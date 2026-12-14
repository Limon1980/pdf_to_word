#!/usr/bin/env python3
"""
Скрипт батчевой конвертации объёмного PDF со сложными математическими формулами
в редактируемый файл .docx с нативными формулами Word (OMML).

Оптимизирован под Windows и видеокарты NVIDIA с 4 ГБ VRAM:
- Делит исходный PDF на батчи (по умолчанию 20 страниц).
- Запускает OCR/распознавание (marker-pdf или MinerU) в изолированном подпроцессе
  для гарантированной очистки VRAM/RAM после каждого батча.
- При нехватке VRAM (CUDA OOM) автоматически дробит проблемный батч пополам.
- Объединяет Markdown-результаты и изображения без коллизий имён.
- Конвертирует итоговый Markdown в .docx через pandoc и проверяет наличие
  нативных формул Word (<m:oMath>) в XML-структуре документа.
"""

from __future__ import annotations

import argparse
import gc
import json
import logging
import os
import re
import shutil
import subprocess
import sys
import time
import urllib.parse
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Iterable

# Настройка логирования с выводом в консоль и файл
LOG_FORMAT = "%(asctime)s [%(levelname)s] %(message)s"
logging.basicConfig(level=logging.INFO, format=LOG_FORMAT)
logger = logging.getLogger("pdf_to_docx")

# Пространства имён XML внутри файла word/document.xml
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"

# Признаки нехватки видеопамяти в логах подпроцесса
OOM_PATTERNS = (
    "cuda out of memory",
    "outofmemoryerror",
    "cublas_status_alloc_failed",
    "cuda error: out of memory",
)

# Поддерживаемые расширения изображений, сохраняемых движками OCR
IMAGE_EXTENSIONS = {
    ".png",
    ".jpg",
    ".jpeg",
    ".gif",
    ".bmp",
    ".webp",
    ".svg",
    ".tif",
    ".tiff",
}


@dataclass
class VerificationReport:
    """Отчёт о проверке конвертации формул в итоговом .docx."""

    docx_path: str
    omath_total_count: int
    omath_block_count: int
    omath_inline_count: int
    unconverted_dollar_fragments: list[str]
    pandoc_math_warnings: list[str]
    success: bool


def validate_args(args: argparse.Namespace) -> None:
    """Проверяет корректность входных параметров перед запуском."""
    input_path = Path(args.input)
    if not input_path.is_file():
        raise FileNotFoundError(f"Входной PDF не найден: {input_path.resolve()}")

    if args.batch_size < 1:
        raise ValueError("Размер батча (--batch-size) должен быть >= 1.")

    if args.start_page is not None and args.start_page < 1:
        raise ValueError("Начальная страница (--start-page) должна быть >= 1.")

    if (
        args.start_page is not None
        and args.end_page is not None
        and args.end_page < args.start_page
    ):
        raise ValueError("--end-page не может быть меньше --start-page.")

    if args.reference_doc is not None and not Path(args.reference_doc).is_file():
        raise FileNotFoundError(
            f"Файл шаблона стилей (--reference-doc) не найден: {args.reference_doc}"
        )


def check_external_tools(engine: str, skip_ocr: bool) -> None:
    """Проверяет наличие необходимых внешних утилит в PATH."""
    if shutil.which("pandoc") is None:
        raise RuntimeError(
            "Утилита 'pandoc' не найдена в PATH. "
            "Установите Pandoc (например: winget install JohnMacFarlane.Pandoc) "
            "и перезапустите терминал."
        )

    if not skip_ocr:
        if engine == "marker":
            if shutil.which("marker_single") is None:
                raise RuntimeError(
                    "Команда 'marker_single' не найдена в PATH. "
                    "Убедитесь, что виртуальное окружение активировано и пакет "
                    "'marker-pdf' установлен."
                )
        elif shutil.which("mineru-kit") is None and shutil.which("mineru") is None:
            raise RuntimeError(
                "Команда 'mineru-kit' (или 'mineru') не найдена в PATH. "
                "Убедитесь, что виртуальное окружение (например .venv_mineru) активировано "
                "и пакет 'mineru' установлен."
            )


def get_pdf_page_count(pdf_path: Path) -> int:
    """Возвращает общее количество страниц в PDF."""
    try:
        from pypdf import PdfReader
    except ImportError as exc:
        raise ImportError(
            "Не установлен пакет 'pypdf'. Установите зависимости: pip install -r requirements.txt"
        ) from exc

    reader = PdfReader(str(pdf_path))
    return len(reader.pages)


def split_pdf_chunk(
    source_pdf: Path,
    chunk_pdf: Path,
    start_page: int,
    end_page: int,
) -> Path:
    """
    Вырезает диапазон страниц [start_page, end_page] (нумерация с 1)
    в отдельный временный PDF-файл.
    """
    from pypdf import PdfReader, PdfWriter

    if chunk_pdf.exists():
        return chunk_pdf

    chunk_pdf.parent.mkdir(parents=True, exist_ok=True)
    reader = PdfReader(str(source_pdf))
    writer = PdfWriter()

    for page_idx in range(start_page - 1, end_page):
        writer.add_page(reader.pages[page_idx])

    with chunk_pdf.open("wb") as f_out:
        writer.write(f_out)

    return chunk_pdf


def build_ocr_env(force_cpu: bool = False) -> dict[str, str]:
    """
    Формирует переменные окружения для экономии 4 ГБ VRAM в Windows.
    Ограничивает размеры внутренних батчей Surya/PyTorch.
    """
    env = os.environ.copy()
    env["PYTHONUTF8"] = "1"

    if force_cpu:
        env["TORCH_DEVICE"] = "cpu"
        env["CUDA_VISIBLE_DEVICES"] = ""
    else:
        env["TORCH_DEVICE"] = "cuda"
        # Снижаем фрагментацию видеопамяти PyTorch
        env["PYTORCH_CUDA_ALLOC_CONF"] = "expandable_segments:True"
        # Уменьшаем размеры внутренних батчей моделей распознавания под 4 ГБ VRAM
        env.setdefault("RECOGNITION_BATCH_SIZE", "16")
        env.setdefault("DETECTOR_BATCH_SIZE", "4")
        env.setdefault("LAYOUT_BATCH_SIZE", "4")
        env.setdefault("TABLE_REC_BATCH_SIZE", "4")
        env.setdefault("OCR_BATCH_SIZE", "16")

    return env


def cleanup_memory() -> None:
    """Принудительная очистка памяти Python и кэша CUDA (если доступен)."""
    gc.collect()
    try:
        import torch  # noqa: PLC0415

        if torch.cuda.is_available():
            torch.cuda.empty_cache()
            torch.cuda.ipc_collect()
    except ImportError:
        pass


def find_batch_markdown(batch_dir: Path) -> Path | None:
    """Ищет итоговый .md файл внутри директории результата батча."""
    md_files = sorted(batch_dir.rglob("*.md"))
    if not md_files:
        return None
    # Выбираем самый крупный .md файл, если их несколько (исключая метаданные)
    return max(md_files, key=lambda p: p.stat().st_size)


def run_ocr_subprocess(
    chunk_pdf: Path,
    batch_dir: Path,
    engine: str,
    force_cpu: bool = False,
    marker_mode: str | None = None,
    disable_multiprocessing: bool = False,
) -> tuple[bool, str]:
    """
    Запускает marker_single или mineru в отдельном процессе.
    Изоляция процесса гарантирует полное освобождение VRAM после завершения.
    """
    batch_dir.mkdir(parents=True, exist_ok=True)
    env = build_ocr_env(force_cpu=force_cpu)

    if engine == "marker":
        cmd = [
            "marker_single",
            str(chunk_pdf),
            "--output_dir",
            str(batch_dir),
            "--output_format",
            "markdown",
        ]
        if marker_mode:
            cmd.extend(["--mode", marker_mode])
        if disable_multiprocessing:
            cmd.append("--disable_multiprocessing")
    else:
        if shutil.which("mineru-kit") is not None:
            cmd = [
                "mineru-kit",
                "parse",
                str(chunk_pdf),
                "-o",
                str(batch_dir),
                "-f",
                "markdown",
                "--ocr-mode",
                "auto",
            ]
        else:
            cmd = [
                "mineru",
                "-p",
                str(chunk_pdf),
                "-o",
                str(batch_dir),
                "-m",
                "auto",
            ]

    logger.info("Запуск команды: %s (CPU=%s)", " ".join(cmd), force_cpu)

    process = subprocess.run(
        cmd,
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )

    combined_log = f"{process.stdout}\n{process.stderr}"
    log_file = batch_dir / "ocr_run.log"
    log_file.write_text(combined_log, encoding="utf-8")

    if process.returncode == 0 and find_batch_markdown(batch_dir) is not None:
        return True, combined_log

    return False, combined_log


def is_oom_error(log_text: str) -> bool:
    """Определяет по логу, произошла ли ошибка нехватки видеопамяти (OOM)."""
    lowered = log_text.lower()
    return any(pattern in lowered for pattern in OOM_PATTERNS)


def process_page_range(
    source_pdf: Path,
    chunks_dir: Path,
    batches_dir: Path,
    start_page: int,
    end_page: int,
    engine: str,
    force: bool,
    marker_mode: str | None = None,
    disable_multiprocessing: bool = False,
) -> list[tuple[int, int, Path]]:
    """
    Обрабатывает диапазон страниц [start_page, end_page].
    При возникновении CUDA OOM рекурсивно делит диапазон пополам,
    а для одиночной страницы переключается на CPU.
    """
    batch_tag = f"batch_{start_page:04d}_{end_page:04d}"
    batch_dir = batches_dir / batch_tag

    existing_md = find_batch_markdown(batch_dir) if batch_dir.exists() else None
    if existing_md is not None and not force:
        logger.info("Пропуск %s — уже обработан (%s).", batch_tag, existing_md.name)
        return [(start_page, end_page, existing_md)]

    if force and batch_dir.exists():
        shutil.rmtree(batch_dir, ignore_errors=True)

    chunk_pdf = chunks_dir / f"chunk_{start_page:04d}_{end_page:04d}.pdf"
    split_pdf_chunk(source_pdf, chunk_pdf, start_page, end_page)

    ok, log_text = run_ocr_subprocess(
        chunk_pdf,
        batch_dir,
        engine,
        force_cpu=False,
        marker_mode=marker_mode,
        disable_multiprocessing=disable_multiprocessing,
    )
    cleanup_memory()

    if ok:
        md_path = find_batch_markdown(batch_dir)
        assert md_path is not None
        logger.info("Батч %s успешно распознан.", batch_tag)
        return [(start_page, end_page, md_path)]

    # Обработка ошибки OOM: дробим батч пополам
    if is_oom_error(log_text):
        shutil.rmtree(batch_dir, ignore_errors=True)
        if start_page < end_page:
            mid = (start_page + end_page) // 2
            logger.warning(
                "Обнаружен CUDA OOM на страницах %d-%d. "
                "Делим батч на [%d-%d] и [%d-%d].",
                start_page,
                end_page,
                start_page,
                mid,
                mid + 1,
                end_page,
            )
            left = process_page_range(
                source_pdf,
                chunks_dir,
                batches_dir,
                start_page,
                mid,
                engine,
                force,
                marker_mode=marker_mode,
                disable_multiprocessing=disable_multiprocessing,
            )
            right = process_page_range(
                source_pdf,
                chunks_dir,
                batches_dir,
                mid + 1,
                end_page,
                engine,
                force,
                marker_mode=marker_mode,
                disable_multiprocessing=disable_multiprocessing,
            )
            return left + right

        # Если даже 1 страница не помещается в 4 ГБ VRAM — запасной прогон на CPU
        logger.warning(
            "CUDA OOM на одиночной странице %d. Переключение на CPU.", start_page
        )
        ok_cpu, cpu_log = run_ocr_subprocess(
            chunk_pdf,
            batch_dir,
            engine,
            force_cpu=True,
            marker_mode=marker_mode,
            disable_multiprocessing=disable_multiprocessing,
        )
        cleanup_memory()
        if ok_cpu:
            md_path = find_batch_markdown(batch_dir)
            assert md_path is not None
            return [(start_page, end_page, md_path)]
        raise RuntimeError(
            f"Не удалось распознать страницу {start_page} даже на CPU. "
            f"Подробности в {batch_dir / 'ocr_run.log'}\n{cpu_log[-1000:]}"
        )

    raise RuntimeError(
        f"Ошибка распознавания батча {batch_tag}. "
        f"Подробности в {batch_dir / 'ocr_run.log'}\n{log_text[-1000:]}"
    )


def normalize_latex_in_markdown(text: str) -> str:
    """
    Приводит LaTeX-формулы к виду, который стабильно распознаёт Pandoc:
    - Заменяет \\[ ... \\] на $$ ... $$
    - Заменяет \\( ... \\) на $ ... $
    - Убирает крайние пробелы внутри inline-формул ($ x $ -> $x$),
      иначе Pandoc не считает их математикой при tex_math_dollars.
    """
    # Блочные формулы \[ ... \] -> $$ ... $$ (с пустыми строками снаружи)
    text = re.sub(
        r"\\\[(.*?)\\\]",
        lambda m: f"\n\n$$\n{m.group(1).strip()}\n$$\n\n",
        text,
        flags=re.DOTALL,
    )

    # Строчные формулы \( ... \) -> $ ... $
    text = re.sub(
        r"\\\((.*?)\\\)",
        lambda m: f"${m.group(1).strip()}$",
        text,
        flags=re.DOTALL,
    )

    # Заменяем устаревший LaTeX-синтаксис {\bf ...} на \mathbf{...} для корректной работы Pandoc
    text = re.sub(r"\{\s*\\bf\s+([^{}]+)\}", r"\\mathbf{\1}", text)

    # Удаляем пустые блочные формулы ($$ $$) и убираем пустые строки внутри $$ ... $$
    # (пустая строка внутри $$ ... $$ ломает распознавание блока в Pandoc)
    def _clean_block_dollars(match: re.Match[str]) -> str:
        inner = re.sub(r"\n{2,}", "\n", match.group(1).strip())
        if not inner:
            return ""
        return f"\n\n$$\n{inner}\n$$\n\n"

    text = re.sub(r"\$\$(.*?)\$\$", _clean_block_dollars, text, flags=re.DOTALL)

    # Аккуратно очищаем пробелы внутри inline-формул $ ... $, не затрагивая $$ ... $$
    # и не путая закрывающий $ одной формулы с открывающим $ следующей.
    def _clean_inline_dollars(src: str) -> str:
        out: list[str] = []
        i = 0
        n = len(src)
        while i < n:
            # Пропускаем экранированный \$ или блочный $$
            if src[i] == "\\" and i + 1 < n and src[i + 1] == "$":
                out.append("\\$")
                i += 2
                continue
            if src.startswith("$$", i):
                end_block = src.find("$$", i + 2)
                if end_block != -1:
                    out.append(src[i : end_block + 2])
                    i = end_block + 2
                    continue
                out.append("$$")
                i += 2
                continue
            if src[i] == "$":
                # Ищем закрывающий одиночный $ на той же строке
                j = i + 1
                found_end = -1
                while j < n and src[j] != "\n":
                    if src[j] == "\\" and j + 1 < n and src[j + 1] == "$":
                        j += 2
                        continue
                    if src[j] == "$" and not src.startswith("$$", j):
                        found_end = j
                        break
                    j += 1
                if found_end != -1:
                    inner = src[i + 1 : found_end].strip(" \t")
                    if inner and inner != "{}":
                        out.append(f"${inner}$")
                        # Pandoc tex_math_dollars не считает $ закрывающим, если сразу за ним идёт цифра
                        if found_end + 1 < n and src[found_end + 1].isdigit():
                            out.append(" ")
                    i = found_end + 1
                    continue
            out.append(src[i])
            i += 1
        return "".join(out)

    text = _clean_inline_dollars(text)
    # Схлопываем избыточные пустые строки (более 2 подряд)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text


def _extract_md_image_target(raw_target: str) -> str:
    """Извлекает путь к изображению из содержимого скобок Markdown `![](...)`."""
    stripped = raw_target.strip()
    if stripped.startswith("<") and ">" in stripped:
        return stripped[1 : stripped.index(">")].strip()
    return stripped.split(None, 1)[0]


def _allocate_unique_image_name(
    images_dir: Path,
    used_names: set[str],
    batch_prefix: str,
    original_name: str,
) -> str:
    """
    Формирует уникальное безопасное имя файла изображения в общей папке images/,
    исключая перезапись между батчами и подпапками одного батча.
    """
    safe_name = original_name.replace(" ", "_")
    base_stem = Path(safe_name).stem
    suffix = Path(safe_name).suffix

    candidate = f"{batch_prefix}_{safe_name}"
    counter = 1
    while candidate in used_names or (images_dir / candidate).exists():
        candidate = f"{batch_prefix}_{base_stem}_{counter}{suffix}"
        counter += 1

    used_names.add(candidate)
    return candidate


def _resolve_batch_image(
    decoded_rel: str,
    md_dir: Path,
    batch_dir: Path,
) -> Path | None:
    """Ищет файл изображения относительно папки .md, папки батча или по имени внутри батча."""
    rel_path = Path(decoded_rel)
    candidates = [
        (md_dir / rel_path).resolve(),
        (batch_dir / rel_path).resolve(),
    ]
    for candidate in candidates:
        if candidate.is_file():
            return candidate

    # Запасной поиск по имени файла внутри всей папки батча
    target_name = rel_path.name
    if target_name and batch_dir.exists():
        for found in sorted(batch_dir.rglob(target_name)):
            if found.is_file():
                return found.resolve()

    return None


def _find_batch_root(md_path: Path) -> Path:
    """Определяет корневую папку батча (batch_XXXX_YYYY) для данного .md файла."""
    for parent in md_path.parents:
        if parent.name.startswith("batch_"):
            return parent
    return md_path.parent


def rewrite_images_and_copy(
    md_text: str,
    md_dir: Path,
    batch_dir: Path,
    images_dir: Path,
    batch_prefix: str,
    used_names: set[str],
) -> str:
    """
    Копирует все изображения батча в общую папку images/ с уникальными именами
    и обновляет ссылки ![](...) в Markdown на images/<имя_файла>.
    """
    images_dir.mkdir(parents=True, exist_ok=True)
    img_pattern = re.compile(r"!\[([^\]]*)\]\(([^)]+)\)")
    copied_by_src: dict[Path, str] = {}

    def _replace(match: re.Match[str]) -> str:
        alt_text = match.group(1)
        raw_target = match.group(2).strip()

        # Внешние ссылки и встроенные data-URI не трогаем
        if raw_target.startswith(("http://", "https://", "data:", "#")):
            return match.group(0)

        target_path_str = _extract_md_image_target(raw_target)
        decoded_rel = urllib.parse.unquote(target_path_str)
        src_img = _resolve_batch_image(decoded_rel, md_dir, batch_dir)

        if src_img is None:
            logger.warning("Изображение не найдено в батче %s: %s", batch_dir.name, decoded_rel)
            return match.group(0)

        if src_img in copied_by_src:
            new_name = copied_by_src[src_img]
        else:
            new_name = _allocate_unique_image_name(
                images_dir, used_names, batch_prefix, src_img.name
            )
            shutil.copy2(src_img, images_dir / new_name)
            copied_by_src[src_img] = new_name

        return f"![{alt_text}](images/{new_name})"

    rewritten_md = img_pattern.sub(_replace, md_text)

    # Копируем также остальные изображения из подпапок батча, даже если они не встретились в Markdown
    if batch_dir.exists():
        for img_path in sorted(batch_dir.rglob("*")):
            if not img_path.is_file() or img_path.suffix.lower() not in IMAGE_EXTENSIONS:
                continue
            resolved_img = img_path.resolve()
            if resolved_img in copied_by_src:
                continue
            new_name = _allocate_unique_image_name(
                images_dir, used_names, batch_prefix, img_path.name
            )
            shutil.copy2(resolved_img, images_dir / new_name)
            copied_by_src[resolved_img] = new_name

    return rewritten_md


def merge_markdown_batches(
    batch_results: Iterable[tuple[int, int, Path]],
    merged_md_path: Path,
    images_dir: Path,
) -> Path:
    """Объединяет Markdown-файлы всех батчей в единый документ и собирает изображения."""
    if images_dir.exists():
        shutil.rmtree(images_dir, ignore_errors=True)
    images_dir.mkdir(parents=True, exist_ok=True)

    used_names: set[str] = set()
    parts: list[str] = []

    for start_page, end_page, md_path in sorted(batch_results, key=lambda x: x[0]):
        raw_text = md_path.read_text(encoding="utf-8", errors="replace")
        batch_prefix = f"p{start_page:04d}_{end_page:04d}"
        batch_dir = _find_batch_root(md_path)

        text_with_images = rewrite_images_and_copy(
            md_text=raw_text,
            md_dir=md_path.parent,
            batch_dir=batch_dir,
            images_dir=images_dir,
            batch_prefix=batch_prefix,
            used_names=used_names,
        )
        normalized_text = normalize_latex_in_markdown(text_with_images)

        parts.append(f"<!-- Страницы {start_page}-{end_page} -->\n\n{normalized_text.strip()}")

    merged_md_path.write_text("\n\n".join(parts) + "\n", encoding="utf-8")
    logger.info("Итоговый Markdown сохранён: %s (изображений: %d)", merged_md_path, len(used_names))
    return merged_md_path


def convert_markdown_to_docx(
    merged_md_path: Path,
    output_docx: Path,
    work_dir: Path,
    reference_doc: Path | None = None,
) -> list[str]:
    """
    Конвертирует объединённый Markdown в .docx через pandoc.
    Возвращает список предупреждений pandoc, связанных с математическими формулами.
    """
    output_docx.parent.mkdir(parents=True, exist_ok=True)

    cmd = [
        "pandoc",
        str(merged_md_path),
        "--from=markdown+tex_math_dollars+tex_math_single_backslash",
        "--to=docx",
        "--standalone",
        f"--resource-path={work_dir.resolve()}",
        "-o",
        str(output_docx),
    ]

    if reference_doc is not None:
        cmd.extend(["--reference-doc", str(reference_doc)])

    logger.info("Запуск Pandoc: %s", " ".join(cmd))
    result = subprocess.run(
        cmd,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )

    if result.returncode != 0:
        raise RuntimeError(f"Pandoc завершился с ошибкой:\n{result.stderr}")

    for line in result.stderr.splitlines():
        if "could not fetch resource" in line.lower() or "image" in line.lower():
            logger.warning("Pandoc (изображения): %s", line.strip())

    math_warnings = [
        line.strip()
        for line in result.stderr.splitlines()
        if "math" in line.lower() or "tex" in line.lower()
    ]
    return math_warnings


def verify_docx_formulas(
    docx_path: Path,
    pandoc_math_warnings: list[str],
) -> VerificationReport:
    """
    Проверяет XML-структуру итогового .docx:
    - Подсчитывает нативные формулы Word (<m:oMath> и <m:oMathPara>).
    - Ищет нераспознанные остатки LaTeX ($...$ или $$...$$) в тексте (<w:t>).
    """
    if not docx_path.is_file():
        raise FileNotFoundError(f"Итоговый .docx не найден: {docx_path}")

    with zipfile.ZipFile(docx_path, "r") as zf:
        if "word/document.xml" not in zf.namelist():
            raise ValueError("Некорректный .docx: отсутствует word/document.xml")
        xml_bytes = zf.read("word/document.xml")

    root = ET.fromstring(xml_bytes)

    omath_all = root.findall(f".//{{{M_NS}}}oMath")
    omath_para = root.findall(f".//{{{M_NS}}}oMathPara")
    omath_total = len(omath_all)
    omath_block = len(omath_para)
    omath_inline = max(0, omath_total - omath_block)

    # Проверяем текстовые узлы на наличие неконвертированного LaTeX
    text_fragments: list[str] = []
    for t_elem in root.findall(f".//{{{W_NS}}}t"):
        if t_elem.text:
            text_fragments.append(t_elem.text)

    full_plain_text = "".join(text_fragments)
    leftover_matches = re.findall(r"\$\$[^$]{1,120}\$\$|\$[^$\n]{1,120}\$", full_plain_text)
    # Сохраняем до 30 уникальных примеров для отчёта
    unique_leftovers = list(dict.fromkeys(leftover_matches))[:30]

    success = omath_total > 0 and len(unique_leftovers) == 0 and len(pandoc_math_warnings) == 0

    return VerificationReport(
        docx_path=str(docx_path.resolve()),
        omath_total_count=omath_total,
        omath_block_count=omath_block,
        omath_inline_count=omath_inline,
        unconverted_dollar_fragments=unique_leftovers,
        pandoc_math_warnings=pandoc_math_warnings[:30],
        success=success,
    )


def parse_args() -> argparse.Namespace:
    """Разбор аргументов командной строки."""
    parser = argparse.ArgumentParser(
        description="Батчевая конвертация PDF с формулами в .docx (под 4 ГБ VRAM)."
    )
    parser.add_argument(
        "--input",
        default="book.pdf",
        help="Путь к исходному PDF-файлу (по умолчанию: book.pdf).",
    )
    parser.add_argument(
        "--output",
        default="book.docx",
        help="Путь к итоговому .docx файлу (по умолчанию: book.docx).",
    )
    parser.add_argument(
        "--work-dir",
        default="work_output",
        help="Рабочая папка для чанков, батчей и изображений (по умолчанию: work_output).",
    )
    parser.add_argument(
        "--batch-size",
        type=int,
        default=20,
        help="Количество страниц в одном батче (рекомендуется 20–30 для 4 ГБ VRAM).",
    )
    parser.add_argument(
        "--engine",
        choices=("marker", "mineru"),
        default="marker",
        help="Движок распознавания PDF в Markdown (marker или mineru).",
    )
    parser.add_argument(
        "--marker-mode",
        choices=("auto", "no_ocr", "fast", "balanced", "vllm", "indra", "surya", "accurate"),
        default=None,
        help="Режим работы marker_single (например: accurate или surya для GPU-распознавания).",
    )
    parser.add_argument(
        "--disable-multiprocessing",
        action="store_true",
        help="Запускать pdftext в marker_single в 1 поток для снижения нагрузки на ЦП.",
    )
    parser.add_argument(
        "--batch-pause",
        type=int,
        default=0,
        help="Пауза в секундах между обработкой батчей для охлаждения GPU (по умолчанию: 0).",
    )
    parser.add_argument(
        "--start-page",
        type=int,
        default=None,
        help="Начальная страница (с 1) для частичного или тестового запуска.",
    )
    parser.add_argument(
        "--end-page",
        type=int,
        default=None,
        help="Конечная страница (включительно).",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="Перезапустить уже обработанные батчи.",
    )
    parser.add_argument(
        "--skip-ocr",
        action="store_true",
        help="Пропустить OCR и выполнить только объединение и конвертацию в .docx.",
    )
    parser.add_argument(
        "--reference-doc",
        default=None,
        help="Путь к шаблонному .docx для оформления стилей в Pandoc.",
    )
    return parser.parse_args()


def main() -> int:
    """Точка входа скрипта."""
    args = parse_args()
    validate_args(args)
    check_external_tools(args.engine, args.skip_ocr)

    input_pdf = Path(args.input)
    output_docx = Path(args.output)
    work_dir = Path(args.work_dir)
    chunks_dir = work_dir / "chunks"
    batches_dir = work_dir / "batches"
    images_dir = work_dir / "images"
    merged_md = work_dir / "book_merged.md"
    report_path = work_dir / "verification_report.json"

    work_dir.mkdir(parents=True, exist_ok=True)

    total_pages = get_pdf_page_count(input_pdf)
    start_page = args.start_page or 1
    end_page = min(args.end_page or total_pages, total_pages)

    logger.info(
        "Файл: %s (всего страниц: %d). Обработка диапазона: %d–%d (батч=%d, движок=%s).",
        input_pdf.name,
        total_pages,
        start_page,
        end_page,
        args.batch_size,
        args.engine,
    )

    batch_results: list[tuple[int, int, Path]] = []

    if args.skip_ocr:
        # Собираем уже существующие результаты батчей
        for batch_dir in sorted(batches_dir.glob("batch_*")):
            match = re.match(r"batch_(\d+)_(\d+)", batch_dir.name)
            md_file = find_batch_markdown(batch_dir)
            if match and md_file:
                batch_results.append((int(match.group(1)), int(match.group(2)), md_file))
        if not batch_results:
            raise RuntimeError("Не найдено готовых батчей для режима --skip-ocr.")
    else:
        batch_ranges = list(range(start_page, end_page + 1, args.batch_size))
        for idx, cur_start in enumerate(batch_ranges):
            cur_end = min(cur_start + args.batch_size - 1, end_page)
            batch_dir = batches_dir / f"batch_{cur_start:04d}_{cur_end:04d}"
            was_cached = find_batch_markdown(batch_dir) is not None and not args.force
            logger.info("=== Обработка батча %d–%d из %d ===", cur_start, cur_end, end_page)
            res = process_page_range(
                source_pdf=input_pdf,
                chunks_dir=chunks_dir,
                batches_dir=batches_dir,
                start_page=cur_start,
                end_page=cur_end,
                engine=args.engine,
                force=args.force,
                marker_mode=args.marker_mode,
                disable_multiprocessing=args.disable_multiprocessing,
            )
            batch_results.extend(res)
            if args.batch_pause > 0 and not was_cached and idx + 1 < len(batch_ranges):
                logger.info(
                    "Пауза %d сек. для охлаждения GPU перед следующим батчем...",
                    args.batch_pause,
                )
                time.sleep(args.batch_pause)

    merge_markdown_batches(batch_results, merged_md, images_dir)

    ref_doc = Path(args.reference_doc) if args.reference_doc else None
    math_warnings = convert_markdown_to_docx(merged_md, output_docx, work_dir, ref_doc)

    report = verify_docx_formulas(output_docx, math_warnings)
    report_path.write_text(
        json.dumps(asdict(report), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    logger.info("Конвертация завершена: %s", output_docx)
    logger.info(
        "Нативные формулы Word (OMML): всего=%d (блочных=%d, строчных=%d)",
        report.omath_total_count,
        report.omath_block_count,
        report.omath_inline_count,
    )

    if report.unconverted_dollar_fragments:
        logger.warning(
            "Найдены потенциально неконвертированные фрагменты LaTeX (%d шт.). "
            "См. отчёт: %s",
            len(report.unconverted_dollar_fragments),
            report_path,
        )

    if report.pandoc_math_warnings:
        logger.warning(
            "Предупреждения Pandoc по формулам (%d шт.). См. отчёт: %s",
            len(report.pandoc_math_warnings),
            report_path,
        )

    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as exc:  # noqa: BLE001
        logger.exception("Критическая ошибка: %s", exc)
        sys.exit(1)
