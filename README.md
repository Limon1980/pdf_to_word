# Конвертация PDF с формулами в редактируемый DOCX (под 4 ГБ VRAM)

Скрипт [convert_pdf_to_docx.py](convert_pdf_to_docx.py) переводит объёмный PDF-файл со сложными математическими формулами в `.docx` с нативными формулами Word (OMML).

## Особенности работы
- **Батчевая обработка (по 20–30 страниц)**: PDF режется на чанки, каждый батч обрабатывается в отдельном подпроцессе — после завершения батча ОС гарантированно очищает 4 ГБ VRAM и RAM.
- **Автозащита от CUDA OOM**: при нехватке видеопамяти проблемный батч автоматически делится пополам (вплоть до переключения на CPU для одной страницы).
- **Чекпоинты**: при прерывании (`Ctrl+C`) повторный запуск пропустит уже распознанные батчи в `work_output/batches/`.
- **Проверка формул**: после конвертации через `pandoc` скрипт проверяет `word/document.xml` внутри `.docx`, подсчитывает нативные теги `<m:oMath>` и `<m:oMathPara>` и сохраняет отчёт в `work_output/verification_report.json`.

---

## Подготовка на новом компьютере (Windows)

### 1. Требования
- **Python 3.10–3.12** (рекомендуется для совместимости с `marker-pdf` и `torch` CUDA).
- **Видеокарта NVIDIA** с установленным драйвером (4 ГБ VRAM достаточно).
- **Pandoc** (для конвертации Markdown → DOCX с формулами OMML).

### 2. Установка Pandoc
Откройте PowerShell и выполните:
```powershell
winget install JohnMacFarlane.Pandoc
```
После установки **перезапустите терминал**, чтобы команда `pandoc` появилась в `PATH`, и проверьте:
```powershell
pandoc --version
```

### 3. Создание окружения и установка зависимостей

#### Вариант A: MinerU (рекомендуется для сканов со схемами, таблицами и формулами)
`MinerU 4.x` на Windows автоматически использует видеокарту (DirectML + Vulkan) **без Docker**, корректно вырезает рисунки/схемы и даёт чистое распознавание формул.

```powershell
python -m venv .venv_mineru
.\.venv_mineru\Scripts\Activate.ps1
pip install --upgrade pip
pip install -r requirements-mineru.txt
```
*(При первом запуске `MinerU` автоматически скачает и закэширует модели весов.)*

#### Вариант B: Marker (`marker-pdf`)
```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1

# Установка PyTorch с поддержкой CUDA (например, CUDA 12.4)
pip install torch torchvision --index-url https://download.pytorch.org/whl/cu124

# Установка marker-pdf и pypdf
pip install -r requirements.txt
```

---

## Запуск

Положите исходный файл `book.pdf` в корень папки проекта (или укажите путь через `--input`).

### 1. Запуск через MinerU (рекомендуется)
Тестовый прогон (например, страницы 1–20):
```powershell
python convert_pdf_to_docx.py --input book.pdf --output test_20p.docx --work-dir work_output_mineru --engine mineru --start-page 1 --end-page 20
```
Полная конвертация всей книги (с паузой 30 сек. между батчами для охлаждения GPU, при необходимости можно `0` или `60`):
```powershell
python convert_pdf_to_docx.py --input book.pdf --output book.docx --work-dir work_output_mineru --engine mineru --batch-pause 30
```

### 2. Запуск через Marker
```powershell
python convert_pdf_to_docx.py --input book.pdf --output book.docx --batch-size 20
```

### Полезные флаги
| Флаг | Назначение |
| :--- | :--- |
| `--engine marker\|mineru` | Выбор движка распознавания (по умолчанию `marker`; для `MinerU` укажите `mineru`) |
| `--batch-size 20` | Размер батча (при частых OOM уменьшите до `10`–`15`, при запасе памяти — до `25`–`30`) |
| `--batch-pause 30` | Пауза в секундах между новыми батчами для охлаждения GPU (по умолчанию `0`) |
| `--marker-mode <mode>` | Режим `marker_single` (`auto`, `fast`, `balanced`, `indra`, `surya`, `accurate`; `surya`/`accurate` требуют Docker) |
| `--disable-multiprocessing` | Запуск `pdftext` в `marker_single` в 1 поток для снижения нагрузки на ЦП |
| `--skip-ocr` | Пропустить распознавание и только пересобрать `.docx` из готовых батчей (включая сбор изображений в `images/`) |
| `--force` | Перезапустить распознавание даже для уже готовых батчей |
| `--reference-doc style.docx` | Использовать шаблон Word для оформления стилей |

---

## Проверка результата
После завершения:
1. Откройте итоговый `book.docx` в Microsoft Word — формулы должны редактироваться во встроенном редакторе уравнений Word.
2. Посмотрите `work_output/verification_report.json`:
   - `omath_total_count` — общее число нативных формул Word.
   - `unconverted_dollar_fragments` — фрагменты `$...$`, которые не удалось превратить в формулу (если такие есть).
   - `pandoc_math_warnings` — предупреждения Pandoc при разборе LaTeX.
