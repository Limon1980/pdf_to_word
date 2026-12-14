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
В папке проекта (`pdf-to-word`):
```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1

# Установка PyTorch с поддержкой CUDA (например, CUDA 12.4)
pip install torch torchvision --index-url https://download.pytorch.org/whl/cu124

# Установка marker-pdf и pypdf
pip install -r requirements.txt
```
*(Если на машине используется `mineru` вместо `marker-pdf`, установите его отдельно и передавайте флаг `--engine mineru`.)*

---

## Запуск

Положите исходный файл `book.pdf` в корень папки проекта (или укажите путь через `--input`).

### 1. Тестовый прогон (первые 20 страниц)
Рекомендуется сначала проверить качество распознавания и скорость на небольшом диапазоне:
```powershell
python convert_pdf_to_docx.py --input book.pdf --output test_20p.docx --batch-size 20 --start-page 1 --end-page 20
```

### 2. Полная конвертация (1000 страниц)
```powershell
python convert_pdf_to_docx.py --input book.pdf --output book.docx --batch-size 20
```

### Полезные флаги
| Флаг | Назначение |
| :--- | :--- |
| `--batch-size 20` | Размер батча (при частых OOM уменьшите до `10`–`15`, при запасе памяти — до `25`–`30`) |
| `--engine marker\|mineru` | Выбор движка распознавания (по умолчанию `marker`) |
| `--skip-ocr` | Пропустить распознавание и только пересобрать `book.docx` из готовых батчей |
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
