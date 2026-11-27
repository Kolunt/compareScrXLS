# compareScrXLS

Скрипт распознаёт **20-значные коды** на скриншотах (OCR) и проверяет, есть ли они в **колонке C** Excel-файла.

## Требования

- Python 3.10+
- [Tesseract OCR](https://github.com/UB-Mannheim/tesseract/wiki) (Windows: `C:\Program Files\Tesseract-OCR\tesseract.exe`)

## Установка

```bash
pip install -r requirements.txt
```

## Использование

Положите в папку проекта:

- папку со скриншотами (например `фото кодов`) или архив `.zip`;
- файл `.xlsx` с кодами в колонке **C**.

Запуск:

```bash
python compare.py
```

Опции:

```bash
python compare.py --images "фото кодов" --excel "order.xlsx" --sheet "Лист1" --output report.txt
```

Результат — файл `report.txt` со статусами `[OK]`, `[MISSING]`, `[OCR FAIL]`.

## Лицензия

GPL-3.0 (как у репозитория на GitHub).