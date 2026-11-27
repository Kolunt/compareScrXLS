#!/usr/bin/env python3
"""Extract 20-digit codes from screenshots and compare with Excel column C."""

from __future__ import annotations

import argparse
import glob
import re
import sys
import zipfile
from dataclasses import dataclass
from pathlib import Path

import pytesseract
from openpyxl import load_workbook
from PIL import Image

TESSERACT_PATHS = (
    r"C:\Program Files\Tesseract-OCR\tesseract.exe",
    r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
)
IMAGE_EXT = {".png", ".jpg", ".jpeg", ".webp", ".bmp"}
CODE_PATTERN = re.compile(r"\d{20}")


@dataclass
class ScanResult:
    filename: str
    code: str | None
    status: str
    in_excel: bool


def configure_tesseract() -> None:
    for path in TESSERACT_PATHS:
        if Path(path).exists():
            pytesseract.pytesseract.tesseract_cmd = path
            return
    if not pytesseract.get_tesseract_version():
        raise RuntimeError(
            "Tesseract OCR not found. Install from: "
            "https://github.com/UB-Mannheim/tesseract/wiki"
        )


def normalize_code(value) -> str | None:
    if value is None:
        return None
    text = str(value).strip()
    if not text:
        return None
    if text.endswith(".0") and text[:-2].isdigit():
        text = text[:-2]
    if text.isdigit():
        return text.zfill(20)
    return text


def load_excel_column_c(path: Path, sheet_name: str | None = None) -> set[str]:
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet_name] if sheet_name else wb.active
    values: set[str] = set()
    for row in ws.iter_rows(min_col=3, max_col=3, values_only=True):
        code = normalize_code(row[0])
        if code:
            values.add(code)
    wb.close()
    return values


def extract_archive(archive: Path, dest: Path) -> Path:
    dest.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(archive, "r") as zf:
        zf.extractall(dest)
    return dest


def resolve_images_dir(project_dir: Path, images_arg: str | None) -> Path:
    if images_arg:
        path = Path(images_arg)
        if not path.is_absolute():
            path = project_dir / path
        if path.is_file() and path.suffix.lower() == ".zip":
            return extract_archive(path, path.with_suffix(""))
        if path.is_dir():
            return path
        raise FileNotFoundError(f"Images path not found: {path}")

    for candidate in sorted(project_dir.iterdir()):
        if candidate.is_dir() and any(
            f.suffix.lower() in IMAGE_EXT for f in candidate.rglob("*") if f.is_file()
        ):
            return candidate

    for candidate in sorted(project_dir.glob("*.zip")):
        return extract_archive(candidate, candidate.with_suffix(""))

    raise FileNotFoundError(
        f"No image folder or zip archive found in {project_dir}"
    )


def resolve_excel_path(project_dir: Path, excel_arg: str | None) -> Path:
    if excel_arg:
        path = Path(excel_arg)
        if not path.is_absolute():
            path = project_dir / path
        if not path.exists():
            raise FileNotFoundError(f"Excel file not found: {path}")
        return path

    matches = sorted(project_dir.glob("*.xlsx"))
    if not matches:
        raise FileNotFoundError(f"No .xlsx file found in {project_dir}")
    if len(matches) > 1:
        print("Multiple Excel files found, using:", matches[0].name, file=sys.stderr)
    return matches[0]


def iter_images(root: Path):
    for path in sorted(root.rglob("*")):
        if path.is_file() and path.suffix.lower() in IMAGE_EXT:
            yield path


def extract_code_from_text(text: str) -> str | None:
    prefix = "0004660"

    for line in text.splitlines():
        if prefix not in re.sub(r"\D", "", line):
            continue
        digits = re.sub(r"\D", "", line)
        start = digits.find(prefix)
        if start >= 0 and len(digits) >= start + 20:
            return digits[start : start + 20]

    anchor = re.search(r"扫码内容[\s\S]{0,120}?((?:\d[\d\s/|O]{18,30}))", text)
    if anchor:
        digits = re.sub(r"\D", "", anchor.group(1))
        start = digits.find(prefix)
        if start >= 0 and len(digits) >= start + 20:
            return digits[start : start + 20]
        if len(digits) >= 20:
            return digits[:20]

    compact = re.sub(r"\s+", "", text)
    match = re.search(r"0004660\d{13}", compact)
    if match:
        return match.group(0)

    match = CODE_PATTERN.search(compact)
    if match:
        return match.group(0)

    digits = re.sub(r"\D", "", text)
    start = digits.find(prefix)
    if start >= 0 and len(digits) >= start + 20:
        return digits[start : start + 20]

    return None


def ocr_image(path: Path) -> str | None:
    text = pytesseract.image_to_string(Image.open(path), lang="chi_sim+eng")
    return extract_code_from_text(text)


def compare(images_dir: Path, excel_path: Path, sheet_name: str | None) -> tuple[list[ScanResult], set[str]]:
    excel_codes = load_excel_column_c(excel_path, sheet_name)
    # Skip header-like values that are not 20-digit codes.
    excel_codes = {code for code in excel_codes if code.isdigit() and len(code) == 20}

    results: list[ScanResult] = []
    seen: dict[str, str] = {}
    scanned_codes: set[str] = set()

    for image_path in iter_images(images_dir):
        code = ocr_image(image_path)
        filename = image_path.name

        if not code:
            results.append(ScanResult(filename, None, "OCR_FAIL", False))
            continue

        scanned_codes.add(code)

        if code in seen:
            status = f"DUPLICATE ({seen[code]})"
        else:
            seen[code] = filename
            status = "FOUND" if code in excel_codes else "NOT_FOUND"

        results.append(ScanResult(filename, code, status, code in excel_codes))

    return results, scanned_codes


def write_excel_report(
    excel_path: Path,
    output_path: Path,
    scanned_codes: set[str],
    sheet_name: str | None = None,
    match_mark: str = "+",
) -> int:
    """Save a copy of the Excel file with a new first column marking screenshot matches."""
    wb = load_workbook(excel_path)
    ws = wb[sheet_name] if sheet_name else wb.active

    ws.insert_cols(1)
    ws.cell(row=1, column=1, value="Скриншот")

    matched_rows = 0
    for row in range(2, ws.max_row + 1):
        # Column C moved to D after inserting the new first column.
        code = normalize_code(ws.cell(row=row, column=4).value)
        if code and code in scanned_codes:
            ws.cell(row=row, column=1, value=match_mark)
            matched_rows += 1

    wb.save(output_path)
    wb.close()
    return matched_rows


def write_report(results: list[ScanResult], output_path: Path) -> None:
    lines: list[str] = []
    ok = missing = failed = duplicates = 0

    for item in results:
        if item.code is None:
            failed += 1
            lines.append(f"[OCR FAIL]  {item.filename}")
        elif item.status.startswith("DUPLICATE"):
            duplicates += 1
            mark = "OK" if item.in_excel else "MISSING"
            lines.append(
                f"[DUP/{mark}]  {item.filename} -> {item.code} ({item.status})"
            )
        elif item.in_excel:
            ok += 1
            lines.append(f"[OK]        {item.filename} -> {item.code}")
        else:
            missing += 1
            lines.append(f"[MISSING]   {item.filename} -> {item.code}")

    lines.extend(
        [
            "",
            "--- Summary ---",
            f"Screenshots processed: {len(results)}",
            f"Found in Excel (column C): {ok}",
            f"Not found in Excel: {missing}",
            f"OCR failures: {failed}",
            f"Duplicate codes: {duplicates}",
        ]
    )

    output_path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Compare 20-digit codes from screenshots with Excel column C."
    )
    parser.add_argument(
        "--project-dir",
        type=Path,
        default=Path(__file__).resolve().parent,
        help="Project directory with images and Excel file",
    )
    parser.add_argument("--images", help="Folder with screenshots or zip archive")
    parser.add_argument("--excel", help="Excel file path")
    parser.add_argument("--sheet", help="Excel sheet name (default: active sheet)")
    parser.add_argument(
        "--output",
        type=Path,
        default=None,
        help="Text report output path (default: report.txt in project dir)",
    )
    parser.add_argument(
        "--excel-output",
        type=Path,
        default=None,
        help="Excel output path (default: <excel_stem>_result.xlsx in project dir)",
    )
    args = parser.parse_args()

    configure_tesseract()
    project_dir = args.project_dir
    images_dir = resolve_images_dir(project_dir, args.images)
    excel_path = resolve_excel_path(project_dir, args.excel)
    output_path = args.output or (project_dir / "report.txt")
    excel_output_path = args.excel_output or (
        project_dir / f"{excel_path.stem}_result.xlsx"
    )

    print(f"Images: {images_dir}")
    print(f"Excel:  {excel_path}")
    print("Running OCR...")

    results, scanned_codes = compare(images_dir, excel_path, args.sheet)
    write_report(results, output_path)
    matched_rows = write_excel_report(
        excel_path, excel_output_path, scanned_codes, args.sheet
    )

    ok = sum(1 for r in results if r.code and r.in_excel and not r.status.startswith("DUPLICATE"))
    missing = sum(1 for r in results if r.code and not r.in_excel and not r.status.startswith("DUPLICATE"))
    failed = sum(1 for r in results if r.code is None)

    print(f"Done. OK: {ok}, missing: {missing}, OCR fail: {failed}")
    print(f"Excel rows marked: {matched_rows}")
    print(f"Report saved to: {output_path}")
    print(f"Excel saved to: {excel_output_path}")
    return 0 if failed == 0 and missing == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
