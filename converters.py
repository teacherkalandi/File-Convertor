"""Core file conversion utilities supporting PDF, Word, Excel, and image formats."""

from __future__ import annotations

import os
import re
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path
from typing import Iterable, List, Optional, Tuple

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from pdf2docx import Converter as PdfToDocxConverter
import pdfplumber
from PIL import Image, ImageColor, ImageOps
from pypdf import PdfReader, PdfWriter


class ConversionError(Exception):
    """Raised when a file conversion fails in a user-facing way."""


def _find_soffice() -> str:
    """Locate the LibreOffice binary on PATH."""
    for candidate in ("soffice", "libreoffice"):
        path = shutil.which(candidate)
        if path:
            return path
    raise ConversionError(
        "LibreOffice is not installed on this server. "
        "Please install libreoffice-writer and libreoffice-calc."
    )


def get_libreoffice_version() -> Optional[str]:
    """Return the installed LibreOffice version string, or None if unavailable."""
    try:
        soffice = _find_soffice()
        result = subprocess.run(
            [soffice, "--version"],
            capture_output=True,
            text=True,
            timeout=10,
            check=False,
        )
        if result.returncode == 0:
            return result.stdout.strip()
    except Exception:
        return None
    return None


def parse_page_ranges(range_str: str, total_pages: int) -> List[int]:
    """Parse a 1-indexed page range string like '1-3, 5' into sorted 0-indexed pages."""
    cleaned = range_str.strip()
    if not cleaned:
        return list(range(total_pages))

    pages: set[int] = set()
    parts = [p.strip() for p in cleaned.split(",") if p.strip()]
    if not parts:
        raise ConversionError("Page range is empty or invalid.")

    for part in parts:
        if "-" in part:
            bounds = part.split("-", 1)
            if len(bounds) != 2 or not bounds[0].strip().isdigit() or not bounds[1].strip().isdigit():
                raise ConversionError(f"Invalid page range '{part}'. Use format like 1-3, 5.")
            start = int(bounds[0].strip())
            end = int(bounds[1].strip())
            if start < 1 or end < start or start > total_pages:
                raise ConversionError(
                    f"Page range '{part}' is out of bounds for a {total_pages}-page PDF."
                )
            end = min(end, total_pages)
            pages.update(range(start - 1, end))
        else:
            if not part.isdigit():
                raise ConversionError(f"Invalid page number '{part}'.")
            num = int(part)
            if num < 1 or num > total_pages:
                raise ConversionError(
                    f"Page {num} is out of bounds for a {total_pages}-page PDF."
                )
            pages.add(num - 1)

    if not pages:
        raise ConversionError("No valid pages selected.")
    return sorted(pages)


def inspect_pdf(input_path: Path) -> dict:
    """Return basic metadata about a PDF file."""
    try:
        reader = PdfReader(str(input_path))
        if reader.is_encrypted:
            raise ConversionError("This PDF is password-protected and cannot be read.")
        return {
            "pages": len(reader.pages),
            "encrypted": False,
        }
    except ConversionError:
        raise
    except Exception as exc:
        raise ConversionError(f"Could not read PDF file: {exc}") from exc


def _run_libreoffice_convert(input_path: Path, output_dir: Path, target_format: str = "pdf") -> Path:
    """Convert an Office document using LibreOffice headless with an isolated profile."""
    soffice = _find_soffice()
    output_dir.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory(prefix="lo_profile_") as profile_dir:
        profile_uri = Path(profile_dir).resolve().as_uri()
        cmd = [
            soffice,
            f"-env:UserInstallation={profile_uri}",
            "--headless",
            "--norestore",
            "--nolockcheck",
            "--convert-to",
            target_format,
            "--outdir",
            str(output_dir),
            str(input_path),
        ]
        try:
            result = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                timeout=120,
                check=False,
            )
        except subprocess.TimeoutExpired as exc:
            raise ConversionError("Document conversion timed out. Try a smaller file.") from exc

    expected = output_dir / f"{input_path.stem}.{target_format.split(':', 1)[0]}"
    if result.returncode != 0 or not expected.exists():
        detail = (result.stderr or result.stdout or "").strip()
        raise ConversionError(
            f"LibreOffice failed to convert the document.{f' Details: {detail}' if detail else ''}"
        )
    return expected


def pdf_to_word(
    input_path: Path,
    output_path: Path,
    page_range: str = "",
) -> Tuple[Path, str]:
    """Convert a PDF file to an editable Word (.docx) document."""
    info = inspect_pdf(input_path)
    total_pages = info["pages"]
    if total_pages == 0:
        raise ConversionError("The uploaded PDF has no pages.")

    pages_idx: Optional[List[int]] = None
    if page_range.strip():
        pages_idx = parse_page_ranges(page_range, total_pages)

    converter = PdfToDocxConverter(str(input_path))
    try:
        if pages_idx is not None:
            converter.convert(str(output_path), pages=pages_idx)
        else:
            converter.convert(str(output_path))
    except Exception as exc:
        raise ConversionError(f"Failed to convert PDF to Word: {exc}") from exc
    finally:
        converter.close()

    if not output_path.exists() or output_path.stat().st_size == 0:
        raise ConversionError("Conversion produced an empty Word document.")

    converted_count = len(pages_idx) if pages_idx is not None else total_pages
    noun = "page" if converted_count == 1 else "pages"
    return output_path, f"Converted {converted_count} {noun} to editable DOCX"


def word_to_pdf(input_path: Path, output_dir: Path) -> Tuple[Path, str]:
    """Convert a Word (.doc, .docx, .odt, .rtf) file to PDF via LibreOffice."""
    pdf_path = _run_libreoffice_convert(input_path, output_dir, "pdf")
    try:
        reader = PdfReader(str(pdf_path))
        page_count = len(reader.pages)
        noun = "page" if page_count == 1 else "pages"
        summary = f"Rendered {page_count} {noun} to PDF"
    except Exception:
        summary = "Rendered document to PDF"
    return pdf_path, summary


def _coerce_cell_value(value: object) -> object:
    """Convert numeric text cells cleanly into int/float while keeping text intact."""
    if value is None:
        return ""
    text = str(value).strip()
    text = re.sub(r"\s+", " ", text)
    if not text:
        return ""

    # Plain integer or decimal (including comma thousands separators)
    numeric_candidate = text.replace(",", "")
    if re.fullmatch(r"-?\d+", numeric_candidate):
        # Avoid turning IDs with leading zeros (like "00123") into numbers
        if len(numeric_candidate.lstrip("-")) > 1 and numeric_candidate.lstrip("-").startswith("0"):
            return text
        try:
            return int(numeric_candidate)
        except ValueError:
            return text
    if re.fullmatch(r"-?\d+\.\d+", numeric_candidate):
        try:
            return float(numeric_candidate)
        except ValueError:
            return text
    return text


def _style_worksheet(ws, has_header: bool = True) -> None:
    """Apply clean, readable formatting to a generated Excel worksheet."""
    header_fill = PatternFill(start_color="EEF2F6", end_color="EEF2F6", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="16202A")
    body_font = Font(name="Calibri", size=10, color="1F2933")
    thin = Side(border_style="thin", color="D8DDE3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    col_widths: dict[int, int] = {}

    for row_idx, row in enumerate(ws.iter_rows(), start=1):
        for col_idx, cell in enumerate(row, start=1):
            is_header = has_header and row_idx == 1
            cell.font = header_font if is_header else body_font
            cell.border = border
            cell.alignment = Alignment(
                vertical="center",
                wrap_text=True,
                horizontal="left" if isinstance(cell.value, str) else "right",
            )
            if is_header:
                cell.fill = header_fill
                cell.alignment = Alignment(vertical="center", wrap_text=True, horizontal="left")

            val_len = len(str(cell.value)) if cell.value is not None else 0
            col_widths[col_idx] = min(max(col_widths.get(col_idx, 10), val_len + 4), 48)

    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    if has_header and ws.max_row >= 1:
        ws.freeze_panes = "A2"


def _sanitize_sheet_title(title: str, used: set[str]) -> str:
    """Return a valid, unique Excel sheet name (<= 31 chars)."""
    clean = re.sub(r"[\\/*?:\[\]]", "_", title).strip()[:31] or "Sheet"
    candidate = clean
    counter = 2
    while candidate in used:
        suffix = f"_{counter}"
        candidate = f"{clean[:31 - len(suffix)]}{suffix}"
        counter += 1
    used.add(candidate)
    return candidate


def _extract_lines_to_rows(page: pdfplumber.page.Page) -> List[List[str]]:
    """Group page words by vertical coordinate to recover column-like rows."""
    words = page.extract_words(use_text_flow=False, keep_blank_chars=False)
    if not words:
        text = page.extract_text() or ""
        return [[line.strip()] for line in text.splitlines() if line.strip()]

    # Group words within a small Y tolerance into lines
    lines: List[List[dict]] = []
    for word in sorted(words, key=lambda w: (round(w["top"], 1), w["x0"])):
        if not lines or abs(word["top"] - lines[-1][0]["top"]) > 4.0:
            lines.append([word])
        else:
            lines[-1].append(word)

    rows: List[List[str]] = []
    for line in lines:
        line_sorted = sorted(line, key=lambda w: w["x0"])
        cells: List[str] = []
        current_text = line_sorted[0]["text"]
        prev_x1 = line_sorted[0]["x1"]
        for word in line_sorted[1:]:
            gap = word["x0"] - prev_x1
            # Larger horizontal gap implies a new column
            if gap > 14.0:
                cells.append(current_text)
                current_text = word["text"]
            else:
                current_text += f" {word['text']}"
            prev_x1 = word["x1"]
        cells.append(current_text)
        rows.append(cells)
    return rows


def pdf_to_excel(
    input_path: Path,
    output_path: Path,
    mode: str = "auto",
) -> Tuple[Path, str]:
    """Extract tables (or structured rows) from a PDF into an Excel (.xlsx) workbook."""
    inspect_pdf(input_path)
    wb = Workbook()
    # Remove default empty sheet once we add extracted sheets
    default_sheet = wb.active
    used_names: set[str] = set()
    tables_found = 0
    rows_total = 0

    try:
        with pdfplumber.open(str(input_path)) as pdf:
            if not pdf.pages:
                raise ConversionError("The uploaded PDF has no pages.")

            for page_num, page in enumerate(pdf.pages, start=1):
                extracted_tables: List[List[List[object]]] = []

                if mode in ("auto", "tables"):
                    # First try default line-based table extraction
                    raw_tables = page.extract_tables() or []
                    if not raw_tables and mode == "auto":
                        # Fallback to text-aligned table detection for borderless PDFs
                        raw_tables = (
                            page.extract_tables(
                                {
                                    "vertical_strategy": "text",
                                    "horizontal_strategy": "text",
                                    "snap_tolerance": 3,
                                    "join_tolerance": 3,
                                }
                            )
                            or []
                        )
                    for tbl in raw_tables:
                        cleaned_tbl = [
                            [_coerce_cell_value(cell) for cell in row]
                            for row in tbl
                            if any(cell is not None and str(cell).strip() != "" for cell in row)
                        ]
                        if cleaned_tbl:
                            extracted_tables.append(cleaned_tbl)

                if extracted_tables:
                    for t_idx, tbl in enumerate(extracted_tables, start=1):
                        base_name = (
                            f"Page {page_num}"
                            if len(extracted_tables) == 1
                            else f"Page {page_num} Table {t_idx}"
                        )
                        ws = wb.create_sheet(title=_sanitize_sheet_title(base_name, used_names))
                        for row in tbl:
                            ws.append(row)
                            rows_total += 1
                        _style_worksheet(ws, has_header=len(tbl) > 1)
                        tables_found += 1
                elif mode in ("auto", "lines"):
                    rows = _extract_lines_to_rows(page)
                    if rows:
                        ws = wb.create_sheet(title=_sanitize_sheet_title(f"Page {page_num}", used_names))
                        for row in rows:
                            ws.append([_coerce_cell_value(c) for c in row])
                            rows_total += 1
                        _style_worksheet(ws, has_header=False)
    except ConversionError:
        raise
    except Exception as exc:
        raise ConversionError(f"Failed to extract data from PDF: {exc}") from exc

    if len(wb.sheetnames) > 1 and default_sheet in wb.worksheets:
        wb.remove(default_sheet)
    elif rows_total == 0:
        if mode == "tables":
            raise ConversionError(
                "No bordered tables were detected in this PDF. "
                "Try switching Extraction Mode to 'Auto-detect' or 'All text lines'."
            )
        ws = default_sheet
        ws.title = "Extracted"
        ws.append(["No extractable text or tables found in this PDF (it may be a scanned image)."])

    wb.save(str(output_path))
    sheet_count = len(wb.sheetnames)
    sheet_word = "sheet" if sheet_count == 1 else "sheets"
    if tables_found > 0:
        table_word = "table" if tables_found == 1 else "tables"
        summary = f"Extracted {tables_found} {table_word} ({rows_total} rows) into {sheet_count} {sheet_word}"
    else:
        summary = f"Extracted {rows_total} text rows into {sheet_count} {sheet_word}"
    return output_path, summary


def excel_to_pdf(
    input_path: Path,
    output_dir: Path,
    fit_to_width: bool = True,
    orientation: str = "auto",
) -> Tuple[Path, str]:
    """Convert an Excel (.xlsx, .xls, .csv) spreadsheet to PDF via LibreOffice."""
    source_path = input_path
    temp_copy: Optional[Path] = None

    if input_path.suffix.lower() == ".xlsx" and (fit_to_width or orientation in ("portrait", "landscape")):
        try:
            wb = load_workbook(str(input_path))
            for ws in wb.worksheets:
                if fit_to_width:
                    ws.sheet_properties.pageSetUpPr.fitToPage = True
                    ws.page_setup.fitToWidth = 1
                    ws.page_setup.fitToHeight = 0
                if orientation == "landscape":
                    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
                elif orientation == "portrait":
                    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
                elif orientation == "auto":
                    ws.page_setup.orientation = (
                        ws.ORIENTATION_LANDSCAPE if ws.max_column > 6 else ws.ORIENTATION_PORTRAIT
                    )
            temp_copy = output_dir / f"{input_path.stem}.xlsx"
            output_dir.mkdir(parents=True, exist_ok=True)
            wb.save(str(temp_copy))
            source_path = temp_copy
        except Exception:
            # If styling preprocessing fails for an unusual workbook, convert the original directly
            source_path = input_path

    pdf_path = _run_libreoffice_convert(source_path, output_dir, "pdf")
    try:
        reader = PdfReader(str(pdf_path))
        page_count = len(reader.pages)
        noun = "page" if page_count == 1 else "pages"
        summary = f"Rendered {page_count} {noun} from spreadsheet to PDF"
    except Exception:
        summary = "Rendered spreadsheet to PDF"
    return pdf_path, summary


def _parse_hex_color(color_str: str) -> Tuple[int, int, int]:
    """Parse a hex or named color into an RGB tuple, defaulting to white."""
    try:
        rgb = ImageColor.getrgb(color_str.strip() or "#FFFFFF")
        return rgb[:3]
    except Exception as exc:
        raise ConversionError(f"Invalid background color '{color_str}'. Use a hex code like #FFFFFF.") from exc


def jpg_to_png(
    input_paths: List[Path],
    original_names: List[str],
    output_dir: Path,
    optimize: bool = True,
) -> Tuple[Path, str, str, str]:
    """Convert one or more JPG images to PNG. Returns (path, download_name, media_type, summary)."""
    if not input_paths:
        raise ConversionError("Please upload at least one JPG image.")

    output_dir.mkdir(parents=True, exist_ok=True)
    converted: List[Tuple[Path, str]] = []

    for path, orig_name in zip(input_paths, original_names):
        try:
            with Image.open(path) as img:
                img = ImageOps.exif_transpose(img)
                if img.mode not in ("RGB", "RGBA", "L", "LA", "P"):
                    img = img.convert("RGB")
                stem = Path(orig_name).stem or "image"
                out_name = f"{stem}.png"
                out_path = output_dir / f"{len(converted)}_{out_name}"
                img.save(out_path, format="PNG", optimize=optimize)
                converted.append((out_path, out_name))
        except Exception as exc:
            raise ConversionError(f"Could not convert '{orig_name}' to PNG: {exc}") from exc

    if len(converted) == 1:
        out_path, out_name = converted[0]
        return out_path, out_name, "image/png", "Converted 1 JPG image to lossless PNG"

    zip_path = output_dir / "converted_png_images.zip"
    used_names: set[str] = set()
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for file_path, out_name in converted:
            final_name = _deduplicate_name(out_name, used_names)
            zf.write(file_path, arcname=final_name)
    return zip_path, "converted_png_images.zip", "application/zip", f"Converted {len(converted)} JPG images to PNG (ZIP)"


def png_to_jpg(
    input_paths: List[Path],
    original_names: List[str],
    output_dir: Path,
    quality: int = 90,
    background: str = "#FFFFFF",
) -> Tuple[Path, str, str, str]:
    """Convert one or more PNG images to JPG. Handles transparency via background fill."""
    if not input_paths:
        raise ConversionError("Please upload at least one PNG image.")

    quality = max(10, min(100, int(quality)))
    bg_rgb = _parse_hex_color(background)
    output_dir.mkdir(parents=True, exist_ok=True)
    converted: List[Tuple[Path, str]] = []

    for path, orig_name in zip(input_paths, original_names):
        try:
            with Image.open(path) as img:
                img = ImageOps.exif_transpose(img)
                if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
                    rgba = img.convert("RGBA")
                    canvas = Image.new("RGB", rgba.size, bg_rgb)
                    canvas.paste(rgba, mask=rgba.split()[3])
                    final_img = canvas
                else:
                    final_img = img.convert("RGB")

                stem = Path(orig_name).stem or "image"
                out_name = f"{stem}.jpg"
                out_path = output_dir / f"{len(converted)}_{out_name}"
                final_img.save(out_path, format="JPEG", quality=quality, optimize=True, progressive=True)
                converted.append((out_path, out_name))
        except Exception as exc:
            raise ConversionError(f"Could not convert '{orig_name}' to JPG: {exc}") from exc

    if len(converted) == 1:
        out_path, out_name = converted[0]
        return out_path, out_name, "image/jpeg", f"Converted 1 PNG image to JPG (quality {quality}%)"

    zip_path = output_dir / "converted_jpg_images.zip"
    used_names: set[str] = set()
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for file_path, out_name in converted:
            final_name = _deduplicate_name(out_name, used_names)
            zf.write(file_path, arcname=final_name)
    return zip_path, "converted_jpg_images.zip", "application/zip", f"Converted {len(converted)} PNG images to JPG (ZIP, quality {quality}%)"


def _deduplicate_name(filename: str, used: set[str]) -> str:
    """Ensure unique filenames inside a ZIP archive."""
    if filename not in used:
        used.add(filename)
        return filename
    stem = Path(filename).stem
    suffix = Path(filename).suffix
    counter = 2
    while f"{stem}_{counter}{suffix}" in used:
        counter += 1
    unique = f"{stem}_{counter}{suffix}"
    used.add(unique)
    return unique


def merge_pdfs(
    input_paths: Iterable[Path],
    original_names: Iterable[str],
    output_path: Path,
) -> Tuple[Path, str]:
    """Merge multiple PDF files into a single PDF in the provided order."""
    paths = list(input_paths)
    names = list(original_names)
    if len(paths) < 2:
        raise ConversionError("Please upload at least 2 PDF files to merge.")

    writer = PdfWriter()
    total_pages = 0
    for path, name in zip(paths, names):
        try:
            reader = PdfReader(str(path))
            if reader.is_encrypted:
                raise ConversionError(f"'{name}' is password-protected and cannot be merged.")
            if len(reader.pages) == 0:
                raise ConversionError(f"'{name}' contains no pages.")
            for page in reader.pages:
                writer.add_page(page)
            total_pages += len(reader.pages)
        except ConversionError:
            raise
        except Exception as exc:
            raise ConversionError(f"Could not read '{name}': {exc}") from exc

    with open(output_path, "wb") as out_file:
        writer.write(out_file)

    file_count = len(paths)
    page_noun = "page" if total_pages == 1 else "pages"
    return output_path, f"Merged {file_count} PDFs into {total_pages} {page_noun}"
