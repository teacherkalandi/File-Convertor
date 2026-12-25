# FormatFlow — File Converter Studio

A fast, clean local web app for converting and merging office documents, PDFs, and images with high fidelity.

## Supported Tools

- **PDF to Word** (`.pdf` → `.docx`) using `pdf2docx` with optional page range selection
- **Word to PDF** (`.doc`, `.docx`, `.odt`, `.rtf` → `.pdf`) using LibreOffice Writer
- **PDF to Excel** (`.pdf` → `.xlsx`) using `pdfplumber` + `openpyxl` (table extraction, borderless auto-detection, or line-by-line fallback)
- **Excel to PDF** (`.xlsx`, `.xls`, `.csv`, `.ods` → `.pdf`) using LibreOffice Calc with fit-to-width and orientation controls
- **JPG to PNG** (single or batch `.jpg`/`.jpeg` → `.png` or `.zip`) using Pillow
- **PNG to JPG** (single or batch `.png` → `.jpg` or `.zip`) with quality slider and transparency background fill
- **Merge PDF** (2+ `.pdf` files → single `.pdf`) with drag-and-drop reordering and live page count inspection

## Setup

System packages:
```bash
sudo apt-get install -y --no-install-recommends libreoffice-writer libreoffice-calc fonts-liberation
```

Python dependencies:
```bash
pip install -r requirements.txt
```

## Run

```bash
chmod +x run.sh
./run.sh
```

The server listens on `http://0.0.0.0:8000` by default (override with `PORT=8080 ./run.sh`).
