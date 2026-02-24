import json
import mimetypes
from pathlib import Path
from datetime import datetime

import pandas as pd

# Optional libraries (script will still work without these file types)
try:
    from PyPDF2 import PdfReader
except Exception:
    PdfReader = None

try:
    from docx import Document
except Exception:
    Document = None

try:
    import openpyxl
except Exception:
    openpyxl = None


def iso_time(ts: float) -> str:
    return datetime.fromtimestamp(ts).isoformat(timespec="seconds")


def basic_file_metadata(path: Path) -> dict:
    stat = path.stat()
    mime, _ = mimetypes.guess_type(str(path))
    return {
        "file_name": path.name,
        "file_path": str(path.resolve()),
        "extension": path.suffix.lower(),
        "mime_type": mime or "unknown",
        "size_bytes": stat.st_size,
        "created_time": iso_time(stat.st_ctime),
        "modified_time": iso_time(stat.st_mtime),
    }


def pdf_metadata(path: Path) -> dict:
    if PdfReader is None:
        return {"pdf_pages": None}
    try:
        reader = PdfReader(str(path))
        return {"pdf_pages": len(reader.pages)}
    except Exception as e:
        return {"pdf_pages": None, "pdf_error": str(e)}


def docx_metadata(path: Path) -> dict:
    if Document is None:
        return {"docx_paragraphs": None, "docx_word_count": None}
    try:
        doc = Document(str(path))
        text = "\n".join(p.text for p in doc.paragraphs).strip()
        word_count = len(text.split()) if text else 0
        return {
            "docx_paragraphs": len(doc.paragraphs),
            "docx_word_count": word_count,
        }
    except Exception as e:
        return {"docx_paragraphs": None, "docx_word_count": None, "docx_error": str(e)}


def xlsx_metadata(path: Path) -> dict:
    if openpyxl is None:
        return {"xlsx_sheet_count": None, "xlsx_sheets": None}
    try:
        wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
        sheets = wb.sheetnames
        return {
            "xlsx_sheet_count": len(sheets),
            "xlsx_sheets": ", ".join(sheets),
        }
    except Exception as e:
        return {"xlsx_sheet_count": None, "xlsx_sheets": None, "xlsx_error": str(e)}


def extract_folder(input_dir: Path) -> list[dict]:
    records = []
    for item in input_dir.rglob("*"):
        if item.is_file():
            rec = basic_file_metadata(item)

            ext = rec["extension"]
            if ext == ".pdf":
                rec.update(pdf_metadata(item))
            elif ext == ".docx":
                rec.update(docx_metadata(item))
            elif ext == ".xlsx":
                rec.update(xlsx_metadata(item))

            records.append(rec)
    return records


def save_outputs(records: list[dict], output_dir: Path) -> None:
    output_dir.mkdir(parents=True, exist_ok=True)

    df = pd.DataFrame(records)
    df.to_csv(output_dir / "metadata.csv", index=False)

    with open(output_dir / "metadata.json", "w", encoding="utf-8") as f:
        json.dump(records, f, indent=2, ensure_ascii=False)


def main():
    input_dir = Path("input_docs")
    output_dir = Path("output")

    if not input_dir.exists():
        raise FileNotFoundError("input_docs folder not found. Create it and add documents.")

    records = extract_folder(input_dir)
    save_outputs(records, output_dir)

    print(f"Done. Extracted metadata for {len(records)} files.")
    print("Saved: output/metadata.csv and output/metadata.json")


if __name__ == "__main__":
    main()