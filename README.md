# Document Metadata Extractor (Python)

A small Python tool that scans a folder of documents and extracts structured metadata.
Exports results to CSV and JSON for downstream automation workflows.

## Supported files
- PDF: page count
- DOCX: paragraph + word count
- XLSX: sheet count + sheet names
- Any file: name, type, size, created/modified timestamps

## Setup
```bash
python -m pip install -r requirements.txt