# Fact Checker Document Parser

This project extracts sentences and their associated footnotes from Microsoft Word `.docx` files and exports them to an Excel spreadsheet.

## Features

- Extracts sentences with footnote references from `.docx` documents.
- Resolves footnote numbers to their actual text.
- Outputs results as an `.xlsx` file.

## Requirements

- Python 3.8+
- `python-docx`
- `lxml`
- `pandas`
- `openpyxl`

Install dependencies with:

```bash
pip install -r requirements.txt
```

## Usage

Place your `.docx` file in the project directory, then run:

```bash
python document_parser.py
```

The output will be saved as `output.xlsx`.

## File Structure

- `document_parser.py` — Main script for parsing and exporting.
- `.gitignore` — Standard Python ignores.
- `README.md` — Project documentation.