# Sheet2Doc - Spreadsheet to Document Generator

Convert spreadsheet data into formatted Word documents and PDFs based on custom criteria.

## Features

- **Multiple input formats**: CSV, Excel (.xlsx, .xls), Google Sheets
- **Multiple output formats**: Word (.docx) and PDF
- **Flexible filtering**: By row numbers, column values, or custom functions
- **Dynamic column discovery**: Works without knowing field names beforehand
- **Formatted output**: Professional documents with headers and structured data

## Installation

```bash
pip install -r requirements.txt
```

**For PDF conversion**, you also need LibreOffice (alternative to Microsoft Word):
- **macOS**: `brew install --cask libreoffice`
- **Linux**: `sudo apt-get install libreoffice`
- **Windows**: Download from [libreoffice.org](https://www.libreoffice.org/)

## Quick Start

```python
from sheet2doc import Sheet2Doc

# Initialize with your data file
generator = Sheet2Doc("data.csv")
# or: generator = Sheet2Doc("data.xlsx", sheet_name="Sheet1")
# or: generator = Sheet2Doc("https://docs.google.com/spreadsheets/d/YOUR_ID/edit")

# Discover available columns
print(generator.get_columns())

# Preview data
print(generator.preview_data())

# Generate documents
generator.generate_by_rows([2, 5, 10])
generator.generate_by_column_value("Name", "Alice Johnson")
```

## Usage Examples

### 1. Filter by Row Numbers

```python
# Generate document for specific rows (1-indexed)
generator.generate_by_rows([2, 5, 10],
                          filename="selected_rows.docx",
                          title="Selected Records")
```

### 2. Filter by Column Value

```python
# Generate document where Department = "Engineering"
generator.generate_by_column_value("Department", "Engineering")
```

### 3. Custom Filtering

```python
# Filter with custom condition
generator.generate_by_custom_filter(
    lambda row: row["Years of Experience"] >= 5 and row["Department"] == "Engineering",
    filename="senior_engineers.docx",
    title="Senior Engineering Staff"
)
```

### 4. Discover Columns Dynamically

```python
# Get all column names
columns = generator.get_columns()
print(f"Available columns: {columns}")

# Search for columns containing a term
email_cols = generator.search_column("email")
print(f"Email-related columns: {email_cols}")

# Preview first 5 rows
preview = generator.preview_data(5)
print(preview)
```

## Input Formats

### CSV File
```python
generator = Sheet2Doc("data.csv")
```

### Excel File
```python
# Default sheet (first sheet)
generator = Sheet2Doc("data.xlsx")

# Specific sheet
generator = Sheet2Doc("data.xlsx", sheet_name="Sheet1")
```

### Google Sheets
```python
url = "https://docs.google.com/spreadsheets/d/YOUR_SHEET_ID/edit"
generator = Sheet2Doc(url)
```

## Output Format

Both Word (.docx) and PDF files are saved in `output_documents/` directory with:
- Main title
- Generation timestamp and record count
- Each record as a section with bold field names and values

## API Reference

### Class: Sheet2Doc

#### Methods

- `__init__(file_path: str, sheet_name: str = None)` - Initialize with data source
- `get_columns() -> List[str]` - Get all column names
- `preview_data(n: int = 5) -> pd.DataFrame` - Preview first n rows
- `search_column(search_term: str) -> List[str]` - Find columns by search term
- `generate_by_rows(row_numbers: List[int], filename: str = None, title: str = None)` - Filter by row numbers, returns (docx_path, pdf_path)
- `generate_by_column_value(column: str, value: Any, filename: str = None, title: str = None)` - Filter by column value, returns (docx_path, pdf_path)
- `generate_by_custom_filter(filter_func: Callable, filename: str, title: str)` - Filter using custom function, returns (docx_path, pdf_path)

## Examples

Run the example script:

```bash
python example_usage.py
```

Run the main script with built-in examples:

```bash
python sheet2doc.py
```
