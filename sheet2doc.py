"""
Sheet to Document Generator
Reads spreadsheet data and generates Word documents and PDFs based on specified criteria.
Supports CSV, Excel (.xlsx, .xls), and Google Sheets (via URL).
"""

import pandas as pd
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx2pdf import convert
import os
import platform
from typing import List, Dict, Any, Callable


class Sheet2Doc:
    def __init__(self, file_path: str, sheet_name: str = None):
        """
        Initialize with path to spreadsheet file.

        Args:
            file_path: Path to CSV/Excel file, or Google Sheets URL
            sheet_name: Sheet name for Excel files (optional, uses first sheet by default)
        """
        self.df = self._load_data(file_path, sheet_name)
        self.output_dir = "output_documents"
        os.makedirs(self.output_dir, exist_ok=True)

    def _load_data(self, file_path: str, sheet_name: str = None) -> pd.DataFrame:
        """Load data from various formats."""
        # Check if it's a Google Sheets URL
        if 'docs.google.com/spreadsheets' in file_path:
            # Convert Google Sheets URL to CSV export URL
            if '/edit' in file_path:
                file_id = file_path.split('/d/')[1].split('/')[0]
                csv_url = f'https://docs.google.com/spreadsheets/d/{file_id}/export?format=csv'
                if sheet_name:
                    csv_url += f'&gid={sheet_name}'
                return pd.read_csv(csv_url)
            else:
                raise ValueError("Invalid Google Sheets URL format")

        # Check file extension
        _, ext = os.path.splitext(file_path)

        if ext.lower() in ['.xlsx', '.xls']:
            # Excel file
            if sheet_name:
                return pd.read_excel(file_path, sheet_name=sheet_name)
            else:
                return pd.read_excel(file_path)
        elif ext.lower() == '.csv':
            # CSV file
            return pd.read_csv(file_path)
        else:
            raise ValueError(f"Unsupported file format: {ext}. Supported: .csv, .xlsx, .xls, or Google Sheets URL")

    def get_columns(self) -> List[str]:
        """Return list of all column names in the dataset."""
        return list(self.df.columns)

    def preview_data(self, n: int = 5) -> pd.DataFrame:
        """Preview first n rows of data."""
        return self.df.head(n)

    def search_column(self, search_term: str) -> List[str]:
        """Search for columns containing the search term (case-insensitive)."""
        return [col for col in self.df.columns if search_term.lower() in col.lower()]

    def filter_by_row_numbers(self, row_numbers: List[int]) -> pd.DataFrame:
        """Filter dataframe by specific row numbers (1-indexed)."""
        # Convert to 0-indexed
        indices = [r - 1 for r in row_numbers if 0 <= r - 1 < len(self.df)]
        return self.df.iloc[indices]

    def filter_by_condition(self, column: str, value: Any) -> pd.DataFrame:
        """Filter dataframe by column value."""
        return self.df[self.df[column] == value]

    def filter_by_custom(self, filter_func: Callable) -> pd.DataFrame:
        """Filter dataframe using custom function."""
        return self.df[self.df.apply(filter_func, axis=1)]

    def create_document(self, filtered_df: pd.DataFrame, filename: str, title: str = "Data Report"):
        """Create a Word document from filtered dataframe."""
        doc = Document()

        # Add title
        title_paragraph = doc.add_heading(title, level=0)
        title_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Add generation info
        info = doc.add_paragraph()
        info.add_run(f"Generated on: {pd.Timestamp.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        info.add_run(f"Total records: {len(filtered_df)}")

        doc.add_paragraph()  # Spacing

        # Add each record
        for idx, row in filtered_df.iterrows():
            # Add record separator
            doc.add_heading(f"Record {idx + 1}", level=1)

            # Add each field with column header as H3
            for column in self.df.columns:
                # Column header as H3
                doc.add_heading(column, level=3)

                # Column value as paragraph
                value = str(row[column]) if pd.notna(row[column]) else "N/A"
                doc.add_paragraph(value)

            doc.add_paragraph()  # Spacing between records

        # Save document
        output_path = os.path.join(self.output_dir, filename)
        doc.save(output_path)
        print(f"✓ Word document created: {output_path}")

        # Convert to PDF
        pdf_path = self._convert_to_pdf(output_path)

        return output_path, pdf_path

    def _convert_to_pdf(self, docx_path: str) -> str:
        """Convert Word document to PDF."""
        pdf_path = docx_path.replace('.docx', '.pdf')

        try:
            # Try using docx2pdf (works on Windows and macOS with Word installed)
            convert(docx_path, pdf_path)
            print(f"✓ PDF created: {pdf_path}")
            return pdf_path
        except Exception as e:
            print(f"⚠ docx2pdf conversion failed: {e}")
            print("  Trying alternative method...")

            try:
                # Alternative: Use LibreOffice (cross-platform)
                import subprocess

                # Check if libreoffice is available
                if platform.system() == "Darwin":  # macOS
                    libreoffice_cmd = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
                else:  # Linux/Windows
                    libreoffice_cmd = "libreoffice"

                subprocess.run([
                    libreoffice_cmd,
                    "--headless",
                    "--convert-to", "pdf",
                    "--outdir", self.output_dir,
                    docx_path
                ], check=True, capture_output=True)

                print(f"✓ PDF created: {pdf_path}")
                return pdf_path

            except Exception as e2:
                print(f"⚠ LibreOffice conversion also failed: {e2}")
                print(f"  Word document saved successfully, but PDF conversion not available.")
                print(f"  To enable PDF conversion, install:")
                print(f"    - macOS: brew install --cask libreoffice")
                print(f"    - Linux: sudo apt-get install libreoffice")
                print(f"    - Windows: Install LibreOffice from https://www.libreoffice.org/")
                return None

    def generate_by_rows(self, row_numbers: List[int], filename: str = None, title: str = None):
        """Generate document for specific row numbers."""
        filtered_df = self.filter_by_row_numbers(row_numbers)
        if filename is None:
            filename = f"rows_{'_'.join(map(str, row_numbers))}.docx"
        if title is None:
            title = f"Data for Rows {', '.join(map(str, row_numbers))}"
        return self.create_document(filtered_df, filename, title)

    def generate_by_column_value(self, column: str, value: Any, filename: str = None, title: str = None):
        """Generate document for records matching column value."""
        filtered_df = self.filter_by_condition(column, value)
        if filename is None:
            filename = f"{column}_{value}.docx".replace(" ", "_")
        if title is None:
            title = f"Data where {column} = {value}"
        return self.create_document(filtered_df, filename, title)

    def generate_by_custom_filter(self, filter_func: Callable, filename: str, title: str):
        """Generate document using custom filter function."""
        filtered_df = self.filter_by_custom(filter_func)
        return self.create_document(filtered_df, filename, title)


# Example usage
if __name__ == "__main__":
    # Initialize
    generator = Sheet2Doc("sample_data.csv")

    print("Available columns:", list(generator.df.columns))
    print(f"Total rows: {len(generator.df)}\n")

    # Example 1: Generate document for specific row numbers
    print("Example 1: Generating document for rows 2, 5, 10...")
    generator.generate_by_rows([2, 5, 10])

    # Example 2: Generate document for specific name
    print("\nExample 2: Generating document for name 'Alice Johnson'...")
    generator.generate_by_column_value("Name", "Alice Johnson",
                                       filename="alice_johnson.docx",
                                       title="Alice Johnson's Information")

    # Example 3: Generate document for specific department
    print("\nExample 3: Generating document for Engineering department...")
    generator.generate_by_column_value("Department", "Engineering",
                                       filename="engineering_dept.docx",
                                       title="Engineering Department Records")

    # Example 4: Generate document using custom filter (Years of Experience >= 5)
    print("\nExample 4: Generating document for employees with 5+ years experience...")
    generator.generate_by_custom_filter(
        lambda row: row["Years of Experience"] >= 5,
        filename="experienced_employees.docx",
        title="Employees with 5+ Years Experience"
    )

    # Example 5: Generate document for multiple names
    print("\nExample 5: Generating document for Bob Smith and Emma Davis...")
    generator.generate_by_custom_filter(
        lambda row: row["Name"] in ["Bob Smith", "Emma Davis"],
        filename="bob_and_emma.docx",
        title="Records for Bob Smith and Emma Davis"
    )

    print("\n✓ All documents generated successfully!")
    print(f"Documents saved in: {generator.output_dir}/")
