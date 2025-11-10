"""
Example usage of Sheet2Doc with interactive filtering
"""

from sheet2doc import Sheet2Doc

# Example 1: Load CSV file
print("=" * 60)
print("Example 1: Loading CSV file")
print("=" * 60)
generator = Sheet2Doc("sample_data.csv")

# Discover available columns
print("\nAvailable columns:")
for i, col in enumerate(generator.get_columns(), 1):
    print(f"  {i}. {col}")

# Preview data
print("\nData preview:")
print(generator.preview_data(3))

# Generate document by row numbers
print("\n→ Generating document for rows 2, 5, 10...")
generator.generate_by_rows([2, 5, 10])

# Generate document by column value
print("\n→ Generating document where Department = 'Engineering'...")
generator.generate_by_column_value("Department", "Engineering")

# Generate document using custom filter
print("\n→ Generating document for Years of Experience >= 5...")
generator.generate_by_custom_filter(
    lambda row: row["Years of Experience"] >= 5,
    filename="experienced_staff.docx",
    title="Experienced Staff (5+ Years)"
)


# Example 2: Load Excel file (uncomment if you have an Excel file)
# print("\n" + "=" * 60)
# print("Example 2: Loading Excel file")
# print("=" * 60)
# generator_excel = Sheet2Doc("sample_data.xlsx", sheet_name="Sheet1")
# generator_excel.generate_by_rows([1, 3, 5])


# Example 3: Load Google Sheets (uncomment and add your URL)
# print("\n" + "=" * 60)
# print("Example 3: Loading Google Sheets")
# print("=" * 60)
# google_sheets_url = "https://docs.google.com/spreadsheets/d/YOUR_SHEET_ID/edit"
# generator_google = Sheet2Doc(google_sheets_url)
# generator_google.generate_by_rows([1, 2])


# Example 4: Interactive column search
print("\n" + "=" * 60)
print("Example 4: Searching for columns")
print("=" * 60)
search_results = generator.search_column("name")
print(f"Columns containing 'name': {search_results}")


# Example 5: Complex filtering
print("\n" + "=" * 60)
print("Example 5: Complex filtering")
print("=" * 60)
print("→ Generating document for Engineering dept with 5+ years experience...")
generator.generate_by_custom_filter(
    lambda row: row["Department"] == "Engineering" and row["Years of Experience"] >= 5,
    filename="senior_engineers.docx",
    title="Senior Engineering Staff"
)


print("\n" + "=" * 60)
print("✓ All examples completed!")
print(f"Documents saved in: {generator.output_dir}/")
print("=" * 60)
