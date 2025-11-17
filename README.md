# Excel to JSONL Converter

CLI tool to convert Excel files to JSONL format with RAGaaS metadata fields.

## Features

- Reads the first sheet of an Excel file using `win32com.client.DispatchEx`
- Converts data to JSONL format
- Adds RAGaaS required metadata fields:
  - `doc_id`: Document ID (auto-generated UUID or custom)
  - `title`: Document title
  - `permission_groups`: List of permission groups
  - `created_time`: Creation timestamp (ISO format)
- Each row in the Excel sheet becomes a separate JSONL entry

## Requirements

- Python 3.6+
- Windows OS (required for `win32com`)
- Microsoft Excel installed

## Installation

```bash
pip install -r requirements.txt
```

## Usage

### Basic Usage

Convert an Excel file to JSONL:

```bash
python excel2jsonl.py input.xlsx
```

This will create `input.jsonl` in the same directory.

### Specify Output File

```bash
python excel2jsonl.py input.xlsx -o output.jsonl
```

### With Custom Metadata

```bash
python excel2jsonl.py input.xlsx -t "Sales Report Q4" -p "sales,finance,management"
```

### Full Options

```bash
python excel2jsonl.py input.xlsx \
  -o output.jsonl \
  -t "Monthly Sales Report" \
  -p "sales,finance" \
  -d "report-2025-01" \
  -c "2025-01-15T10:00:00"
```

## Command Line Options

```
positional arguments:
  excel_file            Path to the Excel file to convert

optional arguments:
  -h, --help            Show this help message and exit
  -o OUTPUT, --output OUTPUT
                        Output JSONL file path (default: same name as input with .jsonl extension)
  -d DOC_ID, --doc-id DOC_ID
                        Document ID (default: auto-generated UUID)
  -t TITLE, --title TITLE
                        Document title (default: Excel filename without extension)
  -p PERMISSION_GROUPS, --permission-groups PERMISSION_GROUPS
                        Permission groups (comma-separated)
  -c CREATED_TIME, --created-time CREATED_TIME
                        Created time in ISO format (default: current time)
```

## Output Format

Each line in the JSONL file represents one row from the Excel sheet:

```json
{"doc_id": "uuid_row_1", "title": "Example", "permission_groups": ["sales", "finance"], "created_time": "2025-11-16T12:00:00", "data": {"Column1": "value1", "Column2": "value2"}}
{"doc_id": "uuid_row_2", "title": "Example", "permission_groups": ["sales", "finance"], "created_time": "2025-11-16T12:00:00", "data": {"Column1": "value3", "Column2": "value4"}}
```

### Output Structure

- `doc_id`: Unique identifier for each row (format: `{base_doc_id}_row_{row_number}`)
- `title`: Document title (shared across all rows)
- `permission_groups`: Array of permission group names
- `created_time`: ISO 8601 formatted timestamp
- `data`: Object containing the actual row data with column headers as keys

## Example

Given an Excel file `sales.xlsx` with:

| Product | Price | Quantity |
|---------|-------|----------|
| Apple   | 1.50  | 100      |
| Banana  | 0.75  | 200      |

Running:

```bash
python excel2jsonl.py sales.xlsx -t "Sales Data" -p "sales,inventory"
```

Produces `sales.jsonl`:

```json
{"doc_id": "abc123_row_1", "title": "Sales Data", "permission_groups": ["sales", "inventory"], "created_time": "2025-11-16T12:00:00.000000", "data": {"Product": "Apple", "Price": 1.5, "Quantity": 100}}
{"doc_id": "abc123_row_2", "title": "Sales Data", "permission_groups": ["sales", "inventory"], "created_time": "2025-11-16T12:00:00.000000", "data": {"Product": "Banana", "Price": 0.75, "Quantity": 200}}
```

## Notes

- Only the first sheet of the Excel file is processed
- The first row is treated as headers
- Empty rows are skipped
- Excel datetime values are automatically converted to ISO format
- The tool uses `DispatchEx` to avoid conflicts with existing Excel instances

## License

MIT
