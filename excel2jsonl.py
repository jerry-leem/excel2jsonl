#!/usr/bin/env python3
"""
Excel to JSONL Converter
Converts the first sheet of an Excel file to JSONL format with RAGaaS fields.
"""

import argparse
import json
import os
import sys
from datetime import datetime
from pathlib import Path
import uuid

try:
    import win32com.client
except ImportError:
    print("Error: pywin32 is required. Install it with: pip install pywin32")
    sys.exit(1)


class ExcelToJSONL:
    """Convert Excel files to JSONL format with RAGaaS metadata."""

    def __init__(self, excel_path, output_path=None, doc_id=None, title=None,
                 permission_groups=None, created_time=None):
        """
        Initialize the converter.

        Args:
            excel_path: Path to the Excel file
            output_path: Path to output JSONL file (optional)
            doc_id: Document ID (optional, auto-generated if not provided)
            title: Document title (optional, uses filename if not provided)
            permission_groups: Permission groups (optional, comma-separated string or list)
            created_time: Created time (optional, uses current time if not provided)
        """
        self.excel_path = Path(excel_path).resolve()

        if not self.excel_path.exists():
            raise FileNotFoundError(f"Excel file not found: {excel_path}")

        # Set output path
        if output_path:
            self.output_path = Path(output_path).resolve()
        else:
            self.output_path = self.excel_path.with_suffix('.jsonl')

        # Set metadata fields
        self.doc_id = doc_id or str(uuid.uuid4())
        self.title = title or self.excel_path.stem

        # Parse permission groups
        if permission_groups:
            if isinstance(permission_groups, str):
                self.permission_groups = [g.strip() for g in permission_groups.split(',')]
            else:
                self.permission_groups = permission_groups
        else:
            self.permission_groups = []

        # Set created time
        if created_time:
            self.created_time = created_time
        else:
            self.created_time = datetime.now().isoformat()

    def read_excel_sheet(self):
        """
        Read the first sheet from Excel file using win32com.

        Returns:
            List of dictionaries representing rows
        """
        print(f"Opening Excel file: {self.excel_path}")

        # Use DispatchEx to create a new instance
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        try:
            # Open workbook
            workbook = excel.Workbooks.Open(str(self.excel_path))

            # Get first sheet
            sheet = workbook.Worksheets(1)
            sheet_name = sheet.Name

            print(f"Reading sheet: {sheet_name}")

            # Get used range
            used_range = sheet.UsedRange
            rows = used_range.Rows.Count
            cols = used_range.Columns.Count

            print(f"Found {rows} rows and {cols} columns")

            # Read all data
            data = []

            # Get header row (first row)
            headers = []
            for col in range(1, cols + 1):
                cell_value = sheet.Cells(1, col).Value
                headers.append(str(cell_value) if cell_value is not None else f"Column_{col}")

            # Read data rows (skip header)
            for row in range(2, rows + 1):
                row_data = {}
                has_data = False

                for col in range(1, cols + 1):
                    cell_value = sheet.Cells(row, col).Value

                    # Convert cell value to appropriate type
                    if cell_value is not None:
                        has_data = True
                        # Handle datetime objects
                        if hasattr(cell_value, 'strftime'):
                            cell_value = cell_value.isoformat()

                    row_data[headers[col - 1]] = cell_value

                # Only add row if it has at least one non-empty cell
                if has_data:
                    data.append(row_data)

            print(f"Successfully read {len(data)} data rows")

            return data

        finally:
            # Clean up
            try:
                workbook.Close(SaveChanges=False)
            except:
                pass

            try:
                excel.Quit()
            except:
                pass

    def convert_to_jsonl(self):
        """
        Convert Excel to JSONL format with RAGaaS metadata.
        """
        # Read Excel data
        excel_data = self.read_excel_sheet()

        print(f"Writing JSONL to: {self.output_path}")

        # Write JSONL file
        with open(self.output_path, 'w', encoding='utf-8') as f:
            for idx, row_data in enumerate(excel_data, start=1):
                # Convert row data to string format for content field
                content_parts = []
                for key, value in row_data.items():
                    if value is not None:
                        content_parts.append(f"{key}: {value}")
                content_string = " | ".join(content_parts)

                # Create JSONL entry with RAGaaS fields
                jsonl_entry = {
                    "doc_id": f"{self.doc_id}_row_{idx}",
                    "title": self.title,
                    "permission_groups": self.permission_groups,
                    "created_time": self.created_time,
                    "content": content_string,
                    "data": row_data
                }

                # Write as single line JSON
                f.write(json.dumps(jsonl_entry, ensure_ascii=False) + '\n')

        print(f"✓ Successfully converted {len(excel_data)} rows to JSONL")
        print(f"✓ Output file: {self.output_path}")

        return self.output_path


def main():
    """Main CLI entry point."""
    parser = argparse.ArgumentParser(
        description='Convert Excel files to JSONL format with RAGaaS metadata fields',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Basic conversion
  python excel2jsonl.py input.xlsx

  # Specify output file
  python excel2jsonl.py input.xlsx -o output.jsonl

  # With custom metadata
  python excel2jsonl.py input.xlsx -t "Sales Report" -p "sales,finance" -d "custom-doc-id"

  # With all options
  python excel2jsonl.py input.xlsx -o output.jsonl -t "Report" -p "group1,group2" -d "doc-123" -c "2025-01-01T00:00:00"
        """
    )

    parser.add_argument(
        'excel_file',
        help='Path to the Excel file to convert'
    )

    parser.add_argument(
        '-o', '--output',
        help='Output JSONL file path (default: same name as input with .jsonl extension)',
        default=None
    )

    parser.add_argument(
        '-d', '--doc-id',
        help='Document ID (default: auto-generated UUID)',
        default=None
    )

    parser.add_argument(
        '-t', '--title',
        help='Document title (default: Excel filename without extension)',
        default=None
    )

    parser.add_argument(
        '-p', '--permission-groups',
        help='Permission groups (comma-separated)',
        default=None
    )

    parser.add_argument(
        '-c', '--created-time',
        help='Created time in ISO format (default: current time)',
        default=None
    )

    args = parser.parse_args()

    try:
        # Create converter instance
        converter = ExcelToJSONL(
            excel_path=args.excel_file,
            output_path=args.output,
            doc_id=args.doc_id,
            title=args.title,
            permission_groups=args.permission_groups,
            created_time=args.created_time
        )

        # Perform conversion
        converter.convert_to_jsonl()

        return 0

    except FileNotFoundError as e:
        print(f"Error: {e}", file=sys.stderr)
        return 1
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        import traceback
        traceback.print_exc()
        return 1


if __name__ == '__main__':
    sys.exit(main())
