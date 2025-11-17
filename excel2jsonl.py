#!/usr/bin/env python3
"""
Excel to JSONL 변환기
Excel 파일의 첫 번째 시트를 RAGaaS 필드가 포함된 JSONL 형식으로 변환합니다.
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
    print("오류: pywin32가 필요합니다. 다음 명령으로 설치하세요: pip install pywin32")
    sys.exit(1)


class ExcelToJSONL:
    """Excel 파일을 RAGaaS 메타데이터가 포함된 JSONL 형식으로 변환합니다."""

    def __init__(self, excel_path, output_path=None, doc_id=None, title=None,
                 permission_groups=None, created_time=None):
        """
        변환기를 초기화합니다.

        인자:
            excel_path: Excel 파일 경로
            output_path: 출력 JSONL 파일 경로 (선택사항)
            doc_id: 문서 ID (선택사항, 제공되지 않으면 자동 생성)
            title: 문서 제목 (선택사항, 제공되지 않으면 파일명 사용)
            permission_groups: 권한 그룹 (선택사항, 쉼표로 구분된 문자열 또는 리스트)
            created_time: 생성 시간 (선택사항, 제공되지 않으면 현재 시간 사용)
        """
        self.excel_path = Path(excel_path).resolve()

        if not self.excel_path.exists():
            raise FileNotFoundError(f"Excel 파일을 찾을 수 없습니다: {excel_path}")

        # 출력 경로 설정
        if output_path:
            self.output_path = Path(output_path).resolve()
        else:
            self.output_path = self.excel_path.with_suffix('.jsonl')

        # 메타데이터 필드 설정
        self.doc_id = doc_id or str(uuid.uuid4())
        self.title = title or self.excel_path.stem

        # 권한 그룹 파싱
        if permission_groups:
            if isinstance(permission_groups, str):
                self.permission_groups = [g.strip() for g in permission_groups.split(',')]
            else:
                self.permission_groups = permission_groups
        else:
            self.permission_groups = []

        # 생성 시간 설정
        if created_time:
            self.created_time = created_time
        else:
            self.created_time = datetime.now().isoformat()

    def read_excel_sheet(self):
        """
        win32com을 사용하여 Excel 파일의 첫 번째 시트를 읽습니다.

        반환값:
            행을 나타내는 딕셔너리 리스트
        """
        print(f"Excel 파일 열기: {self.excel_path}")

        # 새 인스턴스 생성을 위해 DispatchEx 사용
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        try:
            # 워크북 열기
            workbook = excel.Workbooks.Open(str(self.excel_path))

            # 첫 번째 시트 가져오기
            sheet = workbook.Worksheets(1)
            sheet_name = sheet.Name

            print(f"시트 읽기: {sheet_name}")

            # 사용된 범위 가져오기
            used_range = sheet.UsedRange
            rows = used_range.Rows.Count
            cols = used_range.Columns.Count

            print(f"{rows}개 행과 {cols}개 열을 찾았습니다")

            # 모든 데이터 읽기
            data = []

            # 헤더 행 가져오기 (첫 번째 행)
            headers = []
            for col in range(1, cols + 1):
                cell_value = sheet.Cells(1, col).Value
                headers.append(str(cell_value) if cell_value is not None else f"Column_{col}")

            # 데이터 행 읽기 (헤더 건너뛰기)
            for row in range(2, rows + 1):
                row_data = {}
                has_data = False

                for col in range(1, cols + 1):
                    cell_value = sheet.Cells(row, col).Value

                    # 셀 값을 적절한 타입으로 변환
                    if cell_value is not None:
                        has_data = True
                        # datetime 객체 처리
                        if hasattr(cell_value, 'strftime'):
                            cell_value = cell_value.isoformat()

                    row_data[headers[col - 1]] = cell_value

                # 최소한 하나의 비어있지 않은 셀이 있는 경우에만 행 추가
                if has_data:
                    data.append(row_data)

            print(f"{len(data)}개의 데이터 행을 성공적으로 읽었습니다")

            return data

        finally:
            # 정리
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
        Excel을 RAGaaS 메타데이터가 포함된 JSONL 형식으로 변환합니다.
        """
        # Excel 데이터 읽기
        excel_data = self.read_excel_sheet()

        print(f"JSONL 작성 중: {self.output_path}")

        # JSONL 파일 작성
        with open(self.output_path, 'w', encoding='utf-8') as f:
            for idx, row_data in enumerate(excel_data, start=1):
                # RAGaaS 필드가 포함된 JSONL 항목 생성
                jsonl_entry = {
                    "doc_id": f"{self.doc_id}_row_{idx}",
                    "title": self.title,
                    "permission_groups": self.permission_groups,
                    "created_time": self.created_time,
                    "data": row_data
                }

                # 한 줄 JSON으로 작성
                f.write(json.dumps(jsonl_entry, ensure_ascii=False) + '\n')

        print(f"✓ {len(excel_data)}개 행을 JSONL로 성공적으로 변환했습니다")
        print(f"✓ 출력 파일: {self.output_path}")

        return self.output_path


def main():
    """메인 CLI 진입점입니다."""
    parser = argparse.ArgumentParser(
        description='RAGaaS 메타데이터 필드가 포함된 JSONL 형식으로 Excel 파일을 변환합니다',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
예제:
  # 기본 변환
  python excel2jsonl.py input.xlsx

  # 출력 파일 지정
  python excel2jsonl.py input.xlsx -o output.jsonl

  # 사용자 지정 메타데이터 사용
  python excel2jsonl.py input.xlsx -t "매출 보고서" -p "sales,finance" -d "custom-doc-id"

  # 모든 옵션 사용
  python excel2jsonl.py input.xlsx -o output.jsonl -t "보고서" -p "group1,group2" -d "doc-123" -c "2025-01-01T00:00:00"
        """
    )

    parser.add_argument(
        'excel_file',
        help='변환할 Excel 파일 경로'
    )

    parser.add_argument(
        '-o', '--output',
        help='출력 JSONL 파일 경로 (기본값: 입력 파일과 같은 이름에 .jsonl 확장자)',
        default=None
    )

    parser.add_argument(
        '-d', '--doc-id',
        help='문서 ID (기본값: 자동 생성된 UUID)',
        default=None
    )

    parser.add_argument(
        '-t', '--title',
        help='문서 제목 (기본값: 확장자를 제외한 Excel 파일명)',
        default=None
    )

    parser.add_argument(
        '-p', '--permission-groups',
        help='권한 그룹 (쉼표로 구분)',
        default=None
    )

    parser.add_argument(
        '-c', '--created-time',
        help='ISO 형식의 생성 시간 (기본값: 현재 시간)',
        default=None
    )

    args = parser.parse_args()

    try:
        # 변환기 인스턴스 생성
        converter = ExcelToJSONL(
            excel_path=args.excel_file,
            output_path=args.output,
            doc_id=args.doc_id,
            title=args.title,
            permission_groups=args.permission_groups,
            created_time=args.created_time
        )

        # 변환 수행
        converter.convert_to_jsonl()

        return 0

    except FileNotFoundError as e:
        print(f"오류: {e}", file=sys.stderr)
        return 1
    except Exception as e:
        print(f"오류: {e}", file=sys.stderr)
        import traceback
        traceback.print_exc()
        return 1


if __name__ == '__main__':
    sys.exit(main())
