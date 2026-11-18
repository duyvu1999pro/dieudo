
"""Lọc số ngày bán được < ngưỡng, xuất khả năng nhập max.

Cài đặt: python -m pip install openpyxl
Đặt tonkhocuahang.xlsx cùng thư mục với code.
Chạy: python loc_nhu_cau.py
Kết quả: nhu_cau_nhap.xlsx cùng thư mục với code.
Excel phải tính lại và lưu file trước: openpyxl không tự tính công thức.
"""
import argparse
import math
import re
import sys
from pathlib import Path
from collections import OrderedDict

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, Border, Side

CODES = ('201007', '201005', '601002', '601005')
LABELS = ('E10 95-V', 'E10 95-III', 'Do 0.05S-II', 'Do 0.001S-V')


def numeric(value):
    return isinstance(value, (int, float)) and not isinstance(value, bool) and math.isfinite(value)


def product_code(value):
    if value is None:
        return ''
    if isinstance(value, (int, float)) and value == int(value):
        return str(int(value)).lstrip('0')
    return str(value).strip().lstrip('0')


def pickup_point_code(store):
    """Lấy mã tắt từ tên cửa hàng, ưu tiên số sau 'CỬA HÀNG'."""
    if store is None:
        return ''
    text = str(store).strip()

    # Ví dụ: '271001 - PETROLIMEX - CỬA HÀNG 16' -> 'CH16'.
    # Ưu tiên số cửa hàng hiển thị trong tên, không dùng mã nguồn 271001.
    store_number = re.search(r'\bCỬA\s+HÀNG\s+(\d+)\b', text, re.IGNORECASE)
    if store_number:
        return f'CH{int(store_number.group(1))}'

    # Hỗ trợ tên dạng 'CHXD 107' -> 'CH107'.
    chxd_number = re.search(r'\bCHXD\s*(\d+)\b', text, re.IGNORECASE)
    if chxd_number:
        return f'CH{int(chxd_number.group(1))}'

    # Nếu nguồn đã có mã dạng CH114 thì chuẩn hóa và giữ mã đó.
    short_code = re.search(r'(?<![A-Z0-9])CH\s*[-_]?\s*(\d+)(?!\d)', text, re.IGNORECASE)
    if short_code:
        return f'CH{short_code.group(1)}'

    # Không tìm thấy mã rõ ràng thì giữ nguyên để tránh tự đoán.
    return text


def filter_rows(path, sheet_name, days, inclusive=False):
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f'Không tìm thấy sheet {sheet_name!r}. Có: {wb.sheetnames}')
        sheet = wb[sheet_name]
        header = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True))
        required = {3: 'Tên hàng hóa', 7: 'xuất bán', 8: 'số ngày bán đc', 10: 'khả năng nhập max'}
        for col, title in required.items():
            if len(header) <= col or str(header[col]).strip().casefold() != title.casefold():
                raise ValueError(f'Cấu trúc file khác mẫu: cột {col+1} phải là {title!r}.')
        groups = OrderedDict()
        store_days = {}
        store_sales = {}
        issues = []
        store = None
        seen = set()
        matched = 0
        for row_no, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), 2):
            row = list(row) + [None] * max(0, 14-len(row))
            if row[0] is not None and str(row[0]).strip():
                # Cột C là tên CH chuẩn; cột A là tên mô tả.
                store = str(row[2] or row[0]).strip()
            if not row[3]:
                continue
            if not store:
                raise ValueError(f'Dòng {row_no}: mặt hàng chưa có cửa hàng.')
            code = product_code(row[2])
            if code not in CODES:
                raise ValueError(f'Dòng {row_no}: mã mặt hàng không hỗ trợ {row[2]!r}.')
            key = (store, code)
            if key in seen:
                raise ValueError(f'Dòng {row_no}: trùng cửa hàng/mặt hàng {key}. Không tự ghi đè.')
            seen.add(key)
            sales = row[7]
            if sales is not None and (not numeric(sales) or sales < 0):
                issues.append((row_no, store, row[3], f'Lượng bán/ngày không hợp lệ: {sales!r}. Để trống kết quả.'))
                sales = None
            elif sales is None:
                issues.append((row_no, store, row[3], 'Thiếu lượng bán/ngày hoặc kết quả công thức.'))
            store_sales.setdefault(store, [None]*4)[CODES.index(code)] = sales
            remaining = row[8]
            if not numeric(remaining):
                issues.append((row_no, store, row[3], f'Số ngày không hợp lệ hoặc thiếu kết quả công thức: {remaining!r}'))
                continue
            store_days.setdefault(store, [None]*4)[CODES.index(code)] = remaining
            qualifies = remaining <= days if inclusive else remaining < days
            if not qualifies:
                continue
            maximum = row[10]
            if not numeric(maximum):
                raise ValueError(f'Dòng {row_no}: khả năng nhập max không hợp lệ {maximum!r}.')
            if maximum < 0:
                maximum = 0  # Tồn kho vượt sức chứa, không nhập thêm được
            values = groups.setdefault(store, [None]*12)
            index = CODES.index(code)
            values[index] = maximum if maximum > 0 else None
            values[index + 4] = remaining
            matched += 1
            if remaining < 0:
                issues.append((row_no, store, row[3], f'Số ngày âm ({remaining}). Vẫn lọc theo điều kiện, cần kiểm tra nguồn.'))
        for store, values in groups.items():
            values[4:8] = store_days[store]
            values[8:12] = store_sales[store]
        return groups, issues, matched
    finally:
        wb.close()


def load_khach(path):
    """Đọc file khach.xlsx: mỗi dòng là [201007, 201005, 601002, 601005, mã_khách]."""
    if not path.exists():
        return []
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.active
        rows = []
        for row in ws.iter_rows(values_only=True):
            vals = list(row) + [None] * max(0, 5 - len(row))
            point = vals[4]
            if point is None:
                continue
            point = str(int(point)) if isinstance(point, (int, float)) and not isinstance(point, bool) else str(point).strip()
            amounts = []
            for v in vals[:4]:
                if v is not None and numeric(v) and v > 0:
                    amounts.append(v)
                else:
                    amounts.append(None)
            rows.append([*amounts, point])
        return rows
    finally:
        wb.close()


def export_result(output, groups, issues, khach_rows=None):
    # Mỗi cửa hàng lấy số ngày thấp nhất trong các mặt hàng đã lọc.
    # Bỏ qua ô trống; số ngày bằng nhau giữ thứ tự nguồn, thiếu số ngày xếp cuối.
    groups = OrderedDict(sorted(
        groups.items(),
        key=lambda item: min((value for value in item[1][4:8] if numeric(value)),
                             default=math.inf),
    ))
    wb = Workbook()
    ws = wb.active
    ws.title = 'Nhu cau nhap'
    ws.append([*CODES, None])
    ws.append([*LABELS, 'Điểm nhận hàng'])
    for store, amounts in groups.items():
        ws.append([*amounts[:4], pickup_point_code(store)])
    # Gắn nhu cầu khách hàng vào cuối
    if khach_rows is None:
        khach_rows = []
    for row_data in khach_rows:
        ws.append(row_data)
    thin = Side(style='thin', color='000000')
    dotted = Side(style='dotted', color='999999')
    for row in ws:
        for cell in row:
            cell.font = Font(name='Times New Roman', size=13, bold=True, italic=cell.column == 5 and cell.row > 2)
            cell.alignment = Alignment(vertical='center', horizontal='center' if cell.row <= 2 else ('left' if cell.column == 5 else 'right'), wrap_text=cell.row <= 2)
            cell.border = Border(left=thin, right=thin, top=thin if cell.row <= 2 else dotted, bottom=thin if cell.row <= 2 else dotted)
            if cell.row > 2 and cell.column != 5:
                cell.number_format = '0.###'
        ws.row_dimensions[row[0].row].height = 42 if row[0].row == 2 else 25
    for col in 'ABCD':
        ws.column_dimensions[col].width = 19
    ws.column_dimensions['E'].width = 56
    ws.freeze_panes = 'A3'
    ws.sheet_view.showGridLines = False
    day_sheet = wb.create_sheet('So ngay ban duoc')
    day_sheet.append(['Mã cửa hàng', 'Tên cửa hàng',
                      *(f'{label} ({code}) - ngày' for code, label in zip(CODES, LABELS))])
    for store, values in groups.items():
        day_sheet.append([pickup_point_code(store), store, *values[4:8]])
    for row in day_sheet:
        for cell in row:
            cell.font = Font(name='Times New Roman', size=12, bold=cell.row == 1)
            cell.alignment = Alignment(vertical='center', horizontal='left' if cell.column <= 2 else 'right',
                                       wrap_text=cell.row == 1 or cell.column == 2)
            cell.border = Border(left=thin, right=thin, top=thin if cell.row == 1 else dotted,
                                 bottom=thin if cell.row == 1 else dotted)
            if cell.row > 1 and cell.column >= 3:
                cell.number_format = '0.00'
        day_sheet.row_dimensions[row[0].row].height = 44 if row[0].row == 1 else 30
    for col, width in zip('ABCDEF', (16, 56, 24, 24, 24, 24)):
        day_sheet.column_dimensions[col].width = width
    day_sheet.freeze_panes = 'C2'
    day_sheet.auto_filter.ref = day_sheet.dimensions
    day_sheet.sheet_view.showGridLines = False
    sales_sheet = wb.create_sheet('Luong ban moi ngay')
    sales_sheet.append(['Mã cửa hàng', 'Tên cửa hàng',
                        *(f'{label} ({code}) - lít/ngày' for code, label in zip(CODES, LABELS))])
    for store, values in groups.items():
        sales_sheet.append([pickup_point_code(store), store, *values[8:12]])
    for row in sales_sheet:
        for cell in row:
            cell.font = Font(name='Times New Roman', size=12, bold=cell.row == 1)
            cell.alignment = Alignment(vertical='center', horizontal='left' if cell.column <= 2 else 'right',
                                       wrap_text=cell.row == 1 or cell.column == 2)
            cell.border = Border(left=thin, right=thin, top=thin if cell.row == 1 else dotted,
                                 bottom=thin if cell.row == 1 else dotted)
            if cell.row > 1 and cell.column >= 3:
                cell.number_format = '0.###'
        sales_sheet.row_dimensions[row[0].row].height = 54 if row[0].row == 1 else 30
    for col, width in zip('ABCDEF', (16, 56, 26, 26, 26, 26)):
        sales_sheet.column_dimensions[col].width = width
    sales_sheet.freeze_panes = 'C2'
    sales_sheet.auto_filter.ref = sales_sheet.dimensions
    sales_sheet.sheet_view.showGridLines = False
    if issues:
        check = wb.create_sheet('Du lieu can kiem tra')
        check.append(['Dòng nguồn', 'Cửa hàng', 'Mặt hàng', 'Vấn đề'])
        for issue in issues:
            check.append(issue)
        for col, width in zip('ABCD', (14, 48, 32, 90)):
            check.column_dimensions[col].width = width
        check.freeze_panes = 'A2'
        for cell in check[1]:
            cell.font = Font(bold=True)
    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)
    # Kiểm tra số và ô trống sau khi ghi; không làm tròn dữ liệu gốc.
    saved = load_workbook(output, read_only=True, data_only=True)
    try:
        actual = list(saved['Nhu cau nhap'].iter_rows(min_row=3, values_only=True))
        expected_stores = [tuple([*amounts[:4], pickup_point_code(store)]) for store, amounts in groups.items()]
        expected_khach = [tuple(r) for r in (khach_rows or [])]
        expected = expected_stores + expected_khach
        def equal(a, b):
            if numeric(a) and numeric(b):
                return math.isclose(a, b, rel_tol=1e-12, abs_tol=1e-9)
            return a == b
        if len(actual) != len(expected) or any(len(x) != len(y) or not all(equal(a, b) for a, b in zip(x, y)) for x, y in zip(actual, expected)):
            raise ValueError('Kết quả lưu không khớp dữ liệu đã lọc.')
        actual_days = list(saved['So ngay ban duoc'].iter_rows(min_row=2, values_only=True))
        expected_days = [tuple([pickup_point_code(store), store, *values[4:8]]) for store, values in groups.items()]
        if (len(actual_days) != len(expected_days)
                or any(len(x) != len(y) or not all(equal(a, b) for a, b in zip(x, y))
                       for x, y in zip(actual_days, expected_days))):
            raise ValueError('Số ngày bán được lưu không khớp nguồn.')
        actual_sales = list(saved['Luong ban moi ngay'].iter_rows(min_row=2, values_only=True))
        expected_sales = [tuple([pickup_point_code(store), store, *values[8:12]]) for store, values in groups.items()]
        if (len(actual_sales) != len(expected_sales)
                or any(len(x) != len(y) or not all(equal(a, b) for a, b in zip(x, y))
                       for x, y in zip(actual_sales, expected_sales))):
            raise ValueError('Lượng bán/ngày lưu không khớp nguồn.')
    finally:
        saved.close()


def main():
    script_dir = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(description='Lọc từng mặt hàng theo số ngày bán được và xuất khả năng nhập max.')
    parser.add_argument('--input', type=Path, default=script_dir / 'tonkhocuahang.xlsx', help='Mặc định: tonkhocuahang.xlsx cùng thư mục với code')
    parser.add_argument('--output', type=Path, default=script_dir / 'nhu_cau_nhap.xlsx', help='Mặc định: nhu_cau_nhap.xlsx cùng thư mục với code')
    parser.add_argument('--sheet', default='Tồn kho cửa hàng')
    parser.add_argument('--days', type=float, default=3, help='Ngưỡng ngày, mặc định 3')
    parser.add_argument('--inclusive', action='store_true', help='Dùng <= thay vì <')
    parser.add_argument('--khach', type=Path, default=script_dir / 'khach.xlsx', help='Mặc định: khach.xlsx cùng thư mục với code')
    args = parser.parse_args()
    if not math.isfinite(args.days) or args.days < 0:
        parser.error('--days phải là số không âm, hữu hạn.')
    if args.input.resolve() == args.output.resolve():
        parser.error('File đầu ra phải khác file nguồn.')
    try:
        groups, issues, matched = filter_rows(args.input, args.sheet, args.days, args.inclusive)
        khach_rows = load_khach(args.khach)
        export_result(args.output, groups, issues, khach_rows)
    except (ValueError, OSError, KeyError) as error:
        print(f'LỖI: {error}', file=sys.stderr)
        return 1
    sign = '<=' if args.inclusive else '<'
    print(f'Đã lọc {sign} {args.days:g} ngày: {len(groups)} cửa hàng, {matched} mặt hàng.')
    if khach_rows:
        print(f'Đã gắn {len(khach_rows)} dòng khách hàng từ {args.khach.name}.')
    print(f'File kết quả: {args.output}')
    if issues:
        print(f'{len(issues)} dòng cần kiểm tra. Xem sheet Du lieu can kiem tra.')
    return 0


if __name__ == '__main__':
    sys.exit(main())
