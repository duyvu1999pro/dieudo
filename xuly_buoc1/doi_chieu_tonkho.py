"""Đối chiếu 'Lít trống bể' từ TDH.TONKHO.xlsx vào cột 'Chênh lệch' trong tonkhocuahang.xlsx.

- Copy giá trị từ TDH sang tonkhocuahang theo cửa hàng + mặt hàng.
- Nếu lệch > 20%: KHÔNG copy, báo ra CMD.
- Cửa hàng/mặt hàng thiếu trong TDH: tô cam ô Chênh lệch (giữ giá trị cũ).

Cài: pip install openpyxl lxml
Chạy: python doi_chieu_tonkho.py
"""
import argparse
import math
import posixpath
import re
import tempfile
import warnings
from pathlib import Path
from zipfile import ZipFile

import openpyxl
from lxml import etree as ET

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
N = {'s': NS}

PRODUCT_MAP = {
    'xăng e10 ron 95 mức 5': '201007',
    'xăng e10 ron 95 mức 3': '201005',
    'dầu điêzen 0,05s mức 2': '601002',
    'dầu điêzen 0,001s mức 5': '601005',
}


def norm(v):
    return ' '.join(str(v or '').strip().casefold().split())


def doc_tdh(path):
    """Đọc TDH.TONKHO.xlsx, trả dict {(shop_number, product_code): lit_trong_be}."""
    with warnings.catch_warnings():
        warnings.simplefilter('ignore', UserWarning)
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.active
        # Tìm header row có 'Lít trống bể'
        header_row = None
        lit_col = None
        for i, row in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True), 1):
            for j, v in enumerate(row):
                if norm(v) == 'lít trống bể':
                    header_row = i
                    lit_col = j
                    break
            if header_row:
                break
        if lit_col is None:
            raise ValueError('Không tìm thấy cột "Lít trống bể" trong TDH.TONKHO.')

        result = {}
        current_shop = None
        for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
            a = str(row[0] or '').strip()
            b = str(row[1] or '').strip()
            g = row[lit_col]

            # Store header: col A is integer-like (no dot), col B has 'CỬA HÀNG'
            match_store = re.search(r'CỬA\s*HÀNG\s*0*(\d+)', b, re.I)
            if match_store and '.' not in a:
                current_shop = int(match_store.group(1))
                if isinstance(g, (int, float)) and math.isfinite(g):
                    result[(current_shop, 'TOTAL')] = g
                continue

            # Product summary: col A has X.Y format
            if re.match(r'^\d+\.\d+$', a) and current_shop is not None:
                bn = norm(b)
                code = None
                for pattern, c in PRODUCT_MAP.items():
                    if bn == pattern:
                        code = c
                        break
                if code is None:
                    continue
                if isinstance(g, (int, float)) and math.isfinite(g):
                    result[(current_shop, code)] = g
        return result
    finally:
        wb.close()


def doi_chieu(tdh_path, tonkho_path, output_path):
    """Đối chiếu và ghi kết quả."""
    if output_path.resolve() == tdh_path.resolve():
        raise ValueError('File kết quả phải khác TDH.')

    tdh = doc_tdh(tdh_path)
    print(f'TDH.TONKHO: {len(tdh)} mục ({len({k[0] for k in tdh})} cửa hàng)')

    # Đọc tonkhocuahang để xác định vị trí các cell cần sửa
    with warnings.catch_warnings():
        warnings.simplefilter('ignore', UserWarning)
        wb = openpyxl.load_workbook(tonkho_path, read_only=True, data_only=True)
    try:
        ws = wb['Tồn kho cửa hàng']
        headers = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))

        # Tìm cột Chênh lệch
        chenh_lech_col = None
        for j, v in enumerate(headers):
            if norm(v) == 'chênh lệch':
                chenh_lech_col = j
                break
        if chenh_lech_col is None:
            raise ValueError('Không tìm thấy cột "Chênh lệch" trong tonkhocuahang.')

        col_letter = openpyxl.utils.get_column_letter(chenh_lech_col + 1)

        # Map (shop, code) -> (row_number, old_value)
        targets = {}
        current_shop = None
        for i, row in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
            c = str(row[2] or '').strip()  # Col C: tên CH chuẩn
            match_store = re.search(r'CỬA\s*HÀNG\s*0*(\d+)', c, re.I)
            if match_store:
                current_shop = int(match_store.group(1))
                old_val = row[chenh_lech_col]
                targets[(current_shop, 'TOTAL')] = (i, old_val)
                continue
            # Product row
            code = c.strip()
            if code.isdigit() and len(code) in (6, 7):
                code = str(int(code))
                if current_shop is not None:
                    old_val = row[chenh_lech_col]
                    targets[(current_shop, code)] = (i, old_val)
            # Dòng tổng cộng
            raw_a = str(row[0] or '').strip()
            if not any(row[:4]) and any(v is not None for v in row[4:8]):
                old_val = row[chenh_lech_col]
                targets[('ALL', 'TOTAL')] = (i, old_val)
    finally:
        wb.close()

    print(f'tonkhocuahang: {len(targets)} mục ({len({k[0] for k in targets if k[1] != "TOTAL"})} cửa hàng)')

    # So sánh và quyết định copy/skip/highlight
    edits = {}         # address -> new_value (sẽ ghi)
    highlight = []     # address (tô cam vì thiếu trong TDH)
    highlight_red = [] # address (tô đỏ nhạt vì lệch > 20%)
    skipped = []       # (shop, code, old, new, pct) - lệch > 20%

    for key, (row_num, old_val) in targets.items():
        address = f'{col_letter}{row_num}'

        if key not in tdh:
            # Thiếu trong TDH -> tô cam, giữ giá trị cũ
            highlight.append(address)
            continue

        new_val = tdh[key]

        # Kiểm tra lệch 20%
        if (old_val is not None and isinstance(old_val, (int, float)) and math.isfinite(old_val)
                and isinstance(new_val, (int, float)) and math.isfinite(new_val)):
            # Tính % lệch dựa trên giá trị lớn hơn để tránh chia cho 0
            base = max(abs(old_val), abs(new_val))
            if base > 0:
                pct = abs(new_val - old_val) / base
                if pct > 0.20:
                    shop_label = f'CH{key[0]}' if key[1] != 'TOTAL' else f'CH{key[0]} TỔNG'
                    if key == ('ALL', 'TOTAL'):
                        shop_label = 'TỔNG CỘNG'
                    skipped.append((shop_label, key[1], old_val, new_val, pct * 100))
                    highlight_red.append(address)
                    continue

        # OK -> copy
        edits[address] = new_val

    # Tổng kết cho tổng cộng
    if ('ALL', 'TOTAL') in tdh and ('ALL', 'TOTAL') in targets:
        address = f'{col_letter}{targets[("ALL", "TOTAL")][0]}'
        if address not in edits and address not in [s for s in highlight]:
            # Tính tổng mới từ các TOTAL đã copy
            new_total = sum(tdh.get((shop, 'TOTAL'), 0)
                           for shop in {k[0] for k in targets if k[0] != 'ALL' and k[1] == 'TOTAL'}
                           if (shop, 'TOTAL') in tdh)

    print(f'\nKet qua doi chieu:')
    print(f'  Copy: {len(edits)} o')
    print(f'  To cam (thieu TDH): {len(highlight)} o')
    print(f'  To do nhat (lech >20%): {len(skipped)} o')

    if skipped:
        print(f'\n*** CANH BAO: Cac o lech > 20% (KHONG copy) ***')
        for shop_label, code, old, new, pct in skipped:
            code_label = code if code == 'TOTAL' else f'MH {code}'
            print(f'  {shop_label} [{code_label}]: cu={old:,.1f}  TDH={new:,.1f}  lech={pct:.1f}%')

    # Ghi file kết quả bằng lxml (giữ nguyên format)
    with ZipFile(tonkho_path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
        entries = archive.infolist()

    book = ET.fromstring(parts['xl/workbook.xml'])
    sheet_el = next(s for s in book.find('s:sheets', N) if s.get('name') == 'Tồn kho cửa hàng')
    relid = sheet_el.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
    rels = ET.fromstring(parts['xl/_rels/workbook.xml.rels'])
    dest = next(r.get('Target') for r in rels if r.get('Id') == relid)
    sheet_path = posixpath.normpath(dest.lstrip('/') if dest.startswith('/') else 'xl/' + dest)
    root = ET.fromstring(parts[sheet_path])

    rows_el = {int(r.get('r')): r for r in root.findall('s:sheetData/s:row', N)}
    cells_el = {c.get('r'): c for c in root.findall('s:sheetData/s:row/s:c', N)}

    # Ghi giá trị mới
    for address, value in edits.items():
        cell = cells_el.get(address)
        if cell is None:
            cell = ET.Element(f'{{{NS}}}c', r=address)
            row_num = int(re.search(r'\d+', address)[0])
            row_el = rows_el[row_num]
            col_num = openpyxl.utils.column_index_from_string(re.match('[A-Z]+', address)[0])
            idx = next((i for i, c in enumerate(row_el) if openpyxl.utils.column_index_from_string(
                re.match('[A-Z]+', c.get('r'))[0]) > col_num), len(row_el))
            row_el.insert(idx, cell)
            cells_el[address] = cell
        for child in list(cell):
            cell.remove(child)
        cell.attrib.pop('t', None)
        if value is not None:
            cell.set('t', 'n')
            ET.SubElement(cell, f'{{{NS}}}v').text = repr(value)

    # Tô màu các ô cần cảnh báo
    if highlight or highlight_red:
        styles_xml = parts.get('xl/styles.xml')
        if styles_xml is None:
            raise ValueError('Không tìm thấy xl/styles.xml')
        styles = ET.fromstring(styles_xml)

        fills = styles.find(f'{{{NS}}}fills')
        if fills is None:
            fills = ET.SubElement(styles, f'{{{NS}}}fills')

        cell_xfs = styles.find(f'{{{NS}}}cellXfs')
        if cell_xfs is None:
            cell_xfs = ET.SubElement(styles, f'{{{NS}}}cellXfs')

        def _tao_style_mau(rgb_hex, sample_addresses):
            """Thêm fill màu + xf style, trả về style ID."""
            new_fill = ET.SubElement(fills, f'{{{NS}}}fill')
            pat = ET.SubElement(new_fill, f'{{{NS}}}patternFill', patternType='solid')
            ET.SubElement(pat, f'{{{NS}}}fgColor', rgb=rgb_hex)
            ET.SubElement(pat, f'{{{NS}}}bgColor', indexed='64')
            fills.set('count', str(len(fills)))
            fill_id = len(fills) - 1

            # Lấy style gốc từ ô mẫu
            base_id = '0'
            for addr in sample_addresses:
                sc = cells_el.get(addr)
                if sc is not None:
                    base_id = sc.get('s', '0')
                    break
            base_xf = list(cell_xfs)[int(base_id)] if int(base_id) < len(list(cell_xfs)) else None
            new_xf = ET.SubElement(cell_xfs, f'{{{NS}}}xf')
            if base_xf is not None:
                for an, av in base_xf.attrib.items():
                    new_xf.set(an, av)
                for child in base_xf:
                    import copy
                    new_xf.append(copy.deepcopy(child))
            new_xf.set('fillId', str(fill_id))
            new_xf.set('applyFill', '1')
            cell_xfs.set('count', str(len(list(cell_xfs))))
            return str(len(list(cell_xfs)) - 1)

        # Cam: thiếu TDH
        if highlight:
            orange_style_id = _tao_style_mau('FFFFA500', highlight)
            for address in highlight:
                cell = cells_el.get(address)
                if cell is not None:
                    cell.set('s', orange_style_id)

        # Đỏ nhạt: lệch > 20%
        if highlight_red:
            red_style_id = _tao_style_mau('FFFF6B6B', highlight_red)
            for address in highlight_red:
                cell = cells_el.get(address)
                if cell is not None:
                    cell.set('s', red_style_id)

        parts['xl/styles.xml'] = ET.tostring(styles, encoding='UTF-8', xml_declaration=True)

    # Tính lại cached values cho công thức
    def _cell_val(addr):
        c = cells_el.get(addr)
        if c is None:
            return None
        v = c.find(f'{{{NS}}}v')
        if v is None or v.text is None:
            return None
        try:
            return float(v.text)
        except (ValueError, TypeError):
            return None

    for cell in root.findall('.//s:c[s:f]', N):
        addr = cell.get('r')
        m = re.match(r'([A-Z]+)(\d+)', addr)
        if not m:
            continue
        col_l, row_n = m[1], m[2]
        result = None
        if col_l == 'I':
            e = _cell_val(f'E{row_n}')
            h = _cell_val(f'H{row_n}')
            j = _cell_val(f'J{row_n}')
            if h and h != 0:
                result = ((e or 0) - h + (j or 0)) / h
        elif col_l == 'K':
            g_val = _cell_val(f'G{row_n}')
            h = _cell_val(f'H{row_n}')
            j = _cell_val(f'J{row_n}')
            result = (g_val or 0) + (h or 0) - (j or 0)
        for cached in cell.findall(f'{{{NS}}}v'):
            cell.remove(cached)
        cell.attrib.pop('t', None)
        if result is not None:
            ET.SubElement(cell, f'{{{NS}}}v').text = repr(result)

    parts[sheet_path] = ET.tostring(root, encoding='UTF-8', xml_declaration=True)

    # Ghi file
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=output_path.parent, suffix='.xlsx', delete=False) as h:
        temp = Path(h.name)
    try:
        with ZipFile(temp, 'w') as archive:
            for entry in entries:
                archive.writestr(entry, parts[entry.filename])
        temp.replace(output_path)
    finally:
        temp.unlink(missing_ok=True)

    print(f'\nKet qua: {output_path.resolve()}')
    if highlight:
        print(f'Cac o to cam (thieu TDH) can kiem tra thu cong.')


def main():
    folder = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--tdh', type=Path, default=folder / 'TDH.TONKHO.xlsx',
                        help='File TDH.TONKHO.xlsx (mặc định: cạnh script)')
    parser.add_argument('--tonkho', type=Path, default=folder / 'tonkhocuahang.xlsx',
                        help='File tonkhocuahang.xlsx (mặc định: cạnh script)')
    parser.add_argument('--output', type=Path,
                        help='File kết quả (mặc định: cập nhật trực tiếp tonkhocuahang.xlsx)')
    args = parser.parse_args()
    try:
        doi_chieu(args.tdh, args.tonkho, args.output or args.tonkho)
    except (OSError, ValueError, KeyError) as exc:
        parser.exit(1, f'Lỗi: {exc}\n')


if __name__ == '__main__':
    main()
