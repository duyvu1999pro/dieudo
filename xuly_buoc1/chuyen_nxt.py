"""Cài: pip install openpyxl lxml
Đặt NXT_WH_TCAT.xlsx và template.xlsx cạnh script, chạy: python chuyen_nxt.py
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
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
N = {'s': NS}


def norm(v):
    return ' '.join(str(v or '').strip().casefold().split())


def index_rows(sheet, column, start):
    result, shop = {}, None
    for number, row in enumerate(sheet.iter_rows(min_row=start, values_only=True), start):
        raw = str(row[column] or '').strip()
        match = re.match(r'^(\d{6})\s*-', raw)
        if match:
            shop = match[1]
            key = (shop, 'TOTAL')
        elif raw.isdigit() and len(raw) in (6, 7):
            if shop is None:
                raise ValueError(f'Dòng {number}: mã hàng chưa có cửa hàng.')
            key = (shop, str(int(raw)))
        elif norm(raw) == 'tổng cộng':
            key = ('ALL', 'TOTAL')
        else:
            continue
        if key in result:
            raise ValueError(f'Trùng cửa hàng/mặt hàng {key} tại dòng {number}.')
        result[key] = (number, row)
    return result


def convert(source, template, output):
    if output.resolve() in (source.resolve(), template.resolve()):
        raise ValueError('File kết quả phải khác NXT và template.')
    with warnings.catch_warnings():
        warnings.simplefilter('ignore', UserWarning)
        src = openpyxl.load_workbook(source, read_only=True, data_only=True)
        dst = None
        try:
            dst = openpyxl.load_workbook(template, read_only=True, data_only=False)
            s, t = src.worksheets[0], dst['Tồn kho cửa hàng']
            top, sub = list(s.iter_rows(min_row=1, max_row=2, values_only=True))
            def col(label):
                hits = [i for i, value in enumerate(top) if norm(value) == norm(label)]
                if len(hits) != 1:
                    raise ValueError(f'Không xác định được cột {label} trong NXT.')
                return hits[0]
            end, start = col('TỒN CUỐI'), col('XUẤT TRONG KỲ')
            totals = [i for i in range(start, end) if norm(sub[i]) == '[total]']
            if len(totals) != 1:
                raise ValueError('Không xác định được [Total] trong XUẤT TRONG KỲ.')
            source_columns = [end, col('Sức chứa'), col('Chênh lệch'), totals[0]]
            sources = index_rows(s, col('Mã Hhóa'), 3)
            targets = index_rows(t, 2, 2)  # Mã hàng đúng của mẫu nằm ở cột C.
            summary = [(i, row) for i, row in enumerate(t.iter_rows(min_row=2, values_only=True), 2)
                       if all(v is None for v in row[:4]) and any(v is not None for v in row[4:8])]
            if ('ALL', 'TOTAL') in sources and len(summary) == 1:
                targets[('ALL', 'TOTAL')] = summary[0]
            if set(sources) != set(targets):
                raise ValueError(f'Không khớp mã. Thiếu trong NXT: {sorted(set(targets)-set(sources))}; '
                                 f'thiếu trong template: {sorted(set(sources)-set(targets))}. Chưa ghi file.')
            headers = next(t.iter_rows(min_row=1, max_row=1, values_only=True))
            edits = {}
            for label, source_index in zip(['Tồn Cuối','Sức chứa','Chênh lệch','xuất bán'], source_columns):
                hits = [i+1 for i, v in enumerate(headers) if norm(v) == norm(label)]
                if len(hits) != 1:
                    raise ValueError(f'Không xác định được cột {label} trong template.')
                letter = openpyxl.utils.get_column_letter(hits[0])
                for key, (rownum, _) in targets.items():
                    value = sources[key][1][source_index]
                    if value is not None and (not isinstance(value, (int,float)) or not math.isfinite(value)):
                        raise ValueError(f'Dữ liệu không phải số tại {key}: {value!r}.')
                    edits[f'{letter}{rownum}'] = value
            title = t.title
        finally:
            src.close()
            if dst is not None:
                dst.close()
    with ZipFile(template) as archive:
        book = ET.fromstring(archive.read('xl/workbook.xml'))
        sheet = next(s for s in book.find('s:sheets',N) if s.get('name') == title)
        rels = ET.fromstring(archive.read('xl/_rels/workbook.xml.rels'))
        target = next(r.get('Target') for r in rels if r.get('Id') == sheet.get(f'{{{REL}}}id'))
        sheet_path = posixpath.normpath(target.lstrip('/') if target.startswith('/') else 'xl/'+target)
        root = ET.fromstring(archive.read(sheet_path))
        rows = {int(r.get('r')):r for r in root.findall('s:sheetData/s:row',N)}
        cells = {c.get('r'):c for c in root.findall('s:sheetData/s:row/s:c',N)}
        for address,value in edits.items():
            cell = cells.get(address)
            if cell is None:
                cell = ET.Element(f'{{{NS}}}c',r=address)
                row = rows[int(re.search(r'\d+',address)[0])]
                colnum = openpyxl.utils.column_index_from_string(re.match('[A-Z]+',address)[0])
                idx = next((i for i,c in enumerate(row) if openpyxl.utils.column_index_from_string(
                    re.match('[A-Z]+',c.get('r'))[0]) > colnum),len(row))
                row.insert(idx,cell)
            for child in list(cell):
                cell.remove(child)
            cell.attrib.pop('t',None)
            if value is not None:
                cell.set('t','n')
                ET.SubElement(cell,f'{{{NS}}}v').text = repr(value)
        # Tính cached values cho công thức để openpyxl data_only=True đọc được.
        # I = (E - H + J) / H  (số ngày bán đc)
        # K = G + H - J         (khả năng nhập max)
        def _cell_val(addr):
            c = cells.get(addr)
            if c is None:
                return None
            v = c.find(f'{{{NS}}}v')
            if v is None or v.text is None:
                return None
            try:
                return float(v.text)
            except (ValueError, TypeError):
                return None

        for cell in root.findall('.//s:c[s:f]',N):
            addr = cell.get('r')
            m = re.match(r'([A-Z]+)(\d+)', addr)
            if not m:
                continue
            col_letter, row_num = m[1], m[2]
            result = None
            if col_letter == 'I':
                e = _cell_val(f'E{row_num}')
                h = _cell_val(f'H{row_num}')
                j = _cell_val(f'J{row_num}')
                if h and h != 0:
                    result = ((e or 0) - h + (j or 0)) / h
            elif col_letter == 'K':
                g = _cell_val(f'G{row_num}')
                h = _cell_val(f'H{row_num}')
                j = _cell_val(f'J{row_num}')
                result = (g or 0) + (h or 0) - (j or 0)
            # Ghi cached value
            for cached in cell.findall(f'{{{NS}}}v'):
                cell.remove(cached)
            cell.attrib.pop('t', None)
            if result is not None:
                ET.SubElement(cell, f'{{{NS}}}v').text = repr(result)
        calc = book.find('s:calcPr',N)
        if calc is None:
            calc = ET.Element(f'{{{NS}}}calcPr')
            later = {'oleSize','customWorkbookViews','pivotCaches','smartTagPr','smartTagTypes',
                     'webPublishing','fileRecoveryPr','webPublishObjects','extLst'}
            book.insert(next((i for i,c in enumerate(book) if ET.QName(c).localname in later),len(book)),calc)
        for name,value in [('calcMode','auto'),('fullCalcOnLoad','1'),('forceFullCalc','1')]:
            calc.set(name,value)
        replacements = {sheet_path:ET.tostring(root,encoding='UTF-8',xml_declaration=True),
                        'xl/workbook.xml':ET.tostring(book,encoding='UTF-8',xml_declaration=True)}
        output.parent.mkdir(parents=True,exist_ok=True)
        with tempfile.NamedTemporaryFile(dir=output.parent,suffix='.xlsx',delete=False) as handle:
            temp = Path(handle.name)
        try:
            with ZipFile(temp,'w') as result:
                for info in archive.infolist():
                    result.writestr(info,replacements.get(info.filename,archive.read(info.filename)))
            temp.replace(output)
        finally:
            temp.unlink(missing_ok=True)
    print(f'Đã cập nhật {len(targets)} dòng / {len(edits)} ô. Kết quả: {output.resolve()}')
    print('Mở bằng Excel để các công thức tự tính lại.')


def main():
    folder = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('nxt',nargs='?',type=Path,default=folder/'NXT_WH_TCAT.xlsx')
    parser.add_argument('--template',type=Path,default=folder/'template.xlsx')
    parser.add_argument('--output',type=Path,default=folder/'tonkhocuahang.xlsx')
    args = parser.parse_args()
    try:
        convert(args.nxt,args.template,args.output)
    except (OSError,ValueError,KeyError) as exc:
        parser.exit(1,f'Lỗi: {exc}\n')


if __name__ == '__main__':
    main()
