"""Điền 'nhập hôm nay' từ tab đầu tiên của PTS. Cài: pip install openpyxl lxml
Chạy: python dien_nhap_homnay.py
Mặc định đọc PTS*.xlsx mới nhất và tonkhocuahang.xlsx cạnh script, cập nhật file tồn kho.
"""
import argparse
from collections import defaultdict
from pathlib import Path
import math
import posixpath
import re
import tempfile
import warnings
from zipfile import ZipFile
import openpyxl
from lxml import etree as ET

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
N = {'s': NS}


def fill(pts, stock, output):
    if output.resolve() == pts.resolve():
        raise ValueError('Không được ghi đè file PTS.')
    incoming, skipped = defaultdict(float), []
    with warnings.catch_warnings():
        warnings.simplefilter('ignore', UserWarning)
        source = openpyxl.load_workbook(pts, read_only=True, data_only=True)
        try:
            sheet = source.worksheets[0]
            tab = sheet.title
            rows = list(sheet.values)
            header = next((i for i,r in enumerate(rows[:20])
                           if any(str(v or '').strip().casefold() == 'điểm nhận hàng' for v in r)),None)
            if header is None:
                raise ValueError('Không tìm thấy cột Điểm nhận hàng trong tab đầu PTS.')
            receiver = next(i for i,v in enumerate(rows[header]) if str(v or '').strip().casefold() == 'điểm nhận hàng')
            codes = {i:str(int(v)) for i,v in enumerate(rows[header-1])
                     if isinstance(v,(int,float)) and float(v).is_integer() and 100000 <= v < 10000000}
            if not codes:
                raise ValueError('Không thấy mã mặt hàng ở dòng ngay trên tiêu đề PTS.')
            for rownum,row in enumerate(rows[header+1:],header+2):
                destination = str(row[receiver] or '').strip()
                # Không lấy các dòng tổng cộng hay số liệu ngoài bảng.
                if not destination or isinstance(row[receiver],(int,float)):
                    continue
                match = re.match(r'^CH\s*0*(\d+)\b',destination,re.I)
                if not match:
                    if any(isinstance(row[i],(int,float)) and row[i] > 0 for i in codes):
                        skipped.append((rownum,destination))
                    continue
                shop = int(match[1])
                for i,code in codes.items():
                    value = row[i]
                    if value is None:
                        continue
                    if not isinstance(value,(int,float)) or not math.isfinite(value) or value < 0:
                        raise ValueError(f'PTS dòng {rownum}: lượng nhập không hợp lệ {value!r}.')
                    if value:
                        incoming[shop,code] += value
        finally:
            source.close()
        target = openpyxl.load_workbook(stock,read_only=True,data_only=False)
        try:
            s = target['Tồn kho cửa hàng']
            data = list(s.values)
            hits = [i+1 for i,v in enumerate(data[0]) if str(v or '').strip().casefold() == 'nhập hôm nay']
            if len(hits) != 1:
                raise ValueError('Không xác định được cột nhập hôm nay trong tồn kho.')
            column = openpyxl.utils.get_column_letter(hits[0])
            products, totals, grand, shop = {}, {}, [], None
            for r,row in enumerate(data[1:],2):
                raw = str(row[2] or '').strip()
                match = re.search(r'CỬA\s*HÀNG\s*0*(\d+)\b',raw,re.I)
                if match:
                    shop = int(match[1])
                    if shop in totals:
                        raise ValueError(f'Trùng mã CH{shop} trong tồn kho.')
                    totals[shop] = r
                elif raw.isdigit() and len(raw) in (6,7):
                    if shop is None:
                        raise ValueError(f'Dòng {r} không có cửa hàng.')
                    key = shop,str(int(raw))
                    if key in products:
                        raise ValueError(f'Trùng cửa hàng/mặt hàng {key}.')
                    products[key] = r
                elif (not any(row[:4]) and any(v is not None for v in row[4:8])) or raw.casefold() == 'tổng cộng':
                    grand.append(r)
            missing = set(incoming)-set(products)
            if missing:
                raise ValueError(f'PTS có cửa hàng/mặt hàng chưa có trong tồn kho: {sorted(missing)}. Chưa ghi file.')
            edits = {f'{column}{r}':incoming.get(key,0) for key,r in products.items()}
            for shop,r in totals.items():
                edits[f'{column}{r}'] = sum(value for (ch,code),value in incoming.items() if ch == shop)
            for r in grand:
                edits[f'{column}{r}'] = sum(incoming.values())
            title = s.title
        finally:
            target.close()
    # Chỉ sửa dữ liệu cột nhập hôm nay, giữ nguyên cấu trúc và định dạng Excel.
    with ZipFile(stock) as archive:
        parts = {name:archive.read(name) for name in archive.namelist()}
        info = archive.infolist()
    book = ET.fromstring(parts['xl/workbook.xml'])
    sheet = next(s for s in book.find('s:sheets',N) if s.get('name') == title)
    relid = sheet.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
    rels = ET.fromstring(parts['xl/_rels/workbook.xml.rels'])
    dest = next(r.get('Target') for r in rels if r.get('Id') == relid)
    path = posixpath.normpath(dest.lstrip('/') if dest.startswith('/') else 'xl/'+dest)
    root = ET.fromstring(parts[path])
    rows = {int(r.get('r')):r for r in root.findall('s:sheetData/s:row',N)}
    cells = {c.get('r'):c for c in root.findall('s:sheetData/s:row/s:c',N)}
    for address,value in edits.items():
        cell = cells.get(address)
        if cell is None:
            cell = ET.Element(f'{{{NS}}}c',r=address)
            row = rows[int(re.search(r'\d+',address)[0])]
            number = openpyxl.utils.column_index_from_string(column)
            index = next((i for i,c in enumerate(row) if openpyxl.utils.column_index_from_string(
                re.match('[A-Z]+',c.get('r'))[0]) > number),len(row))
            row.insert(index,cell)
        for child in list(cell):
            cell.remove(child)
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
    parts[path] = ET.tostring(root,encoding='UTF-8',xml_declaration=True)
    parts['xl/workbook.xml'] = ET.tostring(book,encoding='UTF-8',xml_declaration=True)
    output.parent.mkdir(parents=True,exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=output.parent,suffix='.xlsx',delete=False) as h:
        temp = Path(h.name)
    try:
        with ZipFile(temp,'w') as archive:
            for entry in info:
                archive.writestr(entry,parts[entry.filename])
        temp.replace(output)
    finally:
        temp.unlink(missing_ok=True)
    print(f'PTS: {pts.name}, tab đầu: {tab}')
    print(f'Đã điền {len(incoming)} cặp cửa hàng/mặt hàng có nhập; '
          f'{len({ch for ch,code in incoming})} cửa hàng; tổng {sum(incoming.values()):,.0f} lít.')
    print(f'Các mặt hàng không có lịch nhập được đặt 0; đã cập nhật dòng tổng cửa hàng và tổng cộng.')
    if skipped:
        print(f'Bỏ qua {len(skipped)} dòng giao khách ngoài cửa hàng:')
        for number,name in skipped:
            print(f'  Dòng {number}: {name}')
    print(f'Kết quả: {output.resolve()}. Mở bằng Excel để tính lại công thức.')


def main():
    folder = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--pts',type=Path)
    parser.add_argument('--tonkho',type=Path,default=folder/'tonkhocuahang.xlsx')
    parser.add_argument('--output',type=Path,help='Bỏ trống: cập nhật trực tiếp file tồn kho.')
    args = parser.parse_args()
    try:
        pts = args.pts
        if pts is None:
            candidates = [p for p in folder.glob('*.xlsx') if p.name.upper().startswith('PTS') and not p.name.startswith('~$')]
            if not candidates:
                raise FileNotFoundError('Không thấy PTS*.xlsx cạnh script.')
            pts = max(candidates,key=lambda p:p.stat().st_mtime)
        fill(pts,args.tonkho,args.output or args.tonkho)
    except (OSError,ValueError,KeyError) as exc:
        parser.exit(1,f'Lỗi: {exc}\n')


if __name__ == '__main__':
    main()
