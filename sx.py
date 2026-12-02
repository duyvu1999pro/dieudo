"""Dieu do xe xang dau - mot file sx.py.

Cai dat: pip install openpyxl scipy
Tang toc cac buoc sau: dung thu muc solver_lib kem theo, hoac pip install ortools.
Chay: python sx.py
Ngan sach mac dinh 360 giay; luu nghiem hop le de xuat khi bo giai het gio.

Toi uu: tong lit -> lit nhu cau chinh -> khach -> lai xe -> khu vuc -> ngay thap nhat -> ngay cao nhat -> diem -> it chuyen ghep 3 -> km -> lan giao.
Ngay cua hang doc tu tab So ngay ban duoc trong nhu_cau_nhap.xlsx; khach quy uoc 0 ngay.
Khong khoa ba luot; khu vuc la uu tien mem.
GHI CHU: Khong tu suy dien ma khach hang, ma cua hang, cu ly, dung tich,
mat hang duoc phep. Thu tu giao: diem gan kho truoc, xa kho sau.
File nguon khong bao gio bi ghi de.
Mot nhu cau duoc giao nhieu chuyen; tong lit tat ca chuyen khong vuot nhu cau.
Cua hang CH: toi da 2 lan nhap; 2 lan nhap phai khac mat hang.
Neu 2 lan nhap, it nhat 1 chuyen xuat phat tu Duc Giang/Nghi Son.
"""

from __future__ import annotations

from collections import defaultdict

from dataclasses import dataclass, replace

from itertools import combinations

from pathlib import Path

import re

import sys

import unicodedata

from datetime import date, datetime
import argparse
from bisect import bisect_left, bisect_right
import time
import random
import math
import json
import multiprocessing
import tempfile
import os
from zipfile import BadZipFile
from openpyxl.utils.exceptions import InvalidFileException
try:
    from scipy.optimize._highspy import _core as _highs_core
except ImportError:
    _highs_core = None

THOI_GIAN_TOI_UU_TOI_DA = 360  # Ngan sach ca lan chay, gom doc/kiem tra/xuat Excel.

from openpyxl import load_workbook, Workbook

from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from scipy.optimize import milp, LinearConstraint, Bounds

from scipy.sparse import coo_matrix, csc_matrix, hstack, vstack

import numpy as np

ROOT = Path(__file__).resolve().parent

OUT = ROOT / 'OUTPUT'

FILES = {
    'pts': ROOT / 'PTS.xlsx',
    'max_pvo': ROOT / 'max_pvo.xlsx',
    'nhu_cau': ROOT / 'nhu_cau_nhap.xlsx',
    'xe': ROOT / 'data_static' / 'dungtichxePTS.xlsx',
    'ghep': ROOT / 'data_static' / 'list_link.xlsx',
    'distance': ROOT / 'data_static' / 'distance.xlsx',
    'location': ROOT / 'data_static' / 'location_chung.xlsx',
}

CH_CHI_NHAN_LAI_XE_MOT_CHUYEN = frozenset(
    f"CH{i}" for i in (108, 109, 110, 111, 112, 114, 115, 121, 122, 123, 126))

MAX_DIEM_MOI_CHUYEN = 3

GIOI_HAN_CHUYEN_1 = 70.0

GIOI_HAN_CHUYEN_2 = 150.0

XE_CHI_GIAO_KHACH = frozenset({'36C15507', '36C16609', '36H22207', '37H10391'})

# Lai xe chi giao cua hang CH, khong giao khach
LAI_XE_CHI_GIAO_CH = frozenset({'Vũ Văn Ất'})

LAI_XE_UU_TIEN = {
    'Trần Văn Khang': frozenset({'CH5', 'CH6', 'CH16', 'CH21', 'CH51'}),
    'Vũ Văn Ất': frozenset({'CH7', 'CH9', 'CH10'}),
    'Lê Anh Đức': frozenset({'CH8', 'CH11', 'CH12'}),
    'Lê Xuân Quỳnh': frozenset({'CH109', 'CH111'}),
    'Lê Lương Thanh': frozenset({'CH30', 'CH31', 'CH32', 'CH34', 'CH36', 'CH37', 'CH118', 'CH119'}),
    'Nguyễn Ngọc Hưng': frozenset({'CH30', 'CH31', 'CH32', 'CH34', 'CH36', 'CH37', 'CH118', 'CH119'}),
    'Nguyễn Văn Hòa': frozenset({'CH30', 'CH31', 'CH32', 'CH34', 'CH36', 'CH37', 'CH118', 'CH119'}),
    'Vũ Văn Phụng': frozenset({'CH81', 'CH82', 'CH83'}),
    'Trần Đức Mạnh': frozenset({'CH81', 'CH82', 'CH83'}),
    'Hoàng Sỹ Tâm': frozenset({'CH15', 'CH26', 'CH27', 'CH59', 'CH60'}),
    'Trịnh Văn Hiền': frozenset({'CH1', 'CH2', 'CH3', 'CH18', 'CH19'}),
    'Phạm Quốc Hạnh': frozenset({'CH30', 'CH31', 'CH32', 'CH34', 'CH36', 'CH37', 'CH41', 'CH42', 'CH43', 'CH46', 'CH49', 'CH118', 'CH119'}),
}
_UU_TIEN_THEO_CH = defaultdict(set)
for _lx, _chs in LAI_XE_UU_TIEN.items():
    for _ch in _chs:
        _UU_TIEN_THEO_CH[_ch].add(_lx)
_UU_TIEN_THEO_CH = dict(_UU_TIEN_THEO_CH)

QUY_TAC_KHO = {
    'đức giang': {
        'mat_hang': frozenset({'201007'}),
        'diem_den': frozenset({'CH8', 'CH9', 'CH28', 'CH29'}),
    },
    'nghi sơn': {'mat_hang': frozenset({'601002'})},
    'nghi hương': {'mat_hang': frozenset({'201005', '601002', '601005'})},
    'bến thủy': {'mat_hang': frozenset({'201005', '601002', '601005'})},
    'pvo': {'mat_hang': frozenset({'201005', '601002', '601005'})},
}

MAX_UNG_VIEN = 150000

class DuLieuLoi(Exception):
    pass

@dataclass(frozen=True)
class Xe:
    bien_so: str
    khu_vuc_uu_tien: str | None
    cac_ngan: dict[int, int]
    mat_hang_ngan: dict[int, frozenset[str]] | None = None

@dataclass(frozen=True)
class Chuyen:
    bien_so: str
    so_chuyen: int
    kho: str
    dong_pts: int
    lai_xe: str

@dataclass(frozen=True)
class NhuCau:
    ma_nhu_cau: str
    ma_diem_den: str
    mat_hang: str
    so_luong: float
    dong_nguon: int

@dataclass
class PhuongAn:
    chuyen: Chuyen
    ma_nhu_cau: tuple[str, ...]
    diem_giao: tuple[str, ...]
    phan_bo_ngan: dict[int, dict]
    tong_san_luong: int
    cu_ly_km: float
    luot_xep: int = 0

def _chuoi(x):
    """Do not normalize codes: only convert Excel scalar to literal string."""
    if x is None:
        return ''
    if isinstance(x, float) and x.is_integer():
        return str(int(x))
    return str(x).strip()

def _so(x, where, positive=True):
    try:
        v = float(x)
        if not np.isfinite(v) or (positive and v <= 0) or (not positive and v < 0):
            raise ValueError()
        return v
    except (ValueError, TypeError):
        raise DuLieuLoi(f'{where}: so khong hop le: {x!r}')

def _khoa_cot(s):
    return re.sub(r'[\s_\-]+', '', _chuoi(s).casefold())

def _doc_bang(path, sheet=None, required_headers=(), header_row=None):
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet:
            if sheet not in wb.sheetnames:
                raise DuLieuLoi(f'{path.name}: khong co sheet {sheet!r}')
            ws = wb[sheet]
            candidates = [ws]
        else:
            candidates = list(wb)
        for ws in candidates:
            rows = list(ws.values)
            inspected = [(header_row, rows[header_row - 1])] if header_row else list(enumerate(rows[:15], 1))
            for rowidx, row in inspected:
                h = {_khoa_cot(c): i for i,c in enumerate(row) if _chuoi(c)}
                if all(_khoa_cot(v) in h for v in required_headers):
                    return [dict(zip((_khoa_cot(c) for c in row), r)) for r in rows[rowidx:]], rowidx, ws.title
        raise DuLieuLoi(f'{path.name}: khong tim duoc header {list(required_headers)}. Kiem tra ten cot/sheet.')
    finally:
        wb.close()

def _cot(d, name, default=None):
    return d.get(_khoa_cot(name), default)

def _doc_pts(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]  # newest dated sheet in supplied workbook
        values = list(ws.values)
        columns = None
        for idx, row in enumerate(values[:15]):
            if 'Chuyến' in row and 'Kho' in row and 'Tên Lái xe' in row:
                columns = idx
                break
        if columns is None:
            raise DuLieuLoi(f'PTS sheet {ws.title}: khong tim thay dong tieu de')
        trips, seen, previous_trip = [], {}, None
        for i, row in enumerate(values[columns+1:], columns+2):
            plate = _chuoi(row[0])
            driver = _chuoi(row[1])
            rawtrip = row[2]
            kho = _chuoi(row[3])
            if rawtrip is None or not _chuoi(rawtrip):
                previous_trip = None
                continue
            try:
                trip = int(rawtrip)
                if float(rawtrip) != trip:
                    raise DuLieuLoi(f'PTS dong {i}: so chuyen khong nguyen: {rawtrip!r}')
            except (ValueError, TypeError):
                continue
            if trip not in (1,2):
                continue
            if not plate:
                if (trip != 2 or previous_trip is None or previous_trip.so_chuyen != 1
                        or previous_trip.dong_pts != i - 1):
                    raise DuLieuLoi(f'PTS dong {i}: khong xac dinh duoc nhom xe cua chuyen {trip}')
                plate = previous_trip.bien_so
                driver = driver or previous_trip.lai_xe
            if not kho:
                raise DuLieuLoi(f'PTS sheet {ws.title} dong {i}: thieu kho')
            key = (plate, trip)
            if key in seen:
                raise DuLieuLoi(f'PTS sheet {ws.title}: xe {plate} chuyen {trip} trung dong {seen[key]} va {i}. Can xac minh kho/trang thai truoc khi xep.')
            seen[key] = i
            if any(_chuoi(row[j]) for j in (4,5,6,7,8) if j < len(row)):
                raise DuLieuLoi(f'PTS sheet {ws.title} dong {i} da co hang/diem giao: khong duoc ghi de')
            previous_trip = Chuyen(plate, trip, kho, i, driver)
            trips.append(previous_trip)
        if not trips:
            raise DuLieuLoi('PTS: khong co chuyen 1/2 hop le')
        source_date = next((value for row in values[:columns] for value in row
                            if isinstance(value, (date, datetime))), None)
        return trips, source_date
    finally:
        wb.close()

def _doc_nhu_cau(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if 'Nhu cau nhap' not in wb.sheetnames:
            raise DuLieuLoi('nhu_cau_nhap: thieu sheet Nhu cau nhap')
        ws = wb['Nhu cau nhap']
        rows = list(ws.values)
        if len(rows) < 3 or len(rows[1]) < 5 or _chuoi(rows[1][4]) != 'Điểm nhận hàng':
            raise DuLieuLoi('nhu_cau_nhap: cau truc 4 mat hang + diem nhan thay doi')
        product_codes = [_chuoi(code) for code in rows[0][:4]]
        if len(set(product_codes)) != 4 or not all(product_codes):
            raise DuLieuLoi('nhu_cau_nhap: ma mat hang thieu hoac trung')
        out = []
        for i, row in enumerate(rows[2:], 3):
            destination = _chuoi(row[4])
            if not destination:
                if any(_chuoi(quantity) for quantity in row[:4]):
                    raise DuLieuLoi(f'nhu_cau dong {i}: co san luong nhung thieu diem nhan')
                continue
            code = destination.split(' - ',1)[0].strip()
            for col in range(4):
                if row[col] is None or not _chuoi(row[col]):
                    continue
                amount = _so(row[col], f'nhu_cau dong {i} cot {col+1}')
                product_code = _chuoi(rows[0][col])
                out.append(NhuCau(f'D{i}_{product_code}', code, product_code, amount, i))
        if not out:
            raise DuLieuLoi('nhu_cau_nhap: khong co nhu cau')
        return out, dict(zip(product_codes, rows[1][:4]))
    finally:
        wb.close()

def _doc_so_ngay_ban_duoc(path, needs):
    """Chi doc ngay tu tab So ngay ban duoc trong chinh workbook nhu cau."""
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if 'So ngay ban duoc' not in wb.sheetnames:
            raise DuLieuLoi(f'{path.name}: thieu tab So ngay ban duoc')
        rows = list(wb['So ngay ban duoc'].values)
        if not rows or _khoa_cot(rows[0][0]) != _khoa_cot('Mã cửa hàng'):
            raise DuLieuLoi('Tab So ngay ban duoc: sai cot Ma cua hang')
        columns = {}
        for col, header in enumerate(rows[0]):
            match = re.search(r'\((\d+)\)', _chuoi(header))
            if match:
                code = match.group(1)
                if code in columns:
                    raise DuLieuLoi(f'Tab So ngay ban duoc: trung cot {code}')
                columns[code] = col
        missing_columns = sorted({need.mat_hang for need in needs} - set(columns))
        if missing_columns:
            raise DuLieuLoi('Tab So ngay ban duoc: thieu cot ma hang ' + ', '.join(missing_columns))
        by_point = {}
        for row_no, row in enumerate(rows[1:], 2):
            point = _chuoi(row[0]).upper() if row else ''
            if not point:
                continue
            if point in by_point:
                raise DuLieuLoi(f'Tab So ngay ban duoc dong {row_no}: trung {point}')
            by_point[point] = row
        result, missing = {}, []
        for need in needs:
            point = need.ma_diem_den.upper()
            # Khach (ma khong bat dau CH) duoc quy uoc 0 ngay.
            if not point.startswith('CH'):
                result[need.ma_nhu_cau] = 0.0
                continue
            row = by_point.get(point)
            col = columns[need.mat_hang]
            raw_days = row[col] if row is not None and col < len(row) else None
            if not _chuoi(raw_days):
                if point.startswith('CH') or row is not None:
                    missing.append(f'{need.ma_diem_den}/{need.mat_hang}')
                result[need.ma_nhu_cau] = None
                continue
            if (isinstance(raw_days, bool) or not isinstance(raw_days, (int, float))
                    or not np.isfinite(raw_days)):
                raise DuLieuLoi(f'Tab So ngay ban duoc: ngay khong hop le {need.ma_diem_den}/{need.mat_hang}: {raw_days!r}')
            result[need.ma_nhu_cau] = float(raw_days)
        if missing:
            raise DuLieuLoi('Thieu so ngay cho nhu cau: ' + ', '.join(missing))
        return result
    finally:
        wb.close()

def _doc_xe(path, active_plates):
    rows, _, _ = _doc_bang(path, sheet='Dung Tích xe PTS', required_headers=('Xe','N1'))
    result = {}
    for row in rows:
        plate = _chuoi(_cot(row,'Xe'))
        if plate not in active_plates:
            continue
        if plate in result:
            raise DuLieuLoi(f'dungtichxePTS: trung xe {plate}')
        compartments = {}
        for key, amount in row.items():
            m = re.fullmatch(r'n([1-9][0-9]*)',key)
            if m and _chuoi(amount):
                x = _so(amount, f'xe {plate} {key}')
                if not x.is_integer():
                    raise DuLieuLoi(f'xe {plate} ngan {key}: dung tich khong nguyen')
                compartments[int(m.group(1))] = int(x)
        if not compartments:
            raise DuLieuLoi(f'xe {plate}: khong co ngan')
        area = _chuoi(_cot(row,'Khu vực ưu tiên nhập hàng')) or None
        result[plate] = Xe(plate,area,compartments,None)
    missing = active_plates-set(result)
    if missing:
        raise DuLieuLoi('Thieu xe trong dungtichxePTS: '+', '.join(sorted(missing)))
    return result

def _doc_ghep(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if 'DS ghép xe' not in wb.sheetnames:
            raise DuLieuLoi('list_link.xlsx thieu sheet DS ghép xe')
        groups = []
        for row in wb['DS ghép xe'].values:
            for cell in row:
                codes = frozenset(code.strip() for code in _chuoi(cell).split(',')
                                  if code.strip())
                if len(codes) > 1:
                    groups.append(codes)
        return groups
    finally:
        wb.close()

def _doc_cu_ly(path):
    rows, _, _ = _doc_bang(path, required_headers=('KHO', 'DIEM_DEN', 'CU_LY_KM'))
    distances = {}
    for row in rows:
        kho = _chuoi(_cot(row, 'KHO'))
        dest = _chuoi(_cot(row, 'DIEM_DEN'))
        raw = _cot(row, 'CU_LY_KM')
        if kho and dest and _chuoi(raw):
            distance = _so(raw, f'Cự ly {kho}-{dest}', positive=False)
            # setdefault keeps the first matching Excel row.
            distances.setdefault((kho, dest), distance)
    if not distances:
        raise DuLieuLoi('distance.xlsx: khong co cu ly hop le')
    return distances

def _doc_vi_tri(path):
    # Location is optional lookup, but file must have a discoverable code column.
    rows,_,_=_doc_bang(path, required_headers=('Mã',))
    return {_chuoi(_cot(row,'Mã')):row for row in rows if _chuoi(_cot(row,'Mã'))}

def _tra_vi_tri(ma_diem, data):
    """Tra vi tri theo ma diem, khong phan biet hoa/thuong va khoang trang quanh ngoac."""
    source = data['vi_tri']
    cached = data.get('_chi_muc_vi_tri')
    if cached is None or cached[0] is not source:
        index = {}
        for point, row in source.items():
            index.setdefault(_khoa_cu_ly('', point)[1], row)
        cached = (source, index)
        data['_chi_muc_vi_tri'] = cached
    return cached[1].get(_khoa_cu_ly('', ma_diem)[1], {})

def _doc_max_pvo(path):
    """Sheet 1: ma mat hang, ten mat hang, ton kha dung (nghin lit); nhan 1000 khi doc; 0 = het hang."""
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        result = {}
        allowed = QUY_TAC_KHO['pvo']['mat_hang']
        for rowno, row in enumerate(wb.worksheets[0].iter_rows(values_only=True), 1):
            if not any(_chuoi(v) for v in row):
                continue
            code = _chuoi(row[0])
            if rowno == 1 and _khoa_cot(code) in {'mahang', 'mamat hang'.replace(' ', ''), 'mãhàng', 'mãmặthàng'}:
                continue
            if code not in allowed:
                raise DuLieuLoi(f'{path.name} dong {rowno}: ma mat hang PVO khong hop le: {code!r}')
            if code in result:
                raise DuLieuLoi(f'{path.name}: trung ma mat hang {code}')
            value = row[2] if len(row) > 2 else None
            if isinstance(value, bool):
                raise DuLieuLoi(f'{path.name} dong {rowno}: ton kho phai la so nghin lit')
            result[code] = _so(value, f'{path.name} dong {rowno} cot 3 (nghin lit)', positive=False) * 1000
        missing = allowed - result.keys()
        if missing:
            raise DuLieuLoi(f'{path.name}: thieu ton kho {", ".join(sorted(missing))}; het hang phai ghi 0')
        return result
    finally:
        wb.close()


def _tong_xuat_pvo(selected):
    totals = defaultdict(int)
    for plan in selected:
        if _khoa_cu_ly(plan.chuyen.kho, '')[0] == 'pvo':
            for alloc in plan.phan_bo_ngan.values():
                totals[alloc['mat_hang']] += alloc['so_luong']
    return dict(totals)


def _kiem_tra_ton_pvo(selected, data):
    for product, volume in _tong_xuat_pvo(selected).items():
        limit = data['max_pvo'].get(product, 0)
        if volume > limit + 1e-6:
            raise DuLieuLoi(f'PVO {product}: tong xuat {volume:g} lit vuot ton {limit:g} lit trong max_pvo.xlsx')


def tai_du_lieu():
    missing = [str(p) for p in FILES.values() if not p.is_file()]
    if missing:
        raise DuLieuLoi('Thieu cac file dau vao:\n  - '+'\n  - '.join(missing))
    chuyen, ngay_dieu_do = _doc_pts(FILES['pts'])
    nhu_cau, mat_hang = _doc_nhu_cau(FILES['nhu_cau'])
    xe = _doc_xe(FILES['xe'], {c.bien_so for c in chuyen})
    ghep = _doc_ghep(FILES['ghep'])
    cu_ly = _doc_cu_ly(FILES['distance'])
    vi_tri = _doc_vi_tri(FILES['location'])
    return {
        'chuyen': chuyen, 'nhu_cau': nhu_cau, 'xe': xe,
        'max_pvo': _doc_max_pvo(FILES['max_pvo']),
        'lai_xe_nhieu_chuyen': _lai_xe_nhieu_chuyen(chuyen),
        'nhom_ghep': ghep, 'cu_ly': cu_ly, 'vi_tri': vi_tri,
        'mat_hang': mat_hang, 'ngay_dieu_do': ngay_dieu_do,
        'so_ngay_ban_duoc': _doc_so_ngay_ban_duoc(FILES['nhu_cau'], nhu_cau),
        'luong_ban_moi_ngay': _doc_luong_ban_moi_ngay(FILES['nhu_cau'], nhu_cau),
    }

def _khoa_cu_ly(kho, ma_diem):
    """Chi chuan hoa khoa tra cu ly; giu dau va dia diem trong ngoac."""
    def clean(value):
        text = ' '.join(unicodedata.normalize('NFC', _chuoi(value)).casefold().split())
        return re.sub(r'\s*([()])\s*', r'\1', text)
    return re.sub(r'^kho\s+', '', clean(kho)), clean(ma_diem)


def lay_cu_ly(kho, ma_diem, data):
    # Keep original labels for output; PVO uses the Nghi Son distance table.
    lookup = 'Nghi Sơn' if _khoa_cu_ly(kho, '')[0] == 'pvo' else kho
    source = data['cu_ly']
    cached = data.get('_chi_muc_cu_ly')
    if cached is None or cached[0] is not source:
        index = {}
        for (depot, point), km in source.items():
            # Excel insertion order: the first normalized matching route wins.
            index.setdefault(_khoa_cu_ly(depot, point), km)
        cached = (source, index)
        data['_chi_muc_cu_ly'] = cached
    distance = cached[1].get(_khoa_cu_ly(lookup, ma_diem))
    if distance is None:
        raise DuLieuLoi(f'Thieu cu ly: {lookup} -> {ma_diem}')
    return distance

def kho_duoc_cap(kho, need):
    """Dieu kien cung: kho chi cap dung mat hang va diem den duoc khai bao."""
    name = _khoa_cu_ly(kho, '')[0]
    rule = QUY_TAC_KHO.get(name)
    return rule is None or (
        _chuoi(need.mat_hang) in rule['mat_hang']
        and ('diem_den' not in rule or _chuoi(need.ma_diem_den).upper() in rule['diem_den']))

def kiem_tra_dau_vao(data):
    """Kiem tra ma nhu cau va cu ly truoc khi sinh bat ky phuong an nao."""
    need_ids = [need.ma_nhu_cau for need in data['nhu_cau']]
    if len(need_ids) != len(set(need_ids)):
        raise DuLieuLoi('Trung ma nhu cau')
    keys = [(n.ma_diem_den.upper(),n.mat_hang) for n in data['nhu_cau']]
    if len(keys) != len(set(keys)):
        raise DuLieuLoi('Trung diem/mat hang trong nhu cau; can gom lai truoc khi xep')
    points = {need.ma_diem_den for need in data['nhu_cau']}
    for depot in {trip.kho for trip in data['chuyen']}:
        eligible_points = {need.ma_diem_den for need in data['nhu_cau']
                           if kho_duoc_cap(depot, need)}
        for point in eligible_points:
            lay_cu_ly(depot, point, data)
    if any(_chuoi(vehicle.khu_vuc_uu_tien) for vehicle in data['xe'].values()):
        missing_regions = sorted(point for point in points
                                 if not _chuoi(_cot(_tra_vi_tri(point, data), 'Tên cũ')))
        if missing_regions:
            raise DuLieuLoi('Thieu Ten cu de doi chieu khu vuc: ' + ', '.join(missing_regions))

def duoc_ghep_nhom(points, data):
    points = set(points)
    return len(points) <= 1 or any(points <= group for group in data['nhom_ghep'])


def duoc_ghep(a, b, data):
    return any(a in group and b in group for group in data['nhom_ghep'])

def tim_to_hop_ngan(xe, need, ngan_da_dung=frozenset()):
    """Return every positive full-compartment subset not exceeding demand."""
    available = [(k,v) for k,v in xe.cac_ngan.items() if k not in ngan_da_dung]
    combos = []
    for r in range(1,len(available)+1):
        for subset in combinations(available,r):
            s = sum(v for _,v in subset)
            if 0 < s <= need.so_luong:
                # Product restrictions are checked ONLY if source declares them.
                if xe.mat_hang_ngan and any(
                    n in xe.mat_hang_ngan and need.mat_hang not in xe.mat_hang_ngan[n]
                    for n,_ in subset
                ):
                    continue
                combos.append((frozenset(n for n,_ in subset),s))
    return combos

def khop_lai_xe_uu_tien(lai_xe, ma_diem):
    """Kiem tra lai xe co nam trong danh sach uu tien cua diem giao khong."""
    point = _chuoi(ma_diem).upper()
    drivers = _UU_TIEN_THEO_CH.get(point)
    if drivers is None:
        return False
    name = ' '.join(unicodedata.normalize('NFC', _chuoi(lai_xe)).split())
    return name in drivers

def _lai_xe_chi_giao_ch(lai_xe):
    """Kiem tra lai xe chi duoc giao cua hang CH, khong giao khach."""
    name = ' '.join(unicodedata.normalize('NFC', _chuoi(lai_xe)).split())
    return name in LAI_XE_CHI_GIAO_CH

def _khoa_lai_xe_lich(value):
    return ' '.join(unicodedata.normalize('NFC', _chuoi(value)).casefold().split())


def _lai_xe_nhieu_chuyen(chuyen):
    """Use the PTS roster, not the number of trips eventually selected."""
    trips_by_driver = defaultdict(set)
    multiple = set()
    for trip in chuyen:
        driver = _khoa_lai_xe_lich(trip.lai_xe)
        if not driver:
            continue
        trips_by_driver[driver].add((trip.bien_so, trip.so_chuyen))
        if trip.so_chuyen >= 2:
            multiple.add(driver)
    return frozenset(multiple | {driver for driver, trips in trips_by_driver.items() if len(trips) > 1})


GIOI_HAN_GHEP_C1 = 60.0  # chuyen 1 > 60km cua lai xe 2 chuyen: chi 1 diem
MAX_DIEM_C1_XE_2_CHUYEN = 2  # xe chay 2 chuyen (theo ket qua xep): chuyen 1 toi da 2 diem
GIOI_HAN_GAN_XE_1_CHUYEN = 60.0  # xe chi chay 1 chuyen (theo ket qua xep): moi diem phai >= 60 km


def _c1_cam_ghep(trip, points, data):
    """True neu chuyen 1 cua lai xe 2 chuyen co diem xa >60km => khong duoc ghep them."""
    if trip.so_chuyen != 1:
        return False
    if not any(t.bien_so == trip.bien_so and t.so_chuyen == 2 for t in data['chuyen']):
        return False
    return any(lay_cu_ly(trip.kho, p, data) > GIOI_HAN_GHEP_C1 for p in points)


def duoc_giao_diem(bien_so, ma_diem, lai_xe, data):
    """Quy tac xe/lai xe ap dung ca sinh phuong an, toi uu va hau xu ly."""
    if _chuoi(ma_diem).upper() in CH_CHI_NHAN_LAI_XE_MOT_CHUYEN:
        if _khoa_lai_xe_lich(lai_xe) in data['lai_xe_nhieu_chuyen']:
            return False
    plate = re.sub(r'[^A-Z0-9]', '', _chuoi(bien_so).upper())
    if plate in XE_CHI_GIAO_KHACH and _chuoi(ma_diem).upper().startswith('CH'):
        return False
    if lai_xe is not None and _lai_xe_chi_giao_ch(lai_xe) and not _chuoi(ma_diem).upper().startswith('CH'):
        return False
    return True

def _phuong_an_cuc_bo(chuyen, xe, danh_sach_nhu_cau, data, *, bo_qua_khu_vuc=False):
    """Xet tung diem/cap diem duoc ghep, sau do phan bo cac ngan khong trung."""
    by_point = defaultdict(list)
    choices = {}
    demand_order = {n.ma_nhu_cau: i for i, n in enumerate(danh_sach_nhu_cau)}
    distances = {}
    for need in danh_sach_nhu_cau:
        if not kho_duoc_cap(chuyen.kho, need):
            continue
        if not duoc_giao_diem(xe.bien_so, need.ma_diem_den, chuyen.lai_xe, data):
            continue
        if (not bo_qua_khu_vuc and _chuoi(xe.khu_vuc_uu_tien)
                and not khop_khu_vuc(xe.bien_so, need.ma_diem_den, data)):
            continue
        options = tim_to_hop_ngan(xe, need)
        if not options:
            continue
        if need.ma_diem_den not in distances:
            distances[need.ma_diem_den] = lay_cu_ly(chuyen.kho, need.ma_diem_den, data)
        if chuyen.so_chuyen == 2 and distances[need.ma_diem_den] >= GIOI_HAN_CHUYEN_2:
            continue
        choices[need.ma_nhu_cau] = options
        by_point[need.ma_diem_den].append(need)

    point_groups = [(point,) for point in by_point]
    for size in range(2, MAX_DIEM_MOI_CHUYEN + 1):
        point_groups.extend(group for group in combinations(by_point, size)
                            if duoc_ghep_nhom(group, data)
                            and not _c1_cam_ghep(chuyen, group, data))

    def disjoint_options(demands, index=0, used=frozenset(), chosen=()):
        if index == len(demands):
            yield chosen
            return
        if len(xe.cac_ngan) - len(used) < len(demands) - index:
            return
        for compartments, volume in choices[demands[index].ma_nhu_cau]:
            if not (compartments & used):
                yield from disjoint_options(demands, index + 1, used | compartments,
                                            chosen + ((compartments, volume),))

    plans = {}
    point_matches = {point: khop_khu_vuc(xe.bien_so, point, data)
                     for point in by_point} if _chuoi(xe.khu_vuc_uu_tien) else {}
    for points in point_groups:
        order = tuple(sorted(points, key=lambda point: (distances[point], point)))
        needs = sorted((need for point in points for need in by_point[point]),
                       key = lambda need: demand_order[need.ma_nhu_cau])
        max_demands = min(len(needs), len(xe.cac_ngan))
        for size in range(len(points), max_demands + 1):
            for demands in combinations(needs, size):
                # A pair must use both points; single-point plans were already generated.
                if {need.ma_diem_den for need in demands} != set(points):
                    continue
                for selection in disjoint_options(demands):
                    indices = [ng for compartments, _ in selection for ng in compartments]
                    if len(indices) != len(set(indices)):
                        continue
                    allocations = {
                        ng: {'ma_nhu_cau': need.ma_nhu_cau,
                             'ma_diem_den': need.ma_diem_den,
                             'mat_hang': need.mat_hang,
                             'so_luong': xe.cac_ngan[ng]}
                        for need, (compartments, _) in zip(demands, selection)
                        for ng in compartments
                    }
                    candidate = PhuongAn(
                        chuyen, tuple(need.ma_nhu_cau for need in demands), order,
                        allocations, sum(volume for _, volume in selection),
                        distances[order[-1]],
                    )
                    # Same trip and demand set have identical urgency, conflicts, points and km.
                    # A lower-volume allocation cannot improve any later objective.
                    key = candidate.ma_nhu_cau
                    matched = sum(a['so_luong'] for a in allocations.values()
                                  if point_matches.get(a['ma_diem_den'], False))
                    score = (candidate.tong_san_luong, matched)
                    previous = plans.get(key)
                    if previous is None or score > previous[0]:
                        plans[key] = (score, candidate)
                    if len(plans) > MAX_UNG_VIEN:
                        raise DuLieuLoi(
                            f'Qua {MAX_UNG_VIEN} phuong an cho xe {xe.bien_so} '
                            f'chuyen {chuyen.so_chuyen}; khong cat bot ung vien.')
    return [entry[1] for entry in plans.values()]

def khop_khu_vuc(bien_so, ma_diem, data):
    """Doi chieu Ten cu voi khu vuc uu tien; khong suy dien dia ly."""
    priority = data['xe'][bien_so].khu_vuc_uu_tien
    if not priority:
        return False
    region = _chuoi(_cot(_tra_vi_tri(ma_diem, data), 'Tên cũ'))
    if not region:
        raise DuLieuLoi(f'Diem {ma_diem}: thieu Ten cu de doi chieu khu vuc uu tien')

    def normalized(text):
        text = unicodedata.normalize('NFD', text.casefold()).replace('đ', 'd')
        return ' '.join(''.join(c for c in text if not unicodedata.combining(c)).split())

    def contains_phrase(text, phrase):
        return re.search(r'(?<!\w)' + re.escape(phrase) + r'(?!\w)', text) is not None

    region = normalized(region)
    for item in re.split(r'[,;\n]+', priority):
        item = normalized(item)
        if not item:
            continue
        # An explicit CH code refers only to that store (CH8 is different from CH81).
        codes = re.findall(r'(?<!\w)ch[0-9]+(?!\w)', item)
        if codes:
            if ma_diem.casefold() in codes:
                return True
            continue
        item = re.sub(r'^(?:khu vuc|kv|cac cua hang|cac ch|tat ca kv)\s+', '', item)
        if item and (contains_phrase(item, region) or contains_phrase(region, item)):
            return True
    return False

def _kho_cho_phep_ghep_hai_xe(kho):
    # Physical loading depot only: PVO is not Nghi Son here.
    return _khoa_cu_ly(kho, '')[0] in {'đức giang', 'nghi sơn'}


def kiem_tra_ket_qua(selected, data):
    _kiem_tra_ton_pvo(selected, data)
    _kiem_tra_chuyen_khoa(selected, data)
    chay_2_chuyen = {p.chuyen.bien_so for p in selected if p.chuyen.so_chuyen == 2}
    for p in selected:
        key = (p.chuyen.bien_so, p.chuyen.so_chuyen)
        if p.chuyen.so_chuyen == 1 and p.chuyen.bien_so in chay_2_chuyen \
                and len(set(p.diem_giao)) > MAX_DIEM_C1_XE_2_CHUYEN:
            raise DuLieuLoi(f'Xe chay 2 chuyen: chuyen 1 toi da {MAX_DIEM_C1_XE_2_CHUYEN} diem {key}')
        if p.chuyen.bien_so not in chay_2_chuyen:
            gan = [d for d in p.diem_giao if lay_cu_ly(p.chuyen.kho, d, data) < GIOI_HAN_GAN_XE_1_CHUYEN]
            if gan:
                raise DuLieuLoi(f'Xe chi chay 1 chuyen khong di diem duoi {GIOI_HAN_GAN_XE_1_CHUYEN:g} km {key}: {", ".join(gan)}')
    tripseen = set()
    needs = defaultdict(int)
    bytrip = {}
    all_needs = {n.ma_nhu_cau:n for n in data['nhu_cau']}
    for p in selected:
        trip = (p.chuyen.bien_so,p.chuyen.so_chuyen)
        if trip in tripseen:
            raise DuLieuLoi(f'Xep trung chuyen {trip}')
        tripseen.add(trip)
        bytrip[trip]=p
        if len(set(p.diem_giao)) > MAX_DIEM_MOI_CHUYEN:
            raise DuLieuLoi(f'Qua {MAX_DIEM_MOI_CHUYEN} diem {trip}')
        if len(set(p.diem_giao)) > 1 and _c1_cam_ghep(p.chuyen, p.diem_giao, data):
            raise DuLieuLoi(f'Chuyen 1 >60km khong duoc ghep {trip}')
        if not duoc_ghep_nhom(p.diem_giao, data):
            raise DuLieuLoi(f'Ghep khong hop le {trip}')
        distances = [lay_cu_ly(p.chuyen.kho, point, data) for point in p.diem_giao]
        if any(d is None for d in distances) or distances != sorted(distances):
            raise DuLieuLoi(f'Thu tu giao khong theo cu ly kho {trip}')
        if p.cu_ly_km!=lay_cu_ly(p.chuyen.kho,p.diem_giao[-1],data):
            raise DuLieuLoi(f'Cu ly sai {trip}')
        vehicle = data['xe'][p.chuyen.bien_so]
        co_giao_khach = any(not a['ma_diem_den'].upper().startswith('CH')
                           for a in p.phan_bo_ngan.values())
        ngan_trong = set(vehicle.cac_ngan) - set(p.phan_bo_ngan)
        if ngan_trong and not co_giao_khach:
            raise DuLieuLoi(f'Chuyen chi giao cua hang phai day tat ca ngan {trip}; '
                           f'con trong ngan {sorted(ngan_trong)}')
        if any(not duoc_giao_diem(vehicle.bien_so, point, p.chuyen.lai_xe, data) for point in p.diem_giao):
            raise DuLieuLoi(f'Xe {vehicle.bien_so}, lai xe {p.chuyen.lai_xe}: khong duoc giao diem {p.diem_giao} theo quy tac xe/lai xe va lich PTS')
        subtotal = defaultdict(int)
        for ng,detail in p.phan_bo_ngan.items():
            if ng not in vehicle.cac_ngan or vehicle.cac_ngan[ng]!=detail['so_luong']:
                raise DuLieuLoi(f'Ngăn {ng} khong day, hoac khong thuoc xe {trip}')
            need = all_needs[detail['ma_nhu_cau']]
            if not kho_duoc_cap(p.chuyen.kho, need):
                raise DuLieuLoi(f'Kho {p.chuyen.kho}: khong duoc cap {need.mat_hang} cho {need.ma_diem_den}')
            if need.mat_hang!=detail['mat_hang'] or need.ma_diem_den!=detail['ma_diem_den']:
                raise DuLieuLoi(f'Ngăn {ng} sai diem den/mat hang')
            if vehicle.mat_hang_ngan and ng in vehicle.mat_hang_ngan and need.mat_hang not in vehicle.mat_hang_ngan[ng]:
                raise DuLieuLoi(f'Ngăn {ng} khong duoc chua {need.mat_hang}')
            subtotal[need.ma_nhu_cau]+=detail['so_luong']
        if sum(subtotal.values())!=p.tong_san_luong or set(subtotal)!=set(p.ma_nhu_cau):
            raise DuLieuLoi(f'Tong luong/ma nhu cau khong khop {trip}')
        if set(p.diem_giao)!={all_needs[n].ma_diem_den for n in p.ma_nhu_cau}:
            raise DuLieuLoi(f'Diem giao khong khop nhu cau {trip}')
        for nc,qty in subtotal.items():
            needs[nc] += qty
            n = all_needs[nc]
            if qty <= 0 or needs[nc] > n.so_luong + 1e-6:
                raise DuLieuLoi(f'Tong luong vuot nhu cau {nc}: {needs[nc]} / {n.so_luong}')
    store_trips = defaultdict(set)       # point -> set of (bien_so, so_chuyen)
    store_products = defaultdict(set)    # (point, mat_hang) -> set of (bien_so, so_chuyen)
    store_qualified = set()
    for p in selected:
        for detail in p.phan_bo_ngan.values():
            point = detail['ma_diem_den']
            trip_key = (p.chuyen.bien_so, p.chuyen.so_chuyen)
            store_trips[point].add(trip_key)
            store_products[(point, detail['mat_hang'])].add(trip_key)
            if _kho_cho_phep_ghep_hai_xe(p.chuyen.kho):
                store_qualified.add(point)
    for point, trips_set in store_trips.items():
        if len(trips_set) > 2:
            raise DuLieuLoi(f'{point}: qua 2 lan nhap')
        if len(trips_set) == 2 and point not in store_qualified:
            raise DuLieuLoi(f'{point}: 2 lan nhap nhung khong co chuyen tu Duc Giang/Nghi Son')
    for (point, product), trips_set in store_products.items():
        if len(trips_set) > 1:
            raise DuLieuLoi(f'{point}: mat hang {product} duoc giao boi nhieu chuyen')
    for (plate,trip),p in bytrip.items():
        if trip==2:
            a = bytrip.get((plate,1))
            if a is None or not (a.cu_ly_km<GIOI_HAN_CHUYEN_1) or not (p.cu_ly_km<GIOI_HAN_CHUYEN_2):
                raise DuLieuLoi(f'Chuyen 2 khong du dieu kien: {plate}')
    return True

def _style(ws):
    ws.freeze_panes='A2'
    ws.auto_filter.ref=ws.dimensions
    for c in ws[1]:
        c.font=Font(bold=True,color='FFFFFF')
        c.fill=PatternFill('solid',fgColor='1766A6')
        c.alignment=Alignment(wrap_text=True)
    for col in ws.columns:
        letter = col[0].column_letter
        ws.column_dimensions[letter].width=min(42,max(15,max(len(str(x.value or '')) for x in list(col)[:100])+2))

def _ghi_xe_chua_xep(book, selected, data):
    """Moi xe trong PTS chua co bat ky chuyen nao duoc chon: mot dong."""
    used_keys = {(plan.chuyen.bien_so, plan.chuyen.so_chuyen) for plan in selected}
    plan_by_key = {(plan.chuyen.bien_so, plan.chuyen.so_chuyen): plan for plan in selected}
    used_plates = {plan.chuyen.bien_so for plan in selected}
    delivered = defaultdict(float)
    for plan in selected:
        for a in plan.phan_bo_ngan.values():
            delivered[a['ma_nhu_cau']] += a['so_luong']
    sched_plates = defaultdict(set)
    for trip in data['chuyen']:
        sched_plates[trip.bien_so].add(trip.so_chuyen)

    def ly_do_chuyen_khong_xep(trip):
        """Ly do mot chuyen trong PTS khong duoc xep."""
        if trip.so_chuyen == 2:
            first = plan_by_key.get((trip.bien_so, 1))
            if first is None:
                return 'Chuyến 1 không được xếp nên không chạy chuyến 2.'
            if first.cu_ly_km >= GIOI_HAN_CHUYEN_1:
                return (f'Chuyến 1 đi {", ".join(first.diem_giao)} xa {first.cu_ly_km:g} km '
                        f'(từ {GIOI_HAN_CHUYEN_1:g} km trở lên) nên xe không được chạy chuyến 2.')
        vehicle = data['xe'][trip.bien_so]
        smallest = min(vehicle.cac_ngan.values()) if vehicle.cac_ngan else 0
        will_run_one_trip = trip.so_chuyen == 1 and 2 not in sched_plates[trip.bien_so]
        fit = near_only = 0
        for need in data['nhu_cau']:
            left = need.so_luong - delivered[need.ma_nhu_cau]
            if left + 1e-6 < smallest:
                continue
            if not duoc_giao_diem(trip.bien_so, need.ma_diem_den, trip.lai_xe, data) or not kho_duoc_cap(trip.kho, need):
                continue
            try:
                km = lay_cu_ly(trip.kho, need.ma_diem_den, data)
            except DuLieuLoi:
                continue
            if trip.so_chuyen == 2 and km >= GIOI_HAN_CHUYEN_2:
                continue
            if will_run_one_trip and km < GIOI_HAN_GAN_XE_1_CHUYEN:
                near_only += 1
                continue
            fit += 1
        if fit == 0 and near_only:
            return (f'Xe chạy 1 chuyến chỉ được đi điểm từ {GIOI_HAN_GAN_XE_1_CHUYEN:g} km; '
                    f'nhu cầu còn lại phù hợp kho/xe đều ở điểm gần hơn.')
        if fit == 0:
            return (f'Không còn nhu cầu chưa giao đủ 1 ngăn ({smallest:,.0f} lít) '
                    f'mà kho {trip.kho} cấp được và xe/lái xe được giao.').replace(',', '.')
        return (f'Còn {fit} nhu cầu phù hợp kho/xe nhưng không được chọn theo các ưu tiên '
                f'(ghép tuyến, số lần nhập tại điểm, cự ly...).')

    pending = [trip for trip in sorted(data['chuyen'], key=lambda t: (t.bien_so, t.so_chuyen))
               if (trip.bien_so, trip.so_chuyen) not in used_keys]
    sheet = book.create_sheet('XE_CHUA_XEP')
    sheet.append(['Biển số', 'Tên lái xe', 'Chuyến', 'Kho', 'Dung tích tổng xe (lít)',
                  'Tình trạng xe', 'Khu vực ưu tiên', 'Lý do không xếp'])
    for trip in pending:
        vehicle = data['xe'][trip.bien_so]
        status = 'Xe có chạy chuyến khác' if trip.bien_so in used_plates else 'Xe không chạy chuyến nào'
        sheet.append([trip.bien_so, trip.lai_xe, trip.so_chuyen, trip.kho,
                      sum(vehicle.cac_ngan.values()), status, _chuoi(vehicle.khu_vuc_uu_tien),
                      ly_do_chuyen_khong_xep(trip)])
    if not pending:
        sheet.append(['Tất cả chuyến trong PTS đều được xếp.'])
    _style(sheet)
    for col, width in enumerate([14, 24, 9, 12, 18, 22, 36, 70], 1):
        sheet.column_dimensions[get_column_letter(col)].width = width
    sheet.row_dimensions[1].height = 32
    for row in sheet.iter_rows(min_row=2):
        sheet.row_dimensions[row[0].row].height = 48
        for cell in row:
            cell.alignment = Alignment(vertical='center', wrap_text=True)
        if len(row) > 4:
            row[4].number_format = '#,##0'
    sheet.sheet_view.showGridLines = False
    sheet.print_title_rows = '1:1'
    sheet.print_area = f'A1:H{sheet.max_row}'
    sheet.page_setup.orientation = 'landscape'
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_properties.pageSetUpPr.fitToPage = True

def _phan_loai_nhu_cau_cho_ngan(plan, ng, q, need, data, remaining, has_second_trip, selected):
    """Ly do mot nhu cau khong lap duoc ngan ng (q lit) cua chuyen; 'ok' neu them duoc.

    Tra ve (ma_ly_do, chi_tiet). Kiem tra theo dung thu tu cac quy tac cua code.
    """
    trip = plan.chuyen
    vehicle = data['xe'][trip.bien_so]
    if not duoc_giao_diem(trip.bien_so, need.ma_diem_den, trip.lai_xe, data):
        return 'xe', None
    if not kho_duoc_cap(trip.kho, need):
        return 'kho', None
    if vehicle.mat_hang_ngan and ng in vehicle.mat_hang_ngan and need.mat_hang not in vehicle.mat_hang_ngan[ng]:
        return 'ngan', None
    if remaining[need.ma_nhu_cau] + 1e-6 < q:
        return 'nho', remaining[need.ma_nhu_cau]
    points = set(plan.diem_giao) | {need.ma_diem_den}
    if len(points) > MAX_DIEM_MOI_CHUYEN:
        return 'du_diem', None
    if not duoc_ghep_nhom(points, data):
        return 'ghep', None
    if len(points) > 1 and _c1_cam_ghep(trip, points, data):
        return 'c1_60', None
    if trip.so_chuyen == 1 and has_second_trip and len(points) > MAX_DIEM_C1_XE_2_CHUYEN:
        return 'c1_2_diem', None
    try:
        distance = max(plan.cu_ly_km, lay_cu_ly(trip.kho, need.ma_diem_den, data))
        if not has_second_trip and lay_cu_ly(trip.kho, need.ma_diem_den, data) < GIOI_HAN_GAN_XE_1_CHUYEN:
            return 'xe1_gan', None
    except DuLieuLoi:
        return 'cu_ly', None
    if trip.so_chuyen == 2 and distance >= GIOI_HAN_CHUYEN_2:
        return 'cu_ly', distance
    if trip.so_chuyen == 1 and has_second_trip and distance >= GIOI_HAN_CHUYEN_1:
        return 'cu_ly', distance
    allocations = dict(plan.phan_bo_ngan)
    allocations[ng] = dict(ma_nhu_cau=need.ma_nhu_cau, ma_diem_den=need.ma_diem_den,
                           mat_hang=need.mat_hang, so_luong=q)
    ordered_points = tuple(sorted(points, key=lambda p: (lay_cu_ly(trip.kho, p, data), p)))
    candidate = PhuongAn(trip, tuple(sorted({a['ma_nhu_cau'] for a in allocations.values()})),
                         ordered_points, allocations, plan.tong_san_luong + q, distance)
    try:
        kiem_tra_ket_qua([candidate if p is plan else p for p in selected], data)
    except DuLieuLoi as error:
        return 'quy_tac', str(error)
    return 'ok', None


def _dien_giai_quy_tac(message):
    """Doi thong bao loi kiem tra sang cau ngan gon tieng Viet."""
    text = message or ''
    if 'nhieu chuyen' in text:
        return 'mặt hàng này tại điểm đã do chuyến khác giao'
    if 'qua 2 lan nhap' in text:
        return 'điểm đã nhận đủ 2 lần'
    if 'Duc Giang/Nghi Son' in text:
        return 'lần nhập thứ 2 phải có chuyến từ Đức Giang/Nghi Sơn'
    if 'PVO' in text:
        return 'vượt tồn kho PVO'
    if 'Thu tu giao' in text:
        return 'sai thứ tự giao theo cự ly'
    if 'Chuyen 2 khong du dieu kien' in text:
        return 'xe 2 chuyến không còn đủ điều kiện cự ly'
    if 'Chuyen khoa' in text:
        return 'chuyến đã khóa'
    return text[:80]


_TEN_LY_DO = {
    'xe': 'xe/lái xe không được giao',
    'kho': 'kho {kho} không cấp mặt hàng',
    'ngan': 'ngăn không được chứa mặt hàng',
    'nho': 'nhu cầu còn lại nhỏ hơn ngăn',
    'du_diem': f'chuyến đã đủ {MAX_DIEM_MOI_CHUYEN} điểm giao',
    'ghep': 'không được ghép cùng tuyến với {diem}',
    'c1_60': f'chuyến 1 xa hơn {GIOI_HAN_GHEP_C1:g} km của xe 2 chuyến không được ghép',
    'cu_ly': 'vượt giới hạn cự ly / thiếu cự ly',
    'c1_2_diem': f'chuyến 1 của xe chạy 2 chuyến tối đa {MAX_DIEM_C1_XE_2_CHUYEN} điểm',
    'xe1_gan': f'xe chạy 1 chuyến không đi điểm dưới {GIOI_HAN_GAN_XE_1_CHUYEN:g} km',
    'quy_tac': 'vướng quy tắc điểm nhận/mặt hàng',
}
_THU_TU_LY_DO = ['ghep', 'cu_ly', 'xe1_gan', 'c1_2_diem', 'c1_60', 'du_diem', 'quy_tac', 'nho', 'ngan', 'kho', 'xe']
# Thu tu kiem tra trong _phan_loai_nhu_cau_cho_ngan: ly do cang sau = cang gan lap duoc.
_BAC_LY_DO = {r: i for i, r in enumerate(['xe', 'kho', 'ngan', 'nho', 'du_diem', 'ghep', 'c1_60', 'c1_2_diem', 'xe1_gan', 'cu_ly', 'quy_tac'])}


def _ly_do_chuyen_chua_day(plan, data, remaining, has_second_trip, selected):
    """Giai thich tung ngan trong: ly do nhu cau chinh va nhu cau phu khong lap duoc."""
    vehicle = data['xe'][plan.chuyen.bien_so]
    empty = {ng: q for ng, q in vehicle.cac_ngan.items() if ng not in plan.phan_bo_ngan}
    if not empty:
        return None
    fmt = lambda q: f'{q:,.0f}'.replace(',', '.')
    prefix = f'Trống {len(empty)} ngăn: {fmt(sum(empty.values()))} lít.'
    if (plan.chuyen.bien_so, plan.chuyen.so_chuyen) in data.get('phuong_an_khoa', {}):
        return prefix + '\nChuyến đã khóa theo người dùng, giữ nguyên.'
    mat_hang_ten = data['mat_hang']
    phu_ids = data.get('nhu_cau_phu_ids') or frozenset()
    open_needs = [n for n in data['nhu_cau'] if remaining.get(n.ma_nhu_cau, 0) > 1e-6]
    groups = [('Nhu cầu chính', [n for n in open_needs if n.ma_nhu_cau not in phu_ids])]
    if phu_ids:
        groups.append(('Nhu cầu phụ', [n for n in open_needs if n.ma_nhu_cau in phu_ids]))
    here = set(plan.diem_giao)
    pts_str = ', '.join(plan.diem_giao)
    lines = []
    can_add_any = False
    for ng, q in sorted(empty.items()):
        lines.append(f'Ngăn {ng} ({fmt(q)} lít):')
        for label, needs in groups:
            if not needs:
                lines.append(f'– {label}: không còn nhu cầu chưa giao.')
                continue
            at_points = defaultdict(list)   # ly do -> mo ta tung mat hang tai diem dang giao
            elsewhere_point = {}            # diem khac -> ly do gan lap duoc nhat (moi diem tinh 1 lan)
            addable = None
            for need in sorted(needs, key=lambda n: (n.ma_diem_den not in here, n.ma_diem_den, n.mat_hang)):
                reason, info = _phan_loai_nhu_cau_cho_ngan(plan, ng, q, need, data, remaining,
                                                          has_second_trip, selected)
                if reason == 'ok':
                    addable = addable or need
                    continue
                if need.ma_diem_den in here:
                    name = f'{need.ma_diem_den} {mat_hang_ten.get(need.mat_hang, need.mat_hang)}'
                    if reason == 'nho':
                        at_points[reason].append(f'{name} còn {fmt(info)} lít')
                    elif reason == 'quy_tac':
                        at_points[reason].append(f'{name} ({_dien_giai_quy_tac(info)})')
                    else:
                        at_points[reason].append(name)
                else:
                    old = elsewhere_point.get(need.ma_diem_den)
                    if old is None or _BAC_LY_DO[reason] > _BAC_LY_DO[old]:
                        elsewhere_point[need.ma_diem_den] = reason
            if addable is not None:
                can_add_any = True
                lines.append(f'– {label}: còn có thể thêm {mat_hang_ten.get(addable.mat_hang, addable.mat_hang)} '
                             f'cho {addable.ma_diem_den} (còn {fmt(remaining[addable.ma_nhu_cau])} lít), cần tối ưu tiếp.')
                continue
            parts = []
            for reason in _THU_TU_LY_DO:
                if reason in at_points:
                    what = _TEN_LY_DO[reason].format(kho=plan.chuyen.kho, diem=pts_str)
                    if reason == 'nho':
                        parts.append(f'{"; ".join(at_points[reason])} < ngăn {fmt(q)} lít')
                    elif reason == 'quy_tac':
                        parts.append('; '.join(at_points[reason]))
                    else:
                        parts.append(f'{", ".join(at_points[reason])}: {what}')
            elsewhere = defaultdict(set)
            for point, reason in elsewhere_point.items():
                elsewhere[reason].add(point)
            other = []
            for reason in _THU_TU_LY_DO:
                if reason in elsewhere:
                    what = _TEN_LY_DO[reason].format(kho=plan.chuyen.kho, diem=pts_str)
                    other.append(f'{len(elsewhere[reason])} điểm {what}')
            if other:
                parts.append('điểm khác: ' + '; '.join(other))
            lines.append(f'– {label}: ' + ('; '.join(parts) if parts else 'không còn nhu cầu phù hợp') + '.')
    text = prefix + '\n' + '\n'.join(lines)
    return text if can_add_any else text + '\nMuốn đầy cần đổi tuyến/kho/phân bổ.'


def _ghi_bang_dieu_do(selected, data, source_date, plans=None):
    """Bang theo diem nhan o sheet dau; chi tiet ngan o sheet thu hai."""
    days_after = _tinh_ngay_sau_nhap(selected, data)
    remaining = {n.ma_nhu_cau: n.so_luong for n in data['nhu_cau']}
    for plan in selected:
        for allocation in plan.phan_bo_ngan.values():
            remaining[allocation['ma_nhu_cau']] -= allocation['so_luong']
    second_trips = {p.chuyen.bien_so for p in selected if p.chuyen.so_chuyen == 2}
    book = Workbook()
    sheet = book.active
    sheet.title = 'CHI_TIET'
    products = list(data['mat_hang'])
    sheet.merge_cells('A1:O1')
    sheet['A1'] = 'BẢNG ĐIỀU ĐỘ XE XĂNG DẦU'
    sheet.merge_cells('A2:O2')
    depots = ', '.join(sorted({p.chuyen.kho for p in selected}))
    context = f'Kho: {depots}' if depots else 'Chưa có chuyến được xếp'
    if source_date:
        context = f'Ngày điều độ: {source_date:%d/%m/%Y}    ' + context
    sheet['A2'] = context + '    Đơn vị: lít'
    for col, code in enumerate(products, 5):
        sheet.cell(3, col, code)
    headers = ['Biển số', 'Tên lái xe', 'Chuyến', 'Kho',
               *(data['mat_hang'][code] for code in products),
               'Điểm nhận hàng', 'Cự ly (km)', 'Khu vực ưu tiên',
               'Dung tích tổng xe (lít)', 'Số ngày bán được sau nhập (ước tính)',
               'Giải thích chuyến chưa đầy', 'Khóa']
    locked_keys = set(data.get('phuong_an_khoa', {}))
    for col, label in enumerate(headers, 1):
        sheet.cell(4, col, label)
    ordered = sorted(selected, key=lambda p: (p.chuyen.bien_so, p.chuyen.so_chuyen))
    starts = []
    totals = defaultdict(int)
    for plan in ordered:
        starts.append(sheet.max_row + 1)
        reason = _ly_do_chuyen_chua_day(plan, data, remaining, plan.chuyen.bien_so in second_trips, selected)
        for index, point in enumerate(plan.diem_giao):
            volumes = defaultdict(int)
            for detail in plan.phan_bo_ngan.values():
                if detail['ma_diem_den'] == point:
                    volumes[detail['mat_hang']] += detail['so_luong']
            if set(volumes) - set(products):
                raise DuLieuLoi(f'Diem {point}: mat hang khong co trong tieu de nhu cau')
            region = _chuoi(_cot(_tra_vi_tri(point, data), 'Tên cũ'))
            sheet.append([
                plan.chuyen.bien_so if index == 0 else None,
                plan.chuyen.lai_xe, plan.chuyen.so_chuyen, plan.chuyen.kho,
                *(volumes.get(code) or None for code in products),
                point + (' ' + region if region else ''), plan.cu_ly_km,
                _chuoi(data['xe'][plan.chuyen.bien_so].khu_vuc_uu_tien),
                sum(data['xe'][plan.chuyen.bien_so].cac_ngan.values()) if index == 0 else None,
                '\n'.join(f"{data['mat_hang'][code]}: {days_after[(point.upper(), code)]}"
                          for code in products if code in volumes and (point.upper(), code) in days_after) or None,
                reason if index == 0 else None,
                'x' if (plan.chuyen.bien_so, plan.chuyen.so_chuyen) in locked_keys else None,
            ])
            for code, volume in volumes.items():
                totals[code] += volume
    last_data = sheet.max_row
    # This workbook is a dispatch snapshot; totals come from the verified allocations.
    sheet.append(['TỔNG CỘNG', None, None, None,
                  *(totals[code] for code in products), None, None, None, None, None, None, None])
    dotted = Side(style='dotted', color='8A8A8A')
    thin = Side(style='thin', color='000000')
    widths = [14, 24, 8, 12, 13, 13, 13, 13, 36, 12, 45, 20, 38, 58, 8]
    for col, width in enumerate(widths, 1):
        sheet.column_dimensions[sheet.cell(4, col).column_letter].width = width
    for row in sheet.iter_rows():
        for cell in row:
            cell.font = Font(name='Times New Roman', size=11)
            cell.alignment = Alignment(vertical='center', horizontal='left')
    for row in sheet.iter_rows(min_row=3, max_row=4):
        for cell in row:
            cell.font = Font(name='Times New Roman', size=11, bold=True)
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            if cell.row == 4:
                cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    sheet['A1'].font = Font(name='Times New Roman', size=15, bold=True)
    sheet['A1'].alignment = Alignment(horizontal='center', vertical='center')
    sheet['A2'].alignment = Alignment(horizontal='center', vertical='center')
    for row in sheet.iter_rows(min_row=5, max_row=last_data):
        for cell in row:
            cell.border = Border(left=dotted, right=dotted,
                                 top=thin if cell.row in starts else dotted, bottom=dotted)
            if cell.column <= 2:
                cell.font = Font(name='Times New Roman', size=11, bold=True)
            if cell.column in (3, 4, 15):
                cell.alignment = Alignment(horizontal='center', vertical='center')
            if cell.column == 15:
                cell.font = Font(name='Times New Roman', size=11, bold=True, color='C00000')
    for row in sheet.iter_rows(min_row=5, max_row=last_data):
        sheet.cell(row[0].row, 11).alignment = Alignment(vertical='center', wrap_text=True)
        sheet.cell(row[0].row, 13).alignment = Alignment(vertical='center', wrap_text=True)
        sheet.cell(row[0].row, 14).alignment = Alignment(vertical='center', wrap_text=True)
    for row in sheet.iter_rows(min_row=5):
        for cell in row:
            if cell.column in (5, 6, 7, 8, 10, 12):
                cell.number_format = '#,##0'
                cell.alignment = Alignment(horizontal='right', vertical='center')
    for cell in sheet[sheet.max_row]:
        cell.font = Font(name='Times New Roman', size=11, bold=True)
        cell.border = Border(top=thin)
    for row_number in range(5, sheet.max_row + 1):
        lines = _chuoi(sheet.cell(row_number, 13).value).count('\n') + 1
        reason_lines = sum(max(1, (len(line) + 49)//50)
                           for line in _chuoi(sheet.cell(row_number, 14).value).split('\n'))
        lines = max(lines, reason_lines)
        sheet.row_dimensions[row_number].height = max(38, 16 * lines)
    for row_number, height in ((1, 28), (2, 23), (3, 20), (4, 32)):
        sheet.row_dimensions[row_number].height = height
    # --- Tô màu cam cho dòng ưu tiên lái xe ---
    cam_dam = PatternFill('solid', fgColor='FFA500')
    cam_nhat = PatternFill('solid', fgColor='FFD699')
    for row in sheet.iter_rows(min_row=5, max_row=last_data):
        lai_xe_cell = row[1]   # col B = tên lái xe
        diem_cell = row[8]     # col I = điểm nhận hàng
        diem_val = _chuoi(diem_cell.value).strip()
        ch_code = diem_val.split()[0].upper() if diem_val else ''
        if _UU_TIEN_THEO_CH.get(ch_code):
            lai_xe_val = _chuoi(lai_xe_cell.value or sheet.cell(lai_xe_cell.row, 2).value)
            # tìm lái xe gần nhất phía trên nếu ô trống (dòng gộp)
            if not lai_xe_val.strip():
                for r in range(lai_xe_cell.row - 1, 4, -1):
                    v = _chuoi(sheet.cell(r, 2).value)
                    if v.strip():
                        lai_xe_val = v
                        break
            if khop_lai_xe_uu_tien(lai_xe_val, ch_code):
                fill = cam_dam
            else:
                fill = cam_nhat
            for cell in row:
                cell.fill = fill
    phu_ids = data.get('nhu_cau_phu_ids') or frozenset()
    if phu_ids:
        xanh = PatternFill('solid', fgColor='C6EFCE')
        phu_cells = {(p.chuyen.bien_so, p.chuyen.so_chuyen, a['ma_diem_den'], a['mat_hang'])
                     for p in selected for a in p.phan_bo_ngan.values() if a['ma_nhu_cau'] in phu_ids}
        plate = None
        for row in sheet.iter_rows(min_row=5, max_row=last_data):
            plate = _chuoi(row[0].value) or plate
            point = _chuoi(row[8].value).split(' ')[0]
            for offset, code in enumerate(products):
                if (plate, row[2].value, point, code) in phu_cells:
                    row[4 + offset].fill = xanh
        note = sheet.max_row + 2
        sheet.cell(note, 1, 'Ô nền xanh lá: hàng nhu cầu phụ (lấp ngăn trống).').font = Font(name='Times New Roman', size=10, italic=True)
        sheet.cell(note, 1).fill = xanh
    sheet.freeze_panes = 'E5'
    sheet.auto_filter.ref = f'A4:O{last_data}'
    sheet.sheet_view.showGridLines = False
    sheet.print_title_rows = '1:4'
    sheet.print_area = f'A1:O{sheet.max_row}'
    sheet.page_setup.orientation = 'landscape'
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_properties.pageSetUpPr.fitToPage = True

    detail_sheet = book.create_sheet('PHAN_BO_NGAN')
    detail_sheet.append(['Biển số', 'Tên lái xe', 'Chuyến', 'Kho',
                         'Ngăn', 'Mặt hàng', 'Số lít', 'Điểm nhận hàng', 'Loại'])
    phu_ids_detail = data.get('nhu_cau_phu_ids') or frozenset()
    for plan in ordered:
        for ng, detail in sorted(plan.phan_bo_ngan.items()):
            point = detail['ma_diem_den']
            region = _chuoi(_cot(_tra_vi_tri(point, data), 'Tên cũ'))
            detail_sheet.append([
                plan.chuyen.bien_so, plan.chuyen.lai_xe,
                plan.chuyen.so_chuyen, plan.chuyen.kho, ng,
                data['mat_hang'][detail['mat_hang']], detail['so_luong'],
                point + (' ' + region if region else ''),
                'Phụ' if detail['ma_nhu_cau'] in phu_ids_detail else 'Chính',
            ])
    _style(detail_sheet)
    detail_sheet.sheet_view.showGridLines = False
    detail_sheet.row_dimensions[1].height = 32
    for cell in detail_sheet[1]:
        cell.font = Font(name='Arial', size=10, bold=True, color='FFFFFF')
    for row in detail_sheet.iter_rows(min_row=2):
        detail_sheet.row_dimensions[row[0].row].height = 25
        for cell in row:
            cell.font = Font(name='Arial', size=10)
            cell.alignment = Alignment(vertical='center', wrap_text=cell.column == 8)
            if cell.column == 7:
                cell.number_format = '#,##0'
    for col, width in enumerate([14, 24, 8, 12, 8, 18, 13, 36], 1):
        detail_sheet.column_dimensions[detail_sheet.cell(1, col).column_letter].width = width
    # --- Tô màu cam cho dòng ưu tiên lái xe (PHAN_BO_NGAN) ---
    for row in detail_sheet.iter_rows(min_row=2, max_row=detail_sheet.max_row):
        lai_xe_val = _chuoi(row[1].value)   # col B = tên lái xe
        diem_val = _chuoi(row[7].value).strip()  # col H = điểm nhận hàng
        ch_code = diem_val.split()[0].upper() if diem_val else ''
        if _UU_TIEN_THEO_CH.get(ch_code):
            if khop_lai_xe_uu_tien(lai_xe_val, ch_code):
                fill = cam_dam
            else:
                fill = cam_nhat
            for cell in row:
                cell.fill = fill
    detail_sheet.freeze_panes = 'C2'
    detail_sheet.print_title_rows = '1:1'
    detail_sheet.print_area = f'A1:H{detail_sheet.max_row}'
    detail_sheet.page_setup.orientation = 'landscape'
    detail_sheet.page_setup.fitToWidth = 1
    detail_sheet.page_setup.fitToHeight = 0
    detail_sheet.sheet_properties.pageSetUpPr.fitToPage = True
    _ghi_xe_chua_xep(book, selected, data)
    _ghi_nhu_cau_con_lai(book, selected, data, plans or [])
    _ghi_tong_hop(book, selected, data)
    _ghi_nhu_cau_khong_co_chuyen(book, data)
    book.save(OUT / 'CHI_TIET_DIEU_DO.xlsx')
    book.close()

def _max_ly_thuyet(data):
    """Gia tri max ly thuyet cho 4 tieu chi dau tu du lieu dau vao."""
    if data.get('nhu_cau_phu_ids'):
        data = dict(data, nhu_cau=[n for n in data['nhu_cau'] if n.ma_nhu_cau not in data['nhu_cau_phu_ids']])
    trips = data['chuyen']
    points_with_demand = {n.ma_diem_den.upper() for n in data['nhu_cau']}
    # TC1: nhu cau khach co it nhat 1 phuong an xep duoc
    tc1 = 0
    for need in data['nhu_cau']:
        if need.ma_diem_den.upper().startswith('CH'):
            continue
        for trip in trips:
            xe = data['xe'][trip.bien_so]
            if not kho_duoc_cap(trip.kho, need) or not duoc_giao_diem(trip.bien_so, need.ma_diem_den, trip.lai_xe, data):
                continue
            if trip.so_chuyen == 2 and lay_cu_ly(trip.kho, need.ma_diem_den, data) >= GIOI_HAN_CHUYEN_2:
                continue
            if any(cap <= need.so_luong and (not xe.mat_hang_ngan or ng not in xe.mat_hang_ngan or need.mat_hang in xe.mat_hang_ngan[ng])
                   for ng, cap in xe.cac_ngan.items()):
                tc1 += 1; break
    # TC2: diem giao dung lai xe uu tien (max 2/diem)
    tc2 = 0
    for point in points_with_demand:
        if point not in _UU_TIEN_THEO_CH:
            continue
        count = sum(1 for t in trips if (t.bien_so in _UU_TIEN_THEO_CH[point] or t.lai_xe in _UU_TIEN_THEO_CH[point])
                    and any(kho_duoc_cap(t.kho, n) and duoc_giao_diem(t.bien_so, n.ma_diem_den, t.lai_xe, data)
                            for n in data['nhu_cau'] if n.ma_diem_den.upper() == point))
        tc2 += min(count, 2)
    # TC3: tong lit
    if 'trip_liter_ub' not in data:
        data['trip_liter_ub'] = _gioi_han_lit_tung_chuyen(data)
    tc3 = int(round(sum(data['trip_liter_ub'].values())))
    # TC4: diem giao dung khu vuc uu tien (max 2/diem)
    tc4 = 0
    for point in points_with_demand:
        count = sum(1 for t in trips if data['xe'][t.bien_so].khu_vuc_uu_tien and khop_khu_vuc(t.bien_so, point, data)
                    and any(kho_duoc_cap(t.kho, n) and duoc_giao_diem(t.bien_so, n.ma_diem_den, t.lai_xe, data)
                            for n in data['nhu_cau'] if n.ma_diem_den.upper() == point))
        tc4 += min(count, 2)
    return [tc1, tc2, tc3, tc4, None, None, None, None, None, None, None]


def _ghi_tong_hop(book, selected, data):
    """Fifth tab: actual final priorities and remaining PVO stock."""
    sheet = book.create_sheet('TONG_HOP')
    max_vals = _max_ly_thuyet(data)
    sheet.append(['KẾT QUẢ CÁC TIÊU CHÍ ƯU TIÊN'])
    sheet.merge_cells('A1:F1')
    sheet['A1'].font = Font(bold=True, color='FFFFFF', size=12)
    sheet['A1'].fill = PatternFill('solid', fgColor='1F4E78')
    sheet.row_dimensions[1].height = 28
    sheet.append(['Ưu tiên', 'Tiêu chí', 'Kết quả', 'Đơn vị', 'Mục tiêu', 'Max'])
    labels = [
        ('Nhu cầu khách–mặt hàng được phục vụ', 'nhu cầu', 'Nhiều nhất'),
        ('Điểm giao đúng lái xe ưu tiên', 'lần giao tại điểm', 'Nhiều nhất'),
        ('Tổng lượng giao', 'lít', 'Nhiều nhất'),
        ('Điểm giao đúng khu vực ưu tiên', 'lần giao tại điểm', 'Nhiều nhất'),
        ('Ngày thấp nhất — nhóm có chuyến phù hợp', 'ngày', 'Cao nhất'),
        ('Ngày cao nhất — nhóm có chuyến phù hợp', 'ngày', 'Thấp nhất'),
        ('Điểm nhận khác nhau', 'điểm', 'Nhiều nhất'),
        ('Tổng cự ly quy ước', 'km', 'Ít nhất'),
        ('Tổng số lần giao tại điểm nhận', 'lần', 'Ít nhất'),
        ('Số chuyến ghép 3 điểm', 'chuyến', 'Ít nhất'),
        ('Lượng giao nhu cầu chính', 'lít', 'Nhiều nhất'),
    ]
    score = _diem_phuong_an_goc(selected, data)
    order = _thu_tu_uu_tien(data)
    for r, i in enumerate(order + [k for k in range(len(TIEU_CHI)) if k not in order]):
        label, unit, target = labels[i]
        value = -score[i] if i in (5, 7, 8, I_GHEP_3) else score[i]
        rank = order.index(i) + 1 if i in order else 'Tắt'
        sheet.append([rank, label, value, unit, target, max_vals[i]])
        sheet.cell(r + 3, 3).number_format = '#,##0.00' if i in (4, 5) else '#,##0.###'
        if max_vals[i] is not None:
            sheet.cell(r + 3, 6).number_format = '#,##0'
    sheet.append([])
    for label, value, unit in [
        ('Xe được xếp', len({p.chuyen.bien_so for p in selected}), 'xe'),
        ('Chuyến được xếp', len(selected), 'chuyến'),
        ('Chuyến đầy toàn bộ ngăn', sum(len(p.phan_bo_ngan) == len(data['xe'][p.chuyen.bien_so].cac_ngan) for p in selected), 'chuyến'),
        *([('Trong tổng lít: nhu cầu phụ (lấp ngăn trống)',
            sum(a['so_luong'] for p in selected for a in p.phan_bo_ngan.values()
                if a['ma_nhu_cau'] in data['nhu_cau_phu_ids']), 'lít')]
          if data.get('nhu_cau_phu_ids') else []),
    ]:
        sheet.append([None, label, value, unit])
    for row in sheet.iter_rows(min_row=2):
        sheet.row_dimensions[row[0].row].height = 30
        for cell in row:
            cell.alignment = Alignment(vertical='center', wrap_text=True)
        if row[0].row == 2:
            for cell in row:
                cell.font = Font(bold=True)
                cell.fill = PatternFill('solid', fgColor='D9EAF7')
    for text in [
        'Các kết quả tính từ phương án cuối cùng; không đồng nghĩa tất cả tiêu chí đã được chứng minh tối ưu.',
        'Khách: mỗi nhu cầu–mặt hàng có giao hàng được tính 1. Cự ly: kho đến điểm xa nhất mỗi chuyến. Max: giá trị tối đa lý thuyết từ dữ liệu đầu vào.',
        'Cân bằng: tách nhu cầu không có chuyến phù hợp; chuyển ngăn theo dãy ngày tăng dần. Không bảo đảm tối ưu toàn cục.',
    ]:
        n = sheet.max_row + 1
        sheet.merge_cells(start_row=n, start_column=1, end_row=n, end_column=6)
        sheet.cell(n, 1, text).alignment = Alignment(wrap_text=True, vertical='center')
        sheet.cell(n, 1).font = Font(italic=True, size=10, color='595959')
        sheet.row_dimensions[n].height = 30
    _ghi_ton_pvo(sheet, selected, data)
    for col, width in enumerate([16, 54, 23, 24, 23, 18], 1):
        sheet.column_dimensions[get_column_letter(col)].width = width
    sheet.freeze_panes = 'C3'
    sheet.sheet_view.showGridLines = False
    sheet.page_setup.orientation = 'landscape'
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 1
    sheet.sheet_properties.pageSetUpPr.fitToPage = True


def _ghi_ton_pvo(sheet, selected, data):
    """Append PVO stock in liters to the summary tab."""
    exported = _tong_xuat_pvo(selected)
    start = sheet.max_row + 3
    sheet.merge_cells(start_row=start, start_column=1, end_row=start, end_column=5)
    title = sheet.cell(start, 1, 'TỒN KHO PVO SAU ĐIỀU ĐỘ (LÍT)')
    title.font = Font(bold=True, color='FFFFFF', size=12)
    title.fill = PatternFill('solid', fgColor='1F4E78')
    title.alignment = Alignment(vertical='center')
    sheet.row_dimensions[start].height = 26
    headers = ['Mã mặt hàng', 'Mặt hàng', 'Tồn ban đầu (lít)', 'Đã xếp xuất (lít)', 'Còn lại (lít)']
    for col, value in enumerate(headers, 1):
        cell = sheet.cell(start + 1, col, value)
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', fgColor='D9EAF7')
        cell.alignment = Alignment(wrap_text=True, vertical='center')
    sheet.row_dimensions[start + 1].height = 30
    for index, (code, limit) in enumerate(sorted(data['max_pvo'].items()), start + 2):
        used = exported.get(code, 0)
        if used > limit + 1e-6:
            raise DuLieuLoi(f'PVO {code}: vuot ton kho khi xuat Excel')
        values = [code, data['mat_hang'].get(code, code), limit, used, max(0., limit - used)]
        for col, value in enumerate(values, 1):
            cell = sheet.cell(index, col, value)
            cell.border = Border(bottom=Side(style='thin', color='D9E1F2'))
            cell.alignment = Alignment(vertical='center', wrap_text=col == 2)
            if col >= 3:
                cell.number_format = '#,##0.###'
        sheet.row_dimensions[index].height = 25
    note_row = sheet.max_row + 1
    sheet.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=5)
    note = sheet.cell(note_row, 1, 'Nguồn max_pvo.xlsx: nghìn lít × 1.000. Còn lại = tồn ban đầu − lượng đã xếp xuất từ PVO.')
    note.font = Font(italic=True, size=10, color='595959')
    note.alignment = Alignment(wrap_text=True, vertical='center')
    sheet.row_dimensions[note_row].height = 30
    sheet.print_area = f'A1:{get_column_letter(sheet.max_column)}{sheet.max_row}'


def _ghi_nhu_cau_con_lai(book, selected, data, plans):
    """Tat ca diem con thieu: nhu cau goc tru so lit thuc te da xep."""
    delivered = defaultdict(float)
    for plan in selected:
        for allocation in plan.phan_bo_ngan.values():
            delivered[allocation['ma_nhu_cau']] += allocation['so_luong']
    by_point = defaultdict(list)
    phu_ids = data.get('nhu_cau_phu_ids') or frozenset()
    for need in data['nhu_cau']:
        if need.ma_nhu_cau in phu_ids:
            continue  # nhu cau phu khong bat buoc giao, khong liet ke la con thieu
        remaining = max(0.0, need.so_luong - delivered[need.ma_nhu_cau])
        if remaining > 1e-6:
            by_point[need.ma_diem_den].append((need, remaining))
    products = list(data['mat_hang'])
    sheet = book.create_sheet('NHU_CAU_CHUA_XEP')
    sheet.append(['Mã điểm đến', 'Điểm nhận hàng',
                  *(f"Còn {data['mat_hang'][code]} (lít)" for code in products),
                  'Tổng còn lại (lít)', 'Lý do ngắn gọn',
                  'Ngày trước giao', 'Ngày sau giao'])
    totals = defaultdict(float)
    def urgency_key(item):
        point, entries = item
        # Sort stores by original days in nhu_cau_nhap, considering unmet products only.
        # Customers use the agreed convention of zero days for display sorting.
        if not point.upper().startswith('CH'):
            return (0., 0, point)
        days = [data['so_ngay_ban_duoc'].get(need.ma_nhu_cau)
                for need, remaining in entries]
        valid_days = [float(value) for value in days
                      if value is not None and np.isfinite(float(value))]
        return (min(valid_days, default=float('inf')), 1, point)

    for point, entries in sorted(by_point.items(), key=urgency_key):
        volumes = defaultdict(float)
        unassigned = []
        partial = False
        for need, remaining in entries:
            volumes[need.mat_hang] += remaining
            totals[need.mat_hang] += remaining
            if delivered[need.ma_nhu_cau] > 0:
                partial = True
            else:
                unassigned.append(need)
        reasons = []
        if partial:
            reasons.append('Còn thiếu sau khi giao')
        if unassigned:
            reasons.append(_ly_do_diem_chua_xep(point, unassigned, selected, data, plans))
        before_lines, after_lines = [], []
        for need, remaining in sorted(entries, key=lambda item: item[0].mat_hang):
            if point.upper().startswith('CH'):
                before = data['so_ngay_ban_duoc'][need.ma_nhu_cau]
                rate = data['luong_ban_moi_ngay'][(point.upper(), need.mat_hang)]
                after = before + delivered[need.ma_nhu_cau] / rate
            else:
                before = after = 0.0  # Customer convention, not measured stock days.
            name = data['mat_hang'].get(need.mat_hang, need.mat_hang)
            before_lines.append(name + ': ' + format(before, '.2f').replace('.', ','))
            after_lines.append(name + ': ' + format(after, '.2f').replace('.', ','))
        region = _chuoi(_cot(_tra_vi_tri(point, data), 'Tên cũ'))
        sheet.append([point, point + (' ' + region if region else ''),
                      *(volumes.get(code) or None for code in products),
                      sum(volumes.values()), '; '.join(reasons),
                      '\n'.join(before_lines), '\n'.join(after_lines)])
    sheet.append(['TỔNG CỘNG', None, *(totals[code] for code in products),
                  sum(totals.values()), None, None, None])
    _style(sheet)
    widths = [16, 34, *([20] * len(products)), 22, 48, 32, 32]
    for col, width in enumerate(widths, 1):
        sheet.column_dimensions[get_column_letter(col)].width = width
    sheet.row_dimensions[1].height = 36
    reason_col = len(products) + 4
    last_col = reason_col + 2
    for row in sheet.iter_rows(min_row=2):
        lines = max(str(row[-2].value or '').count('\n') + 1, str(row[-1].value or '').count('\n') + 1)
        sheet.row_dimensions[row[0].row].height = max(36, lines * 18)
        for cell in row:
            cell.alignment = Alignment(vertical='center', wrap_text=cell.column in (2, reason_col, reason_col + 1, last_col))
            if 3 <= cell.column < reason_col:
                cell.number_format = '#,##0.000'
    for cell in sheet[sheet.max_row]:
        cell.font = Font(bold=True)
        cell.border = Border(top=Side(style='thin'))
    sheet.auto_filter.ref = f'A1:{sheet.cell(1, last_col).column_letter}{max(1, sheet.max_row-1)}'
    sheet.freeze_panes = 'C2'
    sheet.sheet_view.showGridLines = False
    sheet.print_title_rows = '1:1'
    sheet.print_area = f'A1:{sheet.cell(1, last_col).column_letter}{sheet.max_row}'
    sheet.page_setup.orientation = 'landscape'
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_properties.pageSetUpPr.fitToPage = True

def xuat_ket_qua(selected, data, plans=None):
    OUT.mkdir(parents=True, exist_ok=True)
    _ghi_bang_dieu_do(selected, data, data.get('ngay_dieu_do'), plans)

def _dem_lai_xe_dung_khu_vuc(selected, data):
    """Dem moi lai xe mot lan khi co it nhat mot diem giao dung khu vuc uu tien."""
    matching = {}
    for plan in selected:
        driver = ' '.join(_chuoi(plan.chuyen.lai_xe).casefold().split())
        if not driver:
            continue
        vehicle = data['xe'][plan.chuyen.bien_so]
        matches = bool(_chuoi(vehicle.khu_vuc_uu_tien)) and any(
            khop_khu_vuc(plan.chuyen.bien_so, point, data) for point in plan.diem_giao)
        matching[driver] = matching.get(driver, False) or matches
    return sum(matching.values())

def _tao_mo_hinh(data):
    """Exact compartment-assignment formulation of the existing hard constraints."""
    varlo, varhi, integral = [], [], []
    def var(lower=0, upper=1, integer=True):
        j = len(varlo)
        varlo.append(lower); varhi.append(upper); integral.append(int(integer))
        return j
    trips = data['chuyen']
    bycomp, byneed, bytrip, bytn = defaultdict(list), defaultdict(list), defaultdict(list), defaultdict(list)
    bytp = defaultdict(list)
    assignments = {}
    distance = {}
    for ti, trip in enumerate(trips):
        xe = data['xe'][trip.bien_so]
        for ni, need in enumerate(data['nhu_cau']):
            if not kho_duoc_cap(trip.kho, need) or not duoc_giao_diem(trip.bien_so, need.ma_diem_den, trip.lai_xe, data):
                continue
            km = lay_cu_ly(trip.kho, need.ma_diem_den, data)
            if trip.so_chuyen == 2 and km >= GIOI_HAN_CHUYEN_2:
                continue
            maximum = need.so_luong
            eligible = [(ng, cap) for ng,cap in xe.cac_ngan.items() if cap <= maximum
                        and (not xe.mat_hang_ngan or ng not in xe.mat_hang_ngan or need.mat_hang in xe.mat_hang_ngan[ng])]
            for ng, cap in eligible:
                j = var()
                assignments[j] = (ti, ni, ng, cap)
                bycomp[(ti, ng)].append(j); byneed[ni].append(j)
                bytrip[ti].append(j); bytn[(ti, ni)].append(j)
                distance[(ti, need.ma_diem_den)] = km
    nassign = len(assignments)
    needtrip = {(ti, ni): var() for ti, ni in bytn}
    for (ti, ni), j in needtrip.items():
        bytp[(ti, data['nhu_cau'][ni].ma_diem_den)].append(j)
    pointtrip = {key: var() for key in bytp}
    tripused = {ti: var() for ti in bytrip}
    tripletrip = {ti: var() for ti in bytrip}
    points = sorted({point for ti, point in bytp})
    pointvars = {point: var() for point in points}
    tripkm = {ti: var(0, max(distance[(ti,p)] for t,p in bytp if t == ti), False) for ti in bytrip}
    customer_served = {ni:var() for ni,need in enumerate(data['nhu_cau']) if not need.ma_diem_den.upper().startswith('CH')}
    rows, lo, hi = [], [], []
    def row(d, a=-np.inf, b=np.inf):
        rows.append(d);lo.append(a);hi.append(b)
    for ids in bycomp.values():
        row(dict.fromkeys(ids, 1), b=1)
    # Used CH-only trips must fill EVERY compartment. A real customer delivery
    # relaxes this requirement; an unused trip is allowed to remain empty.
    for ti, used in tripused.items():
        customers = [v for (t, point), v in pointtrip.items()
                     if t == ti and not point.upper().startswith('CH')]
        for ng in data['xe'][trips[ti].bien_so].cac_ngan:
            coeffs = dict.fromkeys(bycomp.get((ti, ng), []), 1)
            coeffs.update(dict.fromkeys(customers, 1))
            coeffs[used] = -1
            row(coeffs, a=0)
    # One stock constraint per product, shared by every PVO vehicle and trip.
    pvo_rows = defaultdict(dict)
    for j, (ti, ni, ng, cap) in assignments.items():
        if _khoa_cu_ly(trips[ti].kho, '')[0] == 'pvo':
            pvo_rows[data['nhu_cau'][ni].mat_hang][j] = cap
    for product, coefficients in pvo_rows.items():
        row(coefficients, b=data['max_pvo'].get(product, 0))
    trip_liter_rows = {ti:{j:assignments[j][3] for j in ids} for ti,ids in bytrip.items()}
    for ti,coefficients in trip_liter_rows.items():
        trip=trips[ti]
        limit=data.get('trip_liter_ub',{}).get((trip.bien_so,trip.so_chuyen))
        if limit is not None:
            row(coefficients,b=limit)
    quantities = defaultdict(dict)
    for ni, ids in byneed.items():
        coefficients = {j: assignments[j][3] for j in ids}
        quantities[data['nhu_cau'][ni].ma_nhu_cau] = coefficients
        row(coefficients, b=data['nhu_cau'][ni].so_luong)
    for (ti, ni), ids in bytn.items():
        y = needtrip[(ti, ni)]
        for j in ids:
            row({j:1,y:-1}, b=0)
        row({**dict.fromkeys(ids,1),y:-1}, a=0)
    for key, ids in bytp.items():
        v = pointtrip[key]
        for y in ids:
            row({y:1,v:-1}, b=0)
        row({**dict.fromkeys(ids,1),v:-1}, a=0)
    # Count distinct trips per store (not distinct plates).
    by_store_trip = defaultdict(list)      # point -> [pointtrip vars]
    by_product_trip = defaultdict(list)    # (point, product) -> [needtrip vars]
    for (ti, point), v in pointtrip.items():
        by_store_trip[point].append(v)
    for (ti, ni), v in needtrip.items():
        need = data['nhu_cau'][ni]
        by_product_trip[(need.ma_diem_den, need.mat_hang)].append(v)
    for point, trip_vars in by_store_trip.items():
        # Toi da 2 lan nhap
        row(dict.fromkeys(trip_vars, 1), b=2)
        # Neu 2 lan nhap, it nhat 1 tu Duc Giang/Nghi Son
        qualified = [v for (ti,p),v in pointtrip.items()
                     if p == point and _kho_cho_phep_ghep_hai_xe(trips[ti].kho)]
        row({**dict.fromkeys(trip_vars,1), **dict.fromkeys(qualified,-1)}, b=1)
    for (point, product), trip_vars in by_product_trip.items():
        # Cung mat hang chi duoc 1 lan nhap (khac mat hang)
        row(dict.fromkeys(trip_vars, 1), b=1)
    group_choices = {}
    for ti, u in tripused.items():
        vs = [v for (t,p),v in pointtrip.items() if t==ti]
        row({**dict.fromkeys(vs,1),u:-MAX_DIEM_MOI_CHUYEN}, b=0)
        row({**dict.fromkeys(vs,1),u:-1}, a=0)
        # z = 1 exactly when this trip has 3 distinct delivery points.
        row({**dict.fromkeys(vs,1),tripletrip[ti]:-1}, b=2)
        row({**dict.fromkeys(vs,1),tripletrip[ti]:-3}, a=0)
        ps = [p for t,p in pointtrip if t==ti]
        for p in ps:
            row({pointtrip[(ti,p)]:distance[(ti,p)],tripkm[ti]:-1}, b=0)
        # All destinations on a trip must belong to one allowed link group,
        # and much stronger than thousands of pairwise incompatibility rows.
        pointset = set(ps)
        group_sets = {frozenset(g & pointset) for g in data['nhom_ghep'] if g & pointset}
        covered = set().union(*group_sets) if group_sets else set()
        group_sets.update(frozenset({p}) for p in pointset-covered)
        group_sets = [g for g in group_sets if not any(g < h for h in group_sets)]
        groupvars = [(g, var()) for g in sorted(group_sets,key=lambda g:tuple(sorted(g)))]
        group_choices[ti] = groupvars
        row({**{v:1 for g,v in groupvars},u:-1},a=0,b=0)
        for p in ps:
            row({**{v:-1 for g,v in groupvars if p in g},pointtrip[(ti,p)]:1},b=0)
    index = {(trip.bien_so,trip.so_chuyen):ti for ti,trip in enumerate(trips)}
    for ti,u in tripused.items():
        trip=trips[ti]
        if trip.so_chuyen==2:
            first=index.get((trip.bien_so,1))
            if first not in tripused:
                row({u:1},b=0)
            else:
                row({u:1,tripused[first]:-1},b=0)
                for (t,p),v in pointtrip.items():
                    if t==first and distance[(t,p)]>=GIOI_HAN_CHUYEN_1:
                        row({u:1,v:1},b=1)
    # Xe chay 2 chuyen (chuyen 2 duoc dung): chuyen 1 toi da MAX_DIEM_C1_XE_2_CHUYEN diem.
    # Xe chi chay 1 chuyen (khong dung chuyen 2): moi diem cua chuyen 1 phai >= GIOI_HAN_GAN_XE_1_CHUYEN km.
    for ti,u in tripused.items():
        trip=trips[ti]
        if trip.so_chuyen!=1:
            continue
        second=index.get((trip.bien_so,2))
        u2=tripused.get(second) if second is not None else None
        pts1=[v for (t,p),v in pointtrip.items() if t==ti]
        if u2 is not None and pts1:
            # sum diem chuyen 1 <= MAX_DIEM - (MAX_DIEM - 2) * u2
            coeffs={v:1 for v in pts1}; coeffs[u2]=MAX_DIEM_MOI_CHUYEN-MAX_DIEM_C1_XE_2_CHUYEN
            row(coeffs,b=MAX_DIEM_MOI_CHUYEN)
        for (t,p),v in pointtrip.items():
            if t==ti and distance[(t,p)]<GIOI_HAN_GAN_XE_1_CHUYEN:
                row({v:1,u2:-1},b=0) if u2 is not None else row({v:1},b=0)
    # Chuyen 1 cua lai xe 2 chuyen: neu co diem > 60km thi chi duoc 1 diem
    has_second = {trips[ti].bien_so for ti in tripused if trips[ti].so_chuyen == 2}
    for ti, u in tripused.items():
        trip = trips[ti]
        if trip.so_chuyen != 1 or trip.bien_so not in has_second:
            continue
        ps_far = [(p, pointtrip[(ti, p)]) for t, p in pointtrip if t == ti and distance[(ti, p)] > GIOI_HAN_GHEP_C1]
        if not ps_far:
            continue
        ps_all = [(p, pointtrip[(ti, p)]) for t, p in pointtrip if t == ti]
        for p_far, v_far in ps_far:
            for p_other, v_other in ps_all:
                if p_other != p_far:
                    row({v_far: 1, v_other: 1}, b=1)
    for p,c in pointvars.items():
        vs=[v for (ti,point),v in pointtrip.items() if point==p]
        for v in vs:
            row({v:1,c:-1},b=0)
        row({**dict.fromkeys(vs,1),c:-1},a=0)
    for ni,c in customer_served.items():
        ys=[y for (ti,n),y in needtrip.items() if n==ni]
        for y in ys:
            row({y:1,c:-1},b=0)
        row({**dict.fromkeys(ys,1),c:-1},a=0)
    main_min = data.get('min_main_liters', 0)
    if main_min > 0:
        phu_ids = data.get('nhu_cau_phu_ids', ())
        row({j:cap for j,(_,ni,_,cap) in assignments.items()
             if data['nhu_cau'][ni].ma_nhu_cau not in phu_ids}, a=main_min)
    size=len(varlo)
    rr=[];cc=[];vv=[]
    for j,d in enumerate(rows):
        for i,v in d.items():
            if v:rr.append(j);cc.append(i);vv.append(v)
    A=coo_matrix((vv,(rr,cc)),shape=(len(rows),size)).tocsc()
    customer=np.zeros(size)
    for y in customer_served.values():
        customer[y]=1
    liters=np.zeros(size);region=np.zeros(size)
    for j,(ti,ni,ng,cap) in assignments.items():
        liters[j]=cap
    # region = 1 cho moi bien pointtrip (chuyen, diem) dung khu vuc uu tien
    for (ti, point), v in pointtrip.items():
        trip=trips[ti]
        if _chuoi(data['xe'][trip.bien_so].khu_vuc_uu_tien) and khop_khu_vuc(trip.bien_so, point, data):
            region[v]=1
    driver_prio=np.zeros(size)
    for (ti, point), v in pointtrip.items():
        trip=trips[ti]
        if khop_lai_xe_uu_tien(trip.lai_xe, point):
            driver_prio[v]=1
    main_liters=np.zeros(size)
    for j,(_,ni,_,cap) in assignments.items():
        if data['nhu_cau'][ni].ma_nhu_cau not in data.get('nhu_cau_phu_ids', ()):
            main_liters[j]=cap
    coverage=np.zeros(size);coverage[list(pointvars.values())]=1
    km=np.zeros(size);km[list(tripkm.values())]=1
    stops=np.zeros(size);stops[list(pointtrip.values())]=1
    triples=np.zeros(size);triples[list(tripletrip.values())]=1
    def extract(x):
        allocation=defaultdict(dict)
        for j,(ti,ni,ng,cap) in assignments.items():
            if x[j]>.5:
                need=data['nhu_cau'][ni]
                if ng in allocation[ti]:
                    raise DuLieuLoi('Bo giai chon trung ngan')
                allocation[ti][ng]={'ma_nhu_cau':need.ma_nhu_cau,'ma_diem_den':need.ma_diem_den,
                                    'mat_hang':need.mat_hang,'so_luong':cap}
        selected=[]
        for ti,a in allocation.items():
            trip=trips[ti]
            ps=tuple(sorted({v['ma_diem_den'] for v in a.values()},key=lambda p:(distance[(ti,p)],p)))
            needs=tuple(sorted({v['ma_nhu_cau'] for v in a.values()}))
            selected.append(PhuongAn(trip,needs,ps,a,sum(v['so_luong'] for v in a.values()),distance[(ti,ps[-1])]))
        kiem_tra_ket_qua(selected,data)
        return selected
    return dict(A=A,lo=np.array(lo),hi=np.array(hi),varlo=np.array(varlo),varhi=np.array(varhi),
                integral=np.array(integral),size=size,quantities=quantities,customer=customer,
                trip_liter_rows=trip_liter_rows,assignments=assignments,
                needtrip=needtrip,pointtrip=pointtrip,tripused=tripused,pointvars=pointvars,tripletrip=tripletrip,
                customer_served=customer_served,tripkm=tripkm,group_choices=group_choices,
                tie=[('driver_priority',driver_prio,True),('liters',liters,True),('region_points',region,True),('points',coverage,True),
                     ('km',km,False),('stops',stops,False),('triples',triples,False),('main_liters',main_liters,True)],extract=extract,nassign=nassign)

def _doc_luong_ban_moi_ngay(path, needs):
    """Chi doc luong ban/ngay tu chinh file nhu cau; khong doc ton kho ngoai."""
    required = {(n.ma_diem_den.upper(), n.mat_hang) for n in needs
                if n.ma_diem_den.upper().startswith('CH')}
    if not required:
        return {}
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if 'Luong ban moi ngay' not in wb.sheetnames:
            raise DuLieuLoi('nhu_cau_nhap: thieu tab Luong ban moi ngay')
        rows = list(wb['Luong ban moi ngay'].values)
        if not rows:
            raise DuLieuLoi('Tab Luong ban moi ngay khong co du lieu')
        columns = {}
        for col, header in enumerate(rows[0]):
            match = re.search(r'\((\d+)\)', _chuoi(header))
            if match:
                code = match.group(1)
                if code in columns:
                    raise DuLieuLoi(f'Tab Luong ban moi ngay: trung cot {code}')
                columns[code] = col
        missing = {code for _, code in required} - set(columns)
        if missing:
            raise DuLieuLoi('Tab Luong ban moi ngay: thieu ma hang ' + ', '.join(sorted(missing)))
        result, seen = {}, set()
        for row in rows[1:]:
            point = _chuoi(row[0]).upper() if row else ''
            if not point:
                continue
            if point in seen:
                raise DuLieuLoi(f'Tab Luong ban moi ngay: trung {point}')
            seen.add(point)
            for code, col in columns.items():
                key = (point, code)
                if key not in required:
                    continue
                value = row[col] if col < len(row) else None
                if (isinstance(value, bool) or not isinstance(value, (int, float))
                        or not np.isfinite(value) or value <= 0):
                    raise DuLieuLoi(f'Luong ban/ngay {point}/{code} phai la so lon hon 0: {value!r}')
                result[key] = float(value)
        missing = required - set(result)
        if missing:
            raise DuLieuLoi('Thieu luong ban/ngay: ' + ', '.join(f'{p}/{c}' for p, c in sorted(missing)))
        return result
    finally:
        wb.close()


def _ma_hoa_ket_qua(selected, model, data):
    """Doi phuong an thanh nghiem; tinh lai cac bien phu tu phan bo thuc te."""
    kiem_tra_ket_qua(selected, data)
    x = np.zeros(model['size'])
    ti_map = {(t.bien_so, t.so_chuyen): i for i, t in enumerate(data['chuyen'])}
    ni_map = {n.ma_nhu_cau: i for i, n in enumerate(data['nhu_cau'])}
    total = defaultdict(float)
    served_points = set()
    for plan in selected:
        ti = ti_map[(plan.chuyen.bien_so, plan.chuyen.so_chuyen)]
        points = set(plan.diem_giao)
        served_points.update(points)
        for ng, allocation in plan.phan_bo_ngan.items():
            ni = ni_map[allocation['ma_nhu_cau']]
            x[model['assignment_index'][(ti, ni, ng)]] = 1
            x[model['needtrip'][(ti, ni)]] = 1
            total[ni] += allocation['so_luong']
        for point in points:
            x[model['pointtrip'][(ti, point)]] = 1
        x[model['tripused'][ti]] = 1
        x[model['tripletrip'][ti]] = int(len(points) == 3)
        x[model['tripkm'][ti]] = max(lay_cu_ly(plan.chuyen.kho, p, data) for p in points)
        group_var = next(v for g, v in model['group_choices'][ti] if points <= g)
        x[group_var] = 1
    for point in served_points:
        x[model['pointvars'][point]] = 1
    for ni, variable in model['customer_served'].items():
        x[variable] = int(total[ni] > 0)
    days = [before + total[ni] / rate
            for ni, before, rate in model['store_info']]
    x[model['floor_var']] = min(days, default=0.)
    x[model['ceiling_var']] = max(days, default=0.)
    return x


def _nghiem_hop_le(x, model, lower=None, upper=None):
    if x is None or len(x) != model['size'] or not np.all(np.isfinite(x)):
        return False
    lower = model['varlo'] if lower is None else lower
    upper = model['varhi'] if upper is None else upper
    lhs = model['A'] @ x
    return (np.all(x >= lower - 1e-6) and np.all(x <= upper + 1e-6)
            and np.all(lhs >= model['lo'] - 1e-6) and np.all(lhs <= model['hi'] + 1e-6))


def _them_rang_buoc(model, coefficients, lower=-np.inf, upper=np.inf):
    row = csc_matrix(np.asarray(coefficients, dtype=float).reshape(1, -1))
    model['A'] = vstack([model['A'], row], format='csc')
    model['lo'] = np.r_[model['lo'], lower]
    model['hi'] = np.r_[model['hi'], upper]


def _nhu_cau_khong_co_chuyen(data, model=None):
    """Only exclude needs with no eligible compartment, not merely unselected needs."""
    if 'nhu_cau_khong_co_chuyen' not in data:
        model = _tao_mo_hinh(data) if model is None else model
        excluded = set()
        for need in data['nhu_cau']:
            if not need.ma_diem_den.upper().startswith('CH'):
                continue
            ids = model['quantities'][need.ma_nhu_cau]
            eligible = any(_khoa_cu_ly(data['chuyen'][model['assignments'][j][0]].kho, '')[0] != 'pvo'
                           or cap <= data['max_pvo'].get(need.mat_hang, 0)
                           for j, cap in ids.items())
            if not eligible:
                excluded.add(need.ma_nhu_cau)
        data['nhu_cau_khong_co_chuyen'] = excluded
    return data['nhu_cau_khong_co_chuyen']


def _ghi_nhu_cau_khong_co_chuyen(book, data):
    excluded = _nhu_cau_khong_co_chuyen(data)
    sheet = book.create_sheet('KHONG_CO_PHUONG_AN')
    sheet.append(['Điểm nhận', 'Mã hàng', 'Mặt hàng', 'Nhu cầu (lít)', 'Ngày trước giao', 'Lý do'])
    for n in data['nhu_cau']:
        if n.ma_nhu_cau in excluded:
            sheet.append([n.ma_diem_den, n.mat_hang, data['mat_hang'].get(n.mat_hang, n.mat_hang),
                          n.so_luong, data['so_ngay_ban_duoc'][n.ma_nhu_cau],
                          'Không có chuyến/ngăn phù hợp theo lịch kho, mặt hàng, xe và tồn kho.'])
    _style(sheet)
    for col, width in enumerate([20, 16, 24, 22, 22, 85], 1):
        sheet.column_dimensions[get_column_letter(col)].width = width
    sheet.freeze_panes = 'C2'


def _bo_sung_ngay_vao_mo_hinh(model, data):
    oldsize = model['size']
    store_info, dayrows, maxima = [], [], []
    excluded = _nhu_cau_khong_co_chuyen(data, model)
    for ni, need in enumerate(data['nhu_cau']):
        if (not need.ma_diem_den.upper().startswith('CH') or need.ma_nhu_cau in excluded
                or need.ma_nhu_cau in data.get('nhu_cau_phu_ids', ())):
            continue
        before = data['so_ngay_ban_duoc'][need.ma_nhu_cau]
        rate = data['luong_ban_moi_ngay'][(need.ma_diem_den.upper(), need.mat_hang)]
        coefficients = model['quantities'][need.ma_nhu_cau]
        # A subset-sum upper bound. It need not satisfy routes, so remains optimistic.
        limit = int(np.floor(need.so_luong + 1e-8))
        if limit <= 2_000_000:
            bits, mask = 1, (1 << (limit + 1)) - 1
            for quantity in coefficients.values():
                bits = (bits | (bits << int(quantity))) & mask
            maximum = bits.bit_length() - 1
        else:
            maximum = min(limit, sum(coefficients.values()))
        store_info.append((ni, before, rate))
        dayrows.append({j: q / rate for j, q in coefficients.items()})
        maxima.append(before + maximum / rate)
    model['size'] += 2
    model['floor_var'], model['ceiling_var'] = oldsize, oldsize + 1
    floor_lower = min((b for _, b, _ in store_info), default=0.)
    floor_upper = min(maxima, default=0.)
    ceiling_lower = max((b for _, b, _ in store_info), default=0.)
    ceiling_upper = max(maxima, default=0.)
    model['A'] = hstack([model['A'], csc_matrix((model['A'].shape[0], 2))], format='csc')
    model['varlo'] = np.r_[model['varlo'], floor_lower, ceiling_lower]
    model['varhi'] = np.r_[model['varhi'], floor_upper, ceiling_upper]
    model['integral'] = np.r_[model['integral'], 0, 0]
    model['customer'] = np.pad(model['customer'], (0, 2))
    model['tie'] = [(label, np.pad(vector, (0, 2)), maximize)
                    for label, vector, maximize in model['tie']]
    for (_, before, _), row in zip(store_info, dayrows):
        coefficients = np.zeros(model['size'])
        for j, value in row.items():
            coefficients[j] = value
        coefficients[oldsize] = -1
        _them_rang_buoc(model, coefficients, lower=-before)
        coefficients[oldsize] = 0
        coefficients[oldsize + 1] = -1
        _them_rang_buoc(model, coefficients, upper=-before)
    model['store_info'] = store_info
    model['floor_upper'] = floor_upper
    model['ceiling_lower'] = ceiling_lower
    model['assignment_index'] = {(ti, ni, ng): j for j, (ti, ni, ng, _) in model['assignments'].items()}
    return model


def _gioi_han_lit_tung_chuyen(data):
    """Dung dung tich xe; chi liet ke cuc bo khi rat it nhu cau duoc phep."""
    result = {}
    for trip in data['chuyen']:
        xe = data['xe'][trip.bien_so]
        eligible = [n for n in data['nhu_cau'] if kho_duoc_cap(trip.kho, n)
                    and duoc_giao_diem(trip.bien_so, n.ma_diem_den, trip.lai_xe, data)]
        upper = sum(xe.cac_ngan.values())
        if len(eligible) <= 8:
            options = _phuong_an_cuc_bo(trip, xe, eligible, data, bo_qua_khu_vuc=True)
            upper = max((p.tong_san_luong for p in options), default=0)
        result[(trip.bien_so, trip.so_chuyen)] = upper
    return result


def _gioi_han_lit_khi_du_khach(data, independent):
    """Can tren hop le neu tat ca nhu cau khach deu da duoc uu tien phuc vu."""
    upper = sum(independent.values())
    active_points = {n.ma_diem_den for n in data['nhu_cau']}
    by_point = defaultdict(list)
    for need in data['nhu_cau']:
        by_point[need.ma_diem_den].append(need)
    for point, needs in by_point.items():
        if point.upper().startswith('CH'):
            continue
        if any(point in g and (g & active_points) - {point} for g in data['nhom_ghep']):
            continue
        possible = []
        for trip in data['chuyen']:
            xe = data['xe'][trip.bien_so]
            options = _phuong_an_cuc_bo(trip, xe, needs, data, bo_qua_khu_vuc=True)
            dedicated = max((p.tong_san_luong for p in options), default=0)
            if dedicated:
                key = (trip.bien_so, trip.so_chuyen)
                possible.append(sum(independent.values()) - independent[key] + dedicated)
        if possible:
            upper = min(upper, max(possible))
    return upper


COT_KHOA = 15  # cot O tab CHI_TIET: danh dau x de khoa chuyen


def _doc_danh_dau_khoa(wb):
    """Tab CHI_TIET, cot 'Khóa': o nao co gia tri thi ca chuyen do bi khoa."""
    if 'CHI_TIET' not in wb.sheetnames:
        return set()
    sheet = wb['CHI_TIET']
    rows = list(sheet.iter_rows(min_row=4, values_only=True))
    if not rows:
        return set()
    header = [_khoa_cot(v) for v in rows[0]]
    col = next((i for i, v in enumerate(header) if v in {_khoa_cot('Khóa'), _khoa_cot('Khoa')}), None)
    if col is None:
        return set()
    locked, plate = set(), None
    for row in rows[1:]:
        row = list(row) + [None] * max(0, col + 1 - len(row))
        first = _chuoi(row[0])
        if first.upper().startswith('TỔNG CỘNG') or first.upper().startswith('TONG CONG'):
            break
        if first:
            plate = first
        if plate is None or row[2] is None or not _chuoi(row[2]):
            continue
        if _chuoi(row[col]):
            try:
                locked.add((plate, int(row[2])))
            except (TypeError, ValueError):
                raise DuLieuLoi(f'CHI_TIET: so chuyen khong hop le o dong danh dau khoa: {row[2]!r}')
    return locked


def _doc_ket_qua_khoi_tao(path, data):
    """Doc ket qua cu theo tung chuyen.

    Tra ve (chuyen_khoa, chuyen_goi_y):
      - chuyen_khoa: cac chuyen nguoi dung danh dau Khoa, giu nguyen tuyet doi;
        chuyen khoa khong con hop le voi du lieu moi -> bao loi, dung chay.
      - chuyen_goi_y: chuyen khoa + cac chuyen cu khac con hop le, dung de khoi tao.
    Chuyen cu khong hop le (khong khoa) chi bi bo qua, khong lam hong ca file.
    """
    if path is None or not Path(path).is_file():
        return [], []
    tripmap = {(t.bien_so, t.so_chuyen): t for t in data['chuyen']}
    needs = {(n.ma_diem_den, n.mat_hang): n for n in data['nhu_cau']}
    point_codes = sorted({n.ma_diem_den for n in data['nhu_cau']}, key=len, reverse=True)
    codes = {str(label): code for code, label in data['mat_hang'].items()}
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if 'PHAN_BO_NGAN' not in wb.sheetnames:
            raise ValueError('thieu tab PHAN_BO_NGAN')
        locked_keys = _doc_danh_dau_khoa(wb)
        allocated = defaultdict(dict)
        old_driver = {}
        errors = {}
        for row in wb['PHAN_BO_NGAN'].iter_rows(min_row=2, values_only=True):
            if not any(v is not None for v in row):
                continue
            plate, driver, number, depot, ng, label, liters, destination, kind = (list(row) + [None]*9)[:9]
            if _chuoi(kind) == 'Phụ' and not data.get('nhu_cau_phu_ids'):
                continue  # ngan nhu cau phu: coi nhu trong, lan sau lap lai
            try:
                key = (_chuoi(plate), int(number))
            except (TypeError, ValueError):
                continue
            if key in errors:
                continue
            old_driver[key] = _chuoi(driver)
            if key not in tripmap:
                errors[key] = 'khong con trong PTS'
                continue
            if _chuoi(depot) != tripmap[key].kho:
                errors[key] = f'kho da doi ({_chuoi(depot)} -> {tripmap[key].kho})'
                continue
            dest = _chuoi(destination)
            point = next((p for p in point_codes if dest == p or dest.startswith(p+' ')), None)
            if point is None:
                errors[key] = f'diem {dest} khong con trong nhu cau'
                continue
            code = codes.get(_chuoi(label))
            if code is None or (point, code) not in needs:
                errors[key] = f'{point} khong con nhu cau mat hang {_chuoi(label)}'
                continue
            need = needs[(point, code)]
            try:
                ng = int(ng)
                liters = int(round(float(liters)))
            except (TypeError, ValueError):
                errors[key] = 'ngan/so lit khong hop le'
                continue
            if ng in allocated[key]:
                errors[key] = f'trung ngan {ng}'
                continue
            allocated[key][ng] = {'ma_nhu_cau': need.ma_nhu_cau, 'ma_diem_den': point,
                                   'mat_hang': need.mat_hang, 'so_luong': liters}
    finally:
        wb.close()

    def build(key):
        trip, allocation = tripmap[key], allocated[key]
        points = tuple(sorted({a['ma_diem_den'] for a in allocation.values()},
                              key=lambda p: (lay_cu_ly(trip.kho, p, data), p)))
        return PhuongAn(trip, tuple(sorted({a['ma_nhu_cau'] for a in allocation.values()})),
                        points, allocation, sum(a['so_luong'] for a in allocation.values()),
                        lay_cu_ly(trip.kho, points[-1], data))

    # Chuyen 2 bi khoa thi chuyen 1 cung xe phai giu nguyen (rang buoc cu ly chuyen 1/2).
    for plate, number in sorted(locked_keys):
        first = (plate, 1)
        if number == 2 and first not in locked_keys and first in allocated:
            locked_keys.add(first)
            print(f'Khoa them chuyen 1 xe {plate} vi chuyen 2 da khoa.', flush=True)
    # Chuyen 1 khoa co diem duoi 60 km chi hop le khi xe chay 2 chuyen: khoa them chuyen 2 cua ket qua cu.
    for plate, number in sorted(locked_keys):
        second = (plate, 2)
        if number != 1 or second in locked_keys or second not in allocated or (plate, 1) not in allocated:
            continue
        try:
            near = any(lay_cu_ly(tripmap[(plate, 1)].kho, a['ma_diem_den'], data) < GIOI_HAN_GAN_XE_1_CHUYEN
                       for a in allocated[(plate, 1)].values())
        except DuLieuLoi:
            near = False
        if near:
            locked_keys.add(second)
            print(f'Khoa them chuyen 2 xe {plate} vi chuyen 1 da khoa co diem duoi '
                  f'{GIOI_HAN_GAN_XE_1_CHUYEN:g} km (xe phai chay 2 chuyen).', flush=True)
    missing = sorted(k for k in locked_keys if k not in allocated and k not in errors)
    problems = [f'{k[0]} chuyen {k[1]}: {errors[k]}' for k in sorted(locked_keys) if k in errors]
    problems += [f'{k[0]} chuyen {k[1]}: khong co trong tab PHAN_BO_NGAN' for k in missing]
    locked = []
    valid_keys = [k for k in sorted(locked_keys, key=lambda k: (k[1], k[0])) if k not in errors and k not in missing]
    group = [build(k) for k in valid_keys]
    try:
        # Kiem tra ca nhom chuyen khoa cung luc (chuyen 1 va 2 cung xe phu thuoc nhau).
        kiem_tra_ket_qua(group, data)
        locked = group
    except DuLieuLoi:
        # Nhom sai: kiem tra lan luot de chi ra chuyen loi.
        for key, plan in zip(valid_keys, group):
            pair = [q for q in group if q.chuyen.bien_so == key[0] and q is not plan]
            try:
                kiem_tra_ket_qua(locked + [q for q in pair if q not in locked] + [plan], data)
            except DuLieuLoi as error:
                problems.append(f'{key[0]} chuyen {key[1]}: {error}')
                continue
            locked.append(plan)
    for key in valid_keys:
        if old_driver.get(key) and old_driver[key] != tripmap[key].lai_xe:
            print(f'Luu y: chuyen khoa {key[0]}/{key[1]} doi lai xe '
                  f'{old_driver[key]} -> {tripmap[key].lai_xe}.', flush=True)
    if problems:
        raise DuLieuLoi('Chuyen da khoa khong con hop le voi du lieu moi:\n  - '
                        + '\n  - '.join(problems)
                        + '\nBo danh dau Khoa cac chuyen nay hoac sua du lieu roi chay lai.')
    # Validate the complete seed first: trip 1 and trip 2 may depend on each other.
    complete_seed = [build(k) for k in allocated if k not in errors]
    try:
        kiem_tra_ket_qua(complete_seed, data)
        return locked, complete_seed
    except (DuLieuLoi, KeyError, ValueError):
        pass
    seed = list(locked)
    skipped = sum(1 for k in allocated if k not in locked_keys and k in errors)
    for key in sorted(allocated, key=lambda k: (k[1], k[0])):
        if key in locked_keys or key in errors:
            continue
        try:
            plan = build(key)
            kiem_tra_ket_qua(seed + [plan], data)
        except (DuLieuLoi, KeyError, ValueError):
            skipped += 1
            continue
        seed.append(plan)
    if skipped:
        print(f'Ket qua cu: bo qua {skipped} chuyen khong con hop le.', flush=True)
    return locked, seed


def _kiem_tra_chuyen_khoa(selected, data):
    """Chuyen khoa phai co mat va giu nguyen tung ngan."""
    locked = data.get('phuong_an_khoa')
    if not locked:
        return
    current = {(p.chuyen.bien_so, p.chuyen.so_chuyen): p for p in selected}
    for key, plan in locked.items():
        now = current.get(key)
        if now is None:
            raise DuLieuLoi(f'Chuyen khoa {key} bi bo')
        a = {int(ng): (d['ma_nhu_cau'], int(round(d['so_luong']))) for ng, d in plan.phan_bo_ngan.items()}
        b = {int(ng): (d['ma_nhu_cau'], int(round(d['so_luong']))) for ng, d in now.phan_bo_ngan.items()}
        if a != b:
            raise DuLieuLoi(f'Chuyen khoa {key} bi thay doi')


def _ap_khoa_vao_mo_hinh(model, data):
    """Co dinh bien phan bo ngan cua chuyen khoa: dung ngan cu = 1, con lai = 0."""
    locked = data.get('phuong_an_khoa')
    if not locked:
        return
    ti_map = {(t.bien_so, t.so_chuyen): i for i, t in enumerate(data['chuyen'])}
    ni_map = {n.ma_nhu_cau: i for i, n in enumerate(data['nhu_cau'])}
    wanted = {}
    for key, plan in locked.items():
        ti = ti_map[key]
        for ng, d in plan.phan_bo_ngan.items():
            j = model['assignment_index'].get((ti, ni_map[d['ma_nhu_cau']], int(ng)))
            if j is None:
                raise DuLieuLoi(f'Chuyen khoa {key} ngan {ng}: khong con la lua chon hop le trong mo hinh')
            wanted[j] = ti
    locked_ti = {ti_map[key] for key in locked}
    for j, (ti, ni, ng, cap) in model['assignments'].items():
        if ti in locked_ti:
            if j in wanted:
                model['varlo'][j] = 1
            else:
                model['varhi'][j] = 0


def _goi_bo_giai(model, objective, maximize, seconds, seed=None, bounds=None, partial=None):
    """HiGHS co khoi tao khi runtime ho tro; SciPy milp la duong du phong."""
    lower, upper = bounds or (model['varlo'], model['varhi'])
    cost = -objective if maximize else objective
    if _highs_core is not None:
        try:
            cache = model.get('_solver_cache')
            signature = (model['A'], model['lo'], model['hi'], model['integral'])
            reuse = cache is not None and all(a is b for a, b in zip(cache[0], signature))
            h = cache[1] if reuse else _highs_core._Highs()
            h.setOptionValue('output_flag', False)
            h.setOptionValue('time_limit', float(seconds))
            h.setOptionValue('mip_rel_gap', 0.0)
            if reuse:
                indices = np.arange(model['size'], dtype=np.int32)
                updates = (h.changeColsCost(model['size'], indices, cost),
                           h.changeColsBounds(model['size'], indices, lower, upper))
                if any(status != _highs_core.HighsStatus.kOk for status in updates):
                    raise ValueError('HiGHS khong cap nhat mo hinh')
            else:
                lp = _highs_core.HighsLp()
                A = model['A'].tocsc()
                lp.num_col_, lp.num_row_ = model['size'], A.shape[0]
                lp.col_cost_, lp.col_lower_, lp.col_upper_ = cost, lower, upper
                lp.row_lower_, lp.row_upper_ = model['lo'], model['hi']
                lp.integrality_ = [_highs_core.HighsVarType.kInteger if v else _highs_core.HighsVarType.kContinuous
                                   for v in model['integral']]
                lp.a_matrix_.format_ = _highs_core.MatrixFormat.kColwise
                lp.a_matrix_.num_col_, lp.a_matrix_.num_row_ = model['size'], A.shape[0]
                lp.a_matrix_.start_ = A.indptr.astype(np.int32)
                lp.a_matrix_.index_ = A.indices.astype(np.int32)
                lp.a_matrix_.value_ = A.data
                if h.passModel(lp) != _highs_core.HighsStatus.kOk:
                    raise ValueError('HiGHS khong nhan mo hinh')
                model['_solver_cache'] = (signature, h)
            if partial is not None:
                indices, values = partial
                h.setSolution(len(indices), np.asarray(indices, dtype=np.int32), np.asarray(values, dtype=float))
            elif seed is not None:
                h.setSolution(len(seed), np.arange(len(seed), dtype=np.int32), seed)
            h.run()
            info, solution = h.getInfo(), h.getSolution()
            status = h.getModelStatus()
            return {'x': np.asarray(solution.col_value) if solution.value_valid else None,
                    'optimal': status == _highs_core.HighsModelStatus.kOptimal,
                    'status': str(status), 'gap': float(info.mip_gap), 'bound': float(info.mip_dual_bound)}
        except (AttributeError, TypeError, ValueError, RuntimeError) as error:
            model.pop('_solver_cache', None)
            print(f'Bo giai khoi tao khong san sang; dung scipy.milp ({type(error).__name__}).', flush=True)
    result = milp(cost, integrality=model['integral'], bounds=Bounds(lower, upper),
                  constraints=LinearConstraint(model['A'], model['lo'], model['hi']),
                  options={'time_limit': max(.01, seconds), 'mip_rel_gap': 0.0})
    return {'x': result.x, 'optimal': result.status == 0, 'status': str(result.message),
            'gap': float(getattr(result, 'mip_gap', np.inf)),
            'bound': float(getattr(result, 'mip_dual_bound', np.nan))}


def _sua_to_hop_sat_nhu_cau(model, data, old, current, objective, deadline):
    """Tim cach chia cho 1-2 chuyen khi muc ngay moi can gan sat nhu cau.

    Chi la buoc tim nghiem khoi tao; moi ket qua van phai qua tat ca rang buoc.
    Khong khoa nhung thu nghiem nay vao bai toan toi uu chung.
    """
    day_floor = model['varlo'][model['floor_var']]
    bad = set()
    critical = []
    for ni, before, rate in model['store_info']:
        need = data['nhu_cau'][ni]
        old_qty = sum(q*old[j] for j,q in model['quantities'][need.ma_nhu_cau].items())
        minimum = max(0, int(np.ceil((day_floor-before)*rate-1e-5)))
        if old_qty + 1e-6 < minimum:
            bad.add(need.ma_diem_den)
            if need.so_luong-minimum < min((q for q in model['quantities'][need.ma_nhu_cau].values()), default=np.inf):
                critical.append((ni, minimum))
    if not critical:
        return []
    near = set(bad)
    for group in data['nhom_ghep']:
        if group & bad:
            near.update(group)
    results = []
    for ni, minimum in critical[:2]:
        need = data['nhu_cau'][ni]
        choices = []
        for ti, trip in enumerate(data['chuyen']):
            if not kho_duoc_cap(trip.kho, need) or not duoc_giao_diem(trip.bien_so, need.ma_diem_den, trip.lai_xe, data):
                continue
            if trip.so_chuyen == 2 and lay_cu_ly(trip.kho,need.ma_diem_den,data)>=GIOI_HAN_CHUYEN_2:
                continue
            options = tim_to_hop_ngan(data['xe'][trip.bien_so],need)
            choices.append((ti, options))
        trials = []
        for ti, options in choices:
            trials.extend([(ti,ngs)] for ngs,q in options if q>=minimum)
        for i,(ti,options) in enumerate(choices):
            for tj, other in choices[i+1:]:
                by_quantity = {q:ngs for ngs,q in other}
                quantities = sorted(by_quantity)
                for ngs,q in options:
                    left = bisect_left(quantities, minimum-q)
                    right = bisect_right(quantities, need.so_luong-q)
                    for other_q in quantities[left:right]:
                        trials.append([(ti,ngs),(tj,by_quantity[other_q])])
                    if len(trials)>=24:
                        break
        seen = set()
        for trial in trials:
            if deadline-time.monotonic()<.2:
                return results
            signature = tuple((ti,tuple(sorted(ngs))) for ti,ngs in trial)
            if signature in seen:
                continue
            seen.add(signature)
            plates = {data['chuyen'][ti].bien_so for ti,_ in trial}
            unlocked = {ti for j,(ti,nj,ng,q) in model['assignments'].items()
                        if old[j]>.5 and data['nhu_cau'][nj].ma_diem_den in near}
            unlocked.update(ti for ti,t in enumerate(data['chuyen']) if t.bien_so in plates)
            lower, upper = model['varlo'].copy(), model['varhi'].copy()
            fixed = [j for j,(ti,nj,ng,q) in model['assignments'].items() if ti not in unlocked]
            lower[fixed] = old[fixed];upper[fixed] = old[fixed]
            wanted = {(ti,ng) for ti,ngs in trial for ng in ngs}
            for j,(ti,nj,ng,q) in model['assignments'].items():
                if nj == ni:
                    lower[j] = upper[j] = int((ti,ng) in wanted)
            answer = _goi_bo_giai(model,objective,True,min(18.,deadline-time.monotonic()),
                                   bounds=(lower,upper),partial=(fixed,old[fixed]))
            if answer['x'] is not None:
                results.append(answer['x'])
                # A global bound is tested by the caller; return promptly on improvement.
                if objective @ answer['x'] >= objective @ old - 1e-7:
                    return results
            if len(seen)>=6:
                break
    return results


# 10 tieu chi theo thu tu goc. Chi so (0..9) dung cho cham diem, khong doi theo nguoi dung.
TIEU_CHI = [
    # (ma, ten hien thi, ten log, trong so thoi gian)
    ('KHACH', 'Nhu cầu khách–mặt hàng được phục vụ', 'Uu tien khach', 5),
    ('LAI_XE', 'Điểm giao đúng lái xe ưu tiên', 'Uu tien lai xe', 30),
    ('TONG_LIT', 'Tổng lượng giao', 'Tang tong lit giao', 70),
    ('KHU_VUC', 'Điểm giao đúng khu vực ưu tiên', 'Tang so diem giao dung khu vuc', 4),
    ('NGAY_THAP', 'Ngày thấp nhất — nhóm có chuyến phù hợp', 'Nang ngay sau giao thap nhat', 8),
    ('NGAY_CAO', 'Ngày cao nhất — nhóm có chuyến phù hợp', 'Ha ngay sau giao cao nhat', 7),
    ('SO_DIEM', 'Điểm nhận khác nhau', 'Tang so diem nhan', 3),
    ('CU_LY', 'Tổng cự ly quy ước', 'Giam cu ly', 2),
    ('SO_LAN_GIAO', 'Tổng số lần giao tại điểm nhận', 'Giam so lan giao hang', 1),
    ('GHEP_3', 'Số chuyến ghép 3 điểm', 'Giam so chuyen ghep 3 diem', 3),
    ('LIT_CHINH', 'Lượng giao nhu cầu chính', 'Tang lit nhu cau chinh, giu tong lit', 100),
]
MA_TIEU_CHI = {code: i for i, (code, *_rest) in enumerate(TIEU_CHI)}
I_KHACH, I_LAI_XE, I_TONG_LIT, I_KHU_VUC, I_NGAY_THAP, I_NGAY_CAO = range(6)
I_GHEP_3 = 9
I_LIT_CHINH = 10
THU_TU_MAC_DINH = [2, I_LIT_CHINH, 0, 1, 3, 4, 5, 6, I_GHEP_3, 7, 8]


def _thu_tu_uu_tien(data_or_model):
    """Danh sach chi so goc cua cac tieu chi dang bat, theo thu tu nguoi dung chon."""
    order = list(data_or_model.get('thu_tu_uu_tien') or THU_TU_MAC_DINH)
    # Luong chinh la buoc noi bo cua tong lit, luon di ngay sau tong lit.
    order = [k for k in order if k != I_LIT_CHINH]
    if I_TONG_LIT in order:
        order.insert(order.index(I_TONG_LIT) + 1, I_LIT_CHINH)
    if I_GHEP_3 not in order:
        pos = next((i for i, k in enumerate(order) if k in (7, 8)), len(order))
        order.insert(pos, I_GHEP_3)
    return order


SO_TIEU_CHI_CHON = 4  # 4 tieu chi tren menu; luong chinh nam trong tong lit


def _doc_phim():
    """Cho den khi bam phim; tra ve 'up', 'down', 'enter', 'esc' hoac 'other'."""
    if os.name == 'nt':
        import msvcrt
        ch = msvcrt.getwch()
        if ch in ('\x00', '\xe0'):
            return {'H': 'up', 'P': 'down'}.get(msvcrt.getwch(), 'other')
        return {'\r': 'enter', '\n': 'enter', '\x1b': 'esc'}.get(ch, 'other')
    import select, termios, tty
    fd = sys.stdin.fileno()
    old = termios.tcgetattr(fd)
    try:
        tty.setcbreak(fd)
        ch = os.read(fd, 1)
        if ch == b'\x1b':
            if select.select([sys.stdin], [], [], 0.05)[0]:
                seq = os.read(fd, 2)
                return {b'[A': 'up', b'[B': 'down', b'OA': 'up', b'OB': 'down'}.get(seq, 'other')
            return 'esc'
        return {b'\r': 'enter', b'\n': 'enter'}.get(ch, 'other')
    finally:
        termios.tcsetattr(fd, termios.TCSADRAIN, old)


def _bat_ve_tai_cho():
    """Bat che do ma ANSI de ve lai menu tai cho (khong xoa man hinh). Tra ve True neu dung duoc."""
    if os.name != 'nt':
        return True
    try:
        import ctypes
        kernel32 = ctypes.windll.kernel32
        handle = kernel32.GetStdHandle(-11)  # STD_OUTPUT_HANDLE
        mode = ctypes.c_uint32()
        if not kernel32.GetConsoleMode(handle, ctypes.byref(mode)):
            return False
        return bool(kernel32.SetConsoleMode(handle, mode.value | 0x0004))  # VIRTUAL_TERMINAL_PROCESSING
    except Exception:
        return False


def _chon_thu_tu_uu_tien():
    """Menu tren cmd: chon thu tu 4 tieu chi dau bang mui ten LEN/XUONG va ENTER.

    Con tro mac dinh o nut CHAY: bam ENTER la chay ngay theo thu tu mac dinh.
    Khong co ban phim tuong tac (chay tu dong, chuyen huong) -> thu tu mac dinh.
    """
    default = [k for k in THU_TU_MAC_DINH if k != I_LIT_CHINH]
    if not (sys.stdin and sys.stdin.isatty() and sys.stdout.isatty()):
        return _thu_tu_uu_tien({'thu_tu_uu_tien': default})
    names = {0: 'Khach hang', 1: 'Lai xe quen cua hang', 2: 'Tong lit giao', 3: 'Khu vuc uu tien'}
    items = default[:SO_TIEU_CHI_CHON]
    run = SO_TIEU_CHI_CHON          # vi tri nut CHAY
    cursor, held = run, False
    in_place = _bat_ve_tai_cho()
    drawn = 0  # so dong menu da in (de quay con tro len ghi de)

    def draw(hint=None):
        nonlocal drawn
        lines = ['', '  THU TU UU TIEN XEP XE', '']
        for pos, k in enumerate(items):
            text = f'{pos+1}. {names[k]}'
            if cursor == pos:
                lines.append(f'  > [{text}]' if held else f'  >  {text}')
            else:
                lines.append(f'     {text}')
        lines += ['', '  >  CHAY' if cursor == run else '     CHAY', '']
        if hint is None:
            if cursor == run:
                hint = '  Enter = chay      Len = doi thu tu'
            elif held:
                hint = '  Len/Xuong = doi cho      Enter = xong'
            else:
                hint = '  Enter = chon de doi cho      Xuong cuoi = CHAY'
        lines.append(hint)
        out = []
        if drawn and in_place:
            out.append(f'\033[{drawn}F')  # ve dau dong cua dong menu dau tien
        for text in lines:
            out.append(('\033[2K' if in_place else '') + text + '\n')
        sys.stdout.write(''.join(out))
        sys.stdout.flush()
        drawn = len(lines)

    while True:
        draw()
        key = _doc_phim()
        if key == 'up':
            if held:
                if cursor > 0:
                    items[cursor-1], items[cursor] = items[cursor], items[cursor-1]
                    cursor -= 1
            elif cursor > 0:
                cursor -= 1
        elif key == 'down':
            if held:
                if cursor < SO_TIEU_CHI_CHON - 1:
                    items[cursor+1], items[cursor] = items[cursor], items[cursor+1]
                    cursor += 1
            elif cursor < run:
                cursor += 1
        elif key == 'enter':
            if cursor == run:
                break
            held = not held
        elif key == 'esc':
            held = False
    draw('  Da chon. Dang chay...')
    return _thu_tu_uu_tien({'thu_tu_uu_tien': items + default[SO_TIEU_CHI_CHON:]})


def _cac_muc_uu_tien_goc(model):
    """10 muc tieu theo thu tu goc (chi so co dinh)."""
    if '_objectives_goc' in model:
        return model['_objectives_goc']
    floor = np.zeros(model['size']); floor[model['floor_var']] = 1
    ceiling = np.zeros(model['size']); ceiling[model['ceiling_var']] = 1
    by_name = {name: (vector, maximize) for name, vector, maximize in model['tie']}
    model['_objectives_goc'] = [
        (model['customer'], True), by_name['driver_priority'], by_name['liters'],
        by_name['region_points'], (floor, True), (ceiling, False),
        by_name['points'], by_name['km'], by_name['stops'], by_name['triples'], by_name['main_liters']]
    return model['_objectives_goc']


def _cac_muc_uu_tien(model):
    """Mot thu tu duy nhat de cham diem, khoa muc dat duoc va so sanh nghiem."""
    if '_priority_objectives' in model:
        return model['_priority_objectives']
    goc = _cac_muc_uu_tien_goc(model)
    model['_priority_objectives'] = [goc[i] for i in _thu_tu_uu_tien(model)]
    return model['_priority_objectives']


def _diem_uu_tien(model, x):
    # Bo sai so so hoc rat nho cua bien ngay; khong dung tong diem co trong so.
    order = _thu_tu_uu_tien(model)
    return tuple(round(float(v @ x) * (1 if maximize else -1), 7 if order[i] in (I_NGAY_THAP, I_NGAY_CAO) else 5)
                 for i, (v, maximize) in enumerate(_cac_muc_uu_tien(model)))


def _chuan_hoa_nghiem(raw, model, data, lower=None, upper=None):
    """Moi nghiem, ke ca nghiem cuc bo, deu qua cung mot cong kiem tra."""
    if raw is None:
        return None
    try:
        x = np.asarray(raw).copy()
        x[model['integral'] == 1] = np.rint(x[model['integral'] == 1])
        if not _nghiem_hop_le(x, model, lower, upper):
            return None
        x = _ma_hoa_ket_qua(model['extract'](x), model, data)
        return x if _nghiem_hop_le(x, model, lower, upper) else None
    except (DuLieuLoi, ValueError, KeyError, StopIteration):
        return None


def _khoa_muc_da_dat(model, x, count=None):
    order = _thu_tu_uu_tien(model)
    for i, (objective, maximize) in enumerate(_cac_muc_uu_tien(model)[:count]):
        value = float(objective @ x)
        if order[i] == I_NGAY_THAP:
            model['varlo'][model['floor_var']] = max(model['varlo'][model['floor_var']], value-1e-8)
        elif order[i] == I_NGAY_CAO:
            model['varhi'][model['ceiling_var']] = min(model['varhi'][model['ceiling_var']], value+1e-8)
        elif maximize:
            _them_rang_buoc(model, objective, lower=value-1e-7)
        else:
            _them_rang_buoc(model, objective, upper=value+1e-7)


def _cai_thien_nhom_xe(model, data, incumbent, deadline, rounds=60, phase=4, preserve_later=False, on_improvement=None, pos=None):
    """Doi nhom xe theo muc tieu; chi khoa cac uu tien dung truoc muc dang xet.

    Chi khoa o ban sao cuc bo. Rang buoc nghiep vu va tong nhu cau khong doi.
    Toi uu cuc bo khong duoc coi la chung minh toi uu ca doi xe.
    """
    if time.monotonic() >= deadline:
        return incumbent
    local = dict(model)
    local.pop('_solver_cache', None)
    local['varlo'], local['varhi'] = model['varlo'].copy(), model['varhi'].copy()
    # phase: loai tieu chi theo so thu tu goc (1..10); pos: vi tri tieu chi trong thu tu dang dung.
    if pos is None:
        pos = _thu_tu_uu_tien(local).index(phase-1)
    _khoa_muc_da_dat(local, incumbent, None if preserve_later else pos)
    objective, maximize = _cac_muc_uu_tien(local)[pos]
    rng = random.Random(17 if preserve_later else 17 + phase)
    best = incumbent
    working = incumbent
    pool = [incumbent]
    stalled = 0
    matches = {(ti, n.ma_diem_den): bool(data['xe'][t.bien_so].khu_vuc_uu_tien)
               and khop_khu_vuc(t.bien_so, n.ma_diem_den, data)
               for ti, t in enumerate(data['chuyen']) for n in data['nhu_cau']}
    for iteration in range(rounds):
        seconds = min(5., deadline-time.monotonic())
        if seconds < .1:
            break
        trip_points, need_trips = defaultdict(set), defaultdict(set)
        for j, (ti, ni, ng, cap) in local['assignments'].items():
            if working[j] > .5:
                trip_points[ti].add(data['nhu_cau'][ni].ma_diem_den)
                need_trips[ni].add(ti)
        days = [(before + sum(q*working[j] for j, q in local['quantities'][data['nhu_cau'][ni].ma_nhu_cau].items())/rate, ni)
                for ni, before, rate in local['store_info']]
        critical = {ni for _, ni in sorted(days, reverse=(phase != 5))[:1 if preserve_later else min(1+stalled//3, 4)]}
        near = {data['nhu_cau'][ni].ma_diem_den for ni in critical}
        unlocked = set().union(*(need_trips[ni] for ni in critical))
        if phase == 2:
            # Driver priority: mo chuyen co diem uu tien nhung lai xe sai
            prio_trips = []
            for ti, pts in trip_points.items():
                trip = data['chuyen'][ti]
                for pt in pts:
                    drivers = _UU_TIEN_THEO_CH.get(pt.upper())
                    if drivers and not khop_lai_xe_uu_tien(trip.lai_xe, pt):
                        prio_trips.append(ti)
                        break
            if prio_trips:
                rng.shuffle(prio_trips)
                unlocked = set(prio_trips[:2+stalled//3])
                near = set().union(*(trip_points[t] for t in unlocked))
            else:
                candidates = list(trip_points); rng.shuffle(candidates)
                unlocked = set(candidates[:3+stalled//4])
                near = set().union(*(trip_points[t] for t in unlocked))
        elif phase == 3:
            # Load balancing for liters
            loads = defaultdict(float)
            for j, (ti, ni, ng, cap) in local['assignments'].items():
                if working[j] > .5:
                    loads[ti] += cap
            ranked = sorted(local['tripused'], key=lambda ti: (
                loads[ti] / sum(data['xe'][data['chuyen'][ti].bien_so].cac_ngan.values()), ti))
            count = min(len(ranked), 2 + stalled//3)
            unlocked = set(ranked[:count])
            near = set().union(*(trip_points[ti] for ti in unlocked))
            if iteration % 3 == 2:
                rng.shuffle(ranked)
                unlocked.update(ranked[:2])
        elif phase == 4:
            # Dem so diem giao sai khu vuc cho moi chuyen (thay vi dem lit)
            losses = {}
            for j, (ti, ni, ng, cap) in local['assignments'].items():
                if working[j] > .5 and data['xe'][data['chuyen'][ti].bien_so].khu_vuc_uu_tien and not matches[(ti,data['nhu_cau'][ni].ma_diem_den)]:
                    point = data['nhu_cau'][ni].ma_diem_den
                    if ti not in losses:
                        losses[ti] = set()
                    losses[ti].add(point)
            losses_count = {ti: len(pts) for ti, pts in losses.items()}
            ranked = sorted(losses_count, key=lambda t: (-losses_count[t], t))
            if ranked:
                target = ranked[iteration % len(ranked)]
                unlocked = {target}
                near = {n.ma_diem_den for n in data['nhu_cau'] if matches[(target,n.ma_diem_den)]}
        elif phase == 7:
            served = set().union(*trip_points.values()) if trip_points else set()
            missing = sorted(set(local['pointvars'])-served)
            if missing:
                point = missing[iteration % len(missing)]
                near = {point}
                candidates = sorted({ti for ti, ni, ng, cap in local['assignments'].values() if data['nhu_cau'][ni].ma_diem_den == point})
                rng.shuffle(candidates)
                unlocked = set(candidates[:2+stalled//4])
        elif phase >= 8:
            candidates = list(trip_points); rng.shuffle(candidates)
            unlocked = set(candidates[:3+stalled//4])
            near = set().union(*(trip_points[t] for t in unlocked))
        anchors = set(near)
        for group in data['nhom_ghep']:
            if group & anchors:
                near.update(group)
        donors = [ti for ti, pts in trip_points.items() if pts & near and ti not in unlocked]
        rng.shuffle(donors)
        unlocked.update(donors[:2 + iteration % 3 + (0 if preserve_later else min(stalled//4, 3))])
        # Co the mo ca chuyen chua chay, khong chi nhung xe da duoc xep.
        others = [ti for ti in local['tripused'] if ti not in unlocked]
        rng.shuffle(others)
        unlocked.update(others[:iteration % 3])
        plates = {data['chuyen'][ti].bien_so for ti in unlocked}
        unlocked.update(ti for ti, trip in enumerate(data['chuyen']) if trip.bien_so in plates)
        if not unlocked:
            break
        lower, upper = local['varlo'].copy(), local['varhi'].copy()
        fixed = [j for j, (ti, ni, ng, cap) in local['assignments'].items() if ti not in unlocked]
        lower[fixed] = working[fixed]; upper[fixed] = working[fixed]
        answer = _goi_bo_giai(local, objective, maximize, min(seconds, max(.01,deadline-time.monotonic())), working, (lower, upper))
        candidate = _chuan_hoa_nghiem(answer['x'], local, data, lower, upper)
        if candidate is not None and _diem_uu_tien(local, candidate) > _diem_uu_tien(local, best):
            best = candidate
            _khoa_muc_da_dat(local, best, pos+1)
            if on_improvement is not None:
                on_improvement(best)
            stalled = 0
        else:
            stalled += 1
        if candidate is not None:
            pool.append(candidate)
        pool = [x for x in [best, *pool[-4:]] if _nghiem_hop_le(x,local)]
        working = pool[iteration % len(pool)] if stalled >= 3 and not preserve_later else best
        print(f'  Doi nhom xe {iteration+1}/{rounds}, buoc {pos+1}: '
              f'{float(objective@best):,.6g}', flush=True)
    return best


def _goi_cp_sat(model, data, objective, maximize, seconds, seed):
    """CP-SAT cho cac buoc sau khi da khoa muc ngay; None neu khong san sang.

    Khong lam tron cu ly hay rang buoc: chi doi sang met neu bieu dien chinh xac.
    Moi nghiem van duoc kiem tra lai bang mo hinh goc.
    """
    started = time.monotonic()
    try:
        bundled = str(ROOT / 'solver_lib')
        if (ROOT / 'solver_lib').is_dir() and bundled not in sys.path:
            sys.path.insert(0, bundled)
        from ortools.sat.python import cp_model
    except (ImportError, OSError):
        return None
    kmvars = set(model['tripkm'].values())
    dayvars = {model['floor_var'], model['ceiling_var']}
    if any(objective[j] for j in dayvars):
        return None  # Day objectives need the continuous MILP model.
    sat = cp_model.CpModel()
    scales = np.ones(model['size']); scales[list(kmvars)] = 1000
    variables = []
    for j in range(model['size']):
        if j in dayvars:
            variables.append(sat.new_int_var(0, 0, f'unused_day{j}'))
        else:
            variables.append(sat.new_int_var(math.ceil(model['varlo'][j]*scales[j]-1e-7),
                                            math.floor(model['varhi'][j]*scales[j]+1e-7), f'x{j}'))
    A = model['A'].tocsr()
    for i in range(A.shape[0]):
        ids = A.indices[A.indptr[i]:A.indptr[i+1]]
        if any(int(j) in dayvars for j in ids):
            continue
        multiplier = 1000 if any(int(j) in kmvars for j in ids) else 1
        coefficients = A.data[A.indptr[i]:A.indptr[i+1]] / scales[ids] * multiplier
        if np.any(np.abs(coefficients-np.rint(coefficients)) > 1e-7):
            return None
        expression = sum(int(round(c))*variables[int(j)] for j,c in zip(ids,coefficients))
        if np.isfinite(model['lo'][i]): sat.add(expression >= math.ceil(model['lo'][i]*multiplier-1e-7))
        if np.isfinite(model['hi'][i]): sat.add(expression <= math.floor(model['hi'][i]*multiplier+1e-7))
    for ni, before, rate in model['store_info']:
        quantity = sum(int(q)*variables[j] for j,q in model['quantities'][data['nhu_cau'][ni].ma_nhu_cau].items())
        sat.add(quantity >= max(0, math.ceil((model['varlo'][model['floor_var']]-before)*rate-1e-6)))
        sat.add(quantity <= math.floor((model['varhi'][model['ceiling_var']]-before)*rate+1e-6))
    multiplier = 1000 if any(objective[j] for j in kmvars) else 1
    coefficients = objective / scales * multiplier
    if np.any(np.abs(coefficients-np.rint(coefficients)) > 1e-7): return None
    expression = sum(int(round(c))*variables[j] for j,c in enumerate(coefficients) if c)
    if maximize: sat.maximize(expression)
    else: sat.minimize(expression)
    for j,var in enumerate(variables):
        if j not in dayvars: sat.add_hint(var, int(round(seed[j]*scales[j])))
    remaining = seconds-(time.monotonic()-started)
    if remaining < .1: return {'x': None, 'optimal': False, 'gap': None}
    solver = cp_model.CpSolver()
    solver.parameters.max_time_in_seconds = remaining
    solver.parameters.num_search_workers = 8
    solver.parameters.random_seed = 17
    status = solver.solve(sat)
    raw = None
    if status in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        raw = np.array([solver.value(v) for v in variables], dtype=float) / scales
        raw[model['floor_var']] = model['varlo'][model['floor_var']]
        raw[model['ceiling_var']] = model['varhi'][model['ceiling_var']]
    return {'x': raw, 'optimal': status == cp_model.OPTIMAL, 'gap': None}


def _bo_sung_ngan_trong(selected, data, deadline, on_change=None):
    """Them nguyen ngan, kiem tra tat ca quy tac; khong khoa muc ngay/uu tien mem."""
    chosen = list(selected)
    remaining = {n.ma_nhu_cau:n.so_luong for n in data['nhu_cau']}
    for plan in chosen:
        for a in plan.phan_bo_ngan.values():
            remaining[a['ma_nhu_cau']] -= a['so_luong']
    trips = sorted(data['chuyen'], key=lambda t:(t.so_chuyen,t.bien_so))
    for trip in trips:
        index = next((i for i,p in enumerate(chosen) if p.chuyen == trip), None)
        old = chosen[index] if index is not None else None
        allocations = dict(old.phan_bo_ngan) if old else {}
        vehicle = data['xe'][trip.bien_so]
        for ng, cap in sorted(vehicle.cac_ngan.items(), key=lambda item:-item[1]):
            if time.monotonic() >= deadline:
                return chosen
            if ng in allocations:
                continue
            current_points = {a['ma_diem_den'] for a in allocations.values()}
            candidates = sorted(data['nhu_cau'], key=lambda n:(
                n.ma_diem_den not in current_points,-remaining[n.ma_nhu_cau],n.ma_nhu_cau))
            for need in candidates:
                if time.monotonic() >= deadline:
                    return chosen
                if remaining[need.ma_nhu_cau]+1e-6 < cap or not kho_duoc_cap(trip.kho,need):
                    continue
                if not duoc_giao_diem(trip.bien_so,need.ma_diem_den,trip.lai_xe, data):
                    continue
                points = current_points | {need.ma_diem_den}
                if len(points)>MAX_DIEM_MOI_CHUYEN or not duoc_ghep_nhom(points,data):
                    continue
                if len(points) > 1 and _c1_cam_ghep(trip, points, data):
                    continue
                new_allocations = dict(allocations)
                new_allocations[ng] = dict(ma_nhu_cau=need.ma_nhu_cau,ma_diem_den=need.ma_diem_den,
                                           mat_hang=need.mat_hang,so_luong=cap)
                points = tuple(sorted(points,key=lambda p:(lay_cu_ly(trip.kho,p,data),p)))
                plan = PhuongAn(trip,tuple(sorted({a['ma_nhu_cau'] for a in new_allocations.values()})),
                                points,new_allocations,sum(a['so_luong'] for a in new_allocations.values()),
                                lay_cu_ly(trip.kho,points[-1],data))
                trial = chosen.copy()
                if index is None:trial.append(plan)
                else:trial[index]=plan
                try:kiem_tra_ket_qua(trial,data)
                except DuLieuLoi:continue
                chosen = trial
                if index is None:index=len(chosen)-1
                allocations = new_allocations
                remaining[need.ma_nhu_cau] -= cap
                if on_change is not None:on_change(chosen)
                break
    return chosen


def toi_uu_dieu_do(data, seed_path=None, time_limit=THOI_GIAN_TOI_UU_TOI_DA, on_incumbent=None):
    """Khach truoc tong lit; cai thien uu tien cao se mo lai cac muc phia sau."""
    started = time.monotonic();deadline=started+time_limit
    data['trip_liter_ub'] = _gioi_han_lit_tung_chuyen(data)
    base = _bo_sung_ngay_vao_mo_hinh(_tao_mo_hinh(data),data)
    base['thu_tu_uu_tien'] = data.get('thu_tu_uu_tien')
    print(f'Mo hinh: {base["nassign"]:,} lua chon phan bo ngan.',flush=True)
    _ap_khoa_vao_mo_hinh(base,data)
    locked_plans=list(data.get('phuong_an_khoa',{}).values())
    best = _ma_hoa_ket_qua(locked_plans,base,data)
    def accept(raw):
        nonlocal best
        candidate = _chuan_hoa_nghiem(raw,base,data)
        if candidate is not None and _diem_uu_tien(base,candidate)>_diem_uu_tien(base,best):
            best=candidate
            if on_incumbent is not None:on_incumbent(base['extract'](best),data,False)
        return candidate
    if on_incumbent is not None and _nghiem_hop_le(best,base):
        on_incumbent(locked_plans,data,False)
    seed_plans=data.get('phuong_an_goi_y')
    if seed_plans is None and seed_path is not None and Path(seed_path).is_file():
        try:
            seed_plans=_doc_ket_qua_khoi_tao(seed_path,data)[1]
        except (ValueError,KeyError,TypeError,OSError,BadZipFile,InvalidFileException) as error:
            print(f'Khong dung ket qua cu: {error}',flush=True)
    if seed_plans:
        try:
            accept(_ma_hoa_ket_qua(seed_plans,base,data))
            print(f'Da nap {len(seed_plans)} chuyen tu ket qua cu de khoi tao.',flush=True)
        except (DuLieuLoi,ValueError,KeyError,TypeError,StopIteration) as error:
            print(f'Khong dung ket qua cu: {error}',flush=True)
    def liters_of(x):
        return float(_cac_muc_uu_tien_goc(base)[I_TONG_LIT][0]@x)
    def top_up(until):
        old=liters_of(best)
        def save(plans):accept(_ma_hoa_ket_qua(plans,base,data))
        _bo_sung_ngan_trong(base['extract'](best),data,until,save)
        added=liters_of(best)-old
        if added>0:print(f'Bo sung ngan trong: +{added:,.0f} lit; tong {liters_of(best):,.0f} lit.',flush=True)
        return added>0
    top_up(min(deadline,time.monotonic()+min(15.,time_limit*.05)))
    order=_thu_tu_uu_tien(base)
    n_steps=len(order)
    objectives=_cac_muc_uu_tien(base)
    all_bounds={I_KHACH:sum(bool(base['quantities'][n.ma_nhu_cau]) for n in data['nhu_cau'] if not n.ma_diem_den.upper().startswith('CH')),
                I_TONG_LIT:sum(data['trip_liter_ub'].values()),
                I_NGAY_THAP:base['floor_upper'],I_NGAY_CAO:base['ceiling_lower'],I_GHEP_3:0}
    labels=[TIEU_CHI[k][2] for k in order]
    bounds=[all_bounds.get(k) for k in order]
    weights=[TIEU_CHI[k][3] for k in order]
    print('Thu tu uu tien: '+' > '.join(labels),flush=True)
    stats=[None]*n_steps
    index=0
    while index<n_steps and deadline-time.monotonic()>.1:
        kind=order[index]
        objective,maximize=objectives[index]
        model=dict(base);model.pop('_solver_cache',None)
        model['varlo'],model['varhi']=base['varlo'].copy(),base['varhi'].copy()
        _khoa_muc_da_dat(model,best,index)
        initial=[float(objectives[j][0]@best) for j in range(index)]
        value=float(objective@best);bound=bounds[index]
        proven=not np.any(objective) or (bound is not None and abs(value-bound)<1e-7)
        quota=(deadline-time.monotonic())*weights[index]/sum(weights[index:])
        stage_deadline=min(deadline,time.monotonic()+quota)
        print(f'Dang toi uu buoc {index+1}/{n_steps}: {labels[index]}...',flush=True)
        result=None
        if not proven:
            if kind==I_TONG_LIT:
                # Integer CP-SAT searches volume before imposing any day balancing targets.
                seconds=max(.01,(stage_deadline-time.monotonic())*.55)
                result=_goi_cp_sat(model,data,objective,True,seconds,best)
                if result is None:result=_goi_bo_giai(model,objective,True,seconds,best)
                candidate=_chuan_hoa_nghiem(result['x'],model,data)
                if candidate is not None:accept(candidate)
                proven=bool(result['optimal']) and candidate is not None and abs(float(objective@candidate)-float(objective@best))<1e-7
                if not proven and stage_deadline-time.monotonic()>.2:
                    top_up(min(stage_deadline,time.monotonic()+5))
                    accept(_cai_thien_nhom_xe(model,data,best,stage_deadline,rounds=100,phase=kind+1,on_improvement=accept,pos=index))
            else:
                if index>=1 and stage_deadline-time.monotonic()>.2:
                    local_deadline=min(stage_deadline,time.monotonic()+quota*.25)
                    accept(_cai_thien_nhom_xe(model,data,best,local_deadline,phase=kind+1,on_improvement=accept,pos=index))
                seconds=stage_deadline-time.monotonic()
                if seconds>.1:
                    result=_goi_cp_sat(model,data,objective,maximize,seconds,best) if kind in (I_LAI_XE, I_KHU_VUC, 6, 7, 8, I_GHEP_3, I_LIT_CHINH) else None
                    if result is None:result=_goi_bo_giai(model,objective,maximize,max(.01,stage_deadline-time.monotonic()),best)
                    candidate=_chuan_hoa_nghiem(result['x'],model,data)
                    if candidate is not None:accept(candidate)
                    proven=bool(result['optimal']) and candidate is not None and abs(float(objective@candidate)-float(objective@best))<1e-7
        # Fill using the original business constraints, never a stale ceiling on days.
        top_up(min(deadline,time.monotonic()+3))
        value=float(objective@best)
        if bound is not None and abs(value-bound)<1e-7:proven=True
        stats[index]=dict(objective=labels[index],value=value,proven_optimal=proven,gap=None)
        status='da chung minh toi uu' if proven else 'phuong an kha thi, chua chung minh toi uu'
        print(f'Xong buoc {index+1}/{n_steps}: {value:,.6g} ({status}).',flush=True)
        # Muc uu tien cao (3 muc dau) duoc cai thien o buoc sau: mo lai cac muc phia sau no.
        reopened=None
        for j in range(min(index,3)):
            now=float(objectives[j][0]@best)
            if (now>initial[j]+1e-7) if objectives[j][1] else (now<initial[j]-1e-7):
                reopened=j;break
        if reopened is not None:
            print(f'{labels[reopened]} duoc cai thien: mo lai cac uu tien phia sau.',flush=True)
            stats[reopened+1:]=[None]*(n_steps-reopened-1)
            index=reopened+1
        else:index+=1
    for i,(objective,_) in enumerate(objectives):
        actual=float(objective@best)
        if stats[i] is None:stats[i]=dict(objective=labels[i],value=actual,proven_optimal=False,gap=None)
        elif abs(stats[i]['value']-actual)>1e-7:stats[i].update(value=actual,proven_optimal=False,gap=None)
    data['global_solver_statistics']=stats
    data['solver_incomplete']=any(not s['proven_optimal'] for s in stats)
    data['solver_elapsed_seconds']=time.monotonic()-started
    if not _nghiem_hop_le(best,base):
        raise DuLieuLoi('Chua tim duoc nghiem thoa muc nhu cau chinh toi thieu; tang thoi gian hoac kiem tra --min-main-liters.')
    return base['extract'](best)


def _ly_do_diem_chua_xep(point, needs, selected, data, plans=None):
    """Ly do ngan, khong con coi nhu cau da giao la xung dot."""
    eligible = [t for t in data['chuyen'] if duoc_giao_diem(t.bien_so, point, t.lai_xe, data)
                and any(kho_duoc_cap(t.kho, n) for n in needs)]
    if not eligible:
        return 'Không có xe/kho được phép giao.'
    capable = [t for t in eligible if any(kho_duoc_cap(t.kho,n) and tim_to_hop_ngan(data['xe'][t.bien_so],n)
                                         for n in needs)]
    if not capable:
        return 'Không khớp dung tích ngăn.'
    distance_ok = [t for t in capable if t.so_chuyen != 2 or lay_cu_ly(t.kho,point,data) < GIOI_HAN_CHUYEN_2]
    if not distance_ok:
        return 'Chuyến 2 vượt giới hạn cự ly.'
    chosen = {(p.chuyen.bien_so,p.chuyen.so_chuyen):p for p in selected}
    if all(t.so_chuyen == 2 and ((t.bien_so,1) not in chosen or chosen[(t.bien_so,1)].cu_ly_km >= GIOI_HAN_CHUYEN_1)
           for t in distance_ok):
        return 'Chuyến 2 chưa đủ điều kiện.'
    if all((t.bien_so,t.so_chuyen) in chosen and len(chosen[(t.bien_so,t.so_chuyen)].phan_bo_ngan)==len(data['xe'][t.bien_so].cac_ngan)
           for t in distance_ok):
        return 'Xe phù hợp đã đầy ngăn.'
    return 'Chưa được chọn theo các ưu tiên.'


def _worker_toi_uu(data, seed_path, seconds, checkpoint):
    """Tien trinh rieng de bo giai khong the giu ung dung qua han."""
    def save(selected, current_data, final):
        payload = {'final': final,
                   'incomplete': current_data.get('solver_incomplete',True),
                   'statistics': current_data.get('global_solver_statistics',[]),
                   'plans': [{'plate':p.chuyen.bien_so, 'trip':p.chuyen.so_chuyen,
                              'allocations':p.phan_bo_ngan} for p in selected]}
        temp = Path(str(checkpoint)+'.tmp')
        temp.write_text(json.dumps(payload,ensure_ascii=False),encoding='utf-8')
        os.replace(temp,checkpoint)
    selected = toi_uu_dieu_do(data,seed_path,seconds,on_incumbent=save)
    save(selected,data,True)


def _toi_uu_co_han(data, seed_path, seconds):
    """Giu checkpoint hop le va dung worker theo dong ho cua toan ung dung."""
    deadline = time.monotonic()+seconds
    with tempfile.TemporaryDirectory(prefix='sx_opt_') as temporary:
        checkpoint = Path(temporary)/'best.json'
        process = multiprocessing.get_context('spawn').Process(
            target=_worker_toi_uu,args=(data,seed_path,seconds,checkpoint))
        process.start()
        try:
            while process.is_alive() and time.monotonic()<deadline:
                process.join(min(.2,max(.001,deadline-time.monotonic())))
            timed_out = process.is_alive()
            if timed_out:
                process.terminate();process.join(2)
                if process.is_alive():process.kill();process.join()
                print('Da het ngan sach toi uu; dung phuong an tot nhat da luu.',flush=True)
            if not checkpoint.is_file():
                raise DuLieuLoi('Bo giai chua luu duoc nghiem hop le. Thu tang --time-limit.')
            saved = json.loads(checkpoint.read_text(encoding='utf-8'))
            trips = {(t.bien_so,t.so_chuyen):t for t in data['chuyen']}
            selected=[]
            for item in saved['plans']:
                trip=trips[(item['plate'],item['trip'])]
                allocations={int(ng):a for ng,a in item['allocations'].items()}
                points=tuple(sorted({a['ma_diem_den'] for a in allocations.values()},key=lambda p:(lay_cu_ly(trip.kho,p,data),p)))
                selected.append(PhuongAn(trip,tuple(sorted({a['ma_nhu_cau'] for a in allocations.values()})),
                    points,allocations,sum(a['so_luong'] for a in allocations.values()),lay_cu_ly(trip.kho,points[-1],data)))
            kiem_tra_ket_qua(selected,data)
            data['solver_incomplete']=timed_out or not saved['final'] or saved['incomplete']
            data['global_solver_statistics']=saved['statistics']
            return selected
        finally:
            if process.is_alive():process.terminate();process.join(2)


def main():
    global FILES, OUT
    run_started = time.monotonic()
    parser = argparse.ArgumentParser(description='Dieu do nhieu chuyen/nhu cau; can bang ngay va giu tong lit.')
    parser.add_argument('--data-dir', type=Path, default=ROOT)
    parser.add_argument('--output-dir', type=Path, default=OUT)
    parser.add_argument('--seed', type=Path, default=None, help='File ket qua cu de khoi tao; mac dinh dung output cu.')
    parser.add_argument('--time-limit', type=float, default=THOI_GIAN_TOI_UU_TOI_DA, help=f'Ngan sach ca lan chay, gom doc/xuat file; mac dinh {THOI_GIAN_TOI_UU_TOI_DA} giay.')
    parser.add_argument('--khong-hoi', action='store_true', help='Khong hien menu chon thu tu uu tien; dung thu tu mac dinh.')
    parser.add_argument('--min-main-liters', type=float, default=0,
                        help='Luong nhu cau chinh toi thieu; mac dinh 0, khong ap muc san.')
    args = parser.parse_args()
    if not np.isfinite(args.min_main_liters) or args.min_main_liters < 0:
        parser.error('--min-main-liters phai la so khong am')
    if not np.isfinite(args.time_limit) or args.time_limit <= 0:
        parser.error('--time-limit phai lon hon 0')
    files = {key: args.data_dir / path.relative_to(ROOT) for key,path in FILES.items()}
    FILES = files
    OUT = args.output_dir
    thu_tu = THU_TU_MAC_DINH.copy() if args.khong_hoi else _chon_thu_tu_uu_tien()
    run_started = time.monotonic()  # tinh thoi gian chay sau khi nguoi dung chon xong
    print('Thu tu uu tien: ' + ' > '.join(f'{i+1}. {TIEU_CHI[k][2]}' for i, k in enumerate([k for k in thu_tu if k != I_LIT_CHINH][:SO_TIEU_CHI_CHON]))
          + ' > (cac tieu chi sau co dinh)', flush=True)
    print('Dang doc va kiem tra du lieu...', flush=True)
    data = tai_du_lieu()
    kiem_tra_dau_vao(data)
    data['thu_tu_uu_tien'] = thu_tu
    data['min_main_liters'] = args.min_main_liters
    phu = _doc_nhu_cau_phu(FILES['nhu_cau'], data['nhu_cau'])
    if phu:
        data = _them_nhu_cau_phu(data, phu, FILES['nhu_cau'])
        data.pop('nhu_cau_khong_co_chuyen', None)
    print(f"Toi uu chung nhu cau chinh + phu; nhu cau chinh toi thieu {args.min_main_liters:,.0f} lit.", flush=True)
    excluded = _nhu_cau_khong_co_chuyen(data)
    print(f'Tach rieng {len(excluded)} nhu cau khong co chuyen/ngan phu hop.', flush=True)
    seed_path = args.seed or args.output_dir / 'CHI_TIET_DIEU_DO.xlsx'
    if Path(seed_path).is_file():
        try:
            locked_plans, seed_plans = _doc_ket_qua_khoi_tao(seed_path, data)
        except (ValueError, KeyError, TypeError, OSError, BadZipFile, InvalidFileException) as error:
            print(f'Khong dung ket qua cu: {error}', flush=True)
            locked_plans, seed_plans = [], []
        data['phuong_an_khoa'] = {(p.chuyen.bien_so, p.chuyen.so_chuyen): p for p in locked_plans}
        data['phuong_an_goi_y'] = seed_plans
        if locked_plans:
            print(f'Khoa {len(locked_plans)} chuyen theo danh dau cua nguoi dung: '
                  + ', '.join(f'{p.chuyen.bien_so}/{p.chuyen.so_chuyen}' for p in locked_plans), flush=True)
    export_reserve = min(15., max(1., args.time_limit*.05))
    fill_reserve = min(15., args.time_limit * .05)
    solver_budget = max(.01, run_started+args.time_limit-time.monotonic()-export_reserve-fill_reserve)
    chosen = _toi_uu_co_han(data, seed_path, solver_budget)
    kiem_tra_ket_qua(chosen,data)
    chosen = _lap_day_ngan_trong(chosen, data)
    kiem_tra_ket_qua(chosen,data)
    phu_ids = data.get('nhu_cau_phu_ids', ())
    data['lit_nhu_cau_phu'] = sum(a['so_luong'] for p in chosen for a in p.phan_bo_ngan.values()
                                   if a['ma_nhu_cau'] in phu_ids)
    main_liters = sum(p.tong_san_luong for p in chosen) - data['lit_nhu_cau_phu']
    if main_liters + 1e-6 < args.min_main_liters:
        raise DuLieuLoi('Ket qua chua dat muc nhu cau chinh toi thieu; khong ghi de OUTPUT.')
    args.output_dir.mkdir(parents=True, exist_ok=True)
    _ghi_bang_dieu_do(chosen,data,data.get('ngay_dieu_do'))
    print(f'HOAN THANH: {len({point for p in chosen for point in p.diem_giao})} diem nhan, '
          f'{len(chosen)} chuyen, {sum(p.tong_san_luong for p in chosen):,} lit')
    print(f'Cu ly quy uoc: {sum(p.cu_ly_km for p in chosen):g} km (kho den diem xa nhat moi chuyen)')
    if data.get('phuong_an_khoa'):
        print(f"Chuyen khoa giu nguyen: {len(data['phuong_an_khoa'])}")
    if data.get('nhu_cau_phu_ids'):
        print(f"Trong do nhu cau phu: {data.get('lit_nhu_cau_phu', 0):,} lit")
    print(f'So lai xe co it nhat 1 diem giao dung khu vuc uu tien: {_dem_lai_xe_dung_khu_vuc(chosen,data)}')
    prio_count = sum(1 for p in chosen for point in p.diem_giao if khop_lai_xe_uu_tien(p.chuyen.lai_xe, point))
    prio_total = sum(1 for p in chosen for point in p.diem_giao if _UU_TIEN_THEO_CH.get(point.upper()))
    print(f'Uu tien lai xe: {prio_count}/{prio_total} diem giao dung lai xe uu tien.')
    if data['solver_incomplete']:
        print('Luu y: mot so buoc het thoi gian, ket qua hop le nhung chua chung minh toi uu tat ca tieu chi.')
    pvo_export = _tong_xuat_pvo(chosen)
    for product, limit in sorted(data['max_pvo'].items()):
        print(f'PVO {product}: xuat {pvo_export.get(product, 0):g} / {limit:g} lit')
    print(f'Ket qua: {args.output_dir}')
    print(f'Thoi gian ca lan chay: {time.monotonic()-run_started:.1f} giay '
          f'(ngan sach {args.time_limit:g} giay).')


def _diem_phuong_an(selected, data):
    """Diem 10 tieu chi theo thu tu nguoi dung chon (chi tieu chi dang bat); so sanh tu dien."""
    goc = _diem_phuong_an_goc(selected, data)
    return tuple(goc[i] for i in _thu_tu_uu_tien(data))


def _diem_phuong_an_goc(selected, data):
    """Same ten priorities for post-processing, in the original fixed order."""
    delivered = defaultdict(int)
    points = set()
    driver_points = region_points = stops = 0
    for plan in selected:
        points.update(plan.diem_giao)
        stops += len(plan.diem_giao)
        for point in plan.diem_giao:
            driver_points += int(khop_lai_xe_uu_tien(plan.chuyen.lai_xe, point))
            region_points += int(bool(data['xe'][plan.chuyen.bien_so].khu_vuc_uu_tien)
                                 and khop_khu_vuc(plan.chuyen.bien_so, point, data))
        for a in plan.phan_bo_ngan.values():
            delivered[a['ma_nhu_cau']] += a['so_luong']
    customers = 0
    days = []
    excluded = _nhu_cau_khong_co_chuyen(data)
    phu_ids = data.get('nhu_cau_phu_ids') or frozenset()
    for need in data['nhu_cau']:
        if need.ma_diem_den.upper().startswith('CH'):
            if need.ma_nhu_cau in excluded or need.ma_nhu_cau in phu_ids:
                continue
            days.append(data['so_ngay_ban_duoc'][need.ma_nhu_cau]
                        + delivered[need.ma_nhu_cau] / data['luong_ban_moi_ngay'][(need.ma_diem_den.upper(), need.mat_hang)])
        else:
            customers += int(delivered[need.ma_nhu_cau] > 0)
    return (customers, driver_points, sum(delivered.values()), region_points,
            round(min(days, default=0.), 7), round(-max(days, default=0.), 7),
            len(points), round(-sum(p.cu_ly_km for p in selected), 5), -stops,
            -sum(len(set(p.diem_giao)) == 3 for p in selected),
            sum(q for need_id,q in delivered.items() if need_id not in phu_ids))


def _can_bang_tuan_tu(selected, data, deadline):
    """Bounded lexicographic local search; preserve the first four priorities."""
    m = sys.modules[__name__]
    d = data
    plans = list(selected)
    excluded = _nhu_cau_khong_co_chuyen(data)
    active = [n for n in d['nhu_cau'] if n.ma_diem_den.upper().startswith('CH')
              and n.ma_nhu_cau not in excluded]
    order = m._thu_tu_uu_tien(d)
    if m.I_NGAY_THAP not in order:
        return plans  # nguoi dung tat tieu chi nang ngay thap nhat: khong can bang
    keep = order.index(m.I_NGAY_THAP)  # giu nguyen cac tieu chi dung truoc
    def score(plans):
     qty=defaultdict(float)
     for p in plans:
      for a in p.phan_bo_ngan.values():qty[a['ma_nhu_cau']]+=a['so_luong']
     days=sorted(d['so_ngay_ban_duoc'][n.ma_nhu_cau]+qty[n.ma_nhu_cau]/d['luong_ban_moi_ngay'][(n.ma_diem_den,n.mat_hang)] for n in active)
     goc=m._diem_phuong_an_goc(plans,d)
     out=[]
     for k in order:
      out.extend(tuple(round(v,7) for v in days) if k==m.I_NGAY_THAP else (goc[k],))
     return tuple(out)
    moves=0;initial=score(plans)
    while time.monotonic()<deadline:
     best=score(plans);winner=None
     qty=defaultdict(float)
     for p in plans:
      for a in p.phan_bo_ngan.values():qty[a['ma_nhu_cau']]+=a['so_luong']
     targets=sorted(active,key=lambda n:d['so_ngay_ban_duoc'][n.ma_nhu_cau]+qty[n.ma_nhu_cau]/d['luong_ban_moi_ngay'][(n.ma_diem_den,n.mat_hang)])
     for n in targets:
      if time.monotonic()>deadline:break
      for i,p in enumerate(plans):
       if not m.kho_duoc_cap(p.chuyen.kho,n) or not m.duoc_giao_diem(p.chuyen.bien_so,n.ma_diem_den,p.chuyen.lai_xe,d):continue
       for ng,a in p.phan_bo_ngan.items():
        if time.monotonic()>deadline:break
        if a['ma_nhu_cau']==n.ma_nhu_cau or not a['ma_diem_den'].startswith('CH'):continue
        if qty[n.ma_nhu_cau]+a['so_luong']>n.so_luong+1e-6:continue
        alloc=dict(p.phan_bo_ngan);alloc[ng]=dict(ma_nhu_cau=n.ma_nhu_cau,ma_diem_den=n.ma_diem_den,mat_hang=n.mat_hang,so_luong=a['so_luong'])
        pts={v['ma_diem_den'] for v in alloc.values()}
        if len(pts)>m.MAX_DIEM_MOI_CHUYEN or not m.duoc_ghep_nhom(pts,d):continue
        if len(pts)>1 and m._c1_cam_ghep(p.chuyen,pts,d):continue
        pts=tuple(sorted(pts,key=lambda pt:(m.lay_cu_ly(p.chuyen.kho,pt,d),pt)))
        new=replace(p,phan_bo_ngan=alloc,diem_giao=pts,ma_nhu_cau=tuple(sorted({v['ma_nhu_cau'] for v in alloc.values()})),cu_ly_km=m.lay_cu_ly(p.chuyen.kho,pts[-1],d))
        trial=list(plans);trial[i]=new
        try:m.kiem_tra_ket_qua(trial,d)
        except m.DuLieuLoi:continue
        sc=score(trial)
        if any(sc[j]<initial[j] for j in range(keep)):continue
        if sc>best:best=sc;winner=trial
     if winner is None:break
     plans=winner;moves+=1;print(f'Can bang tuan tu: doi {moves} ngan; cac muc ngay thap {best[keep:keep+5]}', flush=True)
    data['can_bang_so_lan_doi'] = moves
    if moves:
        data['solver_incomplete'] = True
    return plans


def _doc_nhu_cau_phu(path, main_needs):
    """Sheet 'Nhu cau phu' (tuy chon) cung cau truc 'Nhu cau nhap'; chi dung lap ngan trong."""
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if 'Nhu cau phu' not in wb.sheetnames:
            return []
        rows = list(wb['Nhu cau phu'].values)
    finally:
        wb.close()
    if len(rows) < 3 or len(rows[1]) < 5 or _chuoi(rows[1][4]) != 'Điểm nhận hàng':
        print('Bo qua sheet Nhu cau phu: cau truc khac sheet Nhu cau nhap.', flush=True)
        return []
    product_codes = [_chuoi(code) for code in rows[0][:4]]
    main_keys = {(n.ma_diem_den.upper(), n.mat_hang) for n in main_needs}
    out = []
    for i, row in enumerate(rows[2:], 3):
        destination = _chuoi(row[4]) if len(row) > 4 else ''
        if not destination:
            continue
        code = destination.split(' - ', 1)[0].strip()
        for col in range(4):
            value = row[col]
            if value is None or not _chuoi(value):
                continue
            amount = _so(value, f'Nhu cau phu dong {i} cot {col+1}')
            if amount <= 0 or (code.upper(), product_codes[col]) in main_keys:
                continue  # khong trung voi nhu cau chinh
            out.append(NhuCau(f'P{i}_{product_codes[col]}', code, product_codes[col], amount, i))
    return out


def _them_nhu_cau_phu(data, phu, path):
    """Ban sao du lieu co them nhu cau phu (de kiem tra va xuat Excel); du lieu goc giu nguyen."""
    try:
        days = _doc_so_ngay_ban_duoc(path, phu)
        rates = _doc_luong_ban_moi_ngay(path, phu)
    except DuLieuLoi as error:
        print(f'Bo qua nhu cau phu: {error}', flush=True)
        return data
    merged = dict(data)
    merged['nhu_cau'] = list(data['nhu_cau']) + list(phu)
    merged['so_ngay_ban_duoc'] = {**data['so_ngay_ban_duoc'], **days}
    merged['luong_ban_moi_ngay'] = {**data['luong_ban_moi_ngay'], **rates}
    merged['nhu_cau_phu_ids'] = frozenset(n.ma_nhu_cau for n in phu)
    return merged


def _lap_day_nhu_cau_phu(selected, data, deadline=None):
    """Buoc cuoi: chi them nhu cau phu vao ngan dang trong; khong dong vao hang da xep.

    Uu tien: diem da co tren chuyen (do them cung cua hang), roi mat hang it ngay ban hon.
    Moi lan them deu qua kiem_tra_ket_qua (kho, xe/lai xe, ghep tuyen, cu ly, so diem, ton PVO...).
    Chuyen da khoa khong bi them.
    """
    phu_ids = data.get('nhu_cau_phu_ids') or frozenset()
    if not phu_ids:
        return list(selected)
    chosen = list(selected)
    phu = [n for n in data['nhu_cau'] if n.ma_nhu_cau in phu_ids]
    remaining = {n.ma_nhu_cau: n.so_luong for n in phu}
    for plan in chosen:
        for a in plan.phan_bo_ngan.values():
            if a['ma_nhu_cau'] in remaining:
                remaining[a['ma_nhu_cau']] -= a['so_luong']
    locked = data.get('phuong_an_khoa', {})
    second_trips = {p.chuyen.bien_so for p in chosen if p.chuyen.so_chuyen == 2}
    added = liters = 0
    improved = True
    while improved and (deadline is None or time.monotonic() < deadline):
        improved = False
        for idx, plan in enumerate(chosen):
            if (plan.chuyen.bien_so, plan.chuyen.so_chuyen) in locked:
                continue
            vehicle = data['xe'][plan.chuyen.bien_so]
            empty = sorted(((ng, q) for ng, q in vehicle.cac_ngan.items() if ng not in plan.phan_bo_ngan),
                           key=lambda item: -item[1])
            for ng, q in empty:
                best = None
                for need in phu:
                    if remaining[need.ma_nhu_cau] + 1e-6 < q:
                        continue
                    if (vehicle.mat_hang_ngan and ng in vehicle.mat_hang_ngan
                            and need.mat_hang not in vehicle.mat_hang_ngan[ng]):
                        continue
                    if not kho_duoc_cap(plan.chuyen.kho, need):
                        continue
                    if not duoc_giao_diem(plan.chuyen.bien_so, need.ma_diem_den, plan.chuyen.lai_xe, data):
                        continue
                    points = set(plan.diem_giao) | {need.ma_diem_den}
                    if len(points) > MAX_DIEM_MOI_CHUYEN or not duoc_ghep_nhom(points, data):
                        continue
                    if len(points) > 1 and _c1_cam_ghep(plan.chuyen, points, data):
                        continue
                    try:
                        distance = max(plan.cu_ly_km, lay_cu_ly(plan.chuyen.kho, need.ma_diem_den, data))
                    except DuLieuLoi:
                        continue
                    if plan.chuyen.so_chuyen == 2 and distance >= GIOI_HAN_CHUYEN_2:
                        continue
                    if (plan.chuyen.so_chuyen == 1 and plan.chuyen.bien_so in second_trips
                            and distance >= GIOI_HAN_CHUYEN_1):
                        continue
                    allocations = dict(plan.phan_bo_ngan)
                    allocations[ng] = dict(ma_nhu_cau=need.ma_nhu_cau, ma_diem_den=need.ma_diem_den,
                                           mat_hang=need.mat_hang, so_luong=q)
                    ordered_points = tuple(sorted(points, key=lambda p: (lay_cu_ly(plan.chuyen.kho, p, data), p)))
                    candidate = PhuongAn(plan.chuyen, tuple(sorted({a['ma_nhu_cau'] for a in allocations.values()})),
                                         ordered_points, allocations, plan.tong_san_luong + q, distance)
                    trial = chosen.copy()
                    trial[idx] = candidate
                    try:
                        kiem_tra_ket_qua(trial, data)
                    except DuLieuLoi:
                        continue
                    score = (need.ma_diem_den in plan.diem_giao,
                             -float(data['so_ngay_ban_duoc'].get(need.ma_nhu_cau) or 0.),
                             remaining[need.ma_nhu_cau])
                    if best is None or score > best[0]:
                        best = (score, need, trial)
                if best is not None:
                    _, need, chosen = best
                    remaining[need.ma_nhu_cau] -= q
                    added += 1
                    liters += q
                    improved = True
                    break
            if improved:
                break
    data['lit_nhu_cau_phu'] = sum(a['so_luong'] for p in chosen for a in p.phan_bo_ngan.values()
                                  if a['ma_nhu_cau'] in phu_ids)
    print(f'Lap ngan trong bang nhu cau phu: them {added} ngan, +{liters:,.0f} lit.'.replace(',', '.'), flush=True)
    return chosen


def _lap_day_ngan_trong(selected, data):
    """Hau xu ly: greedy fill cac ngan trong khi co the them nhu cau."""
    chosen = list(selected)
    remaining = {n.ma_nhu_cau: n.so_luong for n in data['nhu_cau']}
    for plan in chosen:
        for alloc in plan.phan_bo_ngan.values():
            remaining[alloc['ma_nhu_cau']] -= alloc['so_luong']

    second_trips = {p.chuyen.bien_so for p in chosen if p.chuyen.so_chuyen == 2}
    total_added = 0
    added_liters = 0
    improved = True

    while improved:
        improved = False
        for plan_idx, plan in enumerate(chosen):
            vehicle = data['xe'][plan.chuyen.bien_so]
            empty = {ng: q for ng, q in vehicle.cac_ngan.items()
                     if ng not in plan.phan_bo_ngan}
            if not empty:
                continue

            # Nhu cau con lai phu hop kho/xe
            eligible = [n for n in data['nhu_cau'] if remaining.get(n.ma_nhu_cau, 0) > 1e-6
                        and kho_duoc_cap(plan.chuyen.kho, n)
                        and duoc_giao_diem(plan.chuyen.bien_so, n.ma_diem_den, plan.chuyen.lai_xe, data)]
            if not eligible:
                continue

            for ng, q in sorted(empty.items()):
                # Tim nhu cau phu hop ngan nay
                best_need = None
                best_score = -1
                for need in eligible:
                    # Kiem tra mat hang ngan
                    if (vehicle.mat_hang_ngan and ng in vehicle.mat_hang_ngan
                            and need.mat_hang not in vehicle.mat_hang_ngan[ng]):
                        continue
                    # Nhu cau con lai phai >= dung tich ngan
                    if remaining[need.ma_nhu_cau] + 1e-6 < q:
                        continue

                    points = set(plan.diem_giao) | {need.ma_diem_den}
                    if len(points) > MAX_DIEM_MOI_CHUYEN:
                        continue
                    if not duoc_ghep_nhom(points, data):
                        continue
                    if len(points) > 1 and _c1_cam_ghep(plan.chuyen, points, data):
                        continue

                    distance = max(plan.cu_ly_km, lay_cu_ly(plan.chuyen.kho, need.ma_diem_den, data))
                    has_second = plan.chuyen.bien_so in second_trips
                    if (plan.chuyen.so_chuyen == 2 and distance >= GIOI_HAN_CHUYEN_2):
                        continue
                    if (plan.chuyen.so_chuyen == 1 and has_second and distance >= GIOI_HAN_CHUYEN_1):
                        continue

                    # Xay dung phuong an thu
                    allocations = dict(plan.phan_bo_ngan)
                    allocations[ng] = dict(ma_nhu_cau=need.ma_nhu_cau,
                                           ma_diem_den=need.ma_diem_den,
                                           mat_hang=need.mat_hang, so_luong=q)
                    ordered_points = tuple(sorted(points,
                        key=lambda p: (lay_cu_ly(plan.chuyen.kho, p, data), p)))
                    candidate = PhuongAn(
                        plan.chuyen,
                        tuple(sorted({a['ma_nhu_cau'] for a in allocations.values()})),
                        ordered_points, allocations,
                        plan.tong_san_luong + q, distance)

                    trial = chosen.copy()
                    trial[plan_idx] = candidate
                    try:
                        kiem_tra_ket_qua(trial, data)
                    except DuLieuLoi:
                        continue

                    if _diem_phuong_an(trial, data) <= _diem_phuong_an(chosen, data):
                        continue

                    # Uu tien: diem da co trong chuyen > diem moi; nhu cau lon hon
                    score = (2 if need.ma_diem_den in plan.diem_giao else 0) + remaining[need.ma_nhu_cau] / 100000
                    if score > best_score:
                        best_score = score
                        best_need = need
                        best_candidate = candidate
                        best_trial = trial

                if best_need is not None:
                    chosen = best_trial
                    remaining[best_need.ma_nhu_cau] -= q
                    total_added += 1
                    added_liters += q
                    improved = True
                    break  # Re-scan plan vi phan_bo_ngan da thay doi
            if improved:
                break  # Re-scan tu dau

    print(f'Lap day ngan trong: them {total_added} ngan, +{added_liters:,.0f} lit.'.replace(',', '.'), flush=True)
    return chosen


def _can_bang_ngay_sau_giao(selected, data):
    """Hau xu ly: hoan doi ngan de can bang ngay sau giao.

    Giu nguyen tong lit; doi ngan tu nhu cau ngay cao sang nhu cau ngay thap hon.
    Chap nhan khi: min(ngay) khong giam, so diem khu vuc khong giam,
    so diem giao khong giam. Gioi han 500 vong.
    """
    all_needs = {n.ma_nhu_cau: n for n in data['nhu_cau']}
    luong_ban = data.get('luong_ban_moi_ngay', {})
    so_ngay_truoc = {n.ma_nhu_cau: data['so_ngay_ban_duoc'].get(n.ma_nhu_cau)
                     for n in data['nhu_cau']}
    if not luong_ban:
        return selected

    chosen = list(selected)

    def _tinh_delivered(plans):
        d = defaultdict(int)
        for plan in plans:
            for alloc in plan.phan_bo_ngan.values():
                d[alloc['ma_nhu_cau']] += alloc['so_luong']
        return d

    def _remaining(plans):
        r = {n.ma_nhu_cau: n.so_luong for n in data['nhu_cau']}
        for plan in plans:
            for alloc in plan.phan_bo_ngan.values():
                r[alloc['ma_nhu_cau']] -= alloc['so_luong']
        return r

    def _ngay_sau(ma_nhu_cau, delivered_map):
        before = so_ngay_truoc.get(ma_nhu_cau)
        need = all_needs[ma_nhu_cau]
        key = (need.ma_diem_den.upper(), need.mat_hang)
        rate = luong_ban.get(key)
        if before is None or rate is None or rate <= 0:
            return None
        return before + delivered_map.get(ma_nhu_cau, 0) / rate

    # Tap nhu cau ban dau duoc giao - luon kiem tra ke ca khi bi rut het hang
    _init_delivered_needs = None

    def _min_ngay_delivered(delivered_map):
        nonlocal _init_delivered_needs
        if _init_delivered_needs is None:
            _init_delivered_needs = {nc for nc, qty in delivered_map.items() if qty > 0}
        days = []
        for nc in _init_delivered_needs:
            d = _ngay_sau(nc, delivered_map)
            if d is not None:
                days.append(d)
        return min(days) if days else None

    def _dem_diem_khu_vuc(plans):
        """Dem so (chuyen, diem_giao) dung khu vuc uu tien."""
        seen = set()
        for plan in plans:
            bs = plan.chuyen.bien_so
            if not _chuoi(data['xe'][bs].khu_vuc_uu_tien):
                continue
            for alloc in plan.phan_bo_ngan.values():
                diem = alloc['ma_diem_den']
                if khop_khu_vuc(bs, diem, data):
                    key = (id(plan.chuyen), diem)
                    seen.add(key)
        return len(seen)

    def _dem_diem_giao(plans):
        """Dem so diem giao (delivery points) duoc phuc vu."""
        return len({alloc['ma_diem_den']
                    for plan in plans
                    for alloc in plan.phan_bo_ngan.values()})

    # Tinh cac chi tieu ban dau
    init_region = _dem_diem_khu_vuc(chosen)
    init_points = _dem_diem_giao(chosen)
    init_delivered = _tinh_delivered(chosen)
    init_total_lit = sum(init_delivered.values())

    total_swaps = 0
    MAX_ROUNDS = 500
    swapped_pairs = set()

    for _round in range(MAX_ROUNDS):
        delivered = _tinh_delivered(chosen)
        remaining = _remaining(chosen)
        current_min = _min_ngay_delivered(delivered)
        if current_min is None:
            break

        # Tinh ngay sau giao cho moi nhu cau
        ngay_map = {}
        for nc in delivered:
            if delivered[nc] > 0:
                day = _ngay_sau(nc, delivered)
                if day is not None:
                    ngay_map[nc] = day
        for n in data['nhu_cau']:
            if n.ma_nhu_cau not in ngay_map:
                day = _ngay_sau(n.ma_nhu_cau, delivered)
                if day is not None:
                    ngay_map[n.ma_nhu_cau] = day

        # Sap xep tat ca ngan toan cuc theo ngay giam dan
        all_compartments = []
        for plan_idx, plan in enumerate(chosen):
            for ng, alloc in plan.phan_bo_ngan.items():
                cur_day = ngay_map.get(alloc['ma_nhu_cau'])
                if cur_day is not None:
                    all_compartments.append((-cur_day, plan_idx, ng, alloc))
        all_compartments.sort()

        found = False
        for _, plan_idx, ng, alloc in all_compartments:
                if found:
                    break
                plan = chosen[plan_idx]
                vehicle = data['xe'][plan.chuyen.bien_so]
                cur_nc = alloc['ma_nhu_cau']
                cur_day = ngay_map.get(cur_nc)
                if cur_day is None:
                    continue
                cap = alloc['so_luong']

                candidates = []
                for need in data['nhu_cau']:
                    if need.ma_nhu_cau == cur_nc:
                        continue
                    target_day = ngay_map.get(need.ma_nhu_cau)
                    if target_day is None or target_day >= cur_day - 1e-7:
                        continue
                    swap_key = (plan_idx, ng, cur_nc, need.ma_nhu_cau)
                    if swap_key in swapped_pairs:
                        continue
                    if remaining[need.ma_nhu_cau] + 1e-6 < cap:
                        continue
                    if not kho_duoc_cap(plan.chuyen.kho, need):
                        continue
                    if not duoc_giao_diem(plan.chuyen.bien_so, need.ma_diem_den, plan.chuyen.lai_xe, data):
                        continue
                    if vehicle.mat_hang_ngan and ng in vehicle.mat_hang_ngan and need.mat_hang not in vehicle.mat_hang_ngan[ng]:
                        continue
                    new_points = set()
                    for ng2, a2 in plan.phan_bo_ngan.items():
                        if ng2 == ng:
                            new_points.add(need.ma_diem_den)
                        else:
                            new_points.add(a2['ma_diem_den'])
                    if len(new_points) > MAX_DIEM_MOI_CHUYEN:
                        continue
                    if not duoc_ghep_nhom(new_points, data):
                        continue
                    if len(new_points) > 1 and _c1_cam_ghep(plan.chuyen, new_points, data):
                        continue
                    candidates.append((target_day, need))

                if not candidates:
                    continue

                candidates.sort(key=lambda x: x[0])

                for _, best_target in candidates:
                    # Kiem tra min ngay khong giam
                    trial_delivered = dict(delivered)
                    trial_delivered[cur_nc] -= cap
                    trial_delivered[best_target.ma_nhu_cau] = trial_delivered.get(best_target.ma_nhu_cau, 0) + cap
                    new_min = _min_ngay_delivered(trial_delivered)
                    if new_min is None or new_min < current_min - 1e-7:
                        swapped_pairs.add((plan_idx, ng, cur_nc, best_target.ma_nhu_cau))
                        continue

                    # Xay dung plan moi
                    new_allocations = dict(plan.phan_bo_ngan)
                    new_allocations[ng] = dict(ma_nhu_cau=best_target.ma_nhu_cau,
                                               ma_diem_den=best_target.ma_diem_den,
                                               mat_hang=best_target.mat_hang,
                                               so_luong=cap)
                    new_pts = tuple(sorted(
                        {a['ma_diem_den'] for a in new_allocations.values()},
                        key=lambda p: (lay_cu_ly(plan.chuyen.kho, p, data), p)))
                    new_plan = PhuongAn(
                        plan.chuyen,
                        tuple(sorted({a['ma_nhu_cau'] for a in new_allocations.values()})),
                        new_pts, new_allocations,
                        sum(a['so_luong'] for a in new_allocations.values()),
                        lay_cu_ly(plan.chuyen.kho, new_pts[-1], data))

                    trial = chosen.copy()
                    trial[plan_idx] = new_plan

                    # Kiem tra rang buoc co ban
                    try:
                        kiem_tra_ket_qua(trial, data)
                    except DuLieuLoi:
                        swapped_pairs.add((plan_idx, ng, cur_nc, best_target.ma_nhu_cau))
                        continue

                    # Kiem tra so diem khu vuc khong giam
                    new_region = _dem_diem_khu_vuc(trial)
                    if new_region < init_region:
                        swapped_pairs.add((plan_idx, ng, cur_nc, best_target.ma_nhu_cau))
                        continue

                    # Kiem tra so diem giao khong giam
                    new_points_count = _dem_diem_giao(trial)
                    if new_points_count < init_points:
                        swapped_pairs.add((plan_idx, ng, cur_nc, best_target.ma_nhu_cau))
                        continue

                    # Kiem tra tong lit khong doi
                    new_delivered = _tinh_delivered(trial)
                    new_total = sum(new_delivered.values())
                    if abs(new_total - init_total_lit) > 1:
                        swapped_pairs.add((plan_idx, ng, cur_nc, best_target.ma_nhu_cau))
                        continue

                    if _diem_phuong_an(trial, data) <= _diem_phuong_an(chosen, data):
                        swapped_pairs.add((plan_idx, ng, cur_nc, best_target.ma_nhu_cau))
                        continue

                    chosen = trial
                    swapped_pairs.add((plan_idx, ng, cur_nc, best_target.ma_nhu_cau))
                    total_swaps += 1
                    found = True
                    break

        if not found:
            break

    d = _tinh_delivered(chosen)
    mn = _min_ngay_delivered(d)
    final_region = _dem_diem_khu_vuc(chosen)
    final_points = _dem_diem_giao(chosen)
    mn_str = f'{mn:.2f}' if mn is not None else 'N/A'
    print(f'Can bang ngay: hoan doi {total_swaps} ngan, '
          f'ngay thap nhat {mn_str}, '
          f'diem khu vuc {init_region}->{final_region}, '
          f'diem giao {init_points}->{final_points}.', flush=True)
    return chosen


def _dieu_chinh_cung_chuyen(selected, data):
    """Cong doan cuoi: trong cung 1 chuyen, chuyen ngan tu CH ngay cao sang CH ngay thap.

    Neu cung 1 chuyen giao cho ca CH ngay cao va CH ngay thap,
    va CH thap con thieu mat hang do (remaining >= dung tich ngan),
    thi doi dich den cua ngan tu CH cao sang CH thap.
    """
    all_needs = {n.ma_nhu_cau: n for n in data['nhu_cau']}
    luong_ban = data.get('luong_ban_moi_ngay', {})
    so_ngay_truoc = {n.ma_nhu_cau: data['so_ngay_ban_duoc'].get(n.ma_nhu_cau)
                     for n in data['nhu_cau']}
    if not luong_ban:
        return selected

    chosen = list(selected)

    def _tinh_delivered(plans):
        d = defaultdict(int)
        for plan in plans:
            for alloc in plan.phan_bo_ngan.values():
                d[alloc['ma_nhu_cau']] += alloc['so_luong']
        return d

    def _remaining(plans):
        r = {n.ma_nhu_cau: n.so_luong for n in data['nhu_cau']}
        for plan in plans:
            for alloc in plan.phan_bo_ngan.values():
                r[alloc['ma_nhu_cau']] -= alloc['so_luong']
        return r

    def _ngay_sau(ma_nhu_cau, delivered_map):
        before = so_ngay_truoc.get(ma_nhu_cau)
        need = all_needs[ma_nhu_cau]
        key = (need.ma_diem_den.upper(), need.mat_hang)
        rate = luong_ban.get(key)
        if before is None or rate is None or rate <= 0:
            return None
        return before + delivered_map.get(ma_nhu_cau, 0) / rate

    total_moves = 0
    delivered = _tinh_delivered(chosen)
    remain = _remaining(chosen)

    # Tinh ngay sau giao
    ngay_map = {}
    for nc in delivered:
        if delivered[nc] > 0:
            d = _ngay_sau(nc, delivered)
            if d is not None:
                ngay_map[nc] = d
    for n in data['nhu_cau']:
        if n.ma_nhu_cau not in ngay_map:
            d = _ngay_sau(n.ma_nhu_cau, delivered)
            if d is not None:
                ngay_map[n.ma_nhu_cau] = d

    # Duyet 1 luot qua tat ca chuyen
    for plan_idx, plan in enumerate(chosen):
        # Thu thap thong tin ngan CH trong chuyen nay
        ngan_info = []
        for ng, alloc in plan.phan_bo_ngan.items():
            day = ngay_map.get(alloc['ma_nhu_cau'])
            if day is not None and alloc['ma_diem_den'].upper().startswith('CH'):
                ngan_info.append((day, ng, alloc))

        if len(ngan_info) < 2:
            continue

        # Sap xep ngay giam dan
        ngan_info.sort(reverse=True)

        for day_high, ng_high, alloc_high in ngan_info:
            # Tim CH ngay thap trong cung chuyen co nhu cau cung mat hang
            for day_low, ng_low, alloc_low in ngan_info:
                if day_low >= day_high - 0.5:
                    continue  # chenh lech qua nho
                # Tim nhu cau tai diem thap cung mat hang voi ngan cao
                target_need = None
                for need in data['nhu_cau']:
                    if need.ma_diem_den == alloc_low['ma_diem_den'] and \
                       need.mat_hang == alloc_high['mat_hang'] and \
                       remain.get(need.ma_nhu_cau, 0) + 1e-6 >= alloc_high['so_luong'] and \
                       kho_duoc_cap(plan.chuyen.kho, need):
                        target_need = need
                        break

                if target_need is None:
                    continue

                # Xay dung plan moi
                cap = alloc_high['so_luong']
                new_allocations = dict(plan.phan_bo_ngan)
                new_allocations[ng_high] = dict(
                    ma_nhu_cau=target_need.ma_nhu_cau,
                    ma_diem_den=target_need.ma_diem_den,
                    mat_hang=target_need.mat_hang,
                    so_luong=cap)

                new_pts_set = {a['ma_diem_den'] for a in new_allocations.values()}
                if len(new_pts_set) > MAX_DIEM_MOI_CHUYEN:
                    continue
                if len(new_pts_set) > 1 and _c1_cam_ghep(plan.chuyen, new_pts_set, data):
                    continue

                new_pts = tuple(sorted(new_pts_set,
                    key=lambda p: (lay_cu_ly(plan.chuyen.kho, p, data), p)))
                new_plan = PhuongAn(
                    plan.chuyen,
                    tuple(sorted({a['ma_nhu_cau'] for a in new_allocations.values()})),
                    new_pts, new_allocations,
                    sum(a['so_luong'] for a in new_allocations.values()),
                    lay_cu_ly(plan.chuyen.kho, new_pts[-1], data))

                trial = chosen.copy()
                trial[plan_idx] = new_plan

                try:
                    kiem_tra_ket_qua(trial, data)
                except DuLieuLoi:
                    continue

                if _diem_phuong_an(trial, data) <= _diem_phuong_an(chosen, data):
                    continue

                chosen = trial
                remain[alloc_high['ma_nhu_cau']] += cap
                remain[target_need.ma_nhu_cau] -= cap
                total_moves += 1
                break  # chuyen tiep ngan khac trong chuyen nay

    print(f'Dieu chinh cung chuyen: chuyen {total_moves} ngan.', flush=True)
    return chosen


def _tinh_ngay_sau_nhap(selected, data):
    before = {(n.ma_diem_den.upper(),n.mat_hang):data['so_ngay_ban_duoc'].get(n.ma_nhu_cau) for n in data['nhu_cau']}
    delivered = defaultdict(int)
    for plan in selected:
        for allocation in plan.phan_bo_ngan.values():
            delivered[(allocation['ma_diem_den'].upper(),allocation['mat_hang'])] += allocation['so_luong']
    return {key:f"{before[key]+liters/data['luong_ban_moi_ngay'][key]:.2f}".replace('.',',')
            for key,liters in delivered.items() if key[0].startswith('CH')}


if __name__ == '__main__':
    try:
        main()
    except (DuLieuLoi, FileNotFoundError, PermissionError, BadZipFile, InvalidFileException) as error:
        print(f'LOI: {error}', file=sys.stderr)
        sys.exit(1)
