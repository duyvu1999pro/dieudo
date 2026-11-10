#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Dieu do xe xang dau - mot file sx.py.

Cai dat: pip install openpyxl scipy
Chay: python sx.py

GHI CHU: Khong tu suy dien ma khach hang, ma cua hang, cu ly, dung tich,
mat hang duoc phep. Thu tu giao: diem gan kho truoc, xa kho sau.
File nguon khong bao gio bi ghi de.
Moi nhu cau la mot don hang khong duoc chia giua cac chuyen/xe.
"""
from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass
from itertools import combinations, product
from pathlib import Path
import re
import sys
import unicodedata
from datetime import date, datetime

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from scipy.optimize import milp, LinearConstraint, Bounds
from scipy.sparse import lil_matrix
import numpy as np

ROOT = Path(__file__).resolve().parent
OUT = ROOT / 'OUTPUT'
FILES = {
    'pts': ROOT / 'PTS.xlsx',
    'nhu_cau': ROOT / 'nhu_cau_nhap.xlsx',
    'xe': ROOT / 'data_static' / 'dungtichxePTS.xlsx',
    'ghep': ROOT / 'data_static' / 'list_link.xlsx',
    'distance': ROOT / 'data_static' / 'distance.xlsx',
    'location': ROOT / 'data_static' / 'location_chung.xlsx',
}
MAX_THIEU_HUT = 3000
MAX_DIEM_MOI_CHUYEN = 2
GIOI_HAN_CHUYEN_1 = 70.0  # chuyen 1 < 70 cho phep chuyen 2
GIOI_HAN_CHUYEN_2 = 150.0  # chuyen 2 < 150
# Thu tu giao 2 diem: diem co cu ly tu kho ngan hon giao truoc.
# Neu cu ly bang nhau, sap xep ma diem tang dan chi de co ket qua on dinh.
# Xe chi giao khach hang, khong giao diem co ma bat dau bang CH.
XE_CHI_GIAO_KHACH = frozenset({'36C15507', '36C16609', '36H22207', '37H10391'})
QUY_TAC_KHO = {
    'đức giang': {
        'mat_hang': frozenset({'201007'}),
        'diem_den': frozenset({'CH8', 'CH9', 'CH28', 'CH29'}),
    },
}
MAX_UNG_VIEN = 150000   # Bao loi minh bach neu qua lon, khong cat am tham.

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
        'nhom_ghep': ghep, 'cu_ly': cu_ly, 'vi_tri': vi_tri,
        'mat_hang': mat_hang, 'ngay_dieu_do': ngay_dieu_do,
    }


def lay_cu_ly(kho, ma_diem, data):
    # Preserve the PTS depot; PVO uses the Nghi Son distance table.
    lookup = 'Nghi Sơn' if kho.strip().casefold() == 'pvo' else kho
    lookup = re.sub(r'^Kho\s+', '', lookup.strip(), flags=re.IGNORECASE)
    distance = data['cu_ly'].get((lookup, ma_diem))
    if distance is None:
        distance = data['cu_ly'].get(('Kho ' + lookup, ma_diem))
    if distance is None:
        raise DuLieuLoi(f'Thieu cu ly: {lookup} -> {ma_diem}')
    return distance


def kho_duoc_cap(kho, need):
    """Dieu kien cung: kho chi cap dung mat hang va diem den duoc khai bao."""
    name = re.sub(r'^kho\s+', '', ' '.join(_chuoi(kho).casefold().split()))
    rule = QUY_TAC_KHO.get(name)
    return rule is None or (
        _chuoi(need.mat_hang) in rule['mat_hang']
        and _chuoi(need.ma_diem_den).upper() in rule['diem_den'])


def kiem_tra_dau_vao(data):
    """Kiem tra ma nhu cau va cu ly truoc khi sinh bat ky phuong an nao."""
    need_ids = [need.ma_nhu_cau for need in data['nhu_cau']]
    if len(need_ids) != len(set(need_ids)):
        raise DuLieuLoi('Trung ma nhu cau')
    points = {need.ma_diem_den for need in data['nhu_cau']}
    for depot in {trip.kho for trip in data['chuyen']}:
        eligible_points = {need.ma_diem_den for need in data['nhu_cau']
                           if kho_duoc_cap(depot, need)}
        for point in eligible_points:
            lay_cu_ly(depot, point, data)
    if any(vehicle.khu_vuc_uu_tien for vehicle in data['xe'].values()):
        missing_regions = sorted(point for point in points
                                 if not _chuoi(_cot(data['vi_tri'].get(point, {}), 'Tên cũ')))
        if missing_regions:
            raise DuLieuLoi('Thieu Ten cu de doi chieu khu vuc: ' + ', '.join(missing_regions))


def duoc_ghep(a, b, data):
    return any(a in group and b in group for group in data['nhom_ghep'])


def tim_to_hop_ngan(xe, need, ngan_da_dung=frozenset()):
    """Return every full-compartment subset within [need-3000, need]."""
    available = [(k,v) for k,v in xe.cac_ngan.items() if k not in ngan_da_dung]
    combos = []
    for r in range(1,len(available)+1):
        for subset in combinations(available,r):
            s = sum(v for _,v in subset)
            if max(0,need.so_luong-MAX_THIEU_HUT) <= s <= need.so_luong:
                # Product restrictions are checked ONLY if source declares them.
                if xe.mat_hang_ngan and any(
                    n in xe.mat_hang_ngan and need.mat_hang not in xe.mat_hang_ngan[n]
                    for n,_ in subset
                ):
                    continue
                combos.append((frozenset(n for n,_ in subset),s))
    return combos


def duoc_giao_diem(bien_so, ma_diem):
    """Quy tac rieng cua xe ap dung cho tat ca cac luot xep."""
    plate = re.sub(r'[^A-Z0-9]', '', _chuoi(bien_so).upper())
    return plate not in XE_CHI_GIAO_KHACH or not _chuoi(ma_diem).upper().startswith('CH')


def tao_phuong_an(chuyen, xe, danh_sach_nhu_cau, data, *, bo_qua_khu_vuc=False):
    """Xet tung diem/cap diem duoc ghep, sau do phan bo cac ngan khong trung."""
    by_point = defaultdict(list)
    choices = {}
    demand_order = {n.ma_nhu_cau: i for i, n in enumerate(danh_sach_nhu_cau)}
    distances = {}
    for need in danh_sach_nhu_cau:
        if not kho_duoc_cap(chuyen.kho, need):
            continue
        if not duoc_giao_diem(xe.bien_so, need.ma_diem_den):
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
    if MAX_DIEM_MOI_CHUYEN >= 2:
        point_groups.extend(pair for pair in combinations(by_point, 2)
                            if duoc_ghep(*pair, data))

    plans = []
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
                for selection in product(*(choices[need.ma_nhu_cau] for need in demands)):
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
                    plans.append(PhuongAn(
                        chuyen, tuple(need.ma_nhu_cau for need in demands), order,
                        allocations, sum(volume for _, volume in selection),
                        distances[order[-1]],
                    ))
                    if len(plans) > MAX_UNG_VIEN:
                        raise DuLieuLoi(
                            f'Qua {MAX_UNG_VIEN} phuong an cho xe {xe.bien_so} '
                            f'chuyen {chuyen.so_chuyen}; khong cat bot ung vien.')
    return plans


def khop_khu_vuc(bien_so, ma_diem, data):
    """Doi chieu Ten cu voi khu vuc uu tien; khong suy dien dia ly."""
    priority = data['xe'][bien_so].khu_vuc_uu_tien
    if not priority:
        return False
    region = _chuoi(_cot(data['vi_tri'].get(ma_diem, {}), 'Tên cũ'))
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


def toi_uu_dieu_do(plans, chuyen, nhu_cau, data):
    """Ba luot: dung khu vuc, xe moi noi, xe chua dung giao nhu cau con lai."""
    plans[:] = [plan for plan in plans if plan.luot_xep != 3]
    selected = []
    assigned = set()
    for stage, has_priority in ((1, True), (2, False)):
        plates = {
            plate for plate, vehicle in data['xe'].items()
            if bool(_chuoi(vehicle.khu_vuc_uu_tien)) == has_priority
        }
        candidates = [
            plan for plan in plans
            if plan.chuyen.bien_so in plates
            and not assigned.intersection(plan.ma_nhu_cau)
            and (not has_priority or all(
                khop_khu_vuc(plan.chuyen.bien_so, point, data) for point in plan.diem_giao))
        ]
        remaining = [need for need in nhu_cau if need.ma_nhu_cau not in assigned]
        stage_trips = [trip for trip in chuyen if trip.bien_so in plates]
        chosen = _toi_uu_mot_luot(
            candidates, stage_trips, remaining, data,
            diem_da_giao={point for plan in selected for point in plan.diem_giao})
        for plan in chosen:
            plan.luot_xep = stage
        selected.extend(chosen)
        assigned.update(need_id for plan in chosen for need_id in plan.ma_nhu_cau)

    used_plates = {plan.chuyen.bien_so for plan in selected}
    remaining = [need for need in nhu_cau if need.ma_nhu_cau not in assigned]
    spare_trips = [trip for trip in chuyen if trip.bien_so not in used_plates]
    extra = []
    for trip in spare_trips:
        extra.extend(tao_phuong_an(trip, data['xe'][trip.bien_so], remaining, data,
                                 bo_qua_khu_vuc=True))
        if len(plans) + len(extra) > MAX_UNG_VIEN:
            raise DuLieuLoi(f'Tong so ung vien vuot {MAX_UNG_VIEN} khi xep luot 3')
    for plan in extra:
        plan.luot_xep = 3
    plans.extend(extra)
    selected.extend(_toi_uu_mot_luot(
        extra, spare_trips, remaining, data,
        diem_da_giao={point for plan in selected for point in plan.diem_giao}))
    return selected


def _toi_uu_mot_luot(plans, chuyen, nhu_cau, data, *, diem_da_giao=frozenset()):
    """Uu tien diem moi duoc giao, sau do so lit, cuoi cung it luot ghe diem."""
    if not plans:
        return []
    n = len(plans)
    bytrip = defaultdict(list)
    bydemand = defaultdict(list)
    for i,p in enumerate(plans):
        bytrip[(p.chuyen.bien_so,p.chuyen.so_chuyen)].append(i)
        for nc in p.ma_nhu_cau:
            bydemand[nc].append(i)
    constraints = []
    for ids in bytrip.values():
        constraints.append(({i:1 for i in ids}, -np.inf, 1))
    for ids in bydemand.values():
        constraints.append(({i:1 for i in ids}, -np.inf, 1))
    # Trip 2 must have its own PTS row AND a selected trip 1 plan under 70 km.
    for (plate,trip),indices in bytrip.items():
        if trip==2:
            first = [i for i in bytrip.get((plate,1),[]) if plans[i].cu_ly_km < GIOI_HAN_CHUYEN_1]
            row = {i:1 for i in indices}
            for i in first:
                row[i]=-1
            constraints.append((row,-np.inf,0))
    # One binary variable per new physical destination; never double-count a store.
    bypoint = defaultdict(list)
    for i, plan in enumerate(plans):
        for point in set(plan.diem_giao) - set(diem_da_giao):
            bypoint[point].append(i)
    point_variables = {point: n + offset for offset, point in enumerate(sorted(bypoint))}
    for point, variable in point_variables.items():
        ids = bypoint[point]
        constraints.append(({**{i: 1 for i in ids}, variable: -1}, 0, np.inf))
        constraints.append(({**{i: 1 for i in ids}, variable: -len(ids)}, -np.inf, 0))
    variable_count = n + len(point_variables)
    A = lil_matrix((len(constraints)+2, variable_count), dtype=float)
    lo = []
    hi = []
    for r,(coeff,lower,upper) in enumerate(constraints):
        for i,value in coeff.items():
            A[r,i]=value
        lo.append(lower)
        hi.append(upper)
    coverage = np.zeros(variable_count)
    coverage[n:] = 1
    liters = np.zeros(variable_count)
    liters[:n] = [p.tong_san_luong for p in plans]
    stopcounts = np.zeros(variable_count)
    stopcounts[:n] = [len(p.diem_giao) for p in plans]
    def solve(c,mat,lower,upper):
        result = milp(c=c,integrality=np.ones(variable_count),bounds=Bounds(0,1),
                    constraints = LinearConstraint(mat.tocsr(),lower,upper),
                    options = {'time_limit':120, 'mip_rel_gap':0.0})
        if result.x is None or result.status!=0:
            raise DuLieuLoi(f'Bo toi uu chua tim duoc nghiem toi uu da chung minh: '
                            f'status={result.status}, {result.message}')
        return result.x
    base_rows = len(constraints)
    x1 = solve(-coverage, A[:base_rows], lo, hi)
    best_coverage = int(round(float(np.dot(coverage, np.rint(x1)))))
    A[base_rows, :] = coverage
    x2 = solve(-liters, A[:base_rows+1], lo+[best_coverage], hi+[best_coverage])
    best_liters = int(round(float(np.dot(liters, np.rint(x2)))))
    A[base_rows+1, :] = liters
    x3 = solve(stopcounts, A[:base_rows+2],
               lo+[best_coverage, best_liters], hi+[best_coverage, best_liters])
    return [plan for plan, take in zip(plans, x3[:n]) if take > 0.5]


def kiem_tra_ket_qua(selected, data):
    tripseen = set()
    needs = set()
    bytrip = {}
    all_needs = {n.ma_nhu_cau:n for n in data['nhu_cau']}
    earlier_plates = {p.chuyen.bien_so for p in selected if p.luot_xep != 3}
    earlier_needs = {need for p in selected if p.luot_xep != 3 for need in p.ma_nhu_cau}
    seen_third_stage = False
    for p in selected:
        if p.luot_xep == 3:
            seen_third_stage = True
            if p.chuyen.bien_so in earlier_plates or earlier_needs.intersection(p.ma_nhu_cau):
                raise DuLieuLoi('Luot 3 chi duoc dung xe chua xep va nhu cau chua xep')
        elif seen_third_stage:
            raise DuLieuLoi('Ket qua luot 1/2 phai duoc chot truoc luot 3')
        trip = (p.chuyen.bien_so,p.chuyen.so_chuyen)
        if trip in tripseen:
            raise DuLieuLoi(f'Xep trung chuyen {trip}')
        tripseen.add(trip)
        bytrip[trip]=p
        if len(set(p.diem_giao))>2:
            raise DuLieuLoi(f'Qua 2 diem {trip}')
        if len(p.diem_giao)==2:
            if not duoc_ghep(*p.diem_giao,data):
                raise DuLieuLoi(f'Ghep khong hop le {trip}')
            d_first = lay_cu_ly(p.chuyen.kho,p.diem_giao[0],data)
            d_second = lay_cu_ly(p.chuyen.kho,p.diem_giao[1],data)
            if d_first is None or d_second is None or d_first>d_second:
                raise DuLieuLoi(f'Thu tu giao khong theo cu ly kho {trip}')
        if p.cu_ly_km!=lay_cu_ly(p.chuyen.kho,p.diem_giao[-1],data):
            raise DuLieuLoi(f'Cu ly sai {trip}')
        vehicle = data['xe'][p.chuyen.bien_so]
        if any(not duoc_giao_diem(vehicle.bien_so, point) for point in p.diem_giao):
            raise DuLieuLoi(f'Xe {vehicle.bien_so}: chi giao khach hang, khong giao ma CH')
        if p.luot_xep != 3 and _chuoi(vehicle.khu_vuc_uu_tien) and any(
                not khop_khu_vuc(vehicle.bien_so, point, data) for point in p.diem_giao):
            raise DuLieuLoi(f'Xe {vehicle.bien_so}: diem giao ngoai khu vuc duoc phep')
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
            if nc in needs:
                raise DuLieuLoi(f'Nhu cau xep trung: {nc}')
            needs.add(nc)
            n = all_needs[nc]
            if not (max(0,n.so_luong-MAX_THIEU_HUT)<=qty<=n.so_luong):
                raise DuLieuLoi(f'San luong sai cho {nc}: {qty} / {n.so_luong}')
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
    used = {plan.chuyen.bien_so for plan in selected}
    pending = defaultdict(list)
    for trip in data['chuyen']:
        if trip.bien_so not in used:
            pending[trip.bien_so].append(trip)
    sheet = book.create_sheet('XE_CHUA_XEP')
    sheet.append(['Biển số', 'Tên lái xe', 'Kho', 'Chuyến đăng ký',
                  'Dung tích tổng xe (lít)', 'Khu vực ưu tiên'])
    for plate, trips in sorted(pending.items()):
        vehicle = data['xe'][plate]
        sheet.append([
            plate, ', '.join(sorted({trip.lai_xe for trip in trips if trip.lai_xe})),
            ', '.join(sorted({trip.kho for trip in trips})),
            ', '.join(str(number) for number in sorted({trip.so_chuyen for trip in trips})),
            sum(vehicle.cac_ngan.values()), _chuoi(vehicle.khu_vuc_uu_tien),
        ])
    _style(sheet)
    for col, width in enumerate([14, 26, 24, 18, 24, 50], 1):
        sheet.column_dimensions[sheet.cell(1, col).column_letter].width = width
    sheet.row_dimensions[1].height = 32
    for row in sheet.iter_rows(min_row=2):
        sheet.row_dimensions[row[0].row].height = 38
        for cell in row:
            cell.alignment = Alignment(vertical='center', wrap_text=True)
        row[4].number_format = '#,##0'
    sheet.sheet_view.showGridLines = False
    sheet.print_title_rows = '1:1'
    sheet.print_area = f'A1:F{sheet.max_row}'
    sheet.page_setup.orientation = 'landscape'
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_properties.pageSetUpPr.fitToPage = True


def _ghi_bang_dieu_do(selected, data, source_date, plans=None):
    """Bang theo diem nhan o sheet dau; chi tiet ngan o sheet thu hai."""
    book = Workbook()
    sheet = book.active
    sheet.title = 'CHI_TIET'
    products = list(data['mat_hang'])
    sheet.merge_cells('A1:L1')
    sheet['A1'] = 'BẢNG ĐIỀU ĐỘ XE XĂNG DẦU'
    sheet.merge_cells('A2:L2')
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
               'Dung tích tổng xe (lít)']
    for col, label in enumerate(headers, 1):
        sheet.cell(4, col, label)
    ordered = sorted(selected, key=lambda p: (
        p.luot_xep,
        not bool(_chuoi(data['xe'][p.chuyen.bien_so].khu_vuc_uu_tien)),
        p.chuyen.bien_so, p.chuyen.so_chuyen))
    starts = []
    totals = defaultdict(int)
    for plan in ordered:
        starts.append(sheet.max_row + 1)
        for index, point in enumerate(plan.diem_giao):
            volumes = defaultdict(int)
            for detail in plan.phan_bo_ngan.values():
                if detail['ma_diem_den'] == point:
                    volumes[detail['mat_hang']] += detail['so_luong']
            if set(volumes) - set(products):
                raise DuLieuLoi(f'Diem {point}: mat hang khong co trong tieu de nhu cau')
            region = _chuoi(_cot(data['vi_tri'].get(point, {}), 'Tên cũ'))
            sheet.append([
                plan.chuyen.bien_so if index == 0 else None,
                plan.chuyen.lai_xe, plan.chuyen.so_chuyen, plan.chuyen.kho,
                *(volumes.get(code) or None for code in products),
                point + (' ' + region if region else ''), plan.cu_ly_km,
                _chuoi(data['xe'][plan.chuyen.bien_so].khu_vuc_uu_tien),
                sum(data['xe'][plan.chuyen.bien_so].cac_ngan.values()) if index == 0 else None,
            ])
            for code, volume in volumes.items():
                totals[code] += volume
    last_data = sheet.max_row
    # This workbook is a dispatch snapshot; totals come from the verified allocations.
    sheet.append(['TỔNG CỘNG', None, None, None,
                  *(totals[code] for code in products), None, None, None, None])
    dotted = Side(style='dotted', color='8A8A8A')
    thin = Side(style='thin', color='000000')
    widths = [14, 24, 8, 12, 13, 13, 13, 13, 36, 12, 45, 20]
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
            if cell.column in (3, 4):
                cell.alignment = Alignment(horizontal='center', vertical='center')
    for row in sheet.iter_rows(min_row=5, max_row=last_data):
        sheet.cell(row[0].row, 11).alignment = Alignment(vertical='center', wrap_text=True)
    for row in sheet.iter_rows(min_row=5):
        for cell in row:
            if cell.column in (5, 6, 7, 8, 10, 12):
                cell.number_format = '#,##0'
                cell.alignment = Alignment(horizontal='right', vertical='center')
    for cell in sheet[sheet.max_row]:
        cell.font = Font(name='Times New Roman', size=11, bold=True)
        cell.border = Border(top=thin)
    for row_number in range(5, sheet.max_row + 1):
        sheet.row_dimensions[row_number].height = 38
    for row_number, height in ((1, 28), (2, 23), (3, 20), (4, 32)):
        sheet.row_dimensions[row_number].height = height
    sheet.freeze_panes = 'E5'
    sheet.auto_filter.ref = f'A4:L{last_data}'
    sheet.sheet_view.showGridLines = False
    sheet.print_title_rows = '1:4'
    sheet.print_area = f'A1:L{sheet.max_row}'
    sheet.page_setup.orientation = 'landscape'
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_properties.pageSetUpPr.fitToPage = True

    detail_sheet = book.create_sheet('PHAN_BO_NGAN')
    detail_sheet.append(['Biển số', 'Tên lái xe', 'Chuyến', 'Kho',
                         'Ngăn', 'Mặt hàng', 'Số lít', 'Điểm nhận hàng'])
    for plan in ordered:
        for ng, detail in sorted(plan.phan_bo_ngan.items()):
            point = detail['ma_diem_den']
            region = _chuoi(_cot(data['vi_tri'].get(point, {}), 'Tên cũ'))
            detail_sheet.append([
                plan.chuyen.bien_so, plan.chuyen.lai_xe,
                plan.chuyen.so_chuyen, plan.chuyen.kho, ng,
                data['mat_hang'][detail['mat_hang']], detail['so_luong'],
                point + (' ' + region if region else ''),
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
    detail_sheet.freeze_panes = 'C2'
    detail_sheet.print_title_rows = '1:1'
    detail_sheet.print_area = f'A1:H{detail_sheet.max_row}'
    detail_sheet.page_setup.orientation = 'landscape'
    detail_sheet.page_setup.fitToWidth = 1
    detail_sheet.page_setup.fitToHeight = 0
    detail_sheet.sheet_properties.pageSetUpPr.fitToPage = True
    _ghi_xe_chua_xep(book, selected, data)
    _ghi_nhu_cau_con_lai(book, selected, data, plans or [])
    book.save(OUT / 'CHI_TIET_DIEU_DO.xlsx')
    book.close()


def _ly_do_diem_chua_xep(point, needs, selected, data, plans):
    """Giai thich tu dieu kien da kiem tra; khong doan nguyen nhan cua bo toi uu."""
    active = {trip.bien_so for trip in data['chuyen']}
    earlier_plates = {plan.chuyen.bien_so for plan in selected if plan.luot_xep in (1, 2)}
    fallback_plates = active - earlier_plates
    allowed = {plate for plate in active
               if plate in fallback_plates or not _chuoi(data['xe'][plate].khu_vuc_uu_tien)
               or khop_khu_vuc(plate, point, data)}
    allowed = {plate for plate in allowed if duoc_giao_diem(plate, point)}
    eligible_trips = [trip for trip in data['chuyen'] if trip.bien_so in allowed
                      and any(kho_duoc_cap(trip.kho, need) for need in needs)]
    allowed = {trip.bien_so for trip in eligible_trips}
    if not allowed:
        return 'Không có xe/kho được phép giao.'
    capable = {plate for plate in allowed
               if any(kho_duoc_cap(trip.kho, need)
                      and tim_to_hop_ngan(data['xe'][plate], need)
                      for trip in eligible_trips if trip.bien_so == plate for need in needs)}
    if not capable:
        return 'Không khớp dung tích ngăn.'
    candidates = [plan for plan in plans if point in plan.diem_giao]
    if not candidates:
        trips = [trip for trip in eligible_trips if trip.bien_so in capable]
        if trips and all(trip.so_chuyen == 2 for trip in trips) and all(
                lay_cu_ly(trip.kho, point, data) >= GIOI_HAN_CHUYEN_2 for trip in trips):
            return 'Chuyến 2 vượt giới hạn cự ly.'
        return 'Không có phương án hợp lệ.'
    selected_by_trip = {(plan.chuyen.bien_so, plan.chuyen.so_chuyen): plan for plan in selected}
    assigned = {need_id for plan in selected for need_id in plan.ma_nhu_cau}
    remaining = [plan for plan in candidates if not assigned.intersection(plan.ma_nhu_cau)]
    if not remaining:
        return 'Phương án ghép trùng nhu cầu đã xếp.'
    if all((plan.chuyen.bien_so, plan.chuyen.so_chuyen) in selected_by_trip for plan in remaining):
        return 'Xe phù hợp đã xếp chuyến khác.'
    free = [plan for plan in remaining
            if (plan.chuyen.bien_so, plan.chuyen.so_chuyen) not in selected_by_trip]
    if free and all(plan.chuyen.so_chuyen == 2 for plan in free) and all(
            (first := selected_by_trip.get((plan.chuyen.bien_so, 1))) is None
            or first.cu_ly_km >= GIOI_HAN_CHUYEN_1 for plan in free):
        return 'Chuyến 2 chưa đủ điều kiện.'
    return 'Chưa được chọn theo ưu tiên điều độ.'


def _ghi_nhu_cau_con_lai(book, selected, data, plans):
    """Tat ca diem con thieu: nhu cau goc tru so lit thuc te da xep."""
    delivered = defaultdict(float)
    for plan in selected:
        for allocation in plan.phan_bo_ngan.values():
            delivered[allocation['ma_nhu_cau']] += allocation['so_luong']
    by_point = defaultdict(list)
    for need in data['nhu_cau']:
        remaining = max(0.0, need.so_luong - delivered[need.ma_nhu_cau])
        if remaining > 1e-6:
            by_point[need.ma_diem_den].append((need, remaining))
    products = list(data['mat_hang'])
    sheet = book.create_sheet('NHU_CAU_CHUA_XEP')
    sheet.append(['Mã điểm đến', 'Điểm nhận hàng',
                  *(f"Còn {data['mat_hang'][code]} (lít)" for code in products),
                  'Tổng còn lại (lít)', 'Lý do ngắn gọn'])
    totals = defaultdict(float)
    for point, entries in sorted(by_point.items()):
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
        region = _chuoi(_cot(data['vi_tri'].get(point, {}), 'Tên cũ'))
        sheet.append([point, point + (' ' + region if region else ''),
                      *(volumes.get(code) or None for code in products),
                      sum(volumes.values()), '; '.join(reasons)])
    sheet.append(['TỔNG CỘNG', None, *(totals[code] for code in products),
                  sum(totals.values()), None])
    _style(sheet)
    widths = [16, 34, *([20] * len(products)), 22, 48]
    for col, width in enumerate(widths, 1):
        sheet.column_dimensions[sheet.cell(1, col).column_letter].width = width
    sheet.row_dimensions[1].height = 36
    last_col = len(products) + 4
    for row in sheet.iter_rows(min_row=2):
        sheet.row_dimensions[row[0].row].height = 36
        for cell in row:
            cell.alignment = Alignment(vertical='center', wrap_text=cell.column in (2, last_col))
            if 3 <= cell.column < last_col:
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
    if plans is None:
        plans = [plan for trip in data['chuyen']
                 for plan in tao_phuong_an(trip, data['xe'][trip.bien_so], data['nhu_cau'], data)]
        earlier = [plan for plan in selected if plan.luot_xep != 3]
        used_early = {plan.chuyen.bien_so for plan in earlier}
        assigned_early = {need for plan in earlier for need in plan.ma_nhu_cau}
        remaining = [need for need in data['nhu_cau'] if need.ma_nhu_cau not in assigned_early]
        for trip in data['chuyen']:
            if trip.bien_so not in used_early:
                extra = tao_phuong_an(trip, data['xe'][trip.bien_so], remaining, data,
                                      bo_qua_khu_vuc=True)
                for plan in extra:
                    plan.luot_xep = 3
                plans.extend(extra)
                if len(plans) > MAX_UNG_VIEN:
                    raise DuLieuLoi('Qua gioi han phuong an khi giai thich nhu cau chua xep')
    _ghi_bang_dieu_do(selected, data, data.get('ngay_dieu_do'), plans)


def main():
    data = tai_du_lieu()
    kiem_tra_dau_vao(data)
    allplans = []
    for trip in data['chuyen']:
        plans = tao_phuong_an(trip,data['xe'][trip.bien_so],data['nhu_cau'],data)
        allplans.extend(plans)
        if len(allplans)>MAX_UNG_VIEN:
            raise DuLieuLoi(f'Tong so ung vien vuot {MAX_UNG_VIEN}; can thiet ke sinh ung vien nang cao')
    chosen = toi_uu_dieu_do(allplans,data['chuyen'],data['nhu_cau'],data)
    kiem_tra_ket_qua(chosen,data)
    xuat_ket_qua(chosen, data, allplans)
    print(f'HOAN THANH: {len({point for p in chosen for point in p.diem_giao})} diem nhan, '
          f'{len(chosen)} chuyen, {sum(p.tong_san_luong for p in chosen):,} lit')
    print(f'Ket qua: {OUT}')


if __name__=='__main__':
    try:
        main()
    except (DuLieuLoi,FileNotFoundError) as err:
        print(f'LOI DU LIEU: {err}',file=sys.stderr)
        sys.exit(1)
