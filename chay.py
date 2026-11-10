"""Chay toan bo quy trinh dieu do tu thu muc input.

Thu muc input can co:
  - NXT_WH_TCAT.xlsx
  - PTS hom nay (ten bat dau bang PTS, khong phai dung PTS.xlsx, vd: PTS 06.11.xlsx)
  - PTS.xlsx (PTS ngay mai, dung cho buoc 2)
  - khach.xlsx

Chay: python chay.py
Hoac: chay.bat
"""
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
INPUT = ROOT / 'input'
BUOC1 = ROOT / 'xuly_buoc1'


def tim_file(pattern, mo_ta):
    """Tim file trong thu muc input."""
    found = sorted(INPUT.glob(pattern))
    if not found:
        raise FileNotFoundError(f'Khong tim thay {mo_ta} trong thu muc input.')
    return found


def tim_pts_homnay():
    """Tim PTS hom nay: file PTS*.xlsx nhung KHONG phai PTS.xlsx."""
    candidates = [p for p in INPUT.glob('PTS*.xlsx')
                  if p.name.upper() != 'PTS.XLSX' and not p.name.startswith('~$')]
    if not candidates:
        raise FileNotFoundError(
            'Khong tim thay PTS hom nay trong thu muc input.\n'
            'PTS hom nay phai co ten bat dau bang PTS nhung khong dung PTS.xlsx\n'
            'Vi du: PTS 06.11.xlsx, PTS_homnay.xlsx')
    if len(candidates) > 1:
        # Lay file moi nhat
        candidates.sort(key=lambda p: p.stat().st_mtime)
        print(f'  Co {len(candidates)} file PTS*, lay file moi nhat: {candidates[-1].name}')
    return candidates[-1]


def tim_pts_ngaymai():
    """Tim PTS ngay mai: PTS.xlsx."""
    f = INPUT / 'PTS.xlsx'
    if not f.is_file():
        raise FileNotFoundError(
            'Khong tim thay PTS.xlsx (PTS ngay mai) trong thu muc input.')
    return f


def chay_python(script, args=None, cwd=None):
    """Chay script Python, in output, raise neu loi."""
    cmd = [sys.executable, str(script)]
    if args:
        cmd.extend(args)
    result = subprocess.run(cmd, cwd=str(cwd or script.parent),
                            capture_output=False)
    if result.returncode != 0:
        raise RuntimeError(f'{script.name} that bai (exit code {result.returncode})')


def main():
    print('=' * 60)
    print('  CHAY TOAN BO QUY TRINH DIEU DO')
    print('=' * 60)

    # Kiem tra thu muc input
    if not INPUT.is_dir():
        print(f'LOI: Khong co thu muc input. Tao thu muc {INPUT}')
        INPUT.mkdir(exist_ok=True)
        return 1

    # Tim cac file dau vao
    print('\n--- Kiem tra file dau vao ---')
    try:
        nxt = tim_file('NXT_WH_TCAT.xlsx', 'NXT_WH_TCAT.xlsx')[0]
        pts_homnay = tim_pts_homnay()
        pts_ngaymai = tim_pts_ngaymai()
        khach = INPUT / 'khach.xlsx'
        if not khach.is_file():
            print('  Khong co khach.xlsx -> bo qua nhu cau khach hang.')
            khach = None
    except FileNotFoundError as e:
        print(f'LOI: {e}')
        return 1

    print(f'  NXT_WH_TCAT : {nxt.name}')
    print(f'  PTS hom nay : {pts_homnay.name}')
    print(f'  PTS ngay mai: {pts_ngaymai.name}')
    if khach:
        print(f'  Khach       : {khach.name}')

    # ================================================================
    # BUOC 1: xuly_buoc1 - chuyen NXT va dien nhap hom nay
    # ================================================================
    print('\n' + '=' * 60)
    print('  BUOC 1: Xu ly ton kho cua hang')
    print('=' * 60)

    # Copy NXT vao xuly_buoc1
    nxt_dest = BUOC1 / 'NXT_WH_TCAT.xlsx'
    print(f'\n  Copy {nxt.name} -> xuly_buoc1/')
    shutil.copy2(nxt, nxt_dest)

    # Copy PTS hom nay vao xuly_buoc1
    pts_homnay_dest = BUOC1 / pts_homnay.name
    print(f'  Copy {pts_homnay.name} -> xuly_buoc1/')
    shutil.copy2(pts_homnay, pts_homnay_dest)

    # Chay chuyen_nxt.py
    print('\n--- Chay chuyen_nxt.py ---')
    chay_python(BUOC1 / 'chuyen_nxt.py', cwd=BUOC1)

    # Chay dien_nhap_homnay.py
    print('\n--- Chay dien_nhap_homnay.py ---')
    chay_python(BUOC1 / 'dien_nhap_homnay.py', cwd=BUOC1)

    # Copy tonkhocuahang.xlsx tu xuly_buoc1 ra E:\dieudo
    tonkho_src = BUOC1 / 'tonkhocuahang.xlsx'
    tonkho_dest = ROOT / 'tonkhocuahang.xlsx'
    if not tonkho_src.is_file():
        print('LOI: xuly_buoc1 khong xuat ra tonkhocuahang.xlsx')
        return 1
    print(f'\n  Copy tonkhocuahang.xlsx -> {ROOT.name}/')
    shutil.copy2(tonkho_src, tonkho_dest)

    # ================================================================
    # BUOC 2: loc nhu cau + sap xep xe
    # ================================================================
    print('\n' + '=' * 60)
    print('  BUOC 2: Loc nhu cau va sap xep xe')
    print('=' * 60)

    # Copy PTS ngay mai thanh PTS.xlsx o E:\dieudo
    pts_dest = ROOT / 'PTS.xlsx'
    print(f'\n  Copy PTS.xlsx (ngay mai) -> {ROOT.name}/')
    shutil.copy2(pts_ngaymai, pts_dest)

    # Copy khach.xlsx neu co
    if khach:
        khach_dest = ROOT / 'khach.xlsx'
        print(f'  Copy khach.xlsx -> {ROOT.name}/')
        shutil.copy2(khach, khach_dest)

    # Chay loc_nhu_cau.py
    print('\n--- Chay loc_nhu_cau.py ---')
    loc_args = []
    if khach:
        loc_args = ['--khach', str(ROOT / 'khach.xlsx')]
    chay_python(ROOT / 'loc_nhu_cau.py', args=loc_args, cwd=ROOT)

    # Chay sx.py
    print('\n--- Chay sx.py ---')
    chay_python(ROOT / 'sx.py', cwd=ROOT)

    # ================================================================
    print('\n' + '=' * 60)
    print('  HOAN THANH TOAN BO QUY TRINH!')
    print('  Ket qua trong thu muc OUTPUT/')
    print('=' * 60)
    return 0


if __name__ == '__main__':
    try:
        code = main()
    except Exception as e:
        print(f'\nLOI: {e}')
        code = 1
    input('\nNhan Enter de dong...')
    sys.exit(code)
