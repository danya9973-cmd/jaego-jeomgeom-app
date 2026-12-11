"""업로드한 파일을 재고점검.py가 읽는 폴더 구조로 놓고 실행한다. (스트림릿과 무관한 부분)"""
import datetime as dt
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
from pathlib import Path

ROOT = Path(__file__).resolve().parent
코드파일 = ["재고점검.py", "재고기준.yaml"]


def nfc(s):
    return unicodedata.normalize("NFC", s)


def _d8(s):
    return dt.date(int(s[:4]), int(s[4:6]), int(s[6:]))


def 분류(이름):
    """파일명 → (종류, 놓을 상대경로, 날짜) 또는 None."""
    n = nfc(이름)
    if n == "물류관리.xlsx":
        return "품목(물류관리)", n, None
    if n == "신규품목_구매팀.xlsx":
        return "신규품목(구매팀)", n, None
    if m := re.fullmatch(r"WMS_재고현황_로트별_(\d{8})\.xlsx", n):
        d = _d8(m.group(1))
        return "재고현황", f"받은파일/{d}/{n}", d
    if m := re.fullmatch(r"구매_발주잔량_(\d{8})\.xlsx", n):
        d = _d8(m.group(1))
        return "발주잔량", f"받은파일/{d}/{n}", d
    if m := re.fullmatch(r"WMS_수불내역_(\d{8})_(\d{8})\.csv", n):
        # 수불은 끝 날짜 다음 날(기준일) 폴더에 들어온다
        d = _d8(m.group(2)) + dt.timedelta(days=1)
        return "수불", f"받은파일/{d}/{n}", d
    if m := re.fullmatch(r"재고점검_(\d{4}-\d{2}-\d{2})\.xlsx", n):
        d = dt.date.fromisoformat(m.group(1))
        return "지난 결과", f"출력/{n}", d
    return None


def 점검(files, T):
    """files: {이름: bytes}. 기준일 T에 필요한 파일이 있는지 본다. (빠진 것, 경고) 반환."""
    분 = [분류(n) for n in files]
    분 = [x for x in 분 if x]
    빠짐, 경고 = [], []
    if not any(k == "품목(물류관리)" for k, _, _ in 분):
        빠짐.append("물류관리.xlsx")
    if not any(k == "재고현황" and d == T for k, _, d in 분):
        빠짐.append(f"WMS_재고현황_로트별_{T:%Y%m%d}.xlsx")
    if not any(k == "발주잔량" and d == T for k, _, d in 분):
        빠짐.append(f"구매_발주잔량_{T:%Y%m%d}.xlsx")
    수불 = [d for k, _, d in 분 if k == "수불" and d <= T]
    if not 수불:
        빠짐.append(f"WMS_수불내역_<시작>_{T - dt.timedelta(days=1):%Y%m%d}.csv")
    elif T not in 수불:
        경고.append(f"끝 날짜가 {T - dt.timedelta(days=1):%Y-%m-%d}인 수불 파일이 없습니다 (지난 주 수불만 있음)")
    if T.weekday() != 0:
        경고.append(f"{T}은 월요일이 아닙니다")
    return 빠짐, 경고


def 실행(files, T, 이전폴더=None):
    """새 임시 폴더를 만들어 코드와 파일을 놓고 재고점검.py를 돌린다. (폴더, 종료코드, stdout, stderr)"""
    if 이전폴더 and Path(이전폴더).exists():
        shutil.rmtree(이전폴더, ignore_errors=True)
    w = Path(tempfile.mkdtemp(prefix="재고점검_"))
    for f in 코드파일:
        shutil.copy2(ROOT / f, w / f)
    for 이름, data in files.items():
        x = 분류(이름)
        if not x:
            continue
        p = w / x[1]
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_bytes(data)
    (w / "출력").mkdir(exist_ok=True)
    r = subprocess.run([sys.executable, "재고점검.py", T.isoformat()], cwd=w, capture_output=True, text=True)
    return w, r.returncode, r.stdout, r.stderr
