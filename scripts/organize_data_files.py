"""data/coupang, data/naver 바로 아래에 올라온 RAW 파일을 월별 폴더(예: 2026-11/)로 옮긴다.

어느 달인지는 파일에 담긴 날짜로 정한다(가장 많은 날짜가 속한 달).
  1) 파일명의 기간: "_20261201-20261206", "_261001~261031" 등
  2) CSV 첫 줄 제목의 기간: "(2026.11.01.~2026.11.30.)"
  3) 파일 안 날짜 칸(날짜 / 기간 / 일별)의 값
이미 월 폴더 안에 있는 파일은 건드리지 않는다. 날짜를 알 수 없는 파일은 그대로 둔다.

사용: python3 scripts/organize_data_files.py [--dry-run]
"""
import csv
import io
import re
import sys
from collections import Counter
from datetime import date, timedelta
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(Path(__file__).resolve().parent))
import build_dashboard_cache as cache  # noqa: E402  (xlsx/xlsb 리더 재사용)

PLATFORMS = ["coupang", "naver"]
EXTENSIONS = {".csv", ".xlsx", ".xls", ".xlsb"}
DATE_COLS = ["날짜", "기간", "일별"]
MONTH_DIR = re.compile(r"^\d{4}-\d{2}$")


def _to_date(s):
    s = s.strip()
    if len(s) == 6:
        s = "20" + s
    try:
        return date(int(s[:4]), int(s[4:6]), int(s[6:8]))
    except ValueError:
        return None


def _range_days(a, b):
    if not a or not b or b < a or (b - a).days > 400:
        return []
    return [a + timedelta(days=i) for i in range((b - a).days + 1)]


def dates_from_name(name):
    m = re.search(r"(?<!\d)(\d{6}|\d{8})\s*[~_-]\s*(\d{6}|\d{8})(?!\d)", name)
    if m:
        return _range_days(_to_date(m.group(1)), _to_date(m.group(2)))
    return []


def _parse_cell_date(v):
    s = str(v).strip()
    m = re.match(r"(\d{4})[.\-/]\s*(\d{1,2})[.\-/]\s*(\d{1,2})", s)
    if m:
        return date(int(m[1]), int(m[2]), int(m[3]))
    m = re.fullmatch(r"(\d{8})(\.0)?", s)
    if m:
        return _to_date(m.group(1))
    m = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{2})", s)
    if m:
        return date(2000 + int(m[3]), int(m[1]), int(m[2]))
    try:
        f = float(s)
        if 20000 < f < 80000:  # 엑셀 날짜 일련번호
            return date(1899, 12, 30) + timedelta(days=int(f))
    except ValueError:
        pass
    return None


def dates_from_content(path):
    if path.suffix.lower() == ".csv":
        data = path.read_bytes()
        text = None
        for enc in ("utf-8-sig", "cp949"):
            try:
                text = data.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            return []
        lines = text.splitlines()
        if not lines:
            return []
        m = re.search(r"(\d{4})\.\s*(\d{1,2})\.\s*(\d{1,2})\.?\s*~\s*(\d{4})\.\s*(\d{1,2})\.\s*(\d{1,2})", lines[0])
        if m:
            return _range_days(date(int(m[1]), int(m[2]), int(m[3])), date(int(m[4]), int(m[5]), int(m[6])))
        if lines[0].count(",") <= 1:
            lines = lines[1:]
        rows = list(csv.DictReader(io.StringIO("\n".join(lines))))
        col = next((c for c in DATE_COLS if rows and c in rows[0]), None)
        return [d for d in (_parse_cell_date(r.get(col, "")) for r in rows) if d] if col else []
    if path.suffix.lower() in (".xlsx", ".xlsb"):
        try:
            rows = cache.read_xlsb_rows(path) if path.suffix.lower() == ".xlsb" else cache.read_xlsx_rows(path)
        except Exception:
            return []
        if not rows:
            return []
        header = {i: str(h).strip() for i, h in rows[0].items()}
        col = next((i for i, h in header.items() if h in DATE_COLS), None)
        if col is None:
            return []
        return [d for d in (_parse_cell_date(r.get(col, "")) for r in rows[1:] if r) if d]
    return []


def month_of(path):
    days = dates_from_name(path.name) or dates_from_content(path)
    if not days:
        return None
    return Counter(f"{d.year:04d}-{d.month:02d}" for d in days).most_common(1)[0][0]


def main():
    dry = "--dry-run" in sys.argv
    moved = 0
    for platform in PLATFORMS:
        base = ROOT / "data" / platform
        if not base.exists():
            continue
        for f in sorted(base.iterdir()):
            if not f.is_file() or f.suffix.lower() not in EXTENSIONS:
                continue
            month = month_of(f)
            if not month:
                print(f"skip (날짜를 알 수 없음): {f.relative_to(ROOT)}")
                continue
            dest = base / month / f.name
            print(f"{'(dry) ' if dry else ''}{f.relative_to(ROOT)} -> {dest.relative_to(ROOT)}")
            if not dry:
                dest.parent.mkdir(exist_ok=True)
                if dest.exists():
                    dest.unlink()  # 같은 달 같은 이름 = 다시 올린 파일로 보고 새 파일로 교체
                f.rename(dest)
            moved += 1
    print(f"{moved} file(s) {'to move' if dry else 'moved'}")


if __name__ == "__main__":
    main()
