#!/usr/bin/env python3
"""쿠팡 키워드 단위 raw(PA 키워드 리포트)를 대시보드용으로 미리 합쳐 둔다.

쿠팡 PA 키워드 리포트는 한 파일에 수십만 행(키워드별)이 들어있어서,
브라우저가 이 xlsb/xlsx를 통째로 해석하는 순간 메모리가 수백 MB 이상
필요해지고 모바일에서는 탭이 죽거나 무한로딩이 된다. 대시보드(표1~4)는
키워드 단위가 필요 없으므로, 여기서 키워드만 합친 작은 JSON을
data/cache/ 에 만들어 두고 대시보드는 그 JSON만 읽는다.

"쿠팡 상품광고 RAW 다운받기"(CE_RAW/MX_RAW는 원본 1행 = 1행)는 키워드 단위가
필요하지만, CE PA 같은 큰 xlsb는 브라우저의 SheetJS가 아예 읽어내지
못한다(수 분 동안 멈추거나 데이터가 빠짐). 그래서 다운로드에 쓰는
컬럼만 남긴, 행은 원본 그대로인 JSON(<이름>.full.json)도 같이 만든다.

폴더 이름이 "_"로 시작하면 GitHub Pages(Jekyll)가 배포에서 빼버리므로
반드시 "_" 없이 둔다.

외부 패키지 없이(표준 라이브러리만으로) xlsb/xlsx를 읽는다.
"""
import json
import re
import struct
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SRC_DIR = ROOT / "data" / "coupang"
CACHE_DIR = ROOT / "data" / "cache" / "coupang"

KEYWORD_COL = "키워드"
# 대시보드가 쓰는 차원(날짜/품목 조회 키/표4 상품명)은 그대로 두고 키워드만 합친다.
# "광고 노출 지면"(검색/비검색/외부 채널)은 광고 상품별 데이터 표의 노출 지면별 성과용.
GROUP_COLS = ["날짜", "캠페인 ID", "캠페인명", "광고그룹", "광고집행 옵션ID", "광고집행 상품명", "광고 노출 지면"]
METRIC_COLS = ["광고비", "노출수", "클릭수", "직접 판매수량(1일)", "직접 전환매출액(1일)"]

# 다운로드(CE_RAW/MX_RAW, 쿠팡_RAW, 쿠팡_전환상품_RAW, 쿠팡 키워드_RAW, 누적파일)와
# 품목 분류에 쓰는 컬럼만 남긴다. "광고유형"(매출 최적화/수동 성과형)은 누적파일 시트용. 행은 합치지 않고 원본 그대로 둔다.
FULL_TEXT_COLS = ["날짜", "캠페인 ID", "캠페인명", "광고그룹", "광고집행 옵션ID", "광고집행 상품명", "키워드", "광고유형", "광고 노출 지면"]
FULL_METRIC_COLS = [
    "광고비", "노출수", "클릭수",
    "총 판매수량(1일)", "직접 판매수량(1일)", "총 전환매출액(1일)", "직접 전환매출액(1일)",
    "총 판매수량(14일)", "직접 판매수량(14일)", "총 전환매출액(14일)", "직접 전환매출액(14일)",
]

# 대시보드 "캠페인별 월간 상위 키워드" 표용: 월+캠페인+키워드로 합친 뒤
# 캠페인·월마다 광고비 상위 KEYWORD_TOP_N개만 남긴다(키워드 전체를 넣으면
# 로딩이 느려지므로).
KEYWORD_TOP_N = 20

NS = {"a": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


# ---------- xlsb (BIFF12) ----------

def _read_type(buf, pos):
    b0 = buf[pos]
    if b0 & 0x80:
        return (b0 & 0x7F) | ((buf[pos + 1] & 0x7F) << 7), pos + 2
    return b0, pos + 1


def _read_len(buf, pos):
    result, shift = 0, 0
    while True:
        b = buf[pos]
        pos += 1
        result |= (b & 0x7F) << shift
        if not b & 0x80:
            return result, pos
        shift += 7


def _records(buf):
    pos, n = 0, len(buf)
    while pos < n:
        rtype, pos = _read_type(buf, pos)
        rlen, pos = _read_len(buf, pos)
        yield rtype, buf[pos:pos + rlen]
        pos += rlen


def _wide_string(payload, pos):
    cch = struct.unpack_from("<I", payload, pos)[0]
    return payload[pos + 4:pos + 4 + cch * 2].decode("utf-16-le")


def _rk(rk):
    val = rk >> 2
    if rk & 2:
        num = val - (1 << 30) if val & (1 << 29) else val
    else:
        num = struct.unpack("<d", struct.pack("<Q", (rk & 0xFFFFFFFC) << 32))[0]
    return num / 100 if rk & 1 else num


def _first_sheet_path(z, workbook_name, rels_name, is_binary):
    rels = ET.fromstring(z.read(rels_name))
    targets = {r.get("Id"): r.get("Target") for r in rels}
    if is_binary:
        for rtype, payload in _records(z.read(workbook_name)):
            if rtype == 156:  # BrtBundleSh: hsState(4) iTabID(4) strRelID name
                rel_id = _wide_string(payload, 8)
                break
        else:
            raise ValueError("시트를 찾을 수 없습니다")
    else:
        wb = ET.fromstring(z.read(workbook_name))
        rel_id = wb.find("a:sheets/a:sheet", NS).get(f"{{{REL_NS}}}id")
    target = targets[rel_id].lstrip("/")
    return target if target.startswith("xl/") else "xl/" + target


def read_xlsb_rows(path):
    z = zipfile.ZipFile(path)
    sst = []
    if "xl/sharedStrings.bin" in z.namelist():
        for rtype, payload in _records(z.read("xl/sharedStrings.bin")):
            if rtype == 19:  # BrtSSTItem: flags(1) + XLWideString
                sst.append(_wide_string(payload, 1))
    sheet = _first_sheet_path(z, "xl/workbook.bin", "xl/_rels/workbook.bin.rels", True)
    rows, cur = [], None
    for rtype, p in _records(z.read(sheet)):
        if rtype == 0:  # BrtRowHdr
            cur = {}
            rows.append(cur)
            continue
        if cur is None or rtype not in (2, 4, 5, 6, 7, 8, 9, 10):
            continue
        col = struct.unpack_from("<I", p, 0)[0]
        if rtype == 2:
            cur[col] = _rk(struct.unpack_from("<I", p, 8)[0])
        elif rtype in (5, 9):  # BrtCellReal / BrtFmlaNum
            cur[col] = struct.unpack_from("<d", p, 8)[0]
        elif rtype == 7:
            cur[col] = sst[struct.unpack_from("<I", p, 8)[0]]
        elif rtype in (6, 8):  # BrtCellSt / BrtFmlaString
            cur[col] = _wide_string(p, 8)
        elif rtype in (4, 10):  # BrtCellBool / BrtFmlaBool
            cur[col] = bool(p[8])
    return rows


# ---------- xlsx ----------

def _col_index(ref):
    n = 0
    for ch in ref:
        if not ch.isalpha():
            break
        n = n * 26 + ord(ch.upper()) - 64
    return n - 1


def read_xlsx_rows(path):
    z = zipfile.ZipFile(path)
    sst = []
    if "xl/sharedStrings.xml" in z.namelist():
        for si in ET.fromstring(z.read("xl/sharedStrings.xml")).findall("a:si", NS):
            sst.append("".join(t.text or "" for t in si.iter(f"{{{NS['a']}}}t")))
    sheet = _first_sheet_path(z, "xl/workbook.xml", "xl/_rels/workbook.xml.rels", False)
    rows = []
    for row in ET.fromstring(z.read(sheet)).iter(f"{{{NS['a']}}}row"):
        cur = {}
        for c in row.findall("a:c", NS):
            t = c.get("t")
            v = c.find("a:v", NS)
            if t == "inlineStr":
                cur[_col_index(c.get("r"))] = "".join(x.text or "" for x in c.iter(f"{{{NS['a']}}}t"))
                continue
            if v is None or v.text is None:
                continue
            if t == "s":
                val = sst[int(v.text)]
            elif t in ("str", "e"):
                val = v.text
            elif t == "b":
                val = v.text == "1"
            else:
                val = float(v.text)
                if val.is_integer():
                    val = int(val)
            cur[_col_index(c.get("r"))] = val
        rows.append(cur)
    return rows


# ---------- 합치기 ----------

def _clean(v):
    # xlsb는 같은 ID가 RK(정수)/Real(실수)로 섞여 저장될 수 있어서 정수로 맞춘다.
    if isinstance(v, float) and v.is_integer():
        return int(v)
    return v


def _num(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return v
    try:
        return float(str(v).replace(",", "").strip())
    except ValueError:
        return None


def _metric_value(x):
    return int(x) if float(x).is_integer() else round(x, 4)


def _encode(n_cols):
    """상품명처럼 긴 값이 수만 행에 반복되므로, 문자 컬럼은 컬럼별 사전(dicts)에
    한 번만 저장하고 행에는 그 번호만 넣는다."""
    dicts = [[] for _ in range(n_cols)]
    lookup = [{} for _ in range(n_cols)]

    def encode(key):
        out = []
        for j, v in enumerate(key):
            idx = lookup[j].get(v)
            if idx is None:
                idx = lookup[j][v] = len(dicts[j])
                dicts[j].append(v)
            out.append(idx)
        return out

    return dicts, encode


def _month_of(v):
    """날짜 값 -> "YYYY-MM". 20261001(숫자), "2026-10-01"/"2026.10.01"(글자),
    엑셀 날짜 일련번호를 모두 처리한다. 모르면 None."""
    import re
    from datetime import date, timedelta
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        n = int(v)
        if 19000101 <= n <= 29991231:
            return f"{n // 10000:04d}-{n // 100 % 100:02d}"
        if 1 <= n < 100000:  # 엑셀 날짜 일련번호
            d = date(1899, 12, 30) + timedelta(days=n)
            return f"{d.year:04d}-{d.month:02d}"
        return None
    m = re.match(r"\s*(\d{4})[-./]?(\d{1,2})", str(v))
    return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}" if m else None


def _keyword_text(v):
    """키워드 값. 빈 칸과 "-"(MX 리포트의 키워드 없음 표기)는 ""로 맞춘다."""
    t = str(_clean(v) if v is not None else "").strip()
    return "" if t in ("-", "None") else t


PLACEMENT_COL = "광고 노출 지면"


def _placement_keyword_label(placement):
    """키워드가 없는 행의 노출 지면 표기. 비검색 영역 -> "비검색 영역",
    "오디언스 플러스(외부 채널) - Product Ad" -> "외부 채널". 그 외는 ""."""
    p = str(_clean(placement) if placement is not None else "")
    if "비검색" in p:
        return "비검색 영역"
    if "외부 채널" in p or "오디언스" in p:
        return "외부 채널"
    return ""


NO_KEYWORD_LABELS = {"", "비검색 영역", "외부 채널"}


def build_keyword_cache(rows, index, meta):
    """월+캠페인ID+캠페인명+키워드로 합친 뒤, 캠페인·월마다 전환매출 발생/미발생
    키워드를 각각 광고비 상위 KEYWORD_TOP_N개만 남긴 키워드 캐시."""
    metric_cols = [c for c in METRIC_COLS if c in index]
    groups = {}
    for r in rows[1:]:
        if not r:
            continue
        month = _month_of(r.get(index["날짜"]))
        if not month:
            continue
        key = (
            month,
            _clean(r.get(index.get("캠페인 ID"), "")),
            _clean(r.get(index.get("캠페인명"), "")),
            _keyword_text(r.get(index[KEYWORD_COL], ""))
            or _placement_keyword_label(r.get(index[PLACEMENT_COL]) if PLACEMENT_COL in index else None),
        )
        acc = groups.get(key)
        if acc is None:
            acc = groups[key] = [0] * len(metric_cols)
        for j, c in enumerate(metric_cols):
            n = _num(r.get(index[c]))
            if n is not None:
                acc[j] += n
    by_campaign = {}
    for key, acc in groups.items():
        by_campaign.setdefault(key[:3], []).append((key, acc))
    cost_i = metric_cols.index("광고비") if "광고비" in metric_cols else 0
    rev_col = "직접 전환매출액(1일)"
    rev_i = metric_cols.index(rev_col) if rev_col in metric_cols else cost_i
    kept = []
    for items in by_campaign.values():
        items.sort(key=lambda kv: -kv[1][cost_i])
        # 키워드가 빈 행(비검색 영역 등 검색어 없이 노출)은 순위와 별개로 항상
        # 남기고, 실제 키워드는 전환매출 발생/미발생 각각 광고비 상위
        # KEYWORD_TOP_N개를 남긴다(대시보드 표의 발생/미발생 필터용).
        # 키워드 없는 행은 노출 지면으로 "비검색 영역"/"외부 채널" 표기.
        kept.extend([kv for kv in items if kv[0][3] in NO_KEYWORD_LABELS])
        real = [kv for kv in items if kv[0][3] not in NO_KEYWORD_LABELS]
        kept.extend([kv for kv in real if kv[1][rev_i] > 0][:KEYWORD_TOP_N])
        kept.extend([kv for kv in real if not kv[1][rev_i] > 0][:KEYWORD_TOP_N])
    columns = ["월", "캠페인 ID", "캠페인명", KEYWORD_COL]
    dicts, encode = _encode(len(columns))
    out = [encode(key) + [_metric_value(x) for x in acc] for key, acc in kept]
    return {
        "v": 1, **meta, "topN": KEYWORD_TOP_N,
        "groupColumns": columns, "metricColumns": metric_cols,
        "dicts": dicts, "rows": out,
    }


# 같은 캠페인·같은 날짜가 여러 파일에 있으면(월간 파일 11/1~11/30과 주간 파일
# 11/30~12/6이 겹치는 11/30 등) 파일 이름순으로 먼저 나온 파일의 행만 쓴다.
# 행 단위가 아니라 "캠페인 ID + 날짜" 단위로 통째로 고른다 - 내보낸 시점·양식에 따라
# 같은 날의 행이 조금씩 다르게 쪼개지거나(키워드 빈칸 vs "-" 등) 늦게 잡힌 전환이
# 더해질 수 있어서. 대시보드(assets/app.js의 dedupeRowsAcrossFiles)도 같은 규칙.


def _day_key(v):
    digits = re.sub(r"\D", "", str(_clean(v)))
    return digits[:8]


def build_caches(path, seen_keys=None):
    """(대시보드용 합친 캐시, 다운로드용 전체 행 캐시, 키워드 상위 캐시)를
    돌려준다. 키워드 리포트가 아니면 (None, None, None)."""
    path = path.resolve()
    rows = read_xlsb_rows(path) if path.suffix.lower() == ".xlsb" else read_xlsx_rows(path)
    if not rows:
        return None, None, None
    header = {i: str(h).strip() for i, h in rows[0].items() if str(h).strip()}
    index = {name: i for i, name in header.items()}
    if KEYWORD_COL not in index:
        return None, None, None  # 키워드 단위 리포트가 아니면 원본이 이미 가벼우므로 그대로 둔다
    if seen_keys is not None and "캠페인 ID" in index and "날짜" in index:
        ci, di = index["캠페인 ID"], index["날짜"]
        own = set()
        kept_rows = [rows[0]]
        dup = 0
        for r in rows[1:]:
            if not r:
                continue
            key = (str(_clean(r.get(ci, ""))).split(".")[0], _day_key(r.get(di, "")))
            if key in seen_keys:
                dup += 1
                continue
            own.add(key)
            kept_rows.append(r)
        seen_keys |= own
        if dup:
            print(f"{path.name}: 앞선 파일과 겹치는 캠페인·날짜 행 {dup}개 제외")
        rows = kept_rows
    meta = {
        "source": path.relative_to(ROOT).as_posix(),
        "sourceSize": path.stat().st_size,
        "sourceRows": len(rows) - 1,
    }

    # 대시보드용: 키워드만 합친다.
    group_cols = [c for c in GROUP_COLS if c in index]
    metric_cols = [c for c in METRIC_COLS if c in index]
    groups = {}
    for r in rows[1:]:
        if not r:
            continue
        key = tuple(_clean(r.get(index[c], "")) for c in group_cols)
        acc = groups.get(key)
        if acc is None:
            acc = groups[key] = [0] * len(metric_cols)
        for j, c in enumerate(metric_cols):
            n = _num(r.get(index[c]))
            if n is not None:
                acc[j] += n
    dicts, encode = _encode(len(group_cols))
    dash_rows = [encode(key) + [_metric_value(x) for x in acc] for key, acc in groups.items()]
    dashboard = {
        "v": 2, **meta,
        "groupColumns": group_cols, "metricColumns": metric_cols,
        "dicts": dicts, "rows": dash_rows,
    }

    # 다운로드용: 행은 그대로, 필요한 컬럼만.
    text_cols = [c for c in FULL_TEXT_COLS if c in index]
    full_metric_cols = [c for c in FULL_METRIC_COLS if c in index]
    fdicts, fencode = _encode(len(text_cols))
    full_rows = []
    for r in rows[1:]:
        if not r:
            continue
        encoded = fencode(tuple(_clean(r.get(index[c], "")) for c in text_cols))
        for c in full_metric_cols:
            n = _num(r.get(index[c]))
            encoded.append(None if n is None else _metric_value(n))
        full_rows.append(encoded)
    full = {
        "v": 2, **meta,
        "groupColumns": text_cols, "metricColumns": full_metric_cols,
        "dicts": fdicts, "rows": full_rows,
    }
    return dashboard, full, build_keyword_cache(rows, index, meta)


CACHE_SUFFIX = {"dashboard": ".json", "full": ".full.json", "keywords": ".keywords.json"}


def cache_path_for(src, kind="dashboard"):
    # 원본이 월 폴더(data/coupang/2026-11/...)에 있으면 캐시도 같은 하위 폴더에 둔다.
    rel_dir = src.resolve().parent.relative_to(SRC_DIR.resolve())
    return CACHE_DIR / rel_dir / (src.name + CACHE_SUFFIX[kind])


def source_files():
    """data/coupang 아래(월 폴더 포함) 엑셀 파일. 순서는 상대 경로 글자순 - 대시보드
    manifest 순서와 같아야 파일 간 중복 날짜 처리 규칙이 일치한다."""
    files = [p for p in SRC_DIR.rglob("*") if p.is_file() and p.suffix.lower() in (".xlsb", ".xlsx")]
    return sorted(files, key=lambda p: p.relative_to(SRC_DIR).as_posix())


def _write(dest, data):
    dest.write_text(json.dumps(data, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")


def main():
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    wanted = set()
    seen_keys = set()
    for src in source_files():
        try:
            dashboard, full, keywords = build_caches(src, seen_keys)
        except Exception as e:  # DRM이 걸린 파일 등: 이 파일만 건너뛰고 나머지는 계속 만든다
            print(f"skipped {src.name}: 읽을 수 없는 파일 ({type(e).__name__}: {e})")
            continue
        if dashboard is None:
            continue
        for data, kind in ((dashboard, "dashboard"), (full, "full"), (keywords, "keywords")):
            dest = cache_path_for(src, kind)
            dest.parent.mkdir(parents=True, exist_ok=True)
            wanted.add(dest.resolve())
            _write(dest, data)
            print(f"{dest.name}: {data['sourceRows']} rows -> {len(data['rows'])} rows ({dest.stat().st_size // 1024}KB)")
    # 원본이 지워진 캐시는 같이 지운다.
    for old in CACHE_DIR.rglob("*.json"):
        if old.resolve() not in wanted:
            old.unlink()
            print(f"removed stale cache {old.relative_to(CACHE_DIR).as_posix()}")
    for d in sorted((p for p in CACHE_DIR.rglob("*") if p.is_dir()), key=lambda p: -len(p.parts)):
        if not any(d.iterdir()):
            d.rmdir()


if __name__ == "__main__":
    main()
