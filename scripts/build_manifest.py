#!/usr/bin/env python3
"""data/ 폴더 안의 csv/xlsx/xlsb 파일 목록을 data/manifest.json 으로 만든다.

리포트 웹페이지(index.html)는 정적 파일이라 폴더 목록을 직접 읽을 수 없기
때문에, 이 스크립트가 만든 manifest.json 을 보고 어떤 파일이 있는지 안다.
data/coupang, data/naver 에 csv/xlsx/xlsb 를 새로 올릴 때마다 GitHub Actions
(.github/workflows/update-manifest.yml) 가 이 스크립트를 자동으로 실행한다.
"""
import json
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = ROOT / "data"
INDEX_DIR = ROOT / "INDEX"
REPORT_FORM_DIR = ROOT / "리포트양식"
PLATFORMS = ["coupang", "naver"]
PATTERNS = ["*.csv", "*.xlsx", "*.xls", "*.xlsb"]
INDEX_PATTERNS = ["*.xlsb", "*.xlsx", "*.xls"]
REPORT_FORM_PATTERNS = ["*.xlsb", "*.xlsx", "*.xls"]


def unreadable_reason(path):
    """대시보드가 열 수 없는 파일이면 이유를, 괜찮으면 None을 돌려준다.
    회사 문서보안(DRM)이 걸린 채로 올라온 엑셀은 내용이 암호화돼 있어서
    읽을 수 없다(첫 부분이 "<## NASCA DRM FILE ..." 등)."""
    with open(path, "rb") as fh:
        head = fh.read(64)
    if b"DRM" in head[:40] and not head.startswith(b"PK"):
        return "DRM(문서보안)이 걸려 있어 열 수 없습니다. DRM을 해제한 파일로 다시 올려주세요."
    if path.suffix.lower() in (".xlsx", ".xlsb") and not zipfile.is_zipfile(path):
        return "엑셀 파일로 열 수 없습니다(암호·보안이 걸렸거나 손상된 파일). 다시 저장해서 올려주세요."
    return None


def collect(dir_path, patterns, recursive=False):
    """파일 목록. recursive=True면 월 폴더(예: data/coupang/2026-11/) 안까지 찾고,
    상대 경로 글자순으로 정렬한다(월 폴더 -> 파일명 순)."""
    if not dir_path.exists():
        return []
    finder = dir_path.rglob if recursive else dir_path.glob
    return sorted(
        {p for pattern in patterns for p in finder(pattern) if p.is_file()},
        key=lambda p: p.relative_to(dir_path).as_posix(),
    )


def build():
    files = []
    skipped_files = []
    for platform in PLATFORMS:
        for data_path in collect(DATA_DIR / platform, PATTERNS, recursive=True):
            reason = unreadable_reason(data_path)
            if reason:
                # 목록에서 빼서 대시보드가 읽다 멈추지 않게 하고, 화면에 안내한다.
                skipped_files.append(
                    {
                        "platform": platform,
                        "name": data_path.name,
                        "path": data_path.relative_to(ROOT).as_posix(),
                        "size": data_path.stat().st_size,
                        "reason": reason,
                    }
                )
                print(f"skipped (unreadable): {data_path.name} - {reason}")
                continue
            entry = {
                "platform": platform,
                "name": data_path.name,
                "path": data_path.relative_to(ROOT).as_posix(),
                "size": data_path.stat().st_size,
            }
            # scripts/build_dashboard_cache.py가 만든 캐시가 있으면 브라우저는
            # 원본 대신 이걸 읽는다. cache = 키워드를 미리 합친 대시보드용,
            # fullCache = 행은 원본 그대로에 다운로드용 컬럼만 남긴 것.
            # (폴더명이 "_"로 시작하면 GitHub Pages가 배포하지 않으므로 "cache")
            cache_dir = DATA_DIR / "cache" / platform / data_path.parent.relative_to(DATA_DIR / platform)
            cache = cache_dir / (data_path.name + ".json")
            if cache.exists():
                entry["cache"] = cache.relative_to(ROOT).as_posix()
            full_cache = cache_dir / (data_path.name + ".full.json")
            if full_cache.exists():
                entry["fullCache"] = full_cache.relative_to(ROOT).as_posix()
            # keywordCache = 캠페인·월별 광고비 상위 20개 키워드(대시보드 키워드 표용)
            keyword_cache = cache_dir / (data_path.name + ".keywords.json")
            if keyword_cache.exists():
                entry["keywordCache"] = keyword_cache.relative_to(ROOT).as_posix()
            files.append(entry)

    # INDEX/ 폴더: 쿠팡 캠페인의 '품목' 분류표(캠페인ID/VIID -> 품목). 리포트가
    # 파일명 기준으로 최신 것 하나를 골라서 쓴다.
    index_files = []
    for data_path in collect(INDEX_DIR, INDEX_PATTERNS):
        index_files.append(
            {
                "name": data_path.name,
                "path": data_path.relative_to(ROOT).as_posix(),
                "size": data_path.stat().st_size,
            }
        )

    # 리포트양식/ 폴더: 다운로드 버튼이 참고하는 양식 파일들. 예를 들어
    # 네이버 GFA 양식은 캠페인ID/상품코드 -> 품목구분 조회표를 담고 있어서
    # "GFA RAW 다운받기" 버튼이 이 폴더에서 파일명 기준 최신 파일을
    # 읽어 품목명을 채운다.
    report_form_files = []
    for data_path in collect(REPORT_FORM_DIR, REPORT_FORM_PATTERNS):
        report_form_files.append(
            {
                "name": data_path.name,
                "path": data_path.relative_to(ROOT).as_posix(),
                "size": data_path.stat().st_size,
            }
        )

    manifest_path = DATA_DIR / "manifest.json"
    manifest_path.write_text(
        json.dumps(
            {
                "files": files,
                "skippedFiles": skipped_files,
                "indexFiles": index_files,
                "reportFormFiles": report_form_files,
            },
            ensure_ascii=False,
            indent=2,
        )
        + "\n",
        encoding="utf-8",
    )
    print(
        f"Wrote {manifest_path} with {len(files)} file(s), "
        f"{len(index_files)} index file(s), {len(report_form_files)} report form file(s)."
    )


if __name__ == "__main__":
    build()
