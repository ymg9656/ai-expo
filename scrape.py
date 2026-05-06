#!/usr/bin/env python3
"""
AI EXPO Korea 2026 exhibitor scraper.

List : https://www.aiexpo.co.kr/home/v6.php?s=36
Detail: https://www.aiexpo.co.kr/home/v6_view.php?s=36&cnum=<N>

Outputs:
  - exhibitors.csv         summary table (UTF-8 BOM, opens in Excel)
  - exhibitors.json        same data as JSON
  - notes/<cnum>_<name>.md one markdown note per exhibitor

Detail-page HTML is cached under _cache/ so you can resume after a crash.

Usage:
    pip install -r requirements.txt
    python scrape.py                 # list-driven (recommended)
    python scrape.py --range 1 400   # brute-force a cnum range
"""
import argparse
import csv
import json
import re
import sys
import time
from pathlib import Path
from typing import Optional

import requests
from bs4 import BeautifulSoup

BASE = "https://www.aiexpo.co.kr"
LIST_URL = f"{BASE}/home/v6.php?s=36"
DETAIL_URL = f"{BASE}/home/v6_view.php?s=36&cnum={{cnum}}"

HERE = Path(__file__).resolve().parent
CACHE_DIR = HERE / "_cache"
NOTES_DIR = HERE / "notes"
CSV_PATH = HERE / "exhibitors.csv"
JSON_PATH = HERE / "exhibitors.json"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "ko-KR,ko;q=0.9,en-US;q=0.8,en;q=0.7",
    "Referer": BASE + "/",
}

DELAY_SEC = 0.8
TIMEOUT = 20
MAX_RETRIES = 4
ENCODING = "euc-kr"


def fetch(url: str, cache_key: Optional[str] = None) -> str:
    if cache_key:
        cached = CACHE_DIR / f"{cache_key}.html"
        if cached.exists():
            return cached.read_text(encoding="utf-8")

    last_err = None
    for attempt in range(MAX_RETRIES):
        try:
            r = requests.get(url, headers=HEADERS, timeout=TIMEOUT)
            if r.status_code == 200:
                r.encoding = ENCODING
                text = r.text
                if cache_key:
                    CACHE_DIR.mkdir(exist_ok=True)
                    (CACHE_DIR / f"{cache_key}.html").write_text(
                        text, encoding="utf-8"
                    )
                return text
            last_err = f"HTTP {r.status_code}"
        except requests.RequestException as e:
            last_err = repr(e)
        wait = 2 ** attempt
        print(
            f"  retry {attempt+1}/{MAX_RETRIES} in {wait}s ({last_err}) {url}",
            file=sys.stderr,
        )
        time.sleep(wait)
    raise RuntimeError(f"failed: {url} ({last_err})")


def extract_cnums_from_list(html: str) -> list[int]:
    soup = BeautifulSoup(html, "html.parser")
    seen, ordered = set(), []
    for a in soup.select("a[href*='v6_view.php']"):
        m = re.search(r"cnum=(\d+)", a.get("href", ""))
        if not m:
            continue
        n = int(m.group(1))
        if n not in seen:
            seen.add(n)
            ordered.append(n)
    return ordered


def collect_list_metadata(html: str) -> dict[int, dict]:
    """Pull whatever name/type/category text sits next to each detail link."""
    soup = BeautifulSoup(html, "html.parser")
    out: dict[int, dict] = {}
    for a in soup.select("a[href*='v6_view.php']"):
        m = re.search(r"cnum=(\d+)", a.get("href", ""))
        if not m:
            continue
        cnum = int(m.group(1))
        row = a.find_parent(["tr", "li"]) or a.find_parent("div")
        cells = []
        if row:
            for c in row.find_all(["td", "li", "span", "p", "div"]):
                t = c.get_text(" ", strip=True)
                if t and t not in cells:
                    cells.append(t)
        out.setdefault(cnum, {
            "list_name": a.get_text(" ", strip=True),
            "list_cells": cells[:10],
        })
    return out


LABEL_MAP = [
    ("기업명",           ["기업명", "회사명", "업체명", "출품사명"]),
    ("품목구분",         ["품목구분", "품목"]),
    ("카테고리",         ["카테고리", "전시분야", "분야"]),
    ("회사_및_주요_서비스_소개", [
        "회사 및 주요 서비스 소개", "회사소개", "회사 소개",
        "기업소개", "기업 소개", "주요 서비스",
    ]),
    ("전시_제품_및_서비스_소개", [
        "전시 제품 및 서비스 소개", "전시 제품", "전시제품",
        "전시 서비스", "출품 제품",
    ]),
    ("제품별_적용_분야_및_실제_적용_사례", [
        "제품별 적용 분야 및 실제 적용 사례",
        "적용 분야 및 실제 적용 사례",
        "적용 분야", "적용분야", "적용 사례", "적용사례",
    ]),
]


def parse_detail(html: str, cnum: int) -> dict:
    soup = BeautifulSoup(html, "html.parser")
    blocks: dict[str, str] = {}

    for tr in soup.select("tr"):
        cells = tr.find_all(["th", "td"])
        if len(cells) >= 2:
            label = cells[0].get_text(" ", strip=True)
            value = cells[1].get_text("\n", strip=True)
            if label and value and label not in blocks:
                blocks[label] = value

    for dt in soup.select("dt"):
        dd = dt.find_next_sibling("dd")
        if dd:
            label = dt.get_text(" ", strip=True)
            value = dd.get_text("\n", strip=True)
            if label and value:
                blocks.setdefault(label, value)

    def pick(candidates: list[str]) -> str:
        for cand in candidates:
            for label, value in blocks.items():
                if cand.replace(" ", "") in label.replace(" ", ""):
                    return value
        return ""

    out = {"cnum": cnum,
           "url": DETAIL_URL.format(cnum=cnum),
           "_raw_labels": list(blocks.keys())}
    for key, candidates in LABEL_MAP:
        out[key] = pick(candidates)
    return out


_FNAME_BAD = re.compile(r"[^\w\-가-힣]+")


def safe_filename(s: str, fallback: str) -> str:
    s = (s or fallback).strip()
    s = _FNAME_BAD.sub("_", s).strip("_")
    return s[:80] or fallback


def write_note(row: dict) -> Optional[Path]:
    cnum = row.get("cnum")
    if cnum is None:
        return None
    name = row.get("기업명") or row.get("list_name") or f"cnum_{cnum}"
    fname = f"{cnum:04d}_{safe_filename(name, f'cnum_{cnum}')}.md"
    path = NOTES_DIR / fname
    NOTES_DIR.mkdir(exist_ok=True)

    def section(title: str, body: str) -> str:
        body = (body or "").strip() or "_(상세페이지에 정보 없음)_"
        return f"## {title}\n\n{body}\n"

    parts = [
        f"# {name}",
        "",
        f"- cnum: `{cnum}`",
        f"- URL: {row.get('url', '')}",
        f"- 품목구분: {row.get('품목구분', '') or '-'}",
        f"- 카테고리: {row.get('카테고리', '') or '-'}",
        "",
        section("회사 및 주요 서비스 소개",
                row.get("회사_및_주요_서비스_소개", "")),
        section("전시 제품 및 서비스 소개",
                row.get("전시_제품_및_서비스_소개", "")),
        section("제품별 적용 분야 및 실제 적용 사례",
                row.get("제품별_적용_분야_및_실제_적용_사례", "")),
    ]
    if row.get("_error"):
        parts.append(f"\n> ⚠️ fetch error: `{row['_error']}`")
    path.write_text("\n".join(parts), encoding="utf-8")
    return path


def write_outputs(rows: list[dict]) -> None:
    fieldnames = [
        "cnum", "url",
        "기업명", "품목구분", "카테고리",
        "회사_및_주요_서비스_소개",
        "전시_제품_및_서비스_소개",
        "제품별_적용_분야_및_실제_적용_사례",
        "list_name", "list_cells", "_raw_labels", "_error",
    ]
    with CSV_PATH.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=fieldnames, extrasaction="ignore")
        w.writeheader()
        for r in rows:
            row = {**r}
            for k in ("list_cells", "_raw_labels"):
                if isinstance(row.get(k), list):
                    row[k] = " | ".join(row[k])
            w.writerow(row)
    JSON_PATH.write_text(
        json.dumps(rows, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--range", nargs=2, type=int, metavar=("LO", "HI"),
                    help="brute-force cnum range instead of parsing list page")
    args = ap.parse_args()
    CACHE_DIR.mkdir(exist_ok=True)

    if args.range:
        lo, hi = args.range
        cnums = list(range(lo, hi + 1))
        list_meta: dict[int, dict] = {}
        print(f"[1/3] Brute-force range cnum={lo}..{hi} ({len(cnums)} pages)")
    else:
        print(f"[1/3] List page: {LIST_URL}")
        list_html = fetch(LIST_URL, cache_key="list_s36")
        cnums = extract_cnums_from_list(list_html)
        list_meta = collect_list_metadata(list_html)
        print(f"      parsed {len(cnums)} cnum values")
        if not cnums:
            print("      no cnum found — try: python scrape.py --range 1 400",
                  file=sys.stderr)
            sys.exit(1)

    print(f"[2/3] Fetching {len(cnums)} detail pages "
          f"(delay={DELAY_SEC}s, cache={CACHE_DIR.name}/)")
    rows: list[dict] = []
    for i, cnum in enumerate(cnums, 1):
        print(f"      [{i}/{len(cnums)}] cnum={cnum}")
        try:
            html = fetch(DETAIL_URL.format(cnum=cnum),
                         cache_key=f"detail_{cnum}")
            data = parse_detail(html, cnum)
        except Exception as e:
            print(f"      !! cnum={cnum} failed: {e}", file=sys.stderr)
            data = {"cnum": cnum, "_error": str(e)}
        if cnum in list_meta:
            data["list_name"] = list_meta[cnum].get("list_name", "")
            data["list_cells"] = list_meta[cnum].get("list_cells", [])
        rows.append(data)
        if not (CACHE_DIR / f"detail_{cnum}.html").exists():
            time.sleep(DELAY_SEC)

    print(f"[3/3] Writing {CSV_PATH.name}, {JSON_PATH.name}, "
          f"and per-company notes/")
    write_outputs(rows)
    written = 0
    for r in rows:
        if write_note(r):
            written += 1
    print(f"Done. {len(rows)} rows, {written} notes in {NOTES_DIR.name}/. "
          f"Detail HTML cached under {CACHE_DIR.name}/.")


if __name__ == "__main__":
    main()
