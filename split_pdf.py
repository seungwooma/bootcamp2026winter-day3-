#!/usr/bin/env python3
"""PDF를 목차의 장(章)마다 따로 저장합니다.

사용법:
    py split_pdf.py <문서.pdf>                    # 페이지 범위 미리보기만 (저장 안 함)
    py split_pdf.py <문서.pdf> --apply [-o 폴더]   # 실제로 장마다 저장

찾는 방법:
    1) PDF에 책갈피가 있으면 책갈피 기준으로 나눕니다.
    2) 없으면 '목차' 페이지에서 'N장 제목' 항목을 읽고,
       본문에서 그 제목으로 시작하는 페이지를 찾아 장의 시작으로 봅니다.
       한 장은 다음 장 시작 바로 앞 페이지까지입니다.
    - 첫 장보다 앞에 있는 페이지(표지·목차)는 어느 장에도 넣지 않고 따로 알려 줍니다.
    - 파일 이름: <원본이름>_<N장_제목>.pdf
"""

import argparse
import re
import sys
from pathlib import Path

from pypdf import PdfReader, PdfWriter

TOC_ITEM = re.compile(r"^\s*(?:\d+\.\s*)?(\d+\s*장\s*.+?)\s*$")


def first_line(page) -> str:
    for line in (page.extract_text() or "").splitlines():
        if line.strip():
            return line.strip()
    return ""


def norm(s: str) -> str:
    return re.sub(r"\s+", "", s)


def chapters_from_outline(reader):
    items = []
    for o in reader.outline:
        if not isinstance(o, list):
            items.append((o.title, reader.get_destination_page_number(o)))
    return items


def chapters_from_toc(reader):
    toc_page, titles = None, []
    for i, page in enumerate(reader.pages):
        lines = (page.extract_text() or "").splitlines()
        if any(norm(l) == "목차" for l in lines):
            toc_page = i
            titles = [m.group(1) for l in lines if (m := TOC_ITEM.match(l))]
            break
    if toc_page is None:
        raise SystemExit("책갈피도 '목차' 페이지도 찾지 못했습니다.")

    found = []
    for title in titles:
        page = next((i for i in range(toc_page + 1, len(reader.pages))
                     if norm(first_line(reader.pages[i])).startswith(norm(title))), None)
        if page is None:
            raise SystemExit(f"본문에서 '{title}' 시작 페이지를 찾지 못했습니다.")
        found.append((title, page))
    return found


def plan(reader):
    chapters = chapters_from_outline(reader) or chapters_from_toc(reader)
    chapters.sort(key=lambda c: c[1])
    ranges = []
    for k, (title, start) in enumerate(chapters):
        end = chapters[k + 1][1] - 1 if k + 1 < len(chapters) else len(reader.pages) - 1
        ranges.append((title, start, end))
    return ranges


def safe_name(s: str) -> str:
    return re.sub(r'[\\/:*?"<>|]', "", re.sub(r"\s+", "_", s.strip()))


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("pdf")
    ap.add_argument("-o", "--out", help="저장 폴더 (기본: 원본 옆 '<원본이름>_장별' 폴더)")
    ap.add_argument("--apply", action="store_true", help="실제로 저장합니다.")
    ap.add_argument("--overwrite", action="store_true")
    args = ap.parse_args()

    src = Path(args.pdf)
    reader = PdfReader(src)
    ranges = plan(reader)
    out = Path(args.out) if args.out else src.parent / f"{src.stem}_장별"

    print(f"{src.name}: 전체 {len(reader.pages)}쪽")
    if ranges and ranges[0][1] > 0:
        front = "1쪽" if ranges[0][1] == 1 else f"1~{ranges[0][1]}쪽"
        print(f"  (장에 포함 안 됨) {front}: 표지/목차")
    for title, s, e in ranges:
        pages = f"{s + 1}쪽" if s == e else f"{s + 1}~{e + 1}쪽"
        print(f"  {title:<16} {pages:<8} -> {src.stem}_{safe_name(title)}.pdf")

    if not args.apply:
        print("\n미리보기입니다. 저장하려면 --apply 를 붙이세요.")
        return 0

    out.mkdir(parents=True, exist_ok=True)
    for title, s, e in ranges:
        path = out / f"{src.stem}_{safe_name(title)}.pdf"
        if path.exists() and not args.overwrite:
            print(f"이미 있는 파일이라 건너뜀: {path}", file=sys.stderr)
            continue
        w = PdfWriter()
        for i in range(s, e + 1):
            w.add_page(reader.pages[i])
        with open(path, "wb") as fp:
            w.write(fp)
    print(f"\n저장: {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
