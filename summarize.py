#!/usr/bin/env python3
"""폴더의 PDF들을 읽어 문서마다 요약(3줄)·핵심 숫자(쪽 번호)·공통점/차이 표를 .md로 저장합니다.

사용법:
    py summarize.py <PDF 폴더> [-o 요약.md] [--overwrite]

주의: 이 스크립트는 '뽑아내는' 요약입니다. 문장을 새로 쓰지 않고,
      본문에서 숫자가 들어 있는 문장을 골라 보여 줍니다. 사람이 다듬은 요약이 필요하면
      결과를 바탕으로 손보세요.
"""

import argparse
import re
import sys
from collections import Counter
from pathlib import Path

from pypdf import PdfReader

NUMBER = re.compile(r"\d[\d,]*(?:\.\d+)?\s*(?:%|명|건|개|회|점|시간|팀|학점|만원|원)?")
HEADING = re.compile(r"^\s*\d+\.\s+\S")
NOTICE = re.compile(r"^※")


def read_pdf(path: Path):
    """[(쪽, 문장)] 목록, 제목, 소제목 목록, 쪽수를 돌려줍니다."""
    reader = PdfReader(path)
    title, sentences, headings = None, [], []
    for page_no, page in enumerate(reader.pages, start=1):
        for line in (page.extract_text() or "").splitlines():
            line = line.strip()
            if not line:
                continue
            if title is None:
                title = line
                continue
            if NOTICE.match(line):
                continue
            if HEADING.match(line):
                headings.append(re.sub(r"^\s*\d+\.\s*", "", line))
                continue
            sentences.append((page_no, line))
    return title or path.stem, sentences, headings, len(reader.pages)


def key_numbers(sentence: str):
    return [m.group().strip() for m in NUMBER.finditer(sentence) if m.group().strip()]


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("folder")
    ap.add_argument("-o", "--output", help="저장할 .md (기본: 폴더 옆 '요약.md')")
    ap.add_argument("--overwrite", action="store_true")
    args = ap.parse_args()

    folder = Path(args.folder)
    out = Path(args.output) if args.output else folder.parent / "요약.md"
    if out.exists() and not args.overwrite:
        print(f"이미 있는 파일입니다: {out}\n덮어쓰려면 --overwrite 를 붙이세요.", file=sys.stderr)
        return 1

    pdfs = sorted(folder.glob("*.pdf"))
    if not pdfs:
        print("PDF가 없습니다.", file=sys.stderr)
        return 1

    docs = [(p, *read_pdf(p)) for p in pdfs]

    # 모든 문서에 똑같이 나오는 문장은 상투 문구로 보고 요약에서 뺍니다
    sentence_count = Counter(s for _, _, sents, _, _ in docs for s in {t for _, t in sents})
    boiler = {s for s, n in sentence_count.items() if n == len(docs) and len(docs) > 1}

    lines = ["# PDF 요약", "",
             f"- 원본: `{folder}`의 PDF {len(pdfs)}개",
             "- 자동 추출 요약입니다: 숫자가 들어 있는 본문 문장을 앞에서부터 3개 골랐습니다.",
             "- 쪽 번호는 각 PDF 안의 쪽입니다.", "", "---", ""]

    rows = []
    for i, (p, title, sents, heads, n_pages) in enumerate(docs, start=1):
        body = [(pg, s) for pg, s in sents if s not in boiler]
        numeric = [(pg, s) for pg, s in body if key_numbers(s)]
        summary = (numeric or body)[:3]

        lines += [f"## {i}. {title} (`{p.name}`)", "", "**요약**"]
        lines += [f"{k}. {s} ({pg}쪽)" for k, (pg, s) in enumerate(summary, start=1)]
        lines += ["", "**핵심 숫자**", "", "| 숫자 | 문장 | 쪽 |", "|---|---|---|"]
        for pg, s in numeric:
            lines.append(f"| {', '.join(key_numbers(s))} | {s} | {pg} |")
        if not numeric:
            lines.append("| (숫자 없음) | | |")
        lines.append("")
        first = numeric[0] if numeric else (body[0] if body else (None, ""))
        rows.append((p.name, title, n_pages, " → ".join(heads), len(numeric), first))

    lines += ["---", "", "## 공통점과 차이", "", "### 공통점", "",
              "| 항목 | 내용 |", "|---|---|"]
    pages = {r[2] for r in rows}
    structs = {r[3] for r in rows}
    lines.append(f"| 쪽수 | {'모두 ' + str(pages.pop()) + '쪽' if len(pages) == 1 else '문서마다 다름'} |")
    lines.append(f"| 목차 구성 | {'모두 같음: ' + structs.pop() if len(structs) == 1 else '문서마다 다름'} |")
    for s in sorted(boiler):
        lines.append(f"| 모든 문서에 같은 문장 | {s} |")

    lines += ["", "### 차이", "", "| 문서 | 제목 | 쪽수 | 숫자 문장 수 | 첫 핵심 숫자 (쪽) |",
              "|---|---|---|---|---|"]
    for name, title, n_pages, _, n_num, (pg, s) in rows:
        first = f"{', '.join(key_numbers(s))} ({pg}쪽)" if pg else "-"
        lines.append(f"| {name} | {title} | {n_pages} | {n_num} | {first} |")

    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"PDF {len(pdfs)}개 요약 -> {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
