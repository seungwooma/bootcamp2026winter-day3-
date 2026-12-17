#!/usr/bin/env python3
"""폴더의 수료증 PDF를 이름순(가나다)으로 합쳐 하나의 PDF를 만듭니다.

사용법:
    py merge_pdfs.py <PDF 폴더> -o <합친파일.pdf> [--overwrite]

- 대상: 폴더 안의 '수료증_*.pdf' (출력 파일 자신은 제외)
- 순서: '수료증_' 뒤 이름 기준 가나다순. 동명이인은 '김민준' 다음 '김민준_2'.
- 합친 PDF에 사람마다 책갈피(이름)를 넣어 바로 찾아갈 수 있게 합니다.
"""

import argparse
import re
import sys
from pathlib import Path

from pypdf import PdfReader, PdfWriter


def sort_key(p: Path):
    stem = p.stem.removeprefix("수료증_")
    m = re.match(r"(.*?)(?:_(\d+))?$", stem)
    return (m.group(1), int(m.group(2) or 1))


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("folder")
    ap.add_argument("-o", "--output", required=True)
    ap.add_argument("--overwrite", action="store_true")
    args = ap.parse_args()

    out = Path(args.output)
    if out.exists() and not args.overwrite:
        print(f"이미 있는 파일입니다: {out}\n덮어쓰려면 --overwrite 를 붙이세요.", file=sys.stderr)
        return 1

    files = sorted((p for p in Path(args.folder).glob("수료증_*.pdf")
                    if p.resolve() != out.resolve()), key=sort_key)
    if not files:
        print("합칠 PDF가 없습니다.", file=sys.stderr)
        return 1

    writer = PdfWriter()
    for p in files:
        start = len(writer.pages)
        writer.append(PdfReader(p))
        writer.add_outline_item(title=p.stem.removeprefix("수료증_"), page_number=start)

    out.parent.mkdir(parents=True, exist_ok=True)
    with open(out, "wb") as fp:
        writer.write(fp)
    print(f"PDF {len(files)}개 -> {len(writer.pages)}쪽: {out}")
    print("순서: " + ", ".join(p.stem.removeprefix("수료증_") for p in files))
    return 0


if __name__ == "__main__":
    sys.exit(main())
