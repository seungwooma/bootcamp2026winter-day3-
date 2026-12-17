#!/usr/bin/env python3
"""수료증 템플릿(.docx)과 참가자명단(.xlsx)으로 사람마다 수료증을 만듭니다.

사용법:
    py make_docs.py <템플릿.docx> <참가자명단.xlsx> -o <출력폴더>
        [--course "AI 부트캠프 과정"] [--date "2026년 12월 12일"] [--overwrite] [--limit N]

    먼저 몇 명만 만들어 확인하려면 --limit 3 처럼 실행하고,
    확인한 뒤 --limit 없이 --overwrite 를 붙여 전체를 만듭니다.

규칙:
    - 템플릿의 {{이름}} {{학과}} {{학년}} {{과정명}} {{발급일}} 자리를 채웁니다.
      이름/학과/학년은 명단(첫 시트, 1행 머리글)에서, 과정명/발급일은 옵션에서 가져옵니다.
    - 학년이 비어 있으면 '{{학년}}학년' 부분을 통째로 뺍니다 ('소속: 심리학과').
    - 파일 이름은 '수료증_이름.docx'. 같은 이름이 또 나오면 '_2', '_3'을 붙입니다.
    - 채우지 못한 {{ }}가 남으면 그 파일은 만들지 않고 알려 줍니다.
"""

import argparse
import re
import sys
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

from openpyxl import load_workbook

PLACEHOLDER = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")


def load_people(xlsx: Path):
    ws = load_workbook(xlsx, read_only=True, data_only=True).worksheets[0]
    rows = ws.iter_rows(values_only=True)
    header = [str(h).strip() if h is not None else "" for h in next(rows)]
    people = []
    for r in rows:
        rec = dict(zip(header, r))
        if str(rec.get("이름") or "").strip():
            people.append(rec)
    return people


def fill(xml: str, values: dict) -> str:
    # 학년이 없으면 ' {{학년}}학년' 덩어리를 지웁니다
    if values.get("학년") in (None, ""):
        xml = re.sub(r"\s?\{\{\s*학년\s*\}\}\s*학년", "", xml)

    def repl(m):
        key = m.group(1)
        if key not in values or values[key] in (None, ""):
            return m.group(0)  # 못 채운 자리는 그대로 두고 나중에 검사
        return escape(str(values[key]))

    # <w:t> 안의 글자만 바꿉니다 (태그 속성은 건드리지 않음)
    return re.sub(r"(<w:t(?:\s[^>]*)?>)([^<]*)(</w:t>)",
                  lambda m: m.group(1) + PLACEHOLDER.sub(repl, m.group(2)) + m.group(3), xml)


def main() -> int:
    ap = argparse.ArgumentParser(description="사람마다 수료증을 만듭니다.")
    ap.add_argument("template")
    ap.add_argument("roster")
    ap.add_argument("-o", "--out", required=True, help="출력 폴더")
    ap.add_argument("--course", default="AI 부트캠프 과정", help="{{과정명}} 값")
    ap.add_argument("--date", default="2026년 12월 12일", help="{{발급일}} 값")
    ap.add_argument("--overwrite", action="store_true", help="출력 폴더에 수료증이 있어도 덮어씁니다.")
    ap.add_argument("--limit", type=int, help="명단 앞에서부터 N명만 만듭니다 (미리 확인용).")
    args = ap.parse_args()

    template, out = Path(args.template), Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    if any(out.glob("수료증_*.docx")) and not args.overwrite:
        print(f"출력 폴더에 이미 수료증이 있습니다: {out}\n덮어쓰려면 --overwrite 를 붙이세요.",
              file=sys.stderr)
        return 1

    with zipfile.ZipFile(template) as z:
        entries = [(i, z.read(i.filename)) for i in z.infolist() if not i.filename.endswith("/")]
    doc_xml = next(d for i, d in entries if i.filename == "word/document.xml").decode("utf-8")

    people = load_people(Path(args.roster))
    total = len(people)
    if args.limit:
        # 동명이인 번호(_2)가 전체 실행 때와 같도록, 번호는 전체 명단 기준으로 매깁니다
        people_to_make = people[:args.limit]
    else:
        people_to_make = people
    seen, made, problems, renamed = {}, 0, [], []
    for idx, p in enumerate(people):
        if idx >= len(people_to_make):
            break
        name = str(p["이름"]).strip()
        seen[name] = seen.get(name, 0) + 1
        suffix = "" if seen[name] == 1 else f"_{seen[name]}"
        fname = f"수료증_{name}{suffix}.docx"
        if suffix:
            renamed.append(f"{fname} ({p.get('학과')}, {p.get('연락처')})")

        grade = p.get("학년")
        values = {
            "이름": name,
            "학과": p.get("학과"),
            "학년": int(grade) if isinstance(grade, float) and grade.is_integer() else grade,
            "과정명": args.course,
            "발급일": args.date,
        }
        new_xml = fill(doc_xml, values)
        left = set(PLACEHOLDER.findall(re.sub(r"<[^>]+>", "", new_xml)))
        if left:
            problems.append(f"{fname}: 채우지 못한 칸 {', '.join(sorted(left))}")
            continue

        with zipfile.ZipFile(out / fname, "w", zipfile.ZIP_DEFLATED) as zout:
            for info, data in entries:
                if info.filename == "word/document.xml":
                    data = new_xml.encode("utf-8")
                zout.writestr(info, data)
        made += 1

    scope = f" (미리보기: 전체 {total}명 중 앞의 {len(people_to_make)}명)" if args.limit else ""
    print(f"명단 {total}명 -> 수료증 {made}개 생성{scope}: {out}")
    if renamed:
        print("동명이인이라 번호를 붙인 파일:\n  " + "\n  ".join(renamed))
    no_grade = [str(p["이름"]) for p in people_to_make if p.get("학년") in (None, "")]
    if no_grade:
        print("학년이 없어 '소속'에 학과만 적은 사람: " + ", ".join(no_grade))
    if problems:
        print("만들지 못한 파일:\n  " + "\n  ".join(problems))
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
