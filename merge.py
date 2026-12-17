#!/usr/bin/env python3
"""신청서 엑셀 여러 개를 하나로 합쳐 '참가자명단.xlsx'를 만듭니다.

사용법:
    py merge.py <신청서 폴더> [-o 출력파일.xlsx]

처리 규칙:
    - 각 파일에서 '이름'이 있는 행을 찾아 열 이름 행으로 씁니다 (위에 제목 행이 있어도 됨).
    - 열 이름이 달라도 같은 뜻이면 맞춥니다: '전화번호' -> '연락처'.
    - 빈 행은 버리고 '삭제된행' 시트에 기록합니다.
    - 학과: 공백을 모두 지웁니다 ('경영학 과 ' -> '경영학과').
    - 연락처: 010-1234-5678 형식으로 맞춥니다.
    - 신청일: 엑셀 날짜로 바꿉니다.
    - 학년: 숫자. 비어 있으면 빈칸으로 두고 '비고'에 적습니다.
    - 이름과 연락처(형식 통일 후)가 모두 같으면 중복으로 보고, 가장 먼저 신청한
      1건만 명단에 남깁니다. 지운 행은 '삭제된행' 시트에 기록합니다.

결과 파일의 시트:
    1) 참가자명단  - 중복을 뺀 최종 명단 (신청일, 이름 순)
    2) 학과별인원  - 학과별 인원 표와 가로 막대 차트
    3) 삭제된행    - 버린 빈 행과 중복 행, 사유, 대신 남긴 행
    4) 원본전체    - 빈 행을 뺀 합친 모든 행 (정리 후 값, 원본 파일·행 번호 포함)

모든 시트: 머리글은 굵은 흰 글자에 남색 배경, 열 너비는 내용에 맞춤, 첫 행 고정.
"""

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Font, PatternFill

FIELDS = ["이름", "학과", "학년", "연락처", "신청일"]
ALIASES = {"전화번호": "연락처", "휴대폰": "연락처", "핸드폰": "연락처", "성명": "이름"}


def clean_header(v) -> str:
    s = re.sub(r"\s+", "", str(v or ""))
    return ALIASES.get(s, s)


def norm_phone(v):
    digits = re.sub(r"\D", "", str(v or ""))
    if len(digits) == 11:
        return f"{digits[:3]}-{digits[3:7]}-{digits[7:]}"
    if len(digits) == 10:
        return f"{digits[:3]}-{digits[3:6]}-{digits[6:]}"
    return str(v or "").strip() or None


def norm_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = str(v or "").strip()
    m = re.match(r"(\d{4})[-./](\d{1,2})[-./](\d{1,2})", s)
    if m:
        return date(*map(int, m.groups()))
    return None


def norm_grade(v):
    if v in (None, ""):
        return None
    m = re.search(r"\d+", str(v))
    return int(m.group()) if m else None


def read_file(path: Path):
    ws = load_workbook(path, read_only=True, data_only=True).worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    header_idx = next((i for i, r in enumerate(rows)
                       if "이름" in [clean_header(c) for c in r]), None)
    if header_idx is None:
        raise ValueError("'이름' 열을 찾지 못했습니다")
    cols = {clean_header(c): j for j, c in enumerate(rows[header_idx]) if c is not None}
    missing = [f for f in FIELDS if f not in cols]
    if missing:
        raise ValueError(f"없는 열: {', '.join(missing)}")

    records, empty_rows = [], []
    for i, r in enumerate(rows[header_idx + 1:], start=header_idx + 2):
        get = lambda f: r[cols[f]] if cols[f] < len(r) else None
        if all(str(get(f) or "").strip() == "" for f in FIELDS):
            empty_rows.append({"원본파일": path.name, "원본행": i, "사유": "빈 행"})
            continue
        notes = []
        rec = {
            "이름": re.sub(r"\s+", "", str(get("이름") or "")),
            "학과": re.sub(r"\s+", "", str(get("학과") or "")) or None,
            "학년": norm_grade(get("학년")),
            "연락처": norm_phone(get("연락처")),
            "신청일": norm_date(get("신청일")),
            "원본파일": path.name,
            "원본행": i,
        }
        for f in FIELDS:
            if rec[f] in (None, ""):
                notes.append(f"{f} 없음")
        rec["비고"] = ", ".join(notes)
        records.append(rec)
    return records, empty_rows


HEAD_FILL = PatternFill("solid", fgColor="1F3864")   # 남색
HEAD_FONT = Font(bold=True, color="FFFFFF")         # 흰 글자, 굵게
BAR_COLOR = "257DE0"


def text_width(v) -> int:
    """엑셀 열 너비 단위로 본 글자 폭. 한글 등 전각 문자는 2칸으로 셉니다."""
    if v is None:
        return 0
    if isinstance(v, (date, datetime)):
        return 10  # yyyy-mm-dd
    if isinstance(v, str) and v.startswith("="):
        return 4   # 수식은 결과(숫자)만 보임
    return sum(2 if unicodedata.east_asian_width(ch) in "WF" else 1 for ch in str(v))


def style_sheet(ws):
    """머리글 꾸미기, 열 너비 자동 맞춤, 첫 행 고정."""
    for c in ws[1]:
        c.font = HEAD_FONT
        c.fill = HEAD_FILL
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 20
    for col in ws.iter_cols():
        widest = max(text_width(c.value) for c in col)
        # 머리글에 필터 단추가 붙으니 여유를 더 줍니다
        ws.column_dimensions[col[0].column_letter].width = min(widest + 4, 60)
    ws.freeze_panes = "A2"


def write_sheet(ws, headers, rows):
    ws.append(headers)
    for r in rows:
        ws.append([r.get(h) for h in headers])
    if "신청일" in headers:
        col = headers.index("신청일") + 1
        for (cell,) in ws.iter_rows(min_row=2, min_col=col, max_col=col):
            cell.number_format = "yyyy-mm-dd"
    style_sheet(ws)
    if rows:
        ws.auto_filter.ref = ws.dimensions


def write_chart_sheet(ws, final):
    """학과별 인원 표와 가로 막대 차트."""
    counts = {}
    for r in final:
        dept = r["학과"] or "(학과 없음)"
        counts[dept] = counts.get(dept, 0) + 1
    items = sorted(counts.items(), key=lambda kv: (-kv[1], kv[0]))  # 많은 학과부터

    ws.append(["학과", "인원"])
    for dept, n in items:
        ws.append([dept, n])
    total_row = ws.max_row + 1
    ws.cell(total_row, 1, "합계").font = Font(bold=True)
    ws.cell(total_row, 2, f"=SUM(B2:B{total_row - 1})").font = Font(bold=True)
    style_sheet(ws)

    chart = BarChart()
    chart.type = "bar"                  # 가로 막대: 긴 학과 이름이 잘 보임
    chart.title = f"학과별 참가 인원 (총 {len(final)}명)"
    chart.legend = None                 # 계열이 하나라 범례 불필요
    chart.gapWidth = 60
    data = Reference(ws, min_col=2, min_row=1, max_row=total_row - 1)
    cats = Reference(ws, min_col=1, min_row=2, max_row=total_row - 1)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    series = chart.series[0]
    series.graphicalProperties.solidFill = BAR_COLOR
    series.graphicalProperties.line.noFill = True
    series.dLbls = DataLabelList()
    series.dLbls.showVal = True
    for flag in ("showSerName", "showCatName", "showLegendKey", "showPercent"):
        setattr(series.dLbls, flag, False)
    chart.title.overlay = False         # 제목이 막대를 가리지 않게
    chart.x_axis.title = None
    chart.y_axis.title = None           # 제목에 '인원'이 있고 막대마다 숫자가 붙어 있음
    chart.y_axis.majorGridlines = None
    chart.y_axis.scaling.min = 0
    chart.y_axis.majorUnit = 1
    # 가로 막대는 기본이 아래에서 위로 그려지므로 뒤집어서 표와 같은 순서(많은 학과가 위)로
    chart.x_axis.scaling.orientation = "maxMin"
    chart.y_axis.crosses = "max"        # 뒤집어도 숫자 축은 아래쪽에
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.width = 18                    # cm
    chart.height = max(7, 1.1 * len(items) + 3)
    ws.add_chart(chart, "D2")


def main() -> int:
    ap = argparse.ArgumentParser(description="신청서 엑셀을 하나로 합칩니다.")
    ap.add_argument("folder", help="신청서 엑셀이 있는 폴더")
    ap.add_argument("-o", "--output", help="출력 파일 (기본: 폴더의 상위 폴더/참가자명단.xlsx)")
    ap.add_argument("--overwrite", action="store_true", help="출력 파일이 있으면 덮어씁니다.")
    args = ap.parse_args()

    folder = Path(args.folder)
    out = Path(args.output) if args.output else folder.parent / "참가자명단.xlsx"
    if out.exists() and not args.overwrite:
        print(f"이미 있는 파일입니다: {out}\n덮어쓰려면 --overwrite 를 붙이세요.", file=sys.stderr)
        return 1

    files = sorted(p for p in folder.glob("*.xlsx") if not p.name.startswith("~$"))
    all_rows, removed, errors = [], [], []
    for p in files:
        try:
            recs, empties = read_file(p)
            all_rows.extend(recs)
            removed.extend(empties)
            print(f"{p.name}: {len(recs)}명" + (f", 빈 행 {len(empties)}개" if empties else ""))
        except Exception as e:  # 한 파일이 이상해도 나머지는 계속
            errors.append(f"{p.name}: {e}")

    # 이름 + 연락처가 같으면 중복: 가장 이른 신청일 1건만 남김
    order = lambda r: (r["신청일"] or date.max, r["원본파일"], r["원본행"])
    groups = {}
    for r in sorted(all_rows, key=order):
        key = (r["이름"], r["연락처"]) if r["연락처"] else ("__no_phone__", id(r))
        groups.setdefault(key, []).append(r)

    final = []
    for g in groups.values():
        kept = g[0]
        final.append(kept)
        for r in g[1:]:
            removed.append({**r, "사유": "중복 (이름·연락처 같음)",
                            "남긴 행": f"{kept['원본파일']} {kept['원본행']}행"})
        if len(g) > 1:
            kept["비고"] = ", ".join(filter(None, [kept["비고"], f"중복 신청 {len(g)}건 중 첫 신청"]))

    final.sort(key=lambda r: (r["신청일"] or date.max, r["이름"]))
    for n, r in enumerate(final, start=1):
        r["번호"] = n

    wb = Workbook()
    ws = wb.active
    ws.title = "참가자명단"
    write_sheet(ws, ["번호", "이름", "학과", "학년", "연락처", "신청일", "원본파일", "비고"], final)
    write_chart_sheet(wb.create_sheet("학과별인원"), final)
    write_sheet(wb.create_sheet("삭제된행"),
                ["원본파일", "원본행", "사유", "이름", "학과", "학년", "연락처", "신청일", "남긴 행"],
                sorted(removed, key=lambda r: (r["원본파일"], r["원본행"])))
    write_sheet(wb.create_sheet("원본전체"),
                ["원본파일", "원본행", "이름", "학과", "학년", "연락처", "신청일", "비고"],
                sorted(all_rows, key=lambda r: (r["원본파일"], r["원본행"])))
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)

    print()
    n_empty = sum(1 for r in removed if r["사유"] == "빈 행")
    n_dup = len(all_rows) - len(final)
    if errors:
        print("읽지 못한 파일:\n  " + "\n  ".join(errors))
    print(f"저장: {out}")
    print()
    print("===== 결과 =====")
    print(f"원본 파일    : {len(files)}개")
    print(f"원본 총 행 수: {len(all_rows) + n_empty}행 (열 이름·제목 행 제외, 빈 행 {n_empty}개 포함)")
    print(f"빈 행 삭제   : {n_empty}행")
    print(f"중복 수      : {n_dup}건 (이름·연락처 같음)")
    print(f"최종 인원    : {len(final)}명")
    return 1 if errors else 0


if __name__ == "__main__":
    sys.exit(main())
