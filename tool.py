#!/usr/bin/env python3
"""업무 자동화 도구 - 번호를 골라 실행하는 메뉴.

사용법:
    py tool.py

    1. 신청서 취합      (merge.py)       신청서 엑셀들 -> 참가자명단.xlsx
    2. 수료증 일괄 생성 (make_docs.py)   템플릿 + 명단 -> 사람마다 수료증 .docx
    3. PDF 합치기       (merge_pdfs.py)  수료증 폴더 -> 이름순으로 합친 PDF
                                          (.docx만 있으면 Word로 PDF 변환부터)
    4. 문서 요약        (summarize.py)   PDF 폴더 -> 요약.md

경로는 물어볼 때 Enter만 누르면 [기본값]을 씁니다.
파일을 만들거나 덮어쓰기 전에는 항상 한 번 더 묻습니다.
"""

import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent

if (HERE / "신청서").is_dir():
    # 프로젝트 폴더 구성 (README 참고): 신청서/, templates/ 는 입력, output/ 은 결과
    DEFAULTS = {
        "신청서": HERE / "신청서",
        "명단": HERE / "output" / "참가자명단.xlsx",
        "템플릿": HERE / "templates" / "수료증_템플릿.docx",
        "수료증폴더": HERE / "output" / "수료증",
        "합친PDF": HERE / "output" / "수료증_전체.pdf",
        "보고서": HERE / "보고서",
        "요약": HERE / "output" / "요약.md",
    }
else:
    # 프로젝트에 신청서/ 폴더가 없으면 다운로드의 실습 자료 폴더를 기본값으로
    BASE = Path.home() / "Downloads" / "3일차_실습파일"
    DEFAULTS = {
        "신청서": BASE / "연습2_신청서취합" / "신청서",
        "명단": BASE / "연습2_신청서취합" / "참가자명단.xlsx",
        "템플릿": BASE / "연습3_문서생성" / "templates" / "수료증_템플릿.docx",
        "수료증폴더": BASE / "연습3_문서생성" / "output" / "수료증",
        "합친PDF": BASE / "연습3_문서생성" / "output" / "수료증_전체.pdf",
        "보고서": BASE / "연습4_PDF처리" / "보고서",
        "요약": BASE / "연습4_PDF처리" / "요약.md",
    }

# Word로 .docx -> .pdf 변환 (PowerShell에서 실행). 파일 경로는 인자로 넘깁니다.
DOCX2PDF_PS = r"""
param([string]$Folder)
$files = @(Get-ChildItem -LiteralPath $Folder -Filter '*.docx' | Where-Object { -not (Test-Path ($_.FullName -replace '\.docx$','.pdf')) })
Write-Output "변환할 파일: $($files.Count)개"
if ($files.Count -eq 0) { exit 0 }
$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0
$n = 0; $fail = 0
try {
  foreach ($f in $files) {
    try {
      $d = $w.Documents.Open($f.FullName, $false, $true)
      $d.ExportAsFixedFormat(($f.FullName -replace '\.docx$','.pdf'), 17)
      $d.Close(0); $n++
      Write-Output ("  [{0}/{1}] {2}" -f $n, $files.Count, $f.Name)
    } catch { $fail++; Write-Output "  실패: $($f.Name) - $($_.Exception.Message)" }
  }
} finally { $w.Quit(); [Runtime.InteropServices.Marshal]::ReleaseComObject($w) | Out-Null }
Write-Output "변환 완료: $n개, 실패: $fail개"
if ($fail -gt 0) { exit 1 }
"""


def ask(prompt: str, default=None) -> str:
    shown = f" [{default}]" if default is not None else ""
    try:
        v = input(f"{prompt}{shown}: ").strip().strip('"')
    except EOFError:
        v = ""
    return v or (str(default) if default is not None else "")


def confirm(prompt: str) -> bool:
    return ask(f"{prompt} (y/N)", None).lower() in ("y", "yes", "예", "ㅇ")


def run_script(name: str, *args) -> int:
    cmd = [sys.executable, str(HERE / name), *map(str, args)]
    print(f"\n> {name} {' '.join(str(a) for a in args)}\n")
    return subprocess.call(cmd)


def need(path: Path, what: str) -> bool:
    if not path.exists():
        print(f"{what}을(를) 찾을 수 없습니다: {path}")
        return False
    return True


def menu_merge():
    folder = Path(ask("신청서 폴더", DEFAULTS["신청서"]))
    out = Path(ask("저장할 명단 파일", DEFAULTS["명단"]))
    if not need(folder, "신청서 폴더"):
        return 1
    extra = []
    if out.exists():
        if not confirm(f"{out.name}이(가) 이미 있습니다. 덮어쓸까요?"):
            return 0
        extra.append("--overwrite")
    return run_script("merge.py", folder, "-o", out, *extra)


def menu_make_docs():
    template = Path(ask("수료증 템플릿", DEFAULTS["템플릿"]))
    roster = Path(ask("참가자명단", DEFAULTS["명단"]))
    out = Path(ask("저장 폴더", DEFAULTS["수료증폴더"]))
    if not (need(template, "템플릿") and need(roster, "참가자명단")):
        return 1
    course = ask("과정명", "AI 부트캠프 과정")
    date = ask("발급일", "2026년 12월 12일")

    # 먼저 3명만 만들어 확인
    if confirm("먼저 3명만 만들어 확인할까요?"):
        rc = run_script("make_docs.py", template, roster, "-o", out,
                        "--course", course, "--date", date, "--limit", "3", "--overwrite")
        if rc != 0 or not confirm("확인했으면 전체를 만들까요?"):
            return rc
    elif any(out.glob("수료증_*.docx")) and not confirm("폴더에 수료증이 이미 있습니다. 덮어쓸까요?"):
        return 0
    return run_script("make_docs.py", template, roster, "-o", out,
                      "--course", course, "--date", date, "--overwrite")


def menu_merge_pdfs():
    folder = Path(ask("수료증 폴더", DEFAULTS["수료증폴더"]))
    out = Path(ask("합친 PDF 파일", DEFAULTS["합친PDF"]))
    if not need(folder, "수료증 폴더"):
        return 1

    docx = sorted(folder.glob("수료증_*.docx"))
    missing = [p for p in docx if not p.with_suffix(".pdf").exists()]
    if missing:
        print(f"PDF가 없는 수료증이 {len(missing)}개 있습니다 (Word로 1개에 약 3초).")
        if not confirm("Word로 PDF로 변환할까요?"):
            print("변환하지 않으면 이미 있는 PDF만 합칩니다.")
        else:
            rc = subprocess.call(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
                                  "-Command", f"& {{{DOCX2PDF_PS}}} -Folder '{folder}'"])
            if rc != 0:
                print("변환 중 실패한 파일이 있습니다. 위 메시지를 확인하세요.")
                if not confirm("그래도 있는 PDF만 합칠까요?"):
                    return rc

    pdfs = list(folder.glob("수료증_*.pdf"))
    if not pdfs:
        print("합칠 PDF가 없습니다.")
        return 1
    extra = []
    if out.exists():
        if not confirm(f"{out.name}이(가) 이미 있습니다. 덮어쓸까요?"):
            return 0
        extra.append("--overwrite")
    elif not confirm(f"PDF {len(pdfs)}개를 이름순으로 합쳐 {out.name}을(를) 만들까요?"):
        return 0
    return run_script("merge_pdfs.py", folder, "-o", out, *extra)


def menu_summarize():
    folder = Path(ask("PDF 폴더", DEFAULTS["보고서"]))
    out = Path(ask("저장할 요약 파일", DEFAULTS["요약"]))
    if not need(folder, "PDF 폴더"):
        return 1
    extra = []
    if out.exists():
        if not confirm(f"{out.name}이(가) 이미 있습니다. 덮어쓸까요?"):
            return 0
        extra.append("--overwrite")
    return run_script("summarize.py", folder, "-o", out, *extra)


MENU = {
    "1": ("신청서 취합(merge)", menu_merge),
    "2": ("수료증 일괄 생성(make_docs)", menu_make_docs),
    "3": ("PDF 합치기", menu_merge_pdfs),
    "4": ("문서 요약", menu_summarize),
}


def main() -> int:
    print("업무 자동화 도구")
    for k, (label, _) in MENU.items():
        print(f"{k}. {label}")
    print("q. 끝내기")
    choice = ask("번호를 고르세요 >").lower()
    if choice in ("q", ""):
        return 0
    if choice not in MENU:
        print(f"'{choice}'는 없는 번호입니다.")
        return 1
    label, fn = MENU[choice]
    print(f"\n== {label} ==")
    rc = fn()
    print("\n완료" if rc == 0 else f"\n끝남 (코드 {rc})")
    return rc


if __name__ == "__main__":
    sys.exit(main())
