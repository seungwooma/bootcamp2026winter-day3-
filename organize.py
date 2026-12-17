#!/usr/bin/env python3
"""다운로드 폴더를 파일 종류별 하위 폴더로 정리합니다.

사용법:
    python organize.py                      # sample_downloads 폴더를 미리보기 (실제 이동 없음)
    python organize.py --apply              # 실제로 이동
    python organize.py <폴더경로> --apply     # 다른 폴더 정리

규칙:
    - 최상위에 있는 파일만 정리합니다 (하위 폴더는 건드리지 않음).
    - 확장자에 따라 아래 CATEGORIES의 폴더로 이동하고, 해당 없는 파일은 '기타'로 보냅니다.
    - '이름 (1).ext', '이름 (2).ext'처럼 번호만 다른 파일 중 원본과 내용이 똑같은 것은
      '중복' 폴더로 보냅니다. 내용이 다르면 일반 파일처럼 분류합니다.
    - 이동할 곳에 같은 이름의 파일이 있으면:
        * 내용이 같으면(중복) '중복' 폴더로 보냅니다.
        * 내용이 다르면 '이름 (1).ext'처럼 번호를 붙입니다.
    - 숨김 파일(.으로 시작), Windows 시스템 파일(desktop.ini, Thumbs.db),
      다운로드 중인 파일(.crdownload, .part, .tmp)은 건너뜁니다.
"""

import argparse
import filecmp
import re
import shutil
import sys
from pathlib import Path

CATEGORIES = {
    "이미지": {".jpg", ".jpeg", ".png", ".gif", ".bmp", ".webp", ".svg", ".heic", ".ico", ".tif", ".tiff"},
    "문서": {".pdf", ".doc", ".docx", ".hwp", ".hwpx", ".txt", ".md", ".rtf", ".odt",
             ".xls", ".xlsx", ".csv", ".ppt", ".pptx"},
    "압축": {".zip", ".rar", ".7z", ".tar", ".gz", ".bz2", ".xz", ".alz", ".egg"},
    "동영상": {".mp4", ".mkv", ".avi", ".mov", ".wmv", ".flv", ".webm"},
    "음악": {".mp3", ".wav", ".flac", ".aac", ".ogg", ".m4a", ".wma"},
    "설치파일": {".exe", ".msi", ".dmg", ".pkg", ".deb", ".rpm", ".apk"},
    "코드": {".py", ".js", ".ts", ".html", ".css", ".java", ".c", ".cpp", ".h",
             ".json", ".xml", ".yml", ".yaml", ".sh", ".ipynb"},
}
OTHER = "기타"
DUPLICATES = "중복"
SKIP_SUFFIXES = {".crdownload", ".part", ".tmp"}
SKIP_NAMES = {"desktop.ini", "thumbs.db"}  # Windows 시스템 파일 (대소문자 무시)
COPY_SUFFIX = re.compile(r"\s\(\d+\)$")    # 브라우저가 붙이는 ' (1)', ' (2)' ...

EXT_TO_CATEGORY = {ext: cat for cat, exts in CATEGORIES.items() for ext in exts}


def category_for(path: Path) -> str:
    return EXT_TO_CATEGORY.get(path.suffix.lower(), OTHER)


def should_skip(f: Path) -> bool:
    return (not f.is_file()
            or f.name.startswith(".")
            or f.name.lower() in SKIP_NAMES
            or f.suffix.lower() in SKIP_SUFFIXES
            or f.resolve() == Path(__file__).resolve())


def strip_copy_suffix(stem: str):
    """'이름 (1) (2)' -> ('이름', 2). 떼어낸 ' (n)' 개수도 돌려줍니다."""
    count = 0
    while COPY_SUFFIX.search(stem):
        stem = COPY_SUFFIX.sub("", stem)
        count += 1
    return stem, count


def find_copy_duplicates(files):
    """이름이 ' (n)'만 다르고 내용이 같은 파일을 찾습니다.

    같은 묶음에서 번호가 가장 적게 붙은 파일을 원본으로 남기고,
    원본과 내용이 똑같은 나머지를 돌려줍니다.
    """
    groups = {}
    for f in files:
        base, n = strip_copy_suffix(f.stem)
        groups.setdefault((base, f.suffix.lower()), []).append((n, f))

    dups = set()
    for members in groups.values():
        if len(members) < 2:
            continue
        members.sort(key=lambda m: (m[0], len(m[1].name), m[1].name))
        kept = []
        for _, f in members:
            if any(f.stat().st_size == k.stat().st_size and filecmp.cmp(f, k, shallow=False)
                   for k in kept):
                dups.add(f)
            else:
                kept.append(f)
    return dups


def plan_moves(root: Path):
    """(원본, 대상) 목록을 만듭니다. 미리보기 중에 생길 이름 충돌도 반영합니다."""
    files = sorted((f for f in root.iterdir() if not should_skip(f)), key=lambda p: p.name.lower())
    copy_dups = find_copy_duplicates(files)

    planned = set()
    moves = []
    for f in files:
        dest_dir = root / category_for(f)
        target = dest_dir / f.name
        if f in copy_dups or (target.exists() and filecmp.cmp(f, target, shallow=False)):
            dest_dir = root / DUPLICATES
            target = dest_dir / f.name

        # 디스크에 있는 파일 + 이번에 이동하기로 한 파일 모두와 겹치지 않게
        n = 0
        candidate = target
        while candidate.exists() or candidate in planned:
            n += 1
            candidate = target.with_name(f"{target.stem} ({n}){target.suffix}")
        planned.add(candidate)
        moves.append((f, candidate))
    return moves


def main() -> int:
    parser = argparse.ArgumentParser(description="폴더의 파일을 종류별로 정리합니다.")
    parser.add_argument("folder", nargs="?", default="sample_downloads",
                        help="정리할 폴더 (기본값: sample_downloads)")
    parser.add_argument("--apply", action="store_true",
                        help="실제로 이동합니다. 없으면 미리보기만 합니다.")
    args = parser.parse_args()

    root = Path(args.folder).expanduser()
    if not root.is_dir():
        print(f"폴더를 찾을 수 없습니다: {root}", file=sys.stderr)
        return 1

    moves = plan_moves(root)
    if not moves:
        print("정리할 파일이 없습니다.")
        return 0

    mode = "이동" if args.apply else "미리보기"
    counts = {}
    for src, dst in moves:
        rel = dst.relative_to(root)
        print(f"[{mode}] {src.name}  ->  {rel}")
        counts[rel.parts[0]] = counts.get(rel.parts[0], 0) + 1
        if args.apply:
            dst.parent.mkdir(exist_ok=True)
            shutil.move(str(src), str(dst))

    print()
    print("요약: " + ", ".join(f"{k} {v}개" for k, v in sorted(counts.items())))
    if not args.apply:
        print("실제로 이동하려면 --apply 를 붙여 다시 실행하세요.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
