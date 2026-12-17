#!/usr/bin/env python3
"""폴더 안 사진 이름을 '촬영날짜_순번' 형식(예: 20261015_001.png)으로 바꿉니다.

사용법:
    py rename_photos.py <폴더>            # 미리보기 (실제로 바꾸지 않음)
    py rename_photos.py <폴더> --apply    # 실제로 이름 변경
    py rename_photos.py --undo <로그.csv>  # 바꾼 이름 되돌리기

규칙:
    - 폴더 맨 위에 있는 사진만 처리합니다 (하위 폴더는 건드리지 않음).
    - 촬영날짜는 다음 순서로 찾습니다.
        1) JPEG의 EXIF 촬영일시(DateTimeOriginal)
        2) 파일 이름 속 날짜 (예: '스크린샷 2026-10-15 204541', 'IMG_20261015_204541')
        3) 파일 수정한 날짜
    - 순번은 날짜마다 001부터, 촬영 시각 순서로 붙입니다.
    - 확장자는 그대로 두고 소문자로 맞춥니다.
    - --apply 하면 폴더 안에 rename_log_<시각>.csv를 남겨 --undo로 되돌릴 수 있습니다.
"""

import argparse
import csv
import re
import struct
import sys
from datetime import datetime
from pathlib import Path

IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".gif", ".bmp", ".webp", ".heic", ".tif", ".tiff"}

NAME_PATTERNS = [
    # 2026-10-15 204541 / 2026-10-15_20-45-41 / 20261015_204541 / 20261015-204541
    re.compile(r"(?<!\d)(\d{4})-?(\d{2})-?(\d{2})[ _-](\d{2})[-.]?(\d{2})[-.]?(\d{2})(?!\d)"),
    # 날짜만: 2026-10-15 / 20261015
    re.compile(r"(?<!\d)(\d{4})-?(\d{2})-?(\d{2})(?!\d)"),
]


def exif_datetime(path: Path):
    """JPEG에서 EXIF DateTimeOriginal(없으면 DateTime)을 읽습니다. 실패하면 None."""
    if path.suffix.lower() not in {".jpg", ".jpeg"}:
        return None
    try:
        with open(path, "rb") as fp:
            if fp.read(2) != b"\xff\xd8":
                return None
            while True:
                marker = fp.read(2)
                if len(marker) < 2 or marker[0] != 0xFF:
                    return None
                size = struct.unpack(">H", fp.read(2))[0]
                if marker[1] == 0xE1:
                    data = fp.read(size - 2)
                    if data[:6] == b"Exif\x00\x00":
                        return _parse_tiff_datetime(data[6:])
                    return None
                if marker[1] == 0xDA:  # 이미지 데이터 시작: EXIF 없음
                    return None
                fp.seek(size - 2, 1)
    except (OSError, struct.error):
        return None


def _parse_tiff_datetime(tiff: bytes):
    endian = "<" if tiff[:2] == b"II" else ">"

    def ifd_entries(offset):
        count = struct.unpack(endian + "H", tiff[offset:offset + 2])[0]
        for i in range(count):
            e = offset + 2 + i * 12
            tag, typ, n, val = struct.unpack(endian + "HHI4s", tiff[e:e + 12])
            yield tag, typ, n, val

    def ascii_value(n, val):
        off = struct.unpack(endian + "I", val)[0]
        return tiff[off:off + n].rstrip(b"\x00").decode("ascii", "ignore")

    found = {}
    ifd0 = struct.unpack(endian + "I", tiff[4:8])[0]
    for tag, typ, n, val in ifd_entries(ifd0):
        if tag == 0x0132:
            found["DateTime"] = ascii_value(n, val)
        elif tag == 0x8769:  # Exif SubIFD
            sub = struct.unpack(endian + "I", val)[0]
            for t2, _, n2, v2 in ifd_entries(sub):
                if t2 == 0x9003:
                    found["DateTimeOriginal"] = ascii_value(n2, v2)
    for key in ("DateTimeOriginal", "DateTime"):
        try:
            return datetime.strptime(found[key], "%Y:%m:%d %H:%M:%S")
        except (KeyError, ValueError):
            pass
    return None


def name_datetime(path: Path):
    for pat in NAME_PATTERNS:
        m = pat.search(path.stem)
        if m:
            try:
                return datetime(*map(int, m.groups()))
            except ValueError:
                continue
    return None


def taken_at(path: Path):
    """(촬영일시, 출처)를 돌려줍니다."""
    dt = exif_datetime(path)
    if dt:
        return dt, "EXIF"
    dt = name_datetime(path)
    if dt:
        return dt, "파일이름"
    return datetime.fromtimestamp(path.stat().st_mtime), "수정날짜"


def plan(folder: Path):
    photos = [p for p in folder.iterdir()
              if p.is_file() and p.suffix.lower() in IMAGE_EXTS and not p.name.startswith(".")]
    info = sorted(((taken_at(p), p) for p in photos), key=lambda x: (x[0][0], x[1].name.lower()))

    seq = {}
    result = []
    for (dt, source), p in info:
        day = dt.strftime("%Y%m%d")
        seq[day] = seq.get(day, 0) + 1
        result.append((p, f"{day}_{seq[day]:03d}{p.suffix.lower()}", dt, source))
    return result


def apply(folder: Path, moves):
    todo = [(p, folder / new) for p, new, _, _ in moves if p.name != new]
    # 1단계: 임시 이름으로 (새 이름이 다른 파일의 현재 이름과 겹쳐도 안전하게)
    temps = []
    for i, (src, dst) in enumerate(todo):
        tmp = folder / f".__renaming_{i}__{src.suffix}"
        src.rename(tmp)
        temps.append((src, tmp, dst))
    # 2단계: 최종 이름으로
    for _, tmp, dst in temps:
        if dst.exists():
            raise FileExistsError(f"이미 있는 파일: {dst}")
        tmp.rename(dst)

    log = folder / f"rename_log_{datetime.now():%Y%m%d_%H%M%S}.csv"
    with open(log, "w", newline="", encoding="utf-8-sig") as fp:
        w = csv.writer(fp)
        w.writerow(["원래 이름", "새 이름"])
        for src, _, dst in temps:
            w.writerow([src.name, dst.name])
    return len(temps), log


def undo(log: Path):
    folder = log.parent
    with open(log, newline="", encoding="utf-8-sig") as fp:
        rows = list(csv.reader(fp))[1:]
    temps = []
    for i, (old, new) in enumerate(rows):
        tmp = folder / f".__undo_{i}__{Path(new).suffix}"
        (folder / new).rename(tmp)
        temps.append((tmp, folder / old))
    for tmp, dst in temps:
        tmp.rename(dst)
    print(f"{len(temps)}개 파일 이름을 되돌렸습니다.")


def main() -> int:
    ap = argparse.ArgumentParser(description="사진 이름을 '촬영날짜_순번'으로 바꿉니다.")
    ap.add_argument("folder", nargs="?", help="사진 폴더")
    ap.add_argument("--apply", action="store_true", help="실제로 바꿉니다. 없으면 미리보기만 합니다.")
    ap.add_argument("--undo", metavar="LOG", help="rename_log_*.csv로 되돌립니다.")
    args = ap.parse_args()

    if args.undo:
        undo(Path(args.undo))
        return 0
    if not args.folder:
        ap.error("폴더를 지정하세요.")

    folder = Path(args.folder).expanduser()
    if not folder.is_dir():
        print(f"폴더를 찾을 수 없습니다: {folder}", file=sys.stderr)
        return 1

    moves = plan(folder)
    if not moves:
        print("사진이 없습니다.")
        return 0

    sources = {}
    for p, new, dt, source in moves:
        mark = "  (변경 없음)" if p.name == new else ""
        print(f"{p.name}  ->  {new}   [{dt:%Y-%m-%d %H:%M:%S}, {source}]{mark}")
        sources[source] = sources.get(source, 0) + 1
    print()
    print(f"사진 {len(moves)}개 / 날짜 출처: " + ", ".join(f"{k} {v}개" for k, v in sources.items()))

    if args.apply:
        n, log = apply(folder, moves)
        print(f"{n}개 이름을 바꿨습니다. 되돌리기: py rename_photos.py --undo \"{log}\"")
    else:
        print("실제로 바꾸려면 --apply 를 붙여 다시 실행하세요.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
