"""사진 폴더의 사진 이름을 '촬영날짜_순번' 형식으로 바꾸는 스크립트.

예) IMG_4821.jpg → 20261210_01.jpg

사용법
  python3 rename_photos.py          # 미리보기만 (아무것도 바꾸지 않음)
  python3 rename_photos.py --run    # 실제로 이름을 바꾸고 log.txt에 기록

촬영 날짜를 정하는 순서
  1. 사진 안의 촬영 정보(EXIF)에 적힌 촬영 날짜
  2. 없으면 파일 이름에 들어 있는 날짜 (예: KakaoTalk_20261211_001.jpg → 20261211)
  3. 둘 다 없으면 이름을 바꾸지 않고 그대로 둔다

순번은 날짜마다 01부터 촬영 시각 순으로 매긴다.
(시각을 모르는 사진은 그 날짜의 맨 뒤, 원래 이름 순)

안전장치
  - 기본은 미리보기. --run을 붙여야만 실제로 바꾼다.
  - 이미 같은 이름의 다른 파일이 있으면 덮어쓰지 않고 다음 순번을 쓴다.
  - 바꾼 내역은 이 스크립트 옆의 log.txt에 남긴다.
"""

import re
import struct
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
PHOTO_DIR = BASE_DIR / "사진"
LOG_FILE = BASE_DIR / "log.txt"
PHOTO_EXTS = [".jpg", ".jpeg", ".png", ".heic"]


# ── 촬영 날짜 읽기 ────────────────────────────────────
def exif_datetime(path: Path):
    """JPEG의 EXIF에서 촬영 일시를 읽는다. 없으면 None."""
    try:
        data = path.read_bytes()
    except OSError:
        return None
    if data[:2] != b"\xff\xd8":
        return None

    pos = 2
    while pos + 4 <= len(data):
        if data[pos] != 0xFF:
            return None
        marker = data[pos + 1]
        if marker in (0xD9, 0xDA):  # 이미지 끝 / 실제 그림 데이터 시작
            return None
        size = struct.unpack(">H", data[pos + 2:pos + 4])[0]
        segment = data[pos + 4:pos + 2 + size]
        if marker == 0xE1 and segment[:6] == b"Exif\x00\x00":
            return _parse_tiff(segment[6:])
        pos += 2 + size
    return None


def _parse_tiff(tiff: bytes):
    if tiff[:2] == b"II":
        bo = "<"
    elif tiff[:2] == b"MM":
        bo = ">"
    else:
        return None

    def read_ifd(offset):
        tags = {}
        if offset + 2 > len(tiff):
            return tags
        count = struct.unpack(bo + "H", tiff[offset:offset + 2])[0]
        for i in range(count):
            e = offset + 2 + i * 12
            if e + 12 > len(tiff):
                break
            tag, typ, n = struct.unpack(bo + "HHI", tiff[e:e + 8])
            raw = tiff[e + 8:e + 12]
            if typ == 2:  # 문자열
                start = e + 8 if n <= 4 else struct.unpack(bo + "I", raw)[0]
                tags[tag] = tiff[start:start + n].rstrip(b"\x00").decode("ascii", "ignore")
            elif typ == 4:  # 숫자 (다른 IFD 위치)
                tags[tag] = struct.unpack(bo + "I", raw)[0]
        return tags

    try:
        ifd0 = read_ifd(struct.unpack(bo + "I", tiff[4:8])[0])
        exif = read_ifd(ifd0[0x8769]) if 0x8769 in ifd0 else {}
    except struct.error:
        return None

    # 촬영 일시 → 디지털화 일시 → 파일 수정 일시(카메라 기록) 순
    for value in (exif.get(0x9003), exif.get(0x9004), ifd0.get(0x0132)):
        if value:
            try:
                return datetime.strptime(value.strip(), "%Y:%m:%d %H:%M:%S")
            except ValueError:
                continue
    return None


DATE_IN_NAME = re.compile(r"(?<!\d)(20\d{2})[-_.]?(\d{2})[-_.]?(\d{2})(?!\d)")


def date_from_name(name: str):
    for m in DATE_IN_NAME.finditer(name):
        try:
            return datetime(int(m[1]), int(m[2]), int(m[3]))
        except ValueError:
            continue
    return None
# ──────────────────────────────────────────────────────


def nfc(text: str) -> str:
    return unicodedata.normalize("NFC", text)


def key(name: str) -> str:
    return nfc(name).casefold()


def make_plan(folder: Path):
    photos = sorted(
        (p for p in folder.iterdir()
         if p.is_file() and not p.name.startswith(".") and p.suffix.lower() in PHOTO_EXTS),
        key=lambda p: key(p.name),
    )

    dated = []    # (날짜문자열, 시각 or None, 파일, 근거)
    no_date = []  # 날짜를 알 수 없는 파일
    for p in photos:
        shot = exif_datetime(p)
        if shot:
            dated.append((shot.strftime("%Y%m%d"), shot, p, "촬영정보"))
            continue
        from_name = date_from_name(p.stem)
        if from_name:
            dated.append((from_name.strftime("%Y%m%d"), None, p, "파일이름"))
        else:
            no_date.append(p)

    # 날짜 → 촬영 시각(모르면 맨 뒤) → 원래 이름 순
    dated.sort(key=lambda d: (d[0], d[1] is None, d[1] or datetime.min, key(d[2].name)))

    renaming = {key(p.name) for _, _, p, _ in dated}
    # 이번에 이름을 바꾸지 않는 파일의 이름은 피한다 (덮어쓰기 금지)
    occupied = {key(p.name) for p in folder.iterdir() if key(p.name) not in renaming}

    plan = []
    counters = {}
    for day, _, src, source in dated:
        while True:
            counters[day] = counters.get(day, 0) + 1
            new_name = f"{day}_{counters[day]:02d}{src.suffix}"
            if key(new_name) not in occupied:
                break
        occupied.add(key(new_name))
        plan.append((src, src.with_name(new_name), source))
    return plan, no_date


def apply(plan):
    """A→B, B→C 처럼 이름이 겹쳐도 안전하도록 임시 이름을 거쳐서 바꾼다."""
    temps = []
    for i, (src, dest, _) in enumerate(plan):
        if src.name == dest.name:
            continue
        tmp = src.with_name(f".renaming_{i}{src.suffix}")
        src.rename(tmp)
        temps.append((tmp, dest))
    for tmp, dest in temps:
        if dest.exists():
            raise FileExistsError(f"{dest.name} 이(가) 이미 있어 멈춥니다 ({tmp.name} 확인 필요)")
        tmp.rename(dest)
    return len(temps)


def main():
    run = "--run" in sys.argv[1:]
    folder = PHOTO_DIR
    if not folder.is_dir():
        print(f"폴더를 찾을 수 없습니다: {folder}")
        sys.exit(1)

    plan, no_date = make_plan(folder)
    tag = "[변경]" if run else "[미리보기]"

    print(f"대상 폴더: {folder}")
    print("모드: 실제 변경" if run else "모드: 미리보기 (실제로 바꾸지 않음)")
    print()

    width = max((len(nfc(s.name)) for s, _, _ in plan), default=0)
    for src, dest, source in plan:
        if src.name == dest.name:
            print(f"  [그대로] {nfc(src.name)}  (이미 형식에 맞음)")
        else:
            print(f"  {tag} {nfc(src.name):<{width}} → {dest.name}   (날짜: {source})")

    if no_date:
        print()
        print(f"■ 촬영 날짜를 몰라 그대로 둠 ({len(no_date)}개)")
        for p in no_date:
            print(f"  [그대로] {nfc(p.name)}")

    changed = apply(plan) if run else 0
    todo = sum(1 for s, d, _ in plan if s.name != d.name)

    print()
    print(f"총 {len(plan) + len(no_date)}장 중 이름 바꿀 대상 {todo}장, 실제 변경 {changed}장")

    if run and changed:
        stamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with LOG_FILE.open("a", encoding="utf-8") as f:
            f.write(f"[{stamp}] {nfc(folder.name)} 이름 바꾸기 ({changed}장)\n")
            for src, dest, source in plan:
                if src.name != dest.name:
                    f.write(f"  {nfc(src.name)} → {dest.name} (날짜: {source})\n")
            f.write("\n")
        print(f"바꾼 내역을 {LOG_FILE.name}에 남겼습니다.")
    elif not run:
        print("실제로 바꾸려면: python3 rename_photos.py --run")


if __name__ == "__main__":
    main()
