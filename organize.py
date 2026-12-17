"""sample_downloads 폴더를 정리하는 스크립트.

1단계: 파일을 확장자 규칙대로 폴더에 나눠 담는다.
2단계: 이미지/ 폴더의 사진 이름을 '촬영날짜_순번' 형식으로 바꾼다.
       예) IMG_4821.jpg → 20261210_01.jpg

사용법
  python3 organize.py            # 미리보기만 (아무것도 옮기거나 바꾸지 않음)
  python3 organize.py --run      # 실제로 옮기고 이름을 바꾼 뒤 log.txt에 기록

안전장치
  - 기본은 미리보기(dry run). --run을 붙여야만 실제로 바꾼다.
  - 같은 이름 파일이 있으면 덮어쓰지 않는다.
    (폴더 정리는 _1, _2 ... 를 붙이고, 사진 이름은 다음 순번을 쓴다)
  - 옮기거나 바꾼 내역은 이 스크립트 옆의 log.txt에 남긴다.
  - 폴더 안의 하위 폴더와 숨김 파일(.DS_Store 등)은 옮기지 않는다.
  - KEEP_EXTS에 넣은 확장자는 정리하지 않고 그 자리에 그대로 둔다 (지금은 설치 파일 .exe .dmg .msi).
  - 촬영 날짜(사진 속 촬영 정보)가 없는 사진은 이름을 바꾸지 않고 목록으로만 보여 준다.
  - 이미 '촬영날짜_순번' 이름인 사진은 다시 바꾸지 않는다.
"""

import re
import shutil
import struct
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

# ── 정리 규칙 ─────────────────────────────────────────
# 옮길 폴더: 확장자 목록 (대소문자 구분 없음)
RULES = {
    "문서": [".pdf", ".docx", ".hwp", ".txt"],
    "엑셀": [".xlsx", ".xls", ".csv"],
    "이미지": [".jpg", ".png", ".gif"],
    "압축": [".zip"],
}
OTHER_FOLDER = "기타"  # 위에 없는 확장자 (확장자가 없는 파일 포함)
KEEP_EXTS = [".exe", ".dmg", ".msi"]  # 설치 파일: 정리하지 않고 그대로 둔다

PHOTO_FOLDER = "이미지"  # 2단계에서 사진 이름을 바꿀 폴더
# ──────────────────────────────────────────────────────

BASE_DIR = Path(__file__).resolve().parent
TARGET_DIR = BASE_DIR / "sample_downloads"
LOG_FILE = BASE_DIR / "log.txt"
DATED_NAME = re.compile(r"^(\d{8})_(\d{2,})$")  # 이미 바꾼 이름: 20261210_01


def nfc(text: str) -> str:
    return unicodedata.normalize("NFC", text)


def key(name: str) -> str:
    """macOS 파일 이름 비교용: 한글 자모 정규화 + 대소문자 무시."""
    return nfc(name).casefold()


def visible_files(folder: Path):
    if not folder.is_dir():
        return []
    return sorted(
        (p for p in folder.iterdir() if p.is_file() and not p.name.startswith(".")),
        key=lambda p: key(p.name),
    )


# ══ 1단계: 폴더 정리 ═══════════════════════════════════
def folder_for(path: Path) -> str:
    ext = path.suffix.lower()
    for folder, exts in RULES.items():
        if ext in exts:
            return folder
    return OTHER_FOLDER


def unique_dest(dest_dir: Path, name: str, taken: set) -> Path:
    """dest_dir에 이미 있거나 이번에 쓰기로 한 이름이면 _1, _2 ...를 붙인다."""
    stem, suffix = Path(name).stem, Path(name).suffix
    candidate = name
    n = 0
    while (dest_dir / candidate).exists() or key(str(dest_dir / candidate)) in taken:
        n += 1
        candidate = f"{stem}_{n}{suffix}"
    taken.add(key(str(dest_dir / candidate)))
    return dest_dir / candidate


def plan_moves(target: Path):
    taken = set()
    moves = []  # (원래 위치, 폴더 이름, 옮길 위치)
    kept = []
    for src in visible_files(target):
        if src.suffix.lower() in KEEP_EXTS:
            kept.append(src)
            continue
        folder = folder_for(src)
        moves.append((src, folder, unique_dest(target / folder, src.name, taken)))
    return moves, kept


# ══ 2단계: 사진 이름 바꾸기 ════════════════════════════
def shot_datetime(path: Path):
    """사진 속 촬영 정보(EXIF)에서 촬영 일시를 읽는다. 없으면 None."""
    try:
        data = path.read_bytes()
    except OSError:
        return None
    if data[:2] == b"\xff\xd8":  # JPEG
        pos = 2
        while pos + 4 <= len(data) and data[pos] == 0xFF:
            marker = data[pos + 1]
            if marker in (0xD9, 0xDA):  # 이미지 끝 / 그림 데이터 시작
                break
            size = struct.unpack(">H", data[pos + 2:pos + 4])[0]
            segment = data[pos + 4:pos + 2 + size]
            if marker == 0xE1 and segment[:6] == b"Exif\x00\x00":
                return _read_tiff_date(segment[6:])
            pos += 2 + size
    elif data[:8] == b"\x89PNG\r\n\x1a\n":  # PNG (eXIf 덩어리가 있을 때만)
        pos = 8
        while pos + 8 <= len(data):
            length = struct.unpack(">I", data[pos:pos + 4])[0]
            kind = data[pos + 4:pos + 8]
            if kind == b"eXIf":
                return _read_tiff_date(data[pos + 8:pos + 8 + length])
            if kind == b"IEND":
                break
            pos += 12 + length
    return None


def _read_tiff_date(tiff: bytes):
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
            if typ == 2:  # 글자
                start = e + 8 if n <= 4 else struct.unpack(bo + "I", raw)[0]
                tags[tag] = tiff[start:start + n].rstrip(b"\x00").decode("ascii", "ignore")
            elif typ == 4:  # 숫자 (다른 묶음의 위치)
                tags[tag] = struct.unpack(bo + "I", raw)[0]
        return tags

    try:
        ifd0 = read_ifd(struct.unpack(bo + "I", tiff[4:8])[0])
        exif = read_ifd(ifd0[0x8769]) if 0x8769 in ifd0 else {}
    except struct.error:
        return None

    # 촬영 일시 → 디지털화 일시 → 카메라가 적은 일시 순으로 찾는다
    for value in (exif.get(0x9003), exif.get(0x9004), ifd0.get(0x0132)):
        if value:
            try:
                return datetime.strptime(value.strip(), "%Y:%m:%d %H:%M:%S")
            except ValueError:
                continue
    return None


def plan_renames(target: Path, moves):
    """1단계가 끝난 뒤의 이미지 폴더를 기준으로 이름 바꿀 목록을 만든다.

    돌려주는 값
      renames: (바꾸기 전 위치, 바꾼 뒤 위치, 촬영 일시)
      no_date: 촬영 날짜가 없어 그대로 둘 사진
      done:    이미 '촬영날짜_순번' 이름이라 그대로 둘 사진
    """
    photo_dir = target / PHOTO_FOLDER
    photo_exts = RULES[PHOTO_FOLDER]

    # 1단계 후 이미지 폴더에 있게 될 파일: (그때의 위치, 지금 읽을 수 있는 위치)
    after = [(p, p) for p in visible_files(photo_dir)]
    after += [(dest, src) for src, folder, dest in moves if folder == PHOTO_FOLDER]
    after.sort(key=lambda a: key(a[0].name))

    # 1단계 후 이미지 폴더에 생길 모든 이름 (사진이 아닌 것, 하위 폴더 포함)
    all_names = {key(p.name) for p in photo_dir.iterdir()} if photo_dir.is_dir() else set()
    all_names |= {key(dest.name) for _, folder, dest in moves if folder == PHOTO_FOLDER}

    todo, no_date, done = [], [], []
    for final_path, readable in after:
        if final_path.suffix.lower() not in photo_exts:
            continue
        shot = shot_datetime(readable)
        if shot is None:
            no_date.append(final_path)
            continue
        m = DATED_NAME.match(final_path.stem)
        if m and m[1] == shot.strftime("%Y%m%d"):
            done.append(final_path)
        else:
            todo.append((final_path, shot))

    # 이번에 바꾸지 않는 파일의 이름은 쓰지 않는다 (덮어쓰기 금지)
    occupied = all_names - {key(p.name) for p, _ in todo}

    renames = []
    counters = {}
    for src, shot in sorted(todo, key=lambda t: (t[1], key(t[0].name))):
        day = shot.strftime("%Y%m%d")
        while True:
            counters[day] = counters.get(day, 0) + 1
            new_name = f"{day}_{counters[day]:02d}{src.suffix}"
            if key(new_name) not in occupied:
                break
        occupied.add(key(new_name))
        renames.append((src, src.with_name(new_name), shot))
    return renames, no_date, done


def apply_renames(renames):
    """A→B, B→C 처럼 이름이 겹쳐도 안전하도록 임시 이름을 거쳐서 바꾼다."""
    temps = []
    for i, (src, dest, _) in enumerate(renames):
        tmp = src.with_name(f".renaming_{i}{src.suffix}")
        src.rename(tmp)
        temps.append((tmp, dest))
    for tmp, dest in temps:
        if dest.exists():
            raise FileExistsError(f"{dest.name} 이(가) 이미 있어 멈춥니다 ({tmp.name} 확인 필요)")
        tmp.rename(dest)


def write_log(title, lines):
    stamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with LOG_FILE.open("a", encoding="utf-8") as f:
        f.write(f"[{stamp}] {title}\n")
        for line in lines:
            f.write(f"  {line}\n")
        f.write("\n")


# ══ 실행 ══════════════════════════════════════════════
def main():
    run = "--run" in sys.argv[1:]
    target = TARGET_DIR
    if not target.is_dir():
        print(f"폴더를 찾을 수 없습니다: {target}")
        sys.exit(1)

    moves, kept = plan_moves(target)
    renames, no_date, done = plan_renames(target, moves)

    print(f"대상 폴더: {target}")
    print("모드: 실제 실행" if run else "모드: 미리보기 (실제로 옮기거나 바꾸지 않음)")

    # ── 1단계 출력 ──
    print()
    print("━━ 1단계: 확장자별로 폴더 정리 ━━")
    tag = "[이동]" if run else "[미리보기]"
    for folder in list(RULES) + [OTHER_FOLDER]:
        items = [(s, d) for s, f, d in moves if f == folder]
        if not items:
            continue
        print(f"■ {folder}/ ({len(items)}개)")
        for src, dest in items:
            renamed = dest.name != src.name
            shown = f"{folder}/{dest.name}" if renamed else f"{folder}/"
            note = "  (같은 이름이 있어 이름 바꿈)" if renamed else ""
            print(f"  {tag} {nfc(src.name)} → {nfc(shown)}{note}")
    if kept:
        print(f"■ 그대로 둠 ({len(kept)}개)")
        for src in kept:
            print(f"  [그대로] {nfc(src.name)}")
    if not moves:
        print("  옮길 파일 없음 (이미 정리되어 있음)")

    # ── 2단계 출력 ──
    print()
    print(f"━━ 2단계: {PHOTO_FOLDER}/ 사진 이름 바꾸기 (촬영날짜_순번) ━━")
    tag = "[변경]" if run else "[미리보기]"
    width = max((len(nfc(s.name)) for s, _, _ in renames), default=0)
    for src, dest, shot in renames:
        print(f"  {tag} {nfc(src.name):<{width}} → {dest.name}   (촬영 {shot:%Y-%m-%d %H:%M})")
    for p in done:
        print(f"  [그대로] {nfc(p.name)}  (이미 촬영날짜_순번 이름)")
    if not renames and not done:
        print("  이름을 바꿀 사진 없음")
    if no_date:
        print(f"■ 촬영 날짜가 없어 이름을 바꾸지 않은 사진 ({len(no_date)}개)")
        for p in no_date:
            print(f"  [그대로] {nfc(p.name)}")

    # ── 실제 실행 ──
    if run:
        for src, folder, dest in moves:
            dest.parent.mkdir(exist_ok=True)
            shutil.move(str(src), str(dest))
        if moves:
            write_log(f"{target.name} 정리 ({len(moves)}개 이동)",
                      [f"{nfc(s.name)} → {nfc(f)}/{nfc(d.name)}" for s, f, d in moves])
        apply_renames(renames)
        if renames:
            write_log(f"{target.name}/{PHOTO_FOLDER} 사진 이름 바꾸기 ({len(renames)}장)",
                      [f"{nfc(s.name)} → {d.name} (촬영 {t:%Y-%m-%d %H:%M})" for s, d, t in renames])

    # ── 요약 ──
    print()
    print(f"[1단계] 총 {len(moves) + len(kept)}개 파일 중 정리 대상 {len(moves)}개, "
          f"그대로 둠 {len(kept)}개, 실제 이동 {len(moves) if run else 0}개")
    print(f"[2단계] 사진 {len(renames) + len(done) + len(no_date)}장 중 이름 바꿀 대상 {len(renames)}장, "
          f"촬영 날짜 없음 {len(no_date)}장, 실제 변경 {len(renames) if run else 0}장")
    if run and (moves or renames):
        print(f"바꾼 내역을 {LOG_FILE.name}에 남겼습니다.")
    elif not run:
        print("실제로 실행하려면: python3 organize.py --run")


if __name__ == "__main__":
    main()
