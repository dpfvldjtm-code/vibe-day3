"""참가자명단.xlsx 와 Word 템플릿으로 사람마다 수료증을 만드는 스크립트.

사용법
  python3 make_docs.py --preview  # 미리보기만: 만들 내용과 번호 계획을 보여 준다 (파일을 만들거나 바꾸지 않음)
  python3 make_docs.py --sample   # 샘플 3명만 output/수료증_샘플/ 에 만든다 (발급대장은 쓰지 않음)
  python3 make_docs.py            # 전체를 output/수료증/ 에 만들고 발급대장을 남긴다

규칙
  - 템플릿의 {{이름}} {{학과}} {{학년}} 자리를 명단 값으로 채운다.
  - {{발급일}}, {{과정명}} 처럼 명단에 없는 값은 아래 FIXED_VALUES 에서 채운다.
  - 학년이 '미기재'인 사람은 '심리학과 미기재학년' 이 되지 않도록 학년 부분을 뺀다.
    (소속: 심리학과 2학년 → 소속: 심리학과)
  - 파일 이름은 '수료증_이름.docx'. 동명이인은 명단 순서대로 _2, _3 을 붙인다.
  - 다 만든 뒤 문서에 {{ }} 가 남았는지 검사한다.
  - 샘플은 긴 이름, 학년 미기재, 명단 첫 사람으로 고른다.

발급번호와 발급대장
  - 수료증마다 {{발급번호}} 를 넣는다: DCU-AI-2026-001, DCU-AI-2026-002 ...
  - 번호는 이름 가나다순으로 매긴다. 동명이인은 명단 순서대로.
  - 누구에게 몇 번을 발급했는지 수료증_발급대장.xlsx 에 남긴다.
  - 한 번 발급한 번호는 바꾸지 않는다. 다시 실행해도 같은 사람(이름+연락처)은 같은 번호,
    새로 추가된 사람만 마지막 번호 다음부터 가나다순으로 이어서 받는다.

Word 없이, 추가 설치 없이 Python 기본 기능만으로 만든다.
명단은 merge.py 가 만든 참가자명단.xlsx 의 첫 시트(가리지 않은 원본)를 쓴다.
"""

import re
import sys
import unicodedata
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

from merge import read_first_sheet, write_xlsx, MISSING

BASE_DIR = Path(__file__).resolve().parent
TEMPLATE = BASE_DIR / "templates" / "수료증_템플릿.docx"
ROSTER = BASE_DIR / "참가자명단.xlsx"
OUT_DIR = BASE_DIR / "output" / "수료증"
SAMPLE_DIR = BASE_DIR / "output" / "수료증_샘플"
LEDGER = BASE_DIR / "수료증_발급대장.xlsx"
FILE_PREFIX = "수료증"

# 명단에 없는 값: 모든 사람에게 같은 값
FIXED_VALUES = {
    "발급일": "2026년 12월 17일",
    "과정명": "바이브코딩 기반 AI Agent 제작",
}

# 발급번호: NUMBER_PREFIX + 3자리 순번 → DCU-AI-2026-001
NUMBER_PREFIX = "DCU-AI-2026-"
NUMBER_DIGITS = 3

# 학년이 미기재일 때 통째로 지울 부분
GRADE_PART = " {{학년}}학년"

LEDGER_HEADER = ["발급번호", "이름", "학과", "학년", "연락처", "발급일", "파일 이름"]
PLACEHOLDER = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")


def nfc(text) -> str:
    return unicodedata.normalize("NFC", str(text))


def person_key(name, phone):
    """같은 사람인지 가리는 기준: 이름 + 연락처 숫자."""
    return (nfc(name).strip(), re.sub(r"\D", "", str(phone or "")))


def load_roster():
    rows = read_first_sheet(ROSTER)
    order = sorted(rows)
    header = [str(h).strip() for h in rows[order[0]]]
    people = []
    for r in order[1:]:
        values = rows[r] + [None] * len(header)
        people.append({h: values[i] for i, h in enumerate(header)})
    return people


def load_ledger():
    """기존 발급대장: [{발급번호, 이름, ...}, ...]. 없으면 빈 목록."""
    if not LEDGER.exists():
        return []
    rows = read_first_sheet(LEDGER)
    order = sorted(rows)
    header = [str(h).strip() for h in rows[order[0]]]
    entries = []
    for r in order[1:]:
        values = rows[r] + [None] * len(header)
        entries.append({h: values[i] for i, h in enumerate(header)})
    return entries


def safe_filename(text: str) -> str:
    return re.sub(r'[\\/:*?"<>|]', "_", text).strip()


def plan_filenames(people):
    """명단 순서대로 파일 이름을 정한다. 동명이인은 _2, _3 ..."""
    seen = {}
    names = []
    for p in people:
        base = f"{FILE_PREFIX}_{safe_filename(nfc(p['이름']))}"
        seen[base] = seen.get(base, 0) + 1
        names.append(f"{base}.docx" if seen[base] == 1 else f"{base}_{seen[base]}.docx")
    return names


def assign_numbers(people, ledger):
    """사람마다 발급번호를 정한다. 대장에 있는 사람은 그 번호 그대로, 새 사람은 가나다순으로 이어서."""
    issued = {person_key(e["이름"], e["연락처"]): str(e["발급번호"]) for e in ledger}
    used = [int(m.group(1)) for n in issued.values()
            if (m := re.fullmatch(re.escape(NUMBER_PREFIX) + r"(\d+)", n))]
    next_no = max(used, default=0) + 1

    numbers, is_new = {}, {}
    for i, p in enumerate(people):
        key = person_key(p["이름"], p["연락처"])
        if key in issued:
            numbers[i], is_new[i] = issued[key], False
    # 새 사람: 이름 가나다순, 같은 이름이면 명단 순서
    for i in sorted((i for i in range(len(people)) if i not in numbers),
                    key=lambda i: (nfc(people[i]["이름"]), i)):
        numbers[i], is_new[i] = f"{NUMBER_PREFIX}{next_no:0{NUMBER_DIGITS}d}", True
        next_no += 1
    return numbers, is_new


def fill_xml(xml: str, values: dict) -> str:
    if values.get("학년") == MISSING and GRADE_PART in xml:
        xml = xml.replace(GRADE_PART, "")

    def replace(m):
        key = m.group(1)
        if key not in values:
            return m.group(0)  # 모르는 자리 표시는 그대로 두고 나중에 검사에서 알린다
        return escape(nfc(values[key]))

    return PLACEHOLDER.sub(replace, xml)


def xml_lines(xml: str) -> list:
    """document.xml 의 문단별 글자 (빈 문단 제외)."""
    paras = re.findall(r"<w:p[ >].*?</w:p>", xml, re.S)
    lines = ["".join(re.findall(r"<w:t(?: [^>]*)?>([^<]*)</w:t>", p)) for p in paras]
    return [l for l in lines if l.strip()]


def docx_text(path: Path) -> list:
    """docx의 문단별 글자 (확인용)."""
    with zipfile.ZipFile(path) as z:
        return xml_lines(z.read("word/document.xml").decode("utf-8"))


def make_doc(template: zipfile.ZipFile, values: dict, out_path: Path):
    with zipfile.ZipFile(out_path, "w") as out:
        for info in template.infolist():
            data = template.read(info.filename)
            if info.filename.startswith("word/") and info.filename.endswith(".xml"):
                text = data.decode("utf-8")
                if "{{" in text:
                    data = fill_xml(text, values).encode("utf-8")
            # 템플릿의 ZipInfo 를 그대로 쓰면 writestr 가 그 값을 바꿔 템플릿을 다시 읽을 때 깨진다
            new_info = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            new_info.compress_type = info.compress_type
            new_info.external_attr = info.external_attr
            out.writestr(new_info, data)


def pick_samples(people):
    """까다로운 경우를 포함한 샘플 3명: 가장 긴 이름, 학년 미기재, 명단 첫 사람."""
    picks = []
    longest = max(range(len(people)), key=lambda i: len(nfc(people[i]["이름"])))
    picks.append(longest)
    missing = next((i for i, p in enumerate(people) if MISSING in (p.get("학년"), p.get("학과"))), None)
    if missing is not None and missing not in picks:
        picks.append(missing)
    for i in range(len(people)):
        if len(picks) >= 3:
            break
        if i not in picks:
            picks.append(i)
    return sorted(picks)


def show_preview(people, filenames, numbers, is_new, ledger):
    """파일을 쓰지 않고, 실제로 만들 때 무엇이 생기고 바뀌는지 보여 준다."""
    with zipfile.ZipFile(TEMPLATE) as template:
        body = template.read("word/document.xml").decode("utf-8")
    keys = set(PLACEHOLDER.findall(body))
    print(f"명단: {ROSTER.name} {len(people)}명")
    print(f"템플릿: {TEMPLATE.relative_to(BASE_DIR)}  (자리 표시: {', '.join('{{' + k + '}}' for k in sorted(keys))})")
    unknown = keys - set(people[0]) - set(FIXED_VALUES) - {"발급번호"}
    if unknown:
        print(f"  [주의] 명단에도 FIXED_VALUES 에도 없는 자리 표시: {sorted(unknown)}")
    print("고정 값: " + ", ".join(f"{k}={v}" for k, v in FIXED_VALUES.items()))

    print("\n[수료증 내용 미리보기] 까다로운 경우를 포함한 3명")
    for i in pick_samples(people):
        values = {k: ("" if v is None else v) for k, v in people[i].items()}
        values.update(FIXED_VALUES)
        values["발급번호"] = numbers[i]
        print(f"■ {filenames[i]}")
        for line in xml_lines(fill_xml(body, values)):
            print(f"    {line}")

    no_name = [i + 2 for i, p in enumerate(people) if p.get("이름") in (None, "", MISSING)]
    new = sorted((i for i in range(len(people)) if is_new[i] and i + 2 not in no_name), key=lambda i: numbers[i])
    print(f"\n[발급번호] 대장에 있는 사람 {len(people) - len(new) - len(no_name)}명은 번호 그대로, "
          f"새로 발급 {len(new)}명")
    for i in new[:10]:
        print(f"  {numbers[i]}  {nfc(people[i]['이름'])}  {people[i]['학과']}")
    if len(new) > 10:
        print(f"  ... 외 {len(new) - 10}명 (마지막 {numbers[new[-1]]})")

    existing = {nfc(p.name) for p in OUT_DIR.glob("*.docx")} if OUT_DIR.exists() else set()
    planned = {nfc(filenames[i]) for i in range(len(people)) if i + 2 not in no_name}
    print(f"\n[실행하면]")
    print(f"  {OUT_DIR.relative_to(BASE_DIR)}/ 에 수료증 {len(planned)}개를 만듭니다"
          + (f" (같은 이름의 기존 파일 {len(planned & existing)}개는 새로 덮어씀)" if planned & existing else ""))
    print(f"  {LEDGER.name}: 기존 {len(ledger)}건 + 새로 {len(new)}건 = {len(ledger) + len(new)}건")
    if no_name:
        print(f"  이름이 없어 건너뛸 명단 행: {no_name}")
    stale = sorted(existing - planned)
    if stale:
        print(f"  이번 명단에 없는 기존 문서 (지우지 않음): {', '.join(stale)}")
    dup = len(numbers) - len(set(numbers.values()))
    print(f"검사: 겹치는 발급번호 {dup}개")
    print("\n미리보기라서 파일을 만들거나 바꾸지 않았습니다.")
    print("실제로 만들려면: python3 make_docs.py")


def main():
    sample = "--sample" in sys.argv[1:]
    people = load_roster()
    filenames = plan_filenames(people)
    ledger = load_ledger()
    numbers, is_new = assign_numbers(people, ledger)
    if "--preview" in sys.argv[1:]:
        show_preview(people, filenames, numbers, is_new, ledger)
        return

    targets = list(range(len(people)))
    out_dir = OUT_DIR
    if sample:
        targets = pick_samples(people)
        out_dir = SAMPLE_DIR
    out_dir.mkdir(parents=True, exist_ok=True)

    skipped, leftovers, made = [], [], []
    with zipfile.ZipFile(TEMPLATE) as template:
        template_keys = set()
        for info in template.infolist():
            if info.filename.startswith("word/") and info.filename.endswith(".xml"):
                template_keys |= set(PLACEHOLDER.findall(template.read(info.filename).decode("utf-8")))

        for i in targets:
            person = people[i]
            if person.get("이름") in (None, "", MISSING):
                skipped.append((i + 2, "이름 없음"))
                continue
            values = {k: ("" if v is None else v) for k, v in person.items()}
            values.update(FIXED_VALUES)
            values["발급번호"] = numbers[i]
            out_path = out_dir / filenames[i]
            make_doc(template, values, out_path)
            left = [line for line in docx_text(out_path) if "{{" in line]
            if left:
                leftovers.append((out_path.name, left))
            made.append((i, out_path))

    # 발급대장 (전체 생성 때만 쓴다)
    made_idx = {i for i, _ in made}
    new_entries = [[numbers[i], nfc(people[i]["이름"]), people[i]["학과"], people[i]["학년"],
                    people[i]["연락처"], FIXED_VALUES["발급일"], filenames[i]]
                   for i in range(len(people)) if is_new[i] and i in made_idx]
    old_entries = [[e.get(h) for h in LEDGER_HEADER] for e in ledger]
    ledger_rows = sorted(old_entries + new_entries, key=lambda r: str(r[0]))
    if not sample:
        write_xlsx(LEDGER, [{"name": "발급대장", "header": LEDGER_HEADER, "rows": ledger_rows,
                             "freeze": True, "text_cols": [4]}])

    # ── 결과 보고 ──
    print(f"템플릿: {TEMPLATE.relative_to(BASE_DIR)}")
    print(f"자리 표시: {', '.join('{{' + k + '}}' for k in sorted(template_keys))}")
    unknown = template_keys - set(people[0]) - set(FIXED_VALUES) - {"발급번호"}
    if unknown:
        print(f"  [주의] 명단에도 FIXED_VALUES 에도 없는 자리 표시: {sorted(unknown)}")
    print("고정 값: " + ", ".join(f"{k}={v}" for k, v in FIXED_VALUES.items()))
    print()

    if sample:
        for i, path in made:
            print(f"■ {path.relative_to(BASE_DIR)}")
            for line in docx_text(path):
                print(f"    {line}")
            print()
        print(f"발급번호 계획 ({'기존 대장 ' + str(len(ledger)) + '건 이어서' if ledger else '새 대장'}, 이름 가나다순):")
        for i in sorted(range(len(people)), key=lambda i: numbers[i]):
            mark = "" if is_new[i] else "  (대장에 있음)"
            print(f"  {numbers[i]}  {nfc(people[i]['이름'])}  {people[i]['학과']}  → {filenames[i]}{mark}")
        print()
    else:
        print(f"만든 파일: {len(made)}개 → {out_dir.relative_to(BASE_DIR)}/")
        print(f"발급대장: {LEDGER.name} (전체 {len(ledger_rows)}건, 이번에 새로 발급 {len(new_entries)}건)")

    for row, why in skipped:
        print(f"  [건너뜀] 명단 {row}행: {why}")
    print(f"검사: {{{{ }}}} 가 남은 문서 {len(leftovers)}개" + ("" if not leftovers else f" → {leftovers}"))
    dup_numbers = len(numbers) - len(set(numbers.values()))
    print(f"검사: 겹치는 발급번호 {dup_numbers}개")

    if sample:
        print(f"\n샘플 {len(made)}개를 만들었습니다. 발급대장은 쓰지 않았습니다.")
        print("확인 후 전체 생성: python3 make_docs.py")
    else:
        files_now = sorted(out_dir.glob("*.docx"))
        print(f"개수 확인: 명단 {len(people)}명, 폴더 안 문서 {len(files_now)}개, 건너뜀 {len(skipped)}명 → "
              f"{'맞음' if len(files_now) == len(people) - len(skipped) else '안 맞음!'}")
        expected = {nfc(path.name) for _, path in made}
        extra = [nfc(p.name) for p in files_now if nfc(p.name) not in expected]
        if extra:  # 지우지 않고 알리기만 한다
            print(f"  이번 명단에 없는 문서 (예전에 만든 것, 지우지 않음): {', '.join(extra)}")


if __name__ == "__main__":
    main()
