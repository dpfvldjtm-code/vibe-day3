"""회의록에서 결정 사항만 뽑아 한 장으로 정리한다.

사용법
  python3 decisions.py      # 회의록/*.docx → output/결정사항정리.xlsx

규칙
  - 각 회의록의 '결정 사항' 소제목(띄어쓰기 무시) 아래부터 다음 소제목 전까지만 읽는다.
  - 결정 사항을 적는 세 가지 방식을 모두 읽는다.
      목록  "내용 (담당: 이름, 기한: 11/10)"
      번호  "1) 내용 / 담당 이름 / 12/20까지"
      표    결정 내용 | 담당자 | 기한
    "결정된 사항이 없다" 문장은 0건으로 센다.
    어느 방식에도 맞지 않는 문장이 있으면 파일을 만들지 않고 그 문장을 보여 준다.
  - 담당자는 이름만 남긴다 (예: '총무 이하은' → '이하은').
  - 기한에는 연도가 없으므로, 회의 날짜에 더 가까운 쪽 연도로 정한다
    (예: 12/02 회의의 '3/06' → 2027-03-06). 회의 날짜보다 앞선 기한이 나오면 알린다.
  - 기한이 빠른 순서로 정렬한다. '회의록별 건수' 시트에는 결정이 없는 회의도 0건으로 넣는다.
  - 회의록 원본은 읽기만 하고 바꾸지 않는다.
"""

import re
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from datetime import date
from pathlib import Path

from merge import read_first_sheet, write_xlsx

BASE_DIR = Path(__file__).resolve().parent
MINUTES_DIR = BASE_DIR / "회의록"
OUT = BASE_DIR / "output" / "결정사항정리.xlsx"

HEADER = ["회의 날짜", "결정 내용", "담당자", "기한"]
COUNT_HEADER = ["회의 날짜", "회의록 파일", "결정 건수", "비고"]

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# 목록형: 내용 (담당: 이름, 기한: 11/10)
LIST_RE = re.compile(r"^(?P<what>.+?)\s*\(\s*담당\s*:?\s*(?P<who>[^,()]+?)\s*,\s*기한\s*:?\s*(?P<due>[^()]+?)\s*\)\s*$")
# 번호형: 1) 내용 / 담당 이름 / 12/20까지
NUM_RE = re.compile(r"^\d+\s*[).]\s*(?P<what>.+?)\s*/\s*담당\s*:?\s*(?P<who>[^/]+?)\s*/\s*(?P<due>.+?)\s*$")
NONE_RE = re.compile(r"결정(된|한)?\s*사항(이|은)?\s*없")
FULL_DATE_RE = re.compile(r"(\d{4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})")
MONTH_DAY_RE = re.compile(r"(\d{1,2})\s*(?:/|월|\.)\s*(\d{1,2})")


def nfc(text) -> str:
    return unicodedata.normalize("NFC", str(text))


def squash(text: str) -> str:
    return re.sub(r"\s+", "", text)


def read_blocks(path: Path):
    """본문을 순서대로 읽는다: ("p", 스타일, 글자) 또는 ("tbl", "", [[칸, ...], ...])"""
    text = lambda el: nfc("".join(t.text or "" for t in el.iter(W + "t"))).strip()
    with zipfile.ZipFile(path) as z:
        body = ET.fromstring(z.read("word/document.xml")).find(W + "body")
    blocks = []
    for el in body:
        if el.tag == W + "p":
            style = el.find(f"{W}pPr/{W}pStyle")
            blocks.append(("p", style.get(W + "val") if style is not None else "", text(el)))
        elif el.tag == W + "tbl":
            rows = [[text(tc) for tc in tr.findall(W + "tc")] for tr in el.findall(W + "tr")]
            blocks.append(("tbl", "", rows))
    return blocks


def is_heading(block) -> bool:
    return block[0] == "p" and block[1].lower().startswith(("heading", "title"))


def meeting_date(path: Path, blocks) -> date:
    """'일시: 2026-11-04 18:00' 줄에서 회의 날짜를 읽고, 파일 이름의 날짜와 같은지 확인한다."""
    in_doc = next((FULL_DATE_RE.search(b[2]) for b in blocks
                   if b[0] == "p" and b[2].startswith("일시") and FULL_DATE_RE.search(b[2])), None)
    in_name = FULL_DATE_RE.search(nfc(path.stem))
    found = [date(*map(int, m.groups())) for m in (in_doc, in_name) if m]
    if not found:
        raise SystemExit(f"회의 날짜를 찾지 못했습니다: {nfc(path.name)}")
    if len(set(found)) > 1:
        raise SystemExit(f"본문 날짜와 파일 이름 날짜가 다릅니다: {nfc(path.name)} {found}")
    return found[0]


def due_date(text: str, meeting: date):
    """기한 글자 → 날짜. 연도가 없으면 회의 날짜에 더 가까운 해로 정한다."""
    m = FULL_DATE_RE.search(text)
    if m:
        return date(*map(int, m.groups()))
    m = MONTH_DAY_RE.search(text)
    if not m:
        return None
    month, day = map(int, m.groups())
    candidates = []
    for year in (meeting.year - 1, meeting.year, meeting.year + 1):
        try:
            candidates.append(date(year, month, day))
        except ValueError:
            pass
    return min(candidates, key=lambda d: abs((d - meeting).days)) if candidates else None


def split_owner(who: str):
    """'총무 이하은' → ('이하은', '총무'). 이름은 마지막 낱말로 본다."""
    parts = who.split()
    return parts[-1], " ".join(parts[:-1])


def table_items(rows):
    """결정 사항 표 → [(내용, 담당, 기한 글자)]. 머리글로 열 위치를 찾는다."""
    head = [squash(c) for c in rows[0]]
    col = lambda word: next((i for i, h in enumerate(head) if word in h), None)
    i_what, i_who, i_due = col("내용"), col("담당"), col("기한")
    if None in (i_what, i_who, i_due):
        return None
    return [(r[i_what], r[i_who], r[i_due]) for r in rows[1:] if any(c.strip() for c in r)]


def read_minutes(path: Path):
    blocks = read_blocks(path)
    meeting = meeting_date(path, blocks)
    start = next((i for i, b in enumerate(blocks) if is_heading(b) and squash(b[2]) == "결정사항"), None)
    if start is None:
        raise SystemExit(f"'결정 사항' 소제목을 찾지 못했습니다: {nfc(path.name)}")
    end = next((i for i in range(start + 1, len(blocks)) if is_heading(blocks[i])), len(blocks))

    items, unread, says_none, styles = [], [], False, set()
    for kind, _, content in blocks[start + 1:end]:
        if kind == "tbl":
            found = table_items(content)
            if found is None:
                unread.append(f"표 머리글을 알 수 없음: {content[0]}")
            else:
                items += found
                styles.add("표")
        elif not content:
            continue
        elif NONE_RE.search(content):
            says_none = True
        elif m := LIST_RE.match(content):
            items.append((m["what"], m["who"], m["due"]))
            styles.add("목록")
        elif m := NUM_RE.match(content):
            items.append((m["what"], m["who"], m["due"]))
            styles.add("번호")
        else:
            unread.append(content)

    decisions = []
    for what, who, due_text in items:
        name, role = split_owner(who.strip())
        due = due_date(due_text, meeting)
        if due is None:
            unread.append(f"기한을 읽지 못함: {due_text}")
            continue
        decisions.append({"meeting": meeting, "what": what.strip(), "who": name, "role": role,
                          "due": due, "due_text": due_text.strip()})
    return {"file": nfc(path.name), "meeting": meeting, "decisions": decisions, "unread": unread,
            "says_none": says_none, "styles": styles, "all_text": "\n".join(
                b[2] if b[0] == "p" else "\n".join("\t".join(r) for r in b[2]) for b in blocks)}


def main():
    files = sorted(MINUTES_DIR.glob("*.docx"), key=lambda p: nfc(p.name))
    files = [p for p in files if not p.name.startswith("~$")]  # Word 임시 파일 제외
    if not files:
        raise SystemExit(f"회의록이 없습니다: {MINUTES_DIR}")
    minutes = [read_minutes(p) for p in files]

    print(f"회의록 {len(minutes)}개")
    for m in minutes:
        how = ", ".join(sorted(m["styles"])) or ("결정 없음 문장" if m["says_none"] else "-")
        print(f"  {m['file']}: {len(m['decisions'])}건 ({how})")

    unread = [(m["file"], u) for m in minutes for u in m["unread"]]
    if unread:
        print("\n읽지 못한 문장이 있어 파일을 만들지 않았습니다:")
        for f, u in unread:
            print(f"  {f}: {u}")
        raise SystemExit(1)
    no_decision = [m["file"] for m in minutes if not m["decisions"] and not m["says_none"]]
    if no_decision:
        print("\n주의: 결정 사항이 비어 있는데 '없다'는 문장도 없는 회의록:", no_decision)

    decisions = [d for m in minutes for d in m["decisions"]]
    order = {id(d): i for i, d in enumerate(decisions)}
    decisions.sort(key=lambda d: (d["due"], d["meeting"], order[id(d)]))

    rows = [[d["meeting"].isoformat(), d["what"], d["who"], d["due"].isoformat()] for d in decisions]
    counts = [[m["meeting"].isoformat(), m["file"], len(m["decisions"]),
               "결정 사항 없음" if not m["decisions"] else ""] for m in minutes]
    OUT.parent.mkdir(parents=True, exist_ok=True)
    write_xlsx(OUT, [
        {"name": "결정 사항", "header": HEADER, "rows": rows, "freeze": True, "text_cols": (0, 3)},
        {"name": "회의록별 건수", "header": COUNT_HEADER, "rows": counts, "freeze": True,
         "total": ["합계", "", sum(c[2] for c in counts), ""], "text_cols": (0,)},
    ])

    print(f"\n[결정 사항] 기한이 빠른 순, {len(rows)}건")
    for r in rows:
        print("  " + " | ".join(r))
    print(f"\n저장: {OUT.relative_to(BASE_DIR)} (시트: 결정 사항, 회의록별 건수)")

    # ── 알릴 것 ──
    roles = [f"{d['role']} {d['who']} → {d['who']}" for d in decisions if d["role"]]
    if roles:
        print("직책을 뗀 담당자:", ", ".join(sorted(set(roles))))
    other_year = [f"{d['meeting']} 회의의 '{d['due_text']}' → {d['due']}" for d in decisions
                  if d["due"].year != d["meeting"].year]
    if other_year:
        print("회의와 다른 해로 정한 기한:", "; ".join(other_year))
    before = [f"{d['what']} ({d['meeting']} 회의, 기한 {d['due']})" for d in decisions if d["due"] < d["meeting"]]
    print(f"회의 날짜보다 앞선 기한: {len(before)}건" + (f" {before}" if before else ""))

    # ── 확인 ──
    total = sum(len(m["decisions"]) for m in minutes)
    saved = read_first_sheet(OUT)
    saved_rows = [saved[k] for k in sorted(saved)][1:]
    print(f"\n확인 1) 회의록별 건수 합계 {total} = 표의 행 수 {len(rows)} = 저장한 엑셀 행 수 {len(saved_rows)} → "
          f"{'맞음' if total == len(rows) == len(saved_rows) else '안 맞음!'}")
    zero = [m["file"] for m in minutes if not m["decisions"]]
    print(f"확인 2) 결정이 없는 회의도 건수 시트에 0건으로 들어감: {zero if zero else '해당 없음'}")
    text_of = {m["meeting"]: squash(m["all_text"]) for m in minutes}
    not_in = [d["what"] for d in decisions
              if squash(d["what"]) not in text_of[d["meeting"]] or d["who"] not in text_of[d["meeting"]]]
    print(f"확인 3) 결정 내용·담당자가 그 회의록 원문에 그대로 있음: {len(decisions) - len(not_in)}/{len(decisions)}건"
          + (f", 안 맞음 {not_in}" if not_in else ""))
    is_sorted = all(rows[i][3] <= rows[i + 1][3] for i in range(len(rows) - 1))
    print(f"확인 4) 기한이 빠른 순서로 정렬됨 → {'맞음' if is_sorted else '안 맞음!'}")


if __name__ == "__main__":
    main()
