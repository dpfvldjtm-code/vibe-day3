"""PDF 작업 도구: 수료증 PDF 합치기, 학과안내.pdf 장별로 나누기, 장학금 공고의 표를 엑셀로 옮기기.

사용법
  python3 pdf_tools.py merge --preview  # 합칠 순서와 만들 파일만 보여 준다 (미리보기, 파일을 안 바꿈)
  python3 pdf_tools.py merge          # output/수료증/ 의 Word 수료증을 PDF로 바꾸고,
                                      # 이름순으로 합쳐 output/수료증_전체.pdf 를 만든다
  python3 pdf_tools.py split          # 학과안내.pdf 를 목차 기준으로 나눌 쪽 범위만 보여 준다 (미리보기)
  python3 pdf_tools.py split --run    # 보여 준 범위대로 output/학과안내/ 에 장마다 저장한다
  python3 pdf_tools.py table          # 문서/장학금_공고.pdf 의 표를 output/장학금_자격.xlsx 로 옮긴다
  python3 pdf_tools.py share          # 공유용 PDF 미리보기: 쪽 번호·'사본' 표시 위치와 겹침만 검사
  python3 pdf_tools.py share --run    # 수료증_전체.pdf 로 쪽 번호 PDF, '사본' 표시 PDF 두 개를 따로 만든다

규칙
  - 원본(Word 수료증, 학과안내.pdf)은 읽기만 하고 바꾸지 않는다.
  - 합치는 순서: 파일 이름의 사람 이름 가나다순 (김민준 → 김민준_2).
  - 수료증 PDF 가 한 쪽을 넘으면 알린다. 합친 뒤 쪽 수와 이름 순서를 다시 확인한다.
  - 나누는 기준: 첫 쪽 '목차'의 장 제목. 각 장은 그 제목으로 시작하는 쪽부터 다음 장 앞쪽까지.
    표지·목차 쪽은 어느 장에도 넣지 않는다.
  - 표 옮기기: PDF에 그어진 선으로 행·열을 정하고, 글자 위치로 칸을 채운다 (선 없는 표는 못 찾음).
    글자는 원본 그대로 옮기고(숫자로 바꾸지 않음), 옮긴 뒤 행 수와 내용을 원본과 대조한다.

PDF 처리는 macOS 기본 기능(PDFKit)을 쓰는 pdf_helper.swift 가 맡는다. 추가 설치 없음.
단, PDFKit 이 글자 위치를 제대로 못 읽는 PDF(Chrome으로 만든 PDF 등)는 PDF 내용을 직접 읽는다.
"""

import json
import re
import subprocess
import sys
import unicodedata
import zlib
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
HELPER = BASE_DIR / "pdf_helper.swift"

CERT_DIR = BASE_DIR / "output" / "수료증"
CERT_MERGED = BASE_DIR / "output" / "수료증_전체.pdf"

GUIDE = BASE_DIR / "학과안내.pdf"
GUIDE_OUT = BASE_DIR / "output" / "학과안내"

SHARE_NUMBER = BASE_DIR / "output" / "수료증_전체_쪽번호.pdf"
SHARE_COPY = BASE_DIR / "output" / "수료증_전체_사본.pdf"

TABLE_SRC = BASE_DIR / "문서" / "장학금_공고.pdf"
TABLE_OUT = BASE_DIR / "output" / "장학금_자격.xlsx"
TABLE_SHEET = "신청 자격"


def nfc(text) -> str:
    return unicodedata.normalize("NFC", str(text))


def helper(*args) -> str:
    result = subprocess.run(["swift", str(HELPER), *map(str, args)], capture_output=True, text=True)
    if result.returncode != 0:
        raise SystemExit(f"오류: {result.stderr.strip()}")
    return result.stdout


def pdf_info(path: Path) -> dict:
    return json.loads(helper("info", path))


def first_line(text: str) -> str:
    return next((l.strip() for l in text.splitlines() if l.strip()), "")


# ══ 수료증 합치기 ══════════════════════════════════════
def person_sort_key(path: Path):
    """'수료증_김민준_2' → ('김민준', 2): 이름 가나다순, 동명이인은 번호순."""
    stem = nfc(path.stem).split("_", 1)[-1]
    m = re.fullmatch(r"(.+)_(\d+)", stem)
    return (m.group(1), int(m.group(2))) if m else (stem, 1)


def preview_merge():
    """파일을 쓰지 않고, 합칠 순서와 실행하면 생기는 파일을 보여 준다."""
    docs = sorted(CERT_DIR.glob("*.docx"), key=person_sort_key)
    if not docs:
        raise SystemExit(f"Word 수료증이 없습니다: {CERT_DIR}  (먼저 python3 make_docs.py)")
    names = [nfc(d.stem).replace("수료증_", "") for d in docs]
    print(f"Word 수료증: {len(docs)}개 ({CERT_DIR.relative_to(BASE_DIR)}/)")
    print(f"합칠 순서 (이름 가나다순, 1쪽에 한 명):")
    for start in range(0, len(names), 10):
        chunk = names[start:start + 10]
        print(f"  {start + 1:>3}~{start + len(chunk):<3} " + ", ".join(chunk))
    same = sorted({person_sort_key(d)[0] for d in docs if person_sort_key(d)[1] > 1})
    if same:
        print("동명이인: " + ", ".join(f"{n} → {n}_2" for n in same) + " 순서")

    pdfs = [d.with_suffix(".pdf") for d in docs]
    existing = [p for p in pdfs if p.exists()]
    planned = {nfc(p.name) for p in pdfs}
    stale = sorted(nfc(p.name) for p in CERT_DIR.glob("*.pdf") if nfc(p.name) not in planned)
    print("\n[실행하면]")
    print(f"  Word 수료증 {len(docs)}개를 PDF로 바꿔 같은 폴더에 저장합니다"
          + (f" (기존 PDF {len(existing)}개는 새로 덮어씀)" if existing else ""))
    print(f"  {CERT_MERGED.relative_to(BASE_DIR)} 로 합칩니다 ({len(docs)}쪽 예정"
          + (f", 기존 {pdf_info(CERT_MERGED)['pages']}쪽 파일은 새로 덮어씀)" if CERT_MERGED.exists() else ")"))
    if stale:
        print(f"  Word 파일이 없는 기존 PDF (합치지 않고, 지우지도 않음): {', '.join(stale)}")
    print("  변환에는 수십 초가 걸립니다. 한글 굵은 글씨가 보이도록 글꼴은 Apple SD Gothic Neo 로 바꿉니다.")
    print("  다 만든 뒤 쪽 수와, 쪽마다 들어 있는 이름 순서를 다시 확인합니다.")
    print("\n미리보기라서 파일을 만들거나 바꾸지 않았습니다.")
    print("실제로 만들려면: python3 pdf_tools.py merge")


def merge_certificates():
    docs = sorted(CERT_DIR.glob("*.docx"), key=person_sort_key)
    if not docs:
        raise SystemExit(f"Word 수료증이 없습니다: {CERT_DIR}  (먼저 python3 make_docs.py)")

    # 1) Word → PDF (같은 폴더, 같은 이름)
    pairs = []
    for d in docs:
        pairs += [d, d.with_suffix(".pdf")]
    helper("convert", *pairs)
    pdfs = [d.with_suffix(".pdf") for d in docs]

    # 2) 한 쪽을 넘는 수료증 찾기
    over = []
    for p in pdfs:
        n = pdf_info(p)["pages"]
        if n != 1:
            over.append((nfc(p.name), n))

    # 3) 이름순으로 합치기
    pages = int(helper("merge", CERT_MERGED, *pdfs).strip())

    # 4) 합친 파일 다시 확인: 쪽마다 들어 있는 이름이 순서대로인지
    merged = pdf_info(CERT_MERGED)
    expected = [person_sort_key(p)[0] for p in pdfs]
    found = []
    for text in merged["text"]:
        m = re.search(r"성명:\s*(\S+)", text)
        found.append(nfc(m.group(1)) if m else "?")
    order_ok = found == expected

    print(f"Word → PDF 변환: {len(pdfs)}개 → {CERT_DIR.relative_to(BASE_DIR)}/")
    print(f"한 쪽을 넘는 수료증: {len(over)}개" + ("" if not over else f" → {over}"))
    print(f"합친 순서 (이름 가나다순): {', '.join(nfc(p.stem).replace('수료증_', '') for p in pdfs[:5])} … "
          f"{', '.join(nfc(p.stem).replace('수료증_', '') for p in pdfs[-2:])}")
    print(f"저장: {CERT_MERGED.relative_to(BASE_DIR)} ({pages}쪽)")
    print(f"확인: 수료증 {len(pdfs)}개 = 합친 파일 {merged['pages']}쪽 → "
          f"{'맞음' if merged['pages'] == len(pdfs) else '안 맞음!'}")
    print(f"확인: 쪽마다 들어 있는 이름이 합친 순서와 같음 → {'맞음' if order_ok else '안 맞음!'}")


# ══ PDF 객체 직접 읽기 ═════════════════════════════════
class RawPdf:
    """단순한 구조(PDF 1.4 식 xref 표, 한 단계 쪽 묶음)의 PDF를 객체 단위로 읽는다.

    macOS PDFKit 이 Chrome으로 만든 PDF의 글자 정보·위치를 제대로 못 다뤄서 쓴다.
    다른 구조의 PDF면 ValueError 를 낸다.
    """

    def __init__(self, path: Path):
        data = self.data = path.read_bytes()
        if b"/ObjStm" in data or b"/XRef" in data or data.count(b"startxref") != 1:
            raise ValueError("지원하지 않는 PDF 구조")
        self.header = data[:data.index(b"\n") + 1]
        xref_at = int(re.search(rb"startxref\s+(\d+)", data[-2048:]).group(1))
        self.trailer = data[data.rindex(b"trailer"):]

        # xref 표에서 객체 위치 읽기
        offsets = {}
        lines = data[xref_at + len(b"xref"):data.rindex(b"trailer")].split(b"\n")
        i = 0
        while i < len(lines):
            head = lines[i].split()
            if len(head) == 2:
                first, count = int(head[0]), int(head[1])
                for k in range(count):
                    off, _, kind = lines[i + 1 + k].split()[:3]
                    if kind == b"n":
                        offsets[first + k] = int(off)
                i += count + 1
            else:
                i += 1
        ordered = sorted(offsets.items(), key=lambda kv: kv[1])
        self.bounds = {num: (off, ordered[j + 1][1] if j + 1 < len(ordered) else xref_at)
                       for j, (num, off) in enumerate(ordered)}

        self.root = int(re.search(rb"/Root\s+(\d+)\s+0\s+R", self.trailer).group(1))
        self.pages_root = int(re.search(rb"/Pages\s+(\d+)\s+0\s+R", self.body(self.root)[0]).group(1))
        pages_dict = self.body(self.pages_root)[0]
        if re.search(rb"/(Resources|MediaBox|CropBox|Rotate)\b", pages_dict):
            raise ValueError("상위에서 물려받는 설정이 있는 PDF")
        self.kids = self.refs(re.search(rb"/Kids\s*\[(.*?)\]", pages_dict, re.S).group(1))
        if (len(self.kids) != pages_dict.count(b" R")
                or any(re.search(rb"/Type\s*/Pages\b", self.body(k)[0]) for k in self.kids)):
            raise ValueError("쪽 묶음이 여러 단계인 PDF")

    @staticmethod
    def refs(d: bytes):
        return [int(x) for x in re.findall(rb"(\d+)\s+0\s+R", d)]

    def body(self, num):
        """객체 번호 → (사전 부분, 스트림 부분 원본 바이트)"""
        a, b = self.bounds[num]
        chunk = self.data[a:b]
        chunk = chunk[chunk.index(b"obj") + 3:chunk.rindex(b"endobj")]
        m = re.search(rb">>\s*stream\r?\n", chunk)
        return (chunk[:m.start() + 2], chunk[m.start() + 2:]) if m else (chunk, b"")

    def stream(self, num) -> bytes:
        """스트림을 풀어서 돌려준다 (FlateDecode 만 지원)."""
        d, s = self.body(num)
        s = s[re.match(rb"\s*stream\r?\n", s).end():s.rindex(b"endstream")]
        return zlib.decompress(s) if b"/FlateDecode" in d else s

    def resolve(self, d: bytes, key: bytes) -> bytes:
        """사전 d 의 key 값. 'N 0 R' 이면 그 객체를 읽어 온다."""
        m = re.search(rb"/" + key + rb"\s*(\d+)\s+0\s+R", d)
        if m:
            return self.body(int(m.group(1)))[0]
        m = re.search(rb"/" + key + rb"\s*(<<(?:[^<>]|<(?!<)|>(?!>)|<<(?:[^<>]|<(?!<)|>(?!>))*>>)*>>)", d)
        return m.group(1) if m else b""


# ══ 쪽 범위 잘라 내기 (글자 정보 보존) ═══════════════════
def copy_pages(src: Path, dst: Path, start: int, end: int) -> bool:
    """원본 PDF에서 start~end 쪽(1부터)과 그 쪽이 쓰는 글꼴·그림만 그대로 복사해 새 PDF를 만든다.

    macOS PDFKit 으로 쪽을 옮기면 일부 PDF(예: Chrome으로 만든 PDF)는 화면은 같아도
    글자 정보가 사라져 검색·복사가 안 된다. 그래서 원본의 객체를 바이트 그대로 옮긴다.
    단순한 구조(PDF 1.4 식 xref 표)만 다루고, 그 밖의 PDF면 False 를 돌려준다.
    """
    try:
        pdf = RawPdf(src)
    except ValueError:
        return False
    header, body, refs, bounds = pdf.header, pdf.body, pdf.refs, pdf.bounds
    root, pages_root, kids = pdf.root, pdf.pages_root, pdf.kids
    chosen = kids[start - 1:end]

    # 고른 쪽에서 닿는 객체만 모으기 (다른 쪽, 쪽 묶음, 카탈로그는 제외)
    skip = {root, pages_root} | (set(kids) - set(chosen))
    keep, todo = [], list(chosen)
    while todo:
        n = todo.pop(0)
        if n in keep or n in skip or n not in bounds:
            continue
        keep.append(n)
        d = body(n)[0]
        if n in chosen:
            d = re.sub(rb"/Parent\s+\d+\s+0\s+R", b"", d)
        todo += refs(d)

    new_no = {old: k + 3 for k, old in enumerate(keep)}  # 1: 카탈로그, 2: 쪽 묶음
    out = bytearray(header + b"%\xe2\xe3\xcf\xd3\n")
    where = {}

    def add(num, content):
        where[num] = len(out)
        out.extend(f"{num} 0 obj\n".encode() + content + b"\nendobj\n")

    add(1, b"<</Type /Catalog\n/Pages 2 0 R>>")
    add(2, b"<</Type /Pages\n/Count %d\n/Kids [%s]>>"
        % (len(chosen), b" ".join(b"%d 0 R" % new_no[c] for c in chosen)))
    for old in keep:
        d, stream = body(old)
        missing = [r for r in refs(d) if r not in new_no and not (old in chosen and r == pages_root)]
        if missing:
            return False  # 다른 쪽을 가리키는 링크 등: 다루지 않음
        d = re.sub(rb"(\d+)\s+0\s+R",
                   lambda m: b"%d 0 R" % new_no[int(m.group(1))] if int(m.group(1)) in new_no else m.group(0), d)
        if old in chosen:
            d = re.sub(rb"/Parent\s+\d+\s+0\s+R", b"/Parent 2 0 R", d)
        add(new_no[old], d.strip() + (b"\n" + stream.strip(b"\r\n") if stream else b""))

    total = len(keep) + 2
    xref = len(out)
    out.extend(f"xref\n0 {total + 1}\n0000000000 65535 f \n".encode())
    for n in range(1, total + 1):
        out.extend(f"{where[n]:010d} 00000 n \n".encode())
    out.extend(f"trailer\n<</Size {total + 1}\n/Root 1 0 R>>\nstartxref\n{xref}\n%%EOF\n".encode())
    dst.write_bytes(out)
    return True


# ══ 학과안내 나누기 ════════════════════════════════════
def plan_chapters(info: dict):
    """목차에서 장 제목을 읽고, 그 제목으로 시작하는 쪽을 찾아 쪽 범위를 정한다."""
    toc_page = next((i for i, t in enumerate(info["text"]) if "목차" in t), None)
    if toc_page is None:
        raise SystemExit("목차 쪽을 찾지 못했습니다.")
    toc_text = info["text"][toc_page].split("목차", 1)[1]
    titles = [nfc(m.group(1)).strip()
              for m in re.finditer(r"^\s*\d+\.\s*(.+?)\s*$", toc_text, re.M)]

    starts = []
    for title in titles:
        page = next((i for i in range(toc_page + 1, info["pages"])
                     if nfc(first_line(info["text"][i])).replace(" ", "") == title.replace(" ", "")), None)
        starts.append(page)
    if None in starts:
        missing = [t for t, s in zip(titles, starts) if s is None]
        raise SystemExit(f"본문에서 시작 쪽을 찾지 못한 장: {missing}")

    chapters = []
    for k, (title, start) in enumerate(zip(titles, starts)):
        end = starts[k + 1] - 1 if k + 1 < len(starts) else info["pages"] - 1
        head, _, rest = title.partition(" ")  # '1장 학과 소개' → '1장', '학과소개'
        clean = lambda s: re.sub(r"[^0-9A-Za-z가-힣]", "", s)
        name = f"{GUIDE.stem}_{clean(head)}_{clean(rest)}.pdf" if rest else f"{GUIDE.stem}_{clean(head)}.pdf"
        chapters.append({"title": title, "start": start + 1, "end": end + 1, "file": name})
    return toc_page + 1, chapters


def split_guide(run: bool):
    info = pdf_info(GUIDE)
    toc_page, chapters = plan_chapters(info)

    print(f"원본: {GUIDE.name} ({info['pages']}쪽, 목차는 {toc_page}쪽)")
    covered = sorted({p for c in chapters for p in range(c["start"], c["end"] + 1)})
    left_out = [p for p in range(1, info["pages"] + 1) if p not in covered]
    print()
    print("  장                   쪽 범위   쪽 수   저장할 파일")
    for c in chapters:
        pages = c["end"] - c["start"] + 1
        rng = f"{c['start']}쪽" if pages == 1 else f"{c['start']}~{c['end']}쪽"
        print(f"  {c['title']:<16}  {rng:<8}  {pages}쪽    {GUIDE_OUT.relative_to(BASE_DIR)}/{c['file']}")
    print()
    print(f"어느 장에도 넣지 않는 쪽: {', '.join(f'{p}쪽' for p in left_out) or '없음'} (표지·목차)")

    if not run:
        print("\n미리보기라서 파일을 만들지 않았습니다. 이 범위대로 나누려면: python3 pdf_tools.py split --run")
        return

    GUIDE_OUT.mkdir(parents=True, exist_ok=True)
    print()
    for c in chapters:
        out = GUIDE_OUT / c["file"]
        if not copy_pages(GUIDE, out, c["start"], c["end"]):
            helper("extract", GUIDE, out, c["start"], c["end"])
            print("  [참고] 이 PDF 구조는 그대로 복사할 수 없어 macOS 기능으로 잘랐습니다 (글자 검색이 안 될 수 있음)")
        check = pdf_info(out)
        # 원본의 해당 쪽과 글자가 똑같은지까지 비교한다
        same_text = check["text"] == info["text"][c["start"] - 1:c["end"]]
        ok = (check["pages"] == c["end"] - c["start"] + 1 and same_text
              and nfc(first_line(check["text"][0])).replace(" ", "") == c["title"].replace(" ", ""))
        print(f"  저장: {out.relative_to(BASE_DIR)} ({check['pages']}쪽, 첫 줄 '{first_line(check['text'][0])}', "
              f"원본과 글자 같음: {'예' if same_text else '아니오'}) → {'맞음' if ok else '확인 필요!'}")


# ══ 표 꺼내기 ══════════════════════════════════════════
TOKEN = re.compile(rb"""\s*(?:
    (?P<dict><<|>>)
  | (?P<hex><[0-9A-Fa-f\s]*>)
  | (?P<str>\((?:\\.|[^\\()])*\))
  | (?P<name>/[^\s/\[\]()<>{}%]*)
  | (?P<num>[+-]?(?:\d+\.?\d*|\.\d+))
  | (?P<arr>[\[\]])
  | (?P<comment>%[^\r\n]*)
  | (?P<op>[A-Za-z'"*][A-Za-z0-9'"*]*)
)""", re.X)


def _mul(m1, m2):
    """행렬 곱 (먼저 m1, 다음 m2 를 적용)"""
    a1, b1, c1, d1, e1, f1 = m1
    a2, b2, c2, d2, e2, f2 = m2
    return (a1 * a2 + b1 * c2, a1 * b2 + b1 * d2, c1 * a2 + d1 * c2, c1 * b2 + d1 * d2,
            e1 * a2 + f1 * c2 + e2, e1 * b2 + f1 * d2 + f2)


def _apply(m, x, y):
    return (m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5])


def _to_unicode(cmap: bytes) -> dict:
    """ToUnicode CMap → {글자 코드: 문자열}"""
    hexs = lambda h: bytes.fromhex(h.decode()).decode("utf-16-be", "replace")
    table = {}
    for block in re.findall(rb"beginbfchar(.*?)endbfchar", cmap, re.S):
        for src, dst in re.findall(rb"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]*)>", block):
            table[int(src, 16)] = hexs(dst)
    for block in re.findall(rb"beginbfrange(.*?)endbfrange", cmap, re.S):
        for lo, hi, dst in re.findall(rb"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*(<[0-9A-Fa-f]*>|\[[^\]]*\])", block):
            lo, hi = int(lo, 16), int(hi, 16)
            if dst.startswith(b"["):
                for k, d in enumerate(re.findall(rb"<([0-9A-Fa-f]*)>", dst)):
                    table[lo + k] = hexs(d)
            else:
                base = int(dst[1:-1], 16)
                for k in range(hi - lo + 1):
                    table[lo + k] = chr(base + k) if base + k < 0x10000 else hexs(b"%04X" % (base + k))
    return table


class _Font:
    def __init__(self, pdf: RawPdf, d: bytes):
        num = lambda key: re.search(rb"/" + key + rb"\s*([+-]?[\d.]+)", d)
        self.two_byte = b"/Type0" in d
        tu = re.search(rb"/ToUnicode\s+(\d+)\s+0\s+R", d)
        self.unicode = _to_unicode(pdf.stream(int(tu.group(1)))) if tu else {}
        fm = re.search(rb"/FontMatrix\s*\[([^\]]*)\]", d)
        self.scale = float(fm.group(1).split()[0]) if fm else 0.001
        self.first = int(num(rb"FirstChar").group(1)) if num(rb"FirstChar") else 0
        w = re.search(rb"/Widths\s*\[([^\]]*)\]", d)
        self.widths = [float(x) for x in w.group(1).split()] if w else []

    def codes(self, s: bytes):
        if self.two_byte:
            return [int.from_bytes(s[i:i + 2], "big") for i in range(0, len(s) - 1, 2)]
        return list(s)

    def width(self, code) -> float:
        k = code - self.first
        w = self.widths[k] if 0 <= k < len(self.widths) else (1000 if self.two_byte else 500)
        return w * (self.scale if not self.two_byte else 0.001)


def _literal(tok: bytes) -> bytes:
    body = tok[1:-1]
    esc = {b"n": b"\n", b"r": b"\r", b"t": b"\t", b"b": b"\b", b"f": b"\f"}
    out, i = bytearray(), 0
    while i < len(body):
        c = body[i:i + 1]
        if c == b"\\" and i + 1 < len(body):
            n = body[i + 1:i + 2]
            m = re.match(rb"[0-7]{1,3}", body[i + 1:])
            if m:
                out.append(int(m.group(), 8) & 0xFF); i += 1 + len(m.group()); continue
            out += esc.get(n, n); i += 2; continue
        out += c; i += 1
    return bytes(out)


def page_marks(pdf: RawPdf, page_no: int):
    """쪽 하나의 글자(위치 포함)와 그어진 선을 쪽 좌표(왼쪽 아래가 0,0)로 돌려준다.

    글자: [(문자, x, y, 폭, 글자 크기)]  — (x, y)는 글자 가운데쯤
    선:   [(x1, y1, x2, y2)]             — 얇은 사각형이나 직선
    """
    page = pdf.body(pdf.kids[page_no - 1])[0]
    res = pdf.resolve(page, b"Resources")
    font_dict = pdf.resolve(res, b"Font")
    fonts = {name.decode(errors="replace"): _Font(pdf, pdf.body(int(num))[0])
             for name, num in re.findall(rb"/([^\s/]+)\s+(\d+)\s+0\s+R", font_dict)}
    contents = re.search(rb"/Contents\s*(\[[^\]]*\]|\d+\s+0\s+R)", page).group(1)
    data = b"\n".join(pdf.stream(n) for n in pdf.refs(contents))

    glyphs, lines = [], []
    ctm, stack = (1, 0, 0, 1, 0, 0), []
    tm = tlm = (1, 0, 0, 1, 0, 0)
    font, size, tc, tw, th, leading = None, 0, 0, 0, 1, 0
    path, cur, lw = [], None, 1
    operands = []

    def show(s: bytes):
        nonlocal tm
        if font is None:
            return
        for code in font.codes(s):
            w = font.width(code)
            adv = (w * size + tc + (tw if not font.two_byte and code == 32 else 0)) * th
            m = _mul(tm, ctm)
            x, y = _apply(m, adv / 2, size * 0.3)
            ch = font.unicode.get(code, "")
            glyphs.append((ch, x, y, abs(adv * m[0]), abs(size * m[3]) or abs(size * m[1])))
            tm = _mul((1, 0, 0, 1, adv, 0), tm)

    for m in TOKEN.finditer(data):
        kind, tok = m.lastgroup, m.group(m.lastgroup)
        if kind == "comment":
            continue
        if kind != "op":
            if kind == "num":
                operands.append(float(tok))
            elif kind == "hex":
                operands.append(bytes.fromhex(re.sub(rb"\s", b"", tok[1:-1]).decode() + ("0" if len(re.sub(rb"\s", b"", tok[1:-1])) % 2 else "")))
            elif kind == "str":
                operands.append(_literal(tok))
            else:
                operands.append(tok)
            continue
        op, a = tok, operands
        operands = []
        if op == b"q":
            stack.append(ctm)
        elif op == b"Q":
            ctm = stack.pop() if stack else ctm
        elif op == b"cm":
            ctm = _mul(tuple(a[-6:]), ctm)
        elif op == b"w":
            lw = a[-1]
        elif op == b"BT":
            tm = tlm = (1, 0, 0, 1, 0, 0)
        elif op == b"Tf":
            font, size = fonts.get(a[-2][1:].decode(errors="replace")), a[-1]
        elif op == b"Tc":
            tc = a[-1]
        elif op == b"Tw":
            tw = a[-1]
        elif op == b"Tz":
            th = a[-1] / 100
        elif op == b"TL":
            leading = a[-1]
        elif op == b"Tm":
            tm = tlm = tuple(a[-6:])
        elif op in (b"Td", b"TD"):
            if op == b"TD":
                leading = -a[-1]
            tm = tlm = _mul((1, 0, 0, 1, a[-2], a[-1]), tlm)
        elif op == b"T*":
            tm = tlm = _mul((1, 0, 0, 1, 0, -leading), tlm)
        elif op == b"Tj":
            show(a[-1])
        elif op in (b"'", b'"'):
            if op == b'"':
                tw, tc = a[-3], a[-2]
            tm = tlm = _mul((1, 0, 0, 1, 0, -leading), tlm)
            show(a[-1])
        elif op == b"TJ":
            depth = 0
            for item in a:
                if item == b"[":
                    depth += 1
                elif item == b"]":
                    depth -= 1
                elif isinstance(item, bytes):
                    show(item)
                elif isinstance(item, float):
                    tm = _mul((1, 0, 0, 1, -item / 1000 * size * th, 0), tm)
        elif op == b"re":
            x, y, w, h = a[-4:]
            corners = [_apply(ctm, x, y), _apply(ctm, x + w, y + h)]
            path.append(("rect", corners))
        elif op == b"m":
            cur = _apply(ctm, a[-2], a[-1])
        elif op == b"l":
            nxt = _apply(ctm, a[-2], a[-1])
            if cur:
                path.append(("line", [cur, nxt]))
            cur = nxt
        elif op in (b"f", b"F", b"f*", b"B", b"B*", b"b", b"b*", b"S", b"s"):
            width = lw * max(abs(ctm[0]), abs(ctm[3]))
            for kind_, ((x1, y1), (x2, y2)) in path:
                x1, x2 = sorted((x1, x2)); y1, y2 = sorted((y1, y2))
                if kind_ == "line" and op in (b"S", b"s", b"B", b"B*", b"b", b"b*"):
                    x1, x2 = (x1 - width / 2, x2 + width / 2) if x2 - x1 < 0.1 else (x1, x2)
                    y1, y2 = (y1 - width / 2, y2 + width / 2) if y2 - y1 < 0.1 else (y1, y2)
                    lines.append((x1, y1, x2, y2))
                elif kind_ == "rect" and ((y2 - y1 <= 2 and x2 - x1 > 2) or (x2 - x1 <= 2 and y2 - y1 > 2)):
                    lines.append((x1, y1, x2, y2))
            path, cur = [], None
        elif op == b"n":
            path, cur = [], None
    return glyphs, lines


def _merge_positions(values, tol=2.0):
    out = []
    for v in sorted(values):
        if out and v - out[-1][-1] <= tol:
            out[-1].append(v)
        else:
            out.append([v])
    return [sum(g) / len(g) for g in out]


def find_tables(glyphs, lines, tol=2.0):
    """선으로 그린 표를 찾아 칸마다 글자를 채운다. 반환: [{"rows": [[칸, ...], ...], "multi_line": [...]}]"""
    # 서로 닿는 선끼리 묶기 (묶음 하나 = 표 하나)
    parent = list(range(len(lines)))

    def find(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    for i, (a1, b1, a2, b2) in enumerate(lines):
        for j in range(i + 1, len(lines)):
            c1, d1, c2, d2 = lines[j]
            if a1 - tol <= c2 and c1 - tol <= a2 and b1 - tol <= d2 and d1 - tol <= b2:
                parent[find(i)] = find(j)
    groups = {}
    for i in range(len(lines)):
        groups.setdefault(find(i), []).append(lines[i])

    tables = []
    for group in groups.values():
        horiz = [l for l in group if l[3] - l[1] <= tol and l[2] - l[0] > tol]
        vert = [l for l in group if l[2] - l[0] <= tol and l[3] - l[1] > tol]
        ys = sorted(_merge_positions([(l[1] + l[3]) / 2 for l in horiz], tol), reverse=True)  # 위 → 아래
        xs = _merge_positions([(l[0] + l[2]) / 2 for l in vert], tol)                          # 왼쪽 → 오른쪽
        if len(ys) < 2 or len(xs) < 2:
            continue
        cells = [[[] for _ in xs[:-1]] for _ in ys[:-1]]
        for g in glyphs:
            ch, x, y = g[0], g[1], g[2]
            r = next((i for i in range(len(ys) - 1) if ys[i + 1] < y < ys[i]), None)
            c = next((i for i in range(len(xs) - 1) if xs[i] < x < xs[i + 1]), None)
            if r is not None and c is not None:
                cells[r][c].append(g)
        rows, multi = [], []
        for r, row in enumerate(cells):
            texts = []
            for c, cell in enumerate(row):
                # 같은 줄끼리 묶어 위에서 아래, 왼쪽에서 오른쪽 순서로 잇는다
                line_groups = []
                for g in sorted(cell, key=lambda g: -g[2]):
                    if line_groups and abs(line_groups[-1][0][2] - g[2]) <= g[4] * 0.5:
                        line_groups[-1].append(g)
                    else:
                        line_groups.append([g])
                parts = ["".join(g[0] for g in sorted(lg, key=lambda g: g[1])) for lg in line_groups]
                if len(parts) > 1:
                    multi.append((r, c))
                texts.append(re.sub(r"\s+", " ", " ".join(parts)).strip())
            rows.append(texts)
        tables.append({"rows": rows, "multi_line": multi, "top": ys[0]})
    return sorted(tables, key=lambda t: -t["top"])


def extract_table():
    from merge import write_xlsx, read_first_sheet
    print(f"원본: {TABLE_SRC.relative_to(BASE_DIR)}")
    pdf = RawPdf(TABLE_SRC)
    found = []
    for page_no in range(1, len(pdf.kids) + 1):
        glyphs, lines = page_marks(pdf, page_no)
        for tbl in find_tables(glyphs, lines):
            found.append((page_no, tbl))
    print(f"찾은 표: {len(found)}개 " + ", ".join(f"({p}쪽, {len(t['rows'])}줄 × {len(t['rows'][0])}칸)" for p, t in found))
    if len(found) != 1:
        raise SystemExit("표가 1개가 아니라서 멈춥니다. 어느 표를 옮길지 정해 주세요.")
    page_no, tbl = found[0]
    header, rows = tbl["rows"][0], tbl["rows"][1:]
    print(f"머리글: {header}")
    for r in rows:
        print("  " + " | ".join(r))
    if tbl["multi_line"]:
        print("여러 줄로 된 칸 (줄을 띄어 써서 이었음):", [f"{r + 1}행 {c + 1}열" for r, c in tbl["multi_line"]])
    empty = [f"{r + 2}행 {header[c]}" for r, row in enumerate(rows) for c, v in enumerate(row) if not v]
    print(f"빈칸: {len(empty)}개" + (f" {empty}" if empty else ""))

    TABLE_OUT.parent.mkdir(parents=True, exist_ok=True)
    write_xlsx(TABLE_OUT, [{"name": TABLE_SHEET, "header": header, "rows": rows,
                            "freeze": True, "text_cols": range(len(header))}])
    print(f"\n저장: {TABLE_OUT.relative_to(BASE_DIR)}")

    # ── 확인 ──
    saved = [read_first_sheet(TABLE_OUT)[k] for k in sorted(read_first_sheet(TABLE_OUT))]
    saved_header, saved_rows = saved[0], saved[1:]
    same_cells = [list(map(str, r)) for r in saved_rows] == rows and list(map(str, saved_header)) == header
    print(f"확인 1) 행 수: 원본 표 {len(rows)}행 (머리글 빼고) / 엑셀 {len(saved_rows)}행 → "
          f"{'같음' if len(saved_rows) == len(rows) else '다름!'}")
    print(f"확인 2) 엑셀을 다시 열어 본 칸 내용이 추출한 내용과 같음 → {'예' if same_cells else '아니오!'}")
    # macOS 기능(PDFKit)이 따로 읽은 글자와 대조: 각 행의 글자가 원본에 그 순서로 들어 있는지
    plain = re.sub(r"\s+", "", nfc("\n".join(pdf_info(TABLE_SRC)["text"])))
    missing = [r[0] for r in rows if re.sub(r"\s+", "", "".join(r)) not in plain]
    print(f"확인 3) 다른 방법(macOS PDFKit)으로 읽은 원본 글자와 행마다 대조: "
          f"{len(rows) - len(missing)}/{len(rows)}행 일치" + (f", 안 맞는 행 {missing}" if missing else ""))


# ══ 공유용 PDF (쪽 번호, '사본' 표시) ═══════════════════
def share_pdfs(run: bool):
    """합친 수료증 PDF 로 공유용 새 파일 두 개를 만든다. 원본은 읽기만 한다.

    - 쪽 번호: 아래 가운데 '1 / 50' 형식. 이름·내용과 겹치면 만들지 않는다.
    - '사본' 표시: 연한 회색, 45도, 쪽 한가운데(본문)에 겹치게. 곱하기로 섞어 그려서
      겹친 글자도 검은색 그대로 읽힌다. 쪽 밖으로 나가면 만들지 않는다.
    """
    import hashlib
    if not CERT_MERGED.exists():
        raise SystemExit(f"합친 수료증이 없습니다: {CERT_MERGED.relative_to(BASE_DIR)}  (먼저 python3 pdf_tools.py merge)")
    md5 = lambda path: hashlib.md5(path.read_bytes()).hexdigest()
    before = md5(CERT_MERGED)
    src = pdf_info(CERT_MERGED)
    print(f"원본: {CERT_MERGED.relative_to(BASE_DIR)} ({src['pages']}쪽) — 읽기만 하고 바꾸지 않음")

    jobs = [("number", SHARE_NUMBER, "쪽 번호", f"아래 가운데, '1 / {src['pages']}' 형식, 진한 회색 10pt"),
            ("watermark", SHARE_COPY, "'사본' 표시", "연한 회색 글자, 45도, 쪽 한가운데(본문)에 겹치게 (겹친 글자는 그대로 검게 보임)")]
    problems = 0
    for mode, out, label, how in jobs:
        plan = json.loads(helper("stamp", CERT_MERGED, "-", mode))["pages"]
        # 쪽 번호는 내용과 겹치면 안 되고, '사본' 표시는 일부러 겹치되 쪽 밖으로 나가면 안 된다
        bad = [p["page"] for p in plan if not p["inside"] or (mode == "number" and p["overlaps"])]
        problems += len(bad)
        sizes = sorted({int(p["size"]) for p in plan})
        print(f"\n[{label}] → {out.relative_to(BASE_DIR)}" + (" (기존 파일은 새로 덮어씀)" if out.exists() else ""))
        print(f"  {how}" + (f", 글자 크기 {sizes[0]}pt" if mode == "watermark" and len(sizes) == 1 else ""))
        p1 = plan[0]
        print(f"  1쪽: 표시 범위 아래에서 {p1['area'][1]:.0f}~{p1['area'][1] + p1['area'][3]:.0f}pt, "
              f"내용 맨 아래 {p1['content_bottom']:.0f}pt")
        if mode == "number":
            print(f"  검사: 이름·내용과 겹치거나 쪽 밖으로 나가는 쪽 {len(bad)}개" + (f" → {bad}" if bad else ""))
        else:
            hit = sum(1 for p in plan if p["overlaps"])
            print(f"  검사: 내용과 겹치는 쪽 {hit}/{len(plan)}개 (의도한 배치), 쪽 밖으로 나가는 쪽 {len(bad)}개"
                  + (f" → {bad}" if bad else ""))

    if not run:
        print("\n미리보기라서 파일을 만들거나 바꾸지 않았습니다.")
        print("실제로 만들려면: python3 pdf_tools.py share --run")
        return
    if problems:
        raise SystemExit("\n문제가 있는 쪽이 있어 만들지 않았습니다. 위치나 크기를 먼저 정해 주세요.")

    for mode, out, _, _ in jobs:
        helper("stamp", CERT_MERGED, out, mode)

    # ── 확인 ──
    names = lambda info: [m.group(1) if (m := re.search(r"성명:\s*(\S+)", nfc(t))) else "?" for t in info["text"]]
    numbered, copied = pdf_info(SHARE_NUMBER), pdf_info(SHARE_COPY)
    n = src["pages"]
    print(f"\n저장: {SHARE_NUMBER.relative_to(BASE_DIR)}, {SHARE_COPY.relative_to(BASE_DIR)}")
    print(f"확인 1) 쪽 수: 원본 {n} / 쪽 번호 {numbered['pages']} / 사본 {copied['pages']} → "
          f"{'같음' if numbered['pages'] == copied['pages'] == n else '다름!'}")
    same = names(numbered) == names(src) == names(copied)
    print(f"확인 2) 쪽마다 이름이 원본과 같은 순서로 그대로 있음 (글자 정보 유지) → {'맞음' if same else '안 맞음!'}")
    wrong_no = [i for i, t in enumerate(numbered["text"], 1) if not re.search(rf"(?<!\d){i}\s*/\s*{n}(?!\d)", t)]
    print(f"확인 3) 쪽 번호가 '1 / {n}' ~ '{n} / {n}' 로 맞게 들어감 → "
          f"{'맞음' if not wrong_no else f'안 맞는 쪽 {wrong_no}'}")
    no_mark = [i for i, t in enumerate(copied["text"], 1) if "사본" not in re.sub(r"\s+", "", nfc(t))]
    print(f"확인 4) 모든 쪽에 '사본' 표시 → {'맞음' if not no_mark else f'빠진 쪽 {no_mark}'}")
    print(f"확인 5) 원본 파일이 그대로임 → {'맞음' if md5(CERT_MERGED) == before else '바뀜!'}")
    print(f"\n첫 쪽을 눈으로 확인하려면: open {SHARE_COPY.relative_to(BASE_DIR)}")


def main():
    command = sys.argv[1] if len(sys.argv) > 1 else ""
    if command == "merge":
        preview_merge() if "--preview" in sys.argv[2:] else merge_certificates()
    elif command == "split":
        split_guide(run="--run" in sys.argv[2:])
    elif command == "table":
        extract_table()
    elif command == "share":
        share_pdfs(run="--run" in sys.argv[2:])
    else:
        print(__doc__)


if __name__ == "__main__":
    main()
