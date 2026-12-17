"""신청서/ 폴더의 엑셀 파일을 하나로 합쳐 참가자명단.xlsx를 만드는 스크립트.

사용법
  python3 merge.py             # 참가자명단.xlsx 와 참가자명단_공유용.xlsx 를 만든다
  python3 merge.py --preview   # 미리보기만 (파일을 만들거나 바꾸지 않음)

규칙
  - 열은 이름, 학과, 학년, 연락처, 신청일 순서로 맞춘다.
  - '전화번호' 열은 '연락처'로 통일한다.
  - 머리글('이름'으로 시작하는 행) 위의 제목 행은 건너뛴다.
  - 빈 행은 버린다.
  - 연락처는 010-1234-5678 형식으로 통일하고 글자(텍스트)로 저장한다.
    형식을 알 수 없는 번호는 그대로 두고 '형식 확인 필요'로 보여 준다.
  - 이름과 연락처가 같으면 중복으로 보고 처음 나온 것 하나만 남긴다.
  - 버린 행(중복, 빈 행)은 '지운 행' 시트에 이유와 함께 기록한다.
  - 빈칸은 '미기재'로 채우고 '미기재 목록' 시트에 따로 보여 준다.
  - 학과명 앞뒤 공백은 정리한다. 비슷한 학과명(예: '경영학과'와 '경영학 과')은
    고치지 않고 실행 결과 화면에 목록으로만 보여 준다.
  - 단, 사람이 확인하고 고치기로 정한 학과명은 DEPT_FIX 표대로 고친다.
  - 원본 파일은 읽기만 하고 바꾸지 않는다.

공유용 파일 (참가자명단_공유용.xlsx)
  - 이름은 가운데 글자를 가린다: 오*연 (2자는 김*, 4자 이상은 첫·끝 글자만 남김: 남****늘)
  - 연락처는 가운데 4자리를 가린다: 010-****-5678
  - '원본파일' 열과 '지운 행'·'미기재 목록' 시트는 넣지 않는다.
  - '참가자명단'(가림)과 '학과별 인원'(차트 포함) 시트만 넣는다.

서식
  - 머리글은 굵게, 남색 배경에 흰 글자. 열 너비는 내용에 맞춤. 첫 행 고정.
  - '학과별 인원' 시트에 학과별 인원 표와 가로 막대 차트를 넣는다.

openpyxl 같은 추가 설치 없이 Python 기본 기능만으로 엑셀을 읽고 쓴다.
"""

import re
import sys
import unicodedata
from difflib import SequenceMatcher
from itertools import combinations
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from xml.sax.saxutils import escape

BASE_DIR = Path(__file__).resolve().parent
SOURCE_DIR = BASE_DIR / "신청서"
OUTPUT_FILE = BASE_DIR / "참가자명단.xlsx"
SHARE_FILE = BASE_DIR / "참가자명단_공유용.xlsx"   # 개인정보를 가린 공유용

COLUMNS = ["이름", "학과", "학년", "연락처", "신청일"]
SAME_COLUMN = {"전화번호": "연락처"}  # 같은 뜻의 열 이름 → 통일할 이름

NS = {
    "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
M = "{%s}" % NS["m"]


# ══ 엑셀 읽기 ══════════════════════════════════════════
def col_index(ref: str) -> int:
    n = 0
    for ch in re.match(r"[A-Z]+", ref).group():
        n = n * 26 + ord(ch) - 64
    return n - 1


def read_first_sheet(path: Path):
    """첫 번째 시트를 {행 번호: [값, ...]} 으로 읽는다. 빈 행은 들어 있지 않다."""
    with zipfile.ZipFile(path) as z:
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            for si in ET.fromstring(z.read("xl/sharedStrings.xml")).findall("m:si", NS):
                shared.append("".join(t.text or "" for t in si.iter(M + "t")))

        workbook = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        targets = {r.get("Id"): r.get("Target") for r in rels}
        first = workbook.find("m:sheets", NS)[0]
        target = targets[first.get("{%s}id" % NS["r"])].lstrip("/")
        if not target.startswith("xl/"):
            target = "xl/" + target
        sheet = ET.fromstring(z.read(target))

    rows = {}
    for row in sheet.iter(M + "row"):
        cells = {}
        for c in row.findall("m:c", NS):
            kind, v = c.get("t"), c.find("m:v", NS)
            if kind == "s" and v is not None:
                value = shared[int(v.text)]
            elif kind == "inlineStr":
                value = "".join(t.text or "" for t in c.iter(M + "t"))
            elif v is not None and kind in ("str", "b", "e"):
                value = v.text
            elif v is not None:
                number = float(v.text)
                value = int(number) if number.is_integer() else number
            else:
                value = None
            if isinstance(value, str):
                value = unicodedata.normalize("NFC", value)
            cells[col_index(c.get("r"))] = value
        if any(v not in (None, "") for v in cells.values()):
            width = max(cells) + 1
            rows[int(row.get("r"))] = [cells.get(i) for i in range(width)]
    return rows


# ══ 엑셀 쓰기 ══════════════════════════════════════════
HEADER_FILL = "1F3864"   # 머리글 배경: 남색
HEADER_FONT = "FFFFFF"   # 머리글 글자: 흰색
BAR_COLOR = "257DE0"     # 막대 색
TEXT_COLOR = "191919"    # 차트 글자 색
FONT_NAME = "맑은 고딕"

STYLE_NORMAL, STYLE_HEADER, STYLE_BOLD, STYLE_TEXT = 0, 1, 2, 3  # STYLE_TEXT: 셀 서식 '텍스트'

REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
DRAW_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
CHART_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
XDR_NS = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'


def col_letter(i: int) -> str:
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def text_width(value) -> float:
    """엑셀 열 너비 단위로 글자 폭을 어림한다 (한글은 숫자·영문의 약 2배)."""
    if value is None:
        return 0
    return sum(1.8 if unicodedata.east_asian_width(ch) in "WF" else 1.05 for ch in str(value))


def fit_widths(header, rows):
    """열 너비를 내용에 맞춘다: 가장 긴 값 + 여백."""
    widths = []
    for i in range(len(header)):
        longest = max([text_width(header[i])] + [text_width(r[i]) for r in rows if i < len(r)])
        widths.append(round(min(longest + 3, 60), 1))
    return widths


def sheet_xml(sheet):
    header, rows = sheet["header"], sheet["rows"]
    total = sheet.get("total")
    all_rows = [(header, STYLE_HEADER)] + [(r, STYLE_NORMAL) for r in rows]
    if total:
        all_rows.append((total, STYLE_BOLD))

    out = [XML_HEAD, f'<worksheet xmlns="{NS["m"]}" xmlns:r="{REL_NS}">',
           '<sheetViews><sheetView workbookViewId="0">']
    if sheet.get("freeze"):  # 첫 행 고정
        out.append('<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
                   '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/>')
    out.append("</sheetView></sheetViews><cols>")
    for i, w in enumerate(fit_widths(header, rows + ([total] if total else [])), start=1):
        out.append(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>')
    out.append("</cols><sheetData>")
    text_cols = set(sheet.get("text_cols", ()))  # 글자로 저장할 열 (예: 연락처)
    for r, (values, style) in enumerate(all_rows, start=1):
        out.append(f'<row r="{r}">')
        for i, v in enumerate(values):
            cell_style = STYLE_TEXT if style == STYLE_NORMAL and i in text_cols else style
            s = f' s="{cell_style}"' if cell_style else ""
            ref = f"{col_letter(i)}{r}"
            if v is None or v == "":
                if style:  # 머리글·합계 행은 빈칸도 색을 칠한다
                    out.append(f'<c r="{ref}"{s}/>')
                continue
            if isinstance(v, (int, float)) and not isinstance(v, bool) and i not in text_cols:
                out.append(f'<c r="{ref}"{s}><v>{v}</v></c>')
            else:
                out.append(f'<c r="{ref}" t="inlineStr"{s}><is>'
                           f'<t xml:space="preserve">{escape(str(v))}</t></is></c>')
        out.append("</row>")
    out.append("</sheetData>")
    if sheet.get("chart"):
        out.append('<drawing r:id="rId1"/>')
    out.append("</worksheet>")
    return "".join(out)


def _text_props(size, bold=False):
    b = ' b="1"' if bold else ""
    return (f'<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="{size}"{b}>'
            f'<a:solidFill><a:srgbClr val="{TEXT_COLOR}"/></a:solidFill>'
            f'<a:latin typeface="{FONT_NAME}"/><a:ea typeface="{FONT_NAME}"/></a:defRPr></a:pPr>'
            '<a:endParaRPr lang="ko-KR"/></a:p></c:txPr>')


def chart_xml(sheet_name, chart, n):
    """가로 막대 차트: 막대 하나의 색, 큰 값이 위, 막대 끝에 값 표시."""
    ref = "'" + sheet_name.replace("'", "''") + "'"
    cats = "".join(f'<c:pt idx="{i}"><c:v>{escape(str(c))}</c:v></c:pt>'
                   for i, c in enumerate(chart["categories"]))
    vals = "".join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in enumerate(chart["values"]))
    return (
        XML_HEAD
        + f'<c:chartSpace xmlns:c="{CHART_NS}" xmlns:a="{DRAW_NS}" xmlns:r="{REL_NS}">'
        '<c:roundedCorners val="0"/><c:chart>'
        '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr>'
        f'<a:defRPr sz="1400" b="1"><a:solidFill><a:srgbClr val="{TEXT_COLOR}"/></a:solidFill></a:defRPr>'
        f'</a:pPr><a:r><a:rPr lang="ko-KR" sz="1400" b="1"><a:solidFill><a:srgbClr val="{TEXT_COLOR}"/>'
        f'</a:solidFill><a:latin typeface="{FONT_NAME}"/><a:ea typeface="{FONT_NAME}"/></a:rPr>'
        f'<a:t>{escape(chart["title"])}</a:t></a:r></a:p></c:rich></c:tx>'
        '<c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>'
        '<c:plotArea><c:layout/>'
        '<c:barChart><c:barDir val="bar"/><c:grouping val="clustered"/><c:varyColors val="0"/>'
        '<c:ser><c:idx val="0"/><c:order val="0"/>'
        f'<c:tx><c:strRef><c:f>{ref}!$B$1</c:f><c:strCache><c:ptCount val="1"/>'
        f'<c:pt idx="0"><c:v>{escape(chart["series"])}</c:v></c:pt></c:strCache></c:strRef></c:tx>'
        f'<c:spPr><a:solidFill><a:srgbClr val="{BAR_COLOR}"/></a:solidFill></c:spPr>'
        '<c:invertIfNegative val="0"/>'
        '<c:dLbls><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>'
        + _text_props(1000) +
        '<c:dLblPos val="outEnd"/><c:showLegendKey val="0"/><c:showVal val="1"/>'
        '<c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/>'
        '<c:showBubbleSize val="0"/></c:dLbls>'
        f'<c:cat><c:strRef><c:f>{ref}!$A$2:$A${n + 1}</c:f><c:strCache>'
        f'<c:ptCount val="{n}"/>{cats}</c:strCache></c:strRef></c:cat>'
        f'<c:val><c:numRef><c:f>{ref}!$B$2:$B${n + 1}</c:f><c:numCache>'
        f'<c:formatCode>General</c:formatCode><c:ptCount val="{n}"/>{vals}</c:numCache></c:numRef></c:val>'
        '</c:ser><c:gapWidth val="60"/><c:axId val="500001"/><c:axId val="500002"/></c:barChart>'
        # 학과 축: 위에서부터 큰 값 순서 (maxMin), 가는 회색 선
        '<c:catAx><c:axId val="500001"/><c:scaling><c:orientation val="maxMin"/></c:scaling>'
        '<c:delete val="0"/><c:axPos val="l"/><c:numFmt formatCode="General" sourceLinked="0"/>'
        '<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>'
        '<c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr>'
        + _text_props(1000) +
        '<c:crossAx val="500002"/><c:crosses val="autoZero"/><c:auto val="1"/>'
        '<c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>'
        # 값 축: 막대 끝에 숫자가 있으므로 숨김, 눈금선 없음
        '<c:valAx><c:axId val="500002"/><c:scaling><c:orientation val="minMax"/><c:min val="0"/></c:scaling>'
        '<c:delete val="1"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="1"/>'
        '<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>'
        '<c:crossAx val="500001"/><c:crosses val="max"/><c:crossBetween val="between"/></c:valAx>'
        '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>'
        '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>'
        '<c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr>'
        + _text_props(1000) +
        '</c:chartSpace>')


def drawing_xml(chart):
    c0, r0, c1, r1 = chart["anchor"]  # 차트 위치: (왼쪽 열, 위 행, 오른쪽 열, 아래 행), 0부터
    return (
        XML_HEAD
        + f'<xdr:wsDr xmlns:xdr="{XDR_NS}" xmlns:a="{DRAW_NS}"><xdr:twoCellAnchor>'
        f'<xdr:from><xdr:col>{c0}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{r0}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
        f'<xdr:to><xdr:col>{c1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{r1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>'
        '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>'
        f'<xdr:cNvPr id="2" name="{escape(chart["title"])}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>'
        '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>'
        f'<a:graphic><a:graphicData uri="{CHART_NS}">'
        f'<c:chart xmlns:c="{CHART_NS}" xmlns:r="{REL_NS}" r:id="rId1"/>'
        '</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>')


def styles_xml():
    return (
        XML_HEAD + f'<styleSheet xmlns="{NS["m"]}">'
        '<fonts count="3">'
        f'<font><sz val="11"/><name val="{FONT_NAME}"/></font>'
        f'<font><b/><sz val="11"/><color rgb="FF{HEADER_FONT}"/><name val="{FONT_NAME}"/></font>'
        f'<font><b/><sz val="11"/><name val="{FONT_NAME}"/></font></fonts>'
        '<fills count="3"><fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        f'<fill><patternFill patternType="solid"><fgColor rgb="FF{HEADER_FILL}"/><bgColor indexed="64"/></patternFill></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="4">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
        '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
        '<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>'
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        "</styleSheet>")


def write_xlsx(path: Path, sheets):
    """sheets: [{"name", "header", "rows", "freeze", "total"(선택), "chart"(선택)}, ...]"""
    n = len(sheets)
    charted = [i for i, s in enumerate(sheets, start=1) if s.get("chart")]
    ct = "application/vnd.openxmlformats-officedocument"
    content_types = (
        XML_HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        f'<Override PartName="/xl/workbook.xml" ContentType="{ct}.spreadsheetml.sheet.main+xml"/>'
        f'<Override PartName="/xl/styles.xml" ContentType="{ct}.spreadsheetml.styles+xml"/>'
        + "".join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="{ct}.spreadsheetml.worksheet+xml"/>'
                  for i in range(1, n + 1))
        + "".join(f'<Override PartName="/xl/drawings/drawing{i}.xml" ContentType="{ct}.drawing+xml"/>'
                  f'<Override PartName="/xl/charts/chart{i}.xml" ContentType="{ct}.drawingml.chart+xml"/>'
                  for i in charted)
        + "</Types>")
    root_rels = (
        XML_HEAD + f'<Relationships xmlns="{PKG_REL_NS}">'
        f'<Relationship Id="rId1" Type="{REL_NS}/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>")
    workbook = (
        XML_HEAD + f'<workbook xmlns="{NS["m"]}" xmlns:r="{REL_NS}"><sheets>'
        + "".join(f'<sheet name="{escape(s["name"])}" sheetId="{i}" r:id="rId{i}"/>'
                  for i, s in enumerate(sheets, start=1))
        + "</sheets></workbook>")
    workbook_rels = (
        XML_HEAD + f'<Relationships xmlns="{PKG_REL_NS}">'
        + "".join(f'<Relationship Id="rId{i}" Type="{REL_NS}/worksheet" Target="worksheets/sheet{i}.xml"/>'
                  for i in range(1, n + 1))
        + f'<Relationship Id="rId{n + 1}" Type="{REL_NS}/styles" Target="styles.xml"/>'
        "</Relationships>")

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types)
        z.writestr("_rels/.rels", root_rels)
        z.writestr("xl/workbook.xml", workbook)
        z.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        z.writestr("xl/styles.xml", styles_xml())
        for i, sheet in enumerate(sheets, start=1):
            z.writestr(f"xl/worksheets/sheet{i}.xml", sheet_xml(sheet))
            if sheet.get("chart"):
                z.writestr(f"xl/worksheets/_rels/sheet{i}.xml.rels",
                           XML_HEAD + f'<Relationships xmlns="{PKG_REL_NS}">'
                           f'<Relationship Id="rId1" Type="{REL_NS}/drawing" Target="../drawings/drawing{i}.xml"/>'
                           "</Relationships>")
                z.writestr(f"xl/drawings/drawing{i}.xml", drawing_xml(sheet["chart"]))
                z.writestr(f"xl/drawings/_rels/drawing{i}.xml.rels",
                           XML_HEAD + f'<Relationships xmlns="{PKG_REL_NS}">'
                           f'<Relationship Id="rId1" Type="{REL_NS}/chart" Target="../charts/chart{i}.xml"/>'
                           "</Relationships>")
                z.writestr(f"xl/charts/chart{i}.xml",
                           chart_xml(sheet["name"], sheet["chart"], len(sheet["rows"])))


# ══ 합치기 ════════════════════════════════════════════
MISSING = "미기재"          # 빈칸을 채울 말
SIMILAR_RATIO = 0.8          # 학과명이 이만큼 비슷하면 '비슷한 학과명'으로 보여 준다 (0~1)

# 사람이 확인하고 고치기로 정한 학과명: 잘못된 이름 → 바른 이름
DEPT_FIX = {
    "경영학 과": "경영학과",
}


def phone_digits(value) -> str:
    digits = re.sub(r"\D", "", str(value or ""))
    if isinstance(value, (int, float)) and len(digits) == 10 and digits.startswith("10"):
        digits = "0" + digits  # 숫자로 저장돼 맨 앞 0이 사라진 번호
    return digits


def format_phone(value):
    """010-1234-5678 형식으로 바꾼다. 형식을 알 수 없으면 None."""
    d = phone_digits(value)
    if len(d) == 11 and d.startswith("01"):
        return f"{d[:3]}-{d[3:7]}-{d[7:]}"
    if len(d) == 10 and d.startswith("01"):
        return f"{d[:3]}-{d[3:6]}-{d[6:]}"
    return None


def similar_dept_groups(names):
    """공백만 다르거나 글자가 많이 겹치는 학과명끼리 묶는다 (고치지는 않음)."""
    names = sorted({n for n in names if n and n != MISSING})
    group = {n: n for n in names}

    def root(n):
        while group[n] != n:
            n = group[n]
        return n

    for a, b in combinations(names, 2):
        same_without_space = re.sub(r"\s", "", a) == re.sub(r"\s", "", b)
        if same_without_space or SequenceMatcher(None, a, b).ratio() >= SIMILAR_RATIO:
            group[root(b)] = root(a)
    groups = {}
    for n in names:
        groups.setdefault(root(n), []).append(n)
    return [g for g in groups.values() if len(g) > 1]


def mask_name(name):
    """가운데 글자를 가린다. 2자: 김*, 3자: 오*연, 4자 이상: 첫·끝 글자만 남김 (남****늘)."""
    if not isinstance(name, str) or name == MISSING or len(name) < 2:
        return name
    if len(name) == 2:
        return name[0] + "*"
    return name[0] + "*" * (len(name) - 2) + name[-1]


def mask_phone(phone):
    """가운데 자리를 가린다. 010-1234-5678 → 010-****-5678."""
    if not isinstance(phone, str) or phone == MISSING:
        return phone
    parts = phone.split("-")
    if len(parts) == 3:
        return f"{parts[0]}-{'*' * len(parts[1])}-{parts[2]}"
    digits = re.sub(r"\D", "", phone)  # 형식을 알 수 없는 번호: 끝 4자리만 남김
    return "*" * max(len(digits) - 4, 0) + digits[-4:]


def main():
    preview = "--preview" in sys.argv[1:]
    files = sorted(SOURCE_DIR.glob("*.xlsx"), key=lambda p: unicodedata.normalize("NFC", p.name))
    files = [p for p in files if not p.name.startswith(("~$", "."))]  # 엑셀 임시 파일 제외
    if not files:
        print(f"엑셀 파일을 찾을 수 없습니다: {SOURCE_DIR}")
        return

    kept = []        # [이름, 학과, 학년, 연락처, 신청일, 원본파일]
    kept_from = []   # 남긴 행의 (원본파일, 행)
    removed = []     # [원본파일, 행, 이름, 학과, 학년, 연락처, 신청일, 지운 이유]
    seen = {}        # (이름, 연락처 숫자) → "파일 행"
    total_rows = blank_rows = dup_rows = 0
    renamed_files, trimmed, phone_changed, phone_bad = [], [], 0, []
    dept_fixed = []  # (파일, 행, 이름, 고치기 전, 고친 후)

    for path in files:
        name = unicodedata.normalize("NFC", path.name)
        rows = read_first_sheet(path)

        # 머리글 행 찾기: '이름'으로 시작하는 첫 행 (그 위의 제목 행은 건너뜀)
        header_row = next((r for r in sorted(rows) if str(rows[r][0] or "").strip() == "이름"), None)
        if header_row is None:
            print(f"  [건너뜀] {name}: '이름' 머리글을 찾지 못했습니다")
            continue
        raw_header = [str(h or "").strip() for h in rows[header_row]]
        header = [SAME_COLUMN.get(h, h) for h in raw_header]
        if any(h in SAME_COLUMN for h in raw_header):
            renamed_files.append(name)
        unknown = [h for h in header if h and h not in COLUMNS]
        if unknown:
            print(f"  [참고] {name}: 모르는 열 {unknown} 은(는) 합치지 않습니다")
        pos = {h: i for i, h in enumerate(header) if h in COLUMNS}

        for r in range(header_row + 1, max(rows) + 1):
            total_rows += 1
            if r not in rows:
                blank_rows += 1
                removed.append([name, r, None, None, None, None, None, "빈 행"])
                continue
            values = rows[r] + [None] * len(header)
            record = [values[pos[c]] if c in pos else None for c in COLUMNS]

            # 앞뒤 공백 정리 (학과명은 바뀐 것을 기록)
            dept_before = record[1]
            record = [v.strip() if isinstance(v, str) else v for v in record]
            if isinstance(dept_before, str) and dept_before != record[1]:
                trimmed.append((name, r, dept_before, record[1]))

            # 사람이 정한 학과명 고치기 (DEPT_FIX)
            if record[1] in DEPT_FIX:
                dept_fixed.append((name, r, record[0], record[1], DEPT_FIX[record[1]]))
                record[1] = DEPT_FIX[record[1]]

            # 연락처: 010-1234-5678 형식의 글자로
            if record[3] not in (None, ""):
                formatted = format_phone(record[3])
                if formatted is None:
                    phone_bad.append((name, r, record[0], record[3]))
                    record[3] = str(record[3])
                elif formatted != record[3]:
                    phone_changed += 1
                    record[3] = formatted

            person = (record[0], phone_digits(record[3]))
            if record[0] and person[1] and person in seen:
                dup_rows += 1
                removed.append([name, r] + record + [f"중복 ({seen[person]}과 이름·연락처 같음)"])
                continue
            seen.setdefault(person, f"{name} {r}행")
            kept.append(record + [name])
            kept_from.append((name, r))

    # 빈칸 → '미기재' (남긴 행만)
    missing_list = []  # [이름, 연락처, 빈 항목, 원본파일, 행]
    for record, (name, r) in zip(kept, kept_from):
        empty = [COLUMNS[i] for i in range(len(COLUMNS)) if record[i] in (None, "")]
        for i in range(len(COLUMNS)):
            if record[i] in (None, ""):
                record[i] = MISSING
        if empty:
            missing_list.append([record[0], record[3], ", ".join(empty), name, r])

    # 비슷한 학과명 (고치지 않고 목록만)
    dept_count = {}
    for record in kept:
        dept_count[record[1]] = dept_count.get(record[1], 0) + 1
    similar_rows = []  # [묶음, 학과명, 인원, 해당 참가자]
    for n, group in enumerate(similar_dept_groups(dept_count), start=1):
        for dept in sorted(group, key=lambda d: -dept_count[d]):
            people = [f"{rec[0]}({f} {r}행)" for rec, (f, r) in zip(kept, kept_from) if rec[1] == dept]
            similar_rows.append([n, dept, dept_count[dept], ", ".join(people)])

    # 학과별 인원: 많은 순 (같으면 학과 이름 순)
    by_dept = sorted(dept_count.items(), key=lambda kv: (-kv[1], kv[0]))

    dept_sheet = {
        "name": "학과별 인원", "header": ["학과", "인원"],
        "rows": [[d, c] for d, c in by_dept], "total": ["합계", len(kept)], "freeze": True,
        "chart": {"title": "학과별 참가 인원 (명)", "series": "인원",
                  "categories": [d for d, _ in by_dept], "values": [c for _, c in by_dept],
                  "anchor": (3, 0, 12, 22)}}

    # 공유용: 이름·연락처 가리기, 원본파일 열 빼기
    phone_col = COLUMNS.index("연락처")
    share_rows = [[mask_name(r[0]), r[1], r[2], mask_phone(r[3]), r[4]] for r in kept]
    leaks = [(orig[0], orig[3]) for orig, shared in zip(kept, share_rows)
             if (shared[0] == orig[0] and orig[0] != MISSING)
             or (shared[3] == orig[3] and orig[3] != MISSING)]

    if not preview:
        write_xlsx(OUTPUT_FILE, [
            {"name": "참가자명단", "header": COLUMNS + ["원본파일"], "rows": kept, "freeze": True,
             "text_cols": [phone_col]},
            {"name": "지운 행", "header": ["원본파일", "행", *COLUMNS, "지운 이유"],
             "rows": removed, "freeze": True, "text_cols": [2 + phone_col]},
            {"name": "미기재 목록", "header": ["이름", "연락처", "빈 항목", "원본파일", "행"],
             "rows": missing_list, "freeze": True, "text_cols": [1]},
            dept_sheet,
        ])
        write_xlsx(SHARE_FILE, [
            {"name": "참가자명단", "header": COLUMNS, "rows": share_rows, "freeze": True,
             "text_cols": [phone_col]},
            dept_sheet,
        ])

    # ── 결과 보고 ──
    print(f"합친 파일: {len(files)}개 ({SOURCE_DIR.name}/)")
    if renamed_files:
        print(f"'전화번호' → '연락처'로 통일: {', '.join(renamed_files)}")
    print(f"연락처를 010-1234-5678 형식으로 바꿈: {phone_changed}개")
    for f, r, who, value in phone_bad:
        print(f"  [형식 확인 필요] {f} {r}행 {who}: {value}")
    for f, r, before, after in trimmed:
        print(f"학과명 앞뒤 공백 정리: {f} {r}행 '{before}' → '{after}'")
    for f, r, who, before, after in dept_fixed:
        print(f"학과명 고침 (정해 둔 규칙): {f} {r}행 {who} '{before}' → '{after}'")

    print()
    print(f"지운 행 ({len(removed)}개):")
    for row in removed:
        who = f" {row[2]} {row[5]}" if row[2] else ""
        print(f"  {row[0]} {row[1]}행{who} → {row[7]}")

    print()
    print(f"'{MISSING}'로 채운 사람 ({len(missing_list)}명):")
    for who, phone, empty, f, r in missing_list:
        print(f"  {who} ({phone}, {f} {r}행): {empty}")
    if not missing_list:
        print("  없음")

    print()
    print("비슷한 학과명 (고치지 않음, 확인 필요):")
    for n, dept, count, listed in similar_rows:
        print(f"  [{n}] '{dept}' {count}명: {listed}")
    if not similar_rows:
        print("  없음")

    print()
    print(f"원본 총 행 수: {total_rows}행 (머리글·제목 행 제외, 빈 행 포함)")
    print(f"빈 행 수:      {blank_rows}행")
    print(f"중복 수:       {dup_rows}행")
    print(f"최종 인원:     {len(kept)}명")
    ok = total_rows == len(kept) + dup_rows + blank_rows
    print(f"검증: {total_rows} = {len(kept)} + {dup_rows} + {blank_rows}  → {'맞음' if ok else '안 맞음!'}")

    print()
    print(f"━━ 공유용 명단 ({SHARE_FILE.name}) ━━")
    if preview:
        for orig, shared in zip(kept, share_rows):
            print(f"  {orig[0]:<6} → {shared[0]:<6}  {orig[3]} → {shared[3]}  "
                  f"| {shared[1]}, {shared[2]}, {shared[4]}")
    print(f"  들어가는 것: '참가자명단' 시트 {len(share_rows)}명 (열: {', '.join(COLUMNS)}), "
          f"'학과별 인원' 시트+차트")
    print("  빼는 것: '원본파일' 열, '지운 행'·'미기재 목록' 시트")
    print(f"  검사: 가리지 않은 이름·연락처 {len(leaks)}개" + ("" if not leaks else f" → {leaks}"))

    print()
    if preview:
        print("미리보기라서 파일을 만들거나 바꾸지 않았습니다.")
        print("실제로 만들려면: python3 merge.py")
    else:
        print(f"저장: {OUTPUT_FILE.name} (시트: 참가자명단, 지운 행, 미기재 목록, 학과별 인원+차트)")
        print(f"저장: {SHARE_FILE.name} (시트: 참가자명단(가림), 학과별 인원+차트)")


if __name__ == "__main__":
    main()
