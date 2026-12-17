// pdf_helper.swift — pdf_tools.py 가 부르는 macOS 기본 기능(PDFKit, AppKit) 도우미.
// 추가 설치 없이 macOS 에 들어 있는 기능만 쓴다. 직접 실행할 일은 거의 없다.
//
//   swift pdf_helper.swift convert <입력.docx> <출력.pdf> ...  Word → PDF (입력·출력 쌍 여러 개 가능)
//   swift pdf_helper.swift merge <출력.pdf> <입력1.pdf> ...    PDF 합치기 (적은 순서대로)
//   swift pdf_helper.swift info <입력.pdf>                     쪽 수, 목차(책갈피), 쪽마다 앞부분 글자 (JSON)
//   swift pdf_helper.swift extract <입력.pdf> <출력.pdf> <시작쪽> <끝쪽>   쪽 범위 잘라 저장 (1부터 셈)
//   swift pdf_helper.swift stamp <입력.pdf> <출력.pdf 또는 -> <number|watermark>
//       쪽 번호('1 / 10', 아래 가운데) 또는 '사본' 표시(연한 회색, 45도, 내용 가운데에 겹치게)를 넣은 새 PDF.
//       출력을 - 로 주면 파일을 쓰지 않고 위치와 겹침만 검사한다. 결과는 JSON.

import AppKit
import Foundation
import PDFKit

let PDF_FONT_FAMILY = "Apple SD Gothic Neo"  // Word → PDF 변환에 쓸 글꼴

func fail(_ message: String) -> Never {
    FileHandle.standardError.write((message + "\n").data(using: .utf8)!)
    exit(1)
}

/// Word 파일에 '페이지 세로 가운데 맞춤'(w:vAlign center)이 있는지
func docxVerticallyCentered(_ path: String) -> Bool {
    let unzip = Process()
    unzip.executableURL = URL(fileURLWithPath: "/usr/bin/unzip")
    unzip.arguments = ["-p", path, "word/document.xml"]
    let pipe = Pipe()
    unzip.standardOutput = pipe
    unzip.standardError = FileHandle.nullDevice
    guard (try? unzip.run()) != nil else { return false }
    let data = pipe.fileHandleForReading.readDataToEndOfFile()
    unzip.waitUntilExit()
    let xml = String(decoding: data, as: UTF8.self)
    return xml.range(of: #"<w:vAlign\s+w:val="center""#, options: .regularExpression) != nil
}

func convert(_ input: String, _ output: String) {
    let inURL = URL(fileURLWithPath: input)
    var attrs: NSDictionary? = nil
    guard let text = try? NSAttributedString(
        url: inURL,
        options: [.documentType: NSAttributedString.DocumentType.officeOpenXML],
        documentAttributes: &attrs)
    else { fail("Word 파일을 읽지 못했습니다: \(input)") }

    // 글꼴: 템플릿에 글꼴 지정이 없어 macOS 기본 한글 글꼴(명조)로 바뀌면 굵게가 사라진다.
    // 굵은 글꼴이 있는 'Apple SD Gothic Neo'(맑은 고딕과 비슷한 고딕)로 바꾸고 크기·굵기는 유지한다.
    let styled = NSMutableAttributedString(attributedString: text)
    let full = NSRange(location: 0, length: styled.length)
    styled.enumerateAttribute(.font, in: full) { value, range, _ in
        let old = (value as? NSFont) ?? NSFont.systemFont(ofSize: 12)
        let bold = old.fontDescriptor.symbolicTraits.contains(.bold)
        let manager = NSFontManager.shared
        if let replaced = manager.font(withFamily: PDF_FONT_FAMILY, traits: bold ? .boldFontMask : [],
                                       weight: bold ? 9 : 5, size: old.pointSize) {
            styled.addAttribute(.font, value: replaced, range: range)
        }
    }

    // 문서에 적힌 용지 크기와 여백을 그대로 쓴다 (없으면 A4, 여백 72pt)
    let d = attrs as? [NSAttributedString.DocumentAttributeKey: Any] ?? [:]
    let paper = (d[.paperSize] as? NSSize) ?? NSSize(width: 595, height: 842)
    let left = (d[.leftMargin] as? CGFloat) ?? 72, right = (d[.rightMargin] as? CGFloat) ?? 72
    let top = (d[.topMargin] as? CGFloat) ?? 72, bottom = (d[.bottomMargin] as? CGFloat) ?? 72

    let info = NSPrintInfo()
    info.paperSize = paper
    info.leftMargin = left; info.rightMargin = right
    info.topMargin = top; info.bottomMargin = bottom
    info.horizontalPagination = .clip
    info.verticalPagination = .automatic
    info.isHorizontallyCentered = false
    let centered = docxVerticallyCentered(input)  // Word 에서 세로 가운데 맞춤이면 PDF 도 가운데로
    info.isVerticallyCentered = centered
    info.jobDisposition = .save
    info.dictionary()[NSPrintInfo.AttributeKey.jobSavingURL] = URL(fileURLWithPath: output)

    let width = paper.width - left - right
    let view = NSTextView(frame: NSRect(x: 0, y: 0, width: width, height: paper.height - top - bottom))
    view.textContainerInset = .zero
    view.textContainer?.lineFragmentPadding = 0
    view.isVerticallyResizable = true
    view.textStorage?.setAttributedString(styled)
    view.layoutManager?.ensureLayout(for: view.textContainer!)
    if centered {
        // 내용 높이만큼만 남겨야 인쇄할 때 쪽 가운데로 놓인다 (한 쪽을 넘으면 그대로 위에서부터)
        let used = view.layoutManager!.usedRect(for: view.textContainer!).height
        view.minSize = NSSize(width: width, height: 0)
        if used < paper.height - top - bottom {
            view.setFrameSize(NSSize(width: width, height: ceil(used)))
        }
    } else {
        view.sizeToFit()
    }

    let op = NSPrintOperation(view: view, printInfo: info)
    op.showsPrintPanel = false
    op.showsProgressPanel = false
    if !op.run() { fail("PDF로 저장하지 못했습니다: \(output)") }
}

func merge(_ output: String, _ inputs: [String]) {
    let result = PDFDocument()
    for path in inputs {
        guard let doc = PDFDocument(url: URL(fileURLWithPath: path)) else { fail("PDF를 열지 못했습니다: \(path)") }
        for i in 0..<doc.pageCount {
            if let page = doc.page(at: i) { result.insert(page, at: result.pageCount) }
        }
    }
    if !result.write(to: URL(fileURLWithPath: output)) { fail("저장하지 못했습니다: \(output)") }
    print(result.pageCount)
}

func info(_ input: String) {
    guard let doc = PDFDocument(url: URL(fileURLWithPath: input)) else { fail("PDF를 열지 못했습니다: \(input)") }
    var outline: [[String: Any]] = []
    func walk(_ node: PDFOutline?, _ depth: Int) {
        guard let node = node else { return }
        for i in 0..<node.numberOfChildren {
            guard let child = node.child(at: i) else { continue }
            var page = -1
            if let p = child.destination?.page { page = doc.index(for: p) + 1 }
            outline.append(["title": child.label ?? "", "page": page, "depth": depth])
            walk(child, depth + 1)
        }
    }
    walk(doc.outlineRoot, 0)
    var pages: [String] = []
    for i in 0..<doc.pageCount {
        pages.append(doc.page(at: i)?.string ?? "")
    }
    let json: [String: Any] = ["pages": doc.pageCount, "outline": outline, "text": pages,
                               "locked": doc.isLocked]
    let data = try! JSONSerialization.data(withJSONObject: json, options: [])
    print(String(data: data, encoding: .utf8)!)
}

func extract(_ input: String, _ output: String, _ start: Int, _ end: Int) {
    guard let doc = PDFDocument(url: URL(fileURLWithPath: input)) else { fail("PDF를 열지 못했습니다: \(input)") }
    guard start >= 1, end <= doc.pageCount, start <= end else { fail("쪽 범위가 잘못됐습니다: \(start)-\(end)") }
    let result = PDFDocument()
    for i in (start - 1)...(end - 1) {
        if let page = doc.page(at: i) { result.insert(page, at: result.pageCount) }
    }
    if !result.write(to: URL(fileURLWithPath: output)) { fail("저장하지 못했습니다: \(output)") }
    print(result.pageCount)
}

// ── 쪽 번호·'사본' 표시 ──────────────────────────────
struct Mark {
    let line: CTLine
    let glyphs: CGRect   // 글자 모양의 범위 (글자 좌표)
    let center: CGPoint
    let angle: CGFloat
    let size: CGFloat

    /// 쪽 위에서 이 표시가 차지하는 범위 (돌린 글자를 감싸는 직사각형, 넉넉하게 잡음)
    var area: CGRect {
        let corners = [CGPoint(x: glyphs.minX, y: glyphs.minY), CGPoint(x: glyphs.maxX, y: glyphs.minY),
                       CGPoint(x: glyphs.minX, y: glyphs.maxY), CGPoint(x: glyphs.maxX, y: glyphs.maxY)]
        let moved = corners.map { p -> CGPoint in
            let x = p.x - glyphs.midX, y = p.y - glyphs.midY
            return CGPoint(x: center.x + x * cos(angle) - y * sin(angle), y: center.y + x * sin(angle) + y * cos(angle))
        }
        let xs = moved.map { $0.x }, ys = moved.map { $0.y }
        return CGRect(x: xs.min()!, y: ys.min()!, width: xs.max()! - xs.min()!, height: ys.max()! - ys.min()!)
    }
}

func makeMark(_ text: String, font name: String, size: CGFloat, gray: CGFloat, alpha: CGFloat,
              center: CGPoint, angle: CGFloat) -> Mark {
    let font = CTFontCreateWithName(name as CFString, size, nil)
    let attrs: [NSAttributedString.Key: Any] = [
        NSAttributedString.Key(kCTFontAttributeName as String): font,
        NSAttributedString.Key(kCTForegroundColorAttributeName as String): CGColor(gray: gray, alpha: alpha),
    ]
    let line = CTLineCreateWithAttributedString(NSAttributedString(string: text, attributes: attrs))
    return Mark(line: line, glyphs: CTLineGetBoundsWithOptions(line, .useGlyphPathBounds),
                center: center, angle: angle, size: size)
}

let NUMBER_FROM_BOTTOM: CGFloat = 28   // 쪽 번호 가운데의 높이 (아래에서)
let NUMBER_ZONE: CGFloat = 50          // 쪽 번호 자리로 비워 두는 아래쪽 높이

/// '사본' 표시: 내용(글자 줄 전체)의 한가운데에 겹치게, 가로 가운데는 쪽 가운데.
/// 쪽 밖으로 나가지 않는 만큼 크게 (최대 160pt). 곱하기로 섞어 그리므로 겹친 글자도 그대로 읽힌다.
func watermark(_ box: CGRect, _ lines: [CGRect]) -> Mark {
    let content = lines.reduce(CGRect.null) { $0.union($1) }
    let center = CGPoint(x: box.midX, y: content.isNull ? box.midY : content.midY)
    let limit = box.insetBy(dx: 36, dy: NUMBER_ZONE)  // 쪽 번호 자리와 좌우 여백은 비워 둔다
    var size: CGFloat = 160
    while size > 40 {
        let m = makeMark("사본", font: "AppleSDGothicNeo-Bold", size: size, gray: 0.5, alpha: 0.3,
                         center: center, angle: .pi / 4)
        if limit.contains(m.area) { return m }
        size -= 4
    }
    return makeMark("사본", font: "AppleSDGothicNeo-Bold", size: 40, gray: 0.5, alpha: 0.3,
                    center: center, angle: .pi / 4)
}

func stamp(_ input: String, _ output: String, _ mode: String) {
    guard let doc = PDFDocument(url: URL(fileURLWithPath: input)) else { fail("PDF를 열지 못했습니다: \(input)") }
    guard mode == "number" || mode == "watermark" else { fail("number 또는 watermark 만 됩니다: \(mode)") }
    let total = doc.pageCount
    var context: CGContext? = nil
    if output != "-" {
        var first = doc.page(at: 0)!.bounds(for: .mediaBox)
        guard let c = CGContext(URL(fileURLWithPath: output) as CFURL, mediaBox: &first, nil) else {
            fail("PDF를 만들지 못했습니다: \(output)")
        }
        context = c
    }
    var pages: [[String: Any]] = []
    for i in 0..<total {
        let page = doc.page(at: i)!
        if page.rotation != 0 { fail("돌아가 있는 쪽은 지원하지 않습니다: \(i + 1)쪽") }
        var box = page.bounds(for: .mediaBox)
        var lines: [CGRect] = []
        for sel in page.selection(for: box)?.selectionsByLine() ?? [] {
            if (sel.string ?? "").trimmingCharacters(in: .whitespacesAndNewlines).isEmpty { continue }
            lines.append(sel.bounds(for: page))
        }
        let mark = mode == "number"
            ? makeMark("\(i + 1) / \(total)", font: "AppleSDGothicNeo-Regular", size: 10, gray: 0.35, alpha: 1,
                       center: CGPoint(x: box.midX, y: box.minY + NUMBER_FROM_BOTTOM), angle: 0)
            : watermark(box, lines)
        let area = mark.area
        let hits = lines.filter { $0.intersects(area) }.count
        let inside = box.contains(area)

        if let c = context {
            let info = [kCGPDFContextMediaBox as String: Data(bytes: &box, count: MemoryLayout<CGRect>.size)] as CFDictionary
            c.beginPDFPage(info)
            let drawMark = {
                c.saveGState()
                // '사본'은 곱하기(multiply)로 섞는다: 흰 바탕은 연한 회색이 되고 검은 글자는 그대로 검다
                if mode == "watermark" { c.setBlendMode(.multiply) }
                c.textMatrix = .identity
                c.translateBy(x: mark.center.x, y: mark.center.y)
                c.rotate(by: mark.angle)
                c.textPosition = CGPoint(x: -mark.glyphs.midX, y: -mark.glyphs.midY)
                CTLineDraw(mark.line, c)
                c.restoreGState()
            }
            if let ref = page.pageRef { c.drawPDFPage(ref) }  // 원본 쪽을 그대로 그리고
            drawMark()                                         // 그 위에 표시를 얹는다
            c.endPDFPage()
        }
        pages.append(["page": i + 1, "lines": lines.count, "size": Double(mark.size), "overlaps": hits,
                      "inside": inside,
                      "area": [Double(area.minX), Double(area.minY), Double(area.width), Double(area.height)],
                      "content_bottom": Double(lines.map { $0.minY }.min() ?? box.maxY)])
    }
    context?.closePDF()
    let json: [String: Any] = ["pages": pages, "total": total]
    print(String(data: try! JSONSerialization.data(withJSONObject: json), encoding: .utf8)!)
}

let args = CommandLine.arguments
guard args.count >= 2 else { fail("사용법은 파일 맨 위 설명을 보세요.") }
switch args[1] {
case "convert" where args.count >= 4 && args.count % 2 == 0:  // 입력 출력 쌍을 여러 개 받을 수 있음
    for i in stride(from: 2, to: args.count, by: 2) { convert(args[i], args[i + 1]) }
case "merge" where args.count >= 4: merge(args[2], Array(args[3...]))
case "info" where args.count == 3: info(args[2])
case "extract" where args.count == 6:
    guard let s = Int(args[4]), let e = Int(args[5]) else { fail("쪽 번호는 숫자여야 합니다.") }
    extract(args[2], args[3], s, e)
case "stamp" where args.count == 5: stamp(args[2], args[3], args[4])
default: fail("알 수 없는 명령입니다: \(args.dropFirst().joined(separator: " "))")
}
