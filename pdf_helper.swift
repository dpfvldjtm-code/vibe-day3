// pdf_helper.swift — pdf_tools.py 가 부르는 macOS 기본 기능(PDFKit, AppKit) 도우미.
// 추가 설치 없이 macOS 에 들어 있는 기능만 쓴다. 직접 실행할 일은 거의 없다.
//
//   swift pdf_helper.swift convert <입력.docx> <출력.pdf> ...  Word → PDF (입력·출력 쌍 여러 개 가능)
//   swift pdf_helper.swift merge <출력.pdf> <입력1.pdf> ...    PDF 합치기 (적은 순서대로)
//   swift pdf_helper.swift info <입력.pdf>                     쪽 수, 목차(책갈피), 쪽마다 앞부분 글자 (JSON)
//   swift pdf_helper.swift extract <입력.pdf> <출력.pdf> <시작쪽> <끝쪽>   쪽 범위 잘라 저장 (1부터 셈)

import AppKit
import Foundation
import PDFKit

let PDF_FONT_FAMILY = "Apple SD Gothic Neo"  // Word → PDF 변환에 쓸 글꼴

func fail(_ message: String) -> Never {
    FileHandle.standardError.write((message + "\n").data(using: .utf8)!)
    exit(1)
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
    info.isVerticallyCentered = false
    info.jobDisposition = .save
    info.dictionary()[NSPrintInfo.AttributeKey.jobSavingURL] = URL(fileURLWithPath: output)

    let width = paper.width - left - right
    let view = NSTextView(frame: NSRect(x: 0, y: 0, width: width, height: paper.height - top - bottom))
    view.textContainerInset = .zero
    view.textContainer?.lineFragmentPadding = 0
    view.isVerticallyResizable = true
    view.textStorage?.setAttributedString(styled)
    view.layoutManager?.ensureLayout(for: view.textContainer!)
    view.sizeToFit()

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
default: fail("알 수 없는 명령입니다: \(args.dropFirst().joined(separator: " "))")
}
