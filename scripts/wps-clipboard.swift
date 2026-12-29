#!/usr/bin/env swift
// macOS only. Convert once by default. --session opts into a limited period
// of direct WPS → browser switches. Never open file: URLs.
import AppKit
import UniformTypeIdentifiers
import CryptoKit

enum Conversion: Error { case unsupported, changed, write }

func matches(_ pattern: String, _ input: String) -> [NSTextCheckingResult] {
    let regex = try! NSRegularExpression(pattern: pattern)
    return regex.matches(in: input, range: NSRange(input.startIndex..., in: input))
}

func capture(_ pattern: String, _ input: String) -> String? {
    guard let hit = matches(pattern, input).first else { return nil }
    return (input as NSString).substring(with: hit.range(at: 1))
}

func unhex(_ text: String) throws -> Data {
    var output = Data()
    var high: UInt8?
    for c in text.utf8 {
        let value: UInt8
        switch c {
        case 48...57: value = c - 48
        case 65...70: value = c - 55
        case 97...102: value = c - 87
        case 9, 10, 13, 32: continue
        default: throw Conversion.unsupported
        }
        if let first = high {
            output.append(first * 16 + value)
            high = nil
        } else { high = value }
    }
    guard high == nil else { throw Conversion.unsupported }
    return output
}

// WPS uses twips for the unscaled size, but at 72 dpi its HTML width is
// in points. Only match a copy if the two representations agree in order.
func size(_ axis: String, _ fields: String, html: Int) throws -> Int {
    func number(_ name: String) -> Int? {
        capture(#"\\pic"# + name + #"(\d{1,8})\b"#, fields).flatMap(Int.init)
    }
    guard let goal = number(axis + "goal"), let scale = number(axis == "w" ? "scalex" : "scaley")
    else { throw Conversion.unsupported }
    let pixels = Double(goal * scale) / 1500
    guard (1...8192).contains(pixels), abs(pixels * 0.75 - Double(html)) <= 1 else {
        throw Conversion.unsupported
    }
    return Int(pixels.rounded())
}

func altText(_ fields: String) throws -> String {
    guard let raw = capture(#"\\sn wzDescription\}\{\\sv ([^{}]{1,2048})\}"#, fields) else { return "" }
    var text = raw
    if !matches(#"^(?:\\'[a-fA-F0-9]{2})+$"#, raw).isEmpty {
        let bytes = try unhex(raw.replacingOccurrences(of: "\\'", with: ""))
        text = String(data: bytes, encoding: .utf8) ?? ""
    } else if raw.contains("\\") { return "" }
    return text.replacingOccurrences(of: "&", with: "&amp;")
        .replacingOccurrences(of: "\"", with: "&quot;")
        .replacingOccurrences(of: "<", with: "&lt;")
        .replacingOccurrences(of: ">", with: "&gt;")
}

func converted(_ html: String, rtf: Data) throws -> String {
    guard html.utf8.count <= 5_000_000, rtf.count <= 12_000_000,
          rtf.starts(with: Data(#"{\rtf1"#.utf8)) else { throw Conversion.unsupported }
    let source = String(decoding: rtf, as: UTF8.self)
    let tags = matches(#"(?i)<img\b[^<>]{1,4096}>"#, html)
    // The second \pict in WPS's pair is an empty compatibility fallback.
    let pictures = matches(#"\\pict\b"#, source)
    guard (1...64).contains(tags.count), pictures.count == tags.count * 2,
          matches(#"(?i)<img\b"#, html).count == tags.count,
          matches(#"\\(?:png|jpeg)blip\b"#, source).count == tags.count,
          matches(#"\\(?:bin|objdata|emfblip|wmetafile)\d*[\s{]"#, source).isEmpty
    else { throw Conversion.unsupported }
    let output = NSMutableString(string: html)
    let raw = source as NSString
    for i in tags.indices.reversed() {
        let tag = (html as NSString).substring(with: tags[i].range)
        guard matches(#"(?i)\bsrc\s*="#, tag).count == 1,
              tag.lowercased().contains(" src=\"file:"),
              let w = capture(#"\swidth="(\d{1,5})""#, tag).flatMap(Int.init),
              let h = capture(#"\sheight="(\d{1,5})""#, tag).flatMap(Int.init)
        else { throw Conversion.unsupported }
        let start = pictures[2*i].range.location
        let end = pictures[2*i+1].range.location
        let part = raw.substring(with: NSRange(location: start, length: end - start))
        guard let match = matches(#"\\(png|jpeg)blip\s*(?:\{\\\*\\blipuid [a-fA-F0-9]{32}\})?([a-fA-F0-9\s]++)\}"#, part).first,
              match.range.location < 32768 else { throw Conversion.unsupported }
        let fields = (part as NSString).substring(to: match.range.location)
        let format = (part as NSString).substring(with: match.range(at: 1))
        let bytes = try unhex((part as NSString).substring(with: match.range(at: 2)))
        guard bytes.starts(with: format == "png" ? [137,80,78,71,13,10,26,10] : [255,216,255])
        else { throw Conversion.unsupported }
        let width = try size("w", fields, html: w)
        let height = try size("h", fields, html: h)
        var style = ""
        if tag.contains(" align=") {
            let prefix = raw.substring(with: NSRange(location: max(0, start-4096), length: min(4096, start)))
            let shape = prefix.components(separatedBy: "\\shpleft").last ?? ""
            let tail = (part as NSString).substring(from: NSMaxRange(match.range))
            guard prefix.contains("\\shpleft"), shape.contains("\\shpbxcolumn"),
                  shape.contains("\\shpbypara"), shape.contains("\\shpwr2 "),
                  let left = capture(#"^(\d{1,6}) "#, shape).flatMap(Int.init),
                  let top = capture(#"\\shptop(\d{1,6}) "#, shape).flatMap(Int.init)
            else { throw Conversion.unsupported }
            let right = tail.contains(#"\sn posh}{\sv 3}"#) || shape.contains("\\shpwrk1 ")
            style = "float:\(right ? "right" : "left");margin-top:\(Double(top)/20)pt;margin-left:\(Double(left)/20)pt"
        }
        if style.isEmpty {
            // Recover positive indentation only for a picture starting a WPS paragraph.
            let at = tags[i].range.location
            let preceding = (html as NSString).substring(with: NSRange(location: max(0, at-1024), length: min(1024, at)))
            if let para = capture(#"(<p class=MsoNormal [^<>]*>)$"#, preceding) {
                for key in ["margin-left", "margin-top"] {
                    if let v = capture(key + #":([0-9]{1,4}(?:\.[0-9]+)?)pt;"#, para) {
                        style += "\(key):\(v)pt;"
                    }
                }
            }
        }
        let alt = try altText(part)
        let image = "<img width=\"\(width)\" height=\"\(height)\" style=\"\(style)\" alt=\"\(alt)\" src=\"data:image/\(format);base64,\(bytes.base64EncodedString())\">"
        output.replaceCharacters(in: tags[i].range, with: image)
        guard output.length <= 5_000_000 else { throw Conversion.unsupported }
    }
    // WPS emits a pair of decimal UTF-16 references for some supplementary
    // characters. Browsers would decode each half to U+FFFD.
    let text = output as String
    for hit in matches(#"&#(5[45]\d{3});&#(5[56]\d{3});"#, text).reversed() {
        guard let high = UInt16(output.substring(with: hit.range(at: 1))),
              let low = UInt16(output.substring(with: hit.range(at: 2))),
              (0xd800...0xdbff).contains(high), (0xdc00...0xdfff).contains(low) else { continue }
        output.replaceCharacters(in: hit.range, with: String(decoding: [high, low], as: UTF16.self))
    }
    // Remove only the trailing WPS image placeholder, never nonbreaking
    // spaces in user text or elsewhere in the same paragraph.
    return (output as String).replacingOccurrences(
        of: #"(<img [^>]*>)(<span [^>]*>)<o:p>&nbsp;</o:p>(</span></p>)"#,
        with: "$1</p>", options: .regularExpression)
}

let wpsFormat = NSPasteboard.PasteboardType("com.trolltech.anymime.Kingsoft WPS 9.0 Format")
let wpsRTF = NSPasteboard.PasteboardType("com.trolltech.anymime.text--rtf")

// The local Office gateway receives only a digest of the HTML the browser
// actually pasted. Never serve a different copy, raw RTF or a file URL.
func pastedHTML(_ board: NSPasteboard, digest: String) throws -> Data {
    let generation = board.changeCount
    guard let items = board.pasteboardItems, items.count == 1, let item = items.first,
          item.types.contains(wpsFormat) || board.types?.contains(wpsFormat) == true,
          let html = item.string(forType: .html), html.utf8.count <= 5_000_000,
          SHA256.hash(data: Data(html.utf8)).map({ String(format: "%02x", $0) }).joined() == digest,
          let rtf = item.data(forType: wpsRTF) else { throw Conversion.unsupported }
    let output = try converted(html, rtf: rtf)
    guard board.changeCount == generation, output.utf8.count <= 5_000_000 else { throw Conversion.changed }
    return Data(output.utf8)
}

#if OFFICE_PASTE
// A single, read-only operation. The clipboard-writing CLI below is not
// compiled into the gateway executable.
guard CommandLine.arguments.count == 1, let digest = readLine(), digest.utf8.count == 64,
      let result = try? pastedHTML(.general, digest: digest) else { exit(1) }
FileHandle.standardOutput.write(result)
#else
// Only a direct switch after a new copy in WPS can consume the pending
// generation. Never read clipboard contents in response to a timer.
struct CopySession {
    static let wps = "com.kingsoft.wpsoffice.mac"
    let browser: String
    private var start: Int?

    init(browser: String) { self.browser = browser }

    mutating func activate(_ app: String?, generation: Int) -> Bool {
        if app == Self.wps {
            if start == nil { start = generation }
            return false
        }
        defer { start = nil }
        guard let start else { return false }
        return app == browser && generation != start
    }
}

func pasteboardTag() -> UTTagClass { UTTagClass(rawValue: "com.apple.nspboard-type") }

func isWPSDescriptor(_ name: String) -> Bool {
    let legacy = name.hasPrefix("dyn.") ? UTType(name)?.tags[pasteboardTag()]?.first : name
    guard let legacy else { return false }
    return legacy.hasPrefix("com.trolltech.anymime.") && legacy.contains(" ")
}

func translate(_ board: NSPasteboard, version: Int, stillActive: () -> Bool = { true }) throws {
    guard board.changeCount == version && stillActive() else { throw Conversion.changed }
    guard let items = board.pasteboardItems, items.count == 1, let original = items.first,
          original.types.contains(wpsFormat) || board.types?.contains(wpsFormat) == true,
          let data = original.data(forType: wpsRTF),
          let html = original.string(forType: .html) else { throw Conversion.unsupported }
    let result = try converted(html, rtf: data)
    let backup = NSPasteboardItem(), replacement = NSPasteboardItem()
    // Qt publishes legacy pasteboard names with spaces. The item API only
    // accepts UTIs, so map these to AppKit's dynamic representation.
    for type in original.types {
        let target: NSPasteboard.PasteboardType
        let value: Data?
        if type.rawValue.contains(" ") {
            guard let uti = UTType(tag: type.rawValue, tagClass: pasteboardTag(),
                                   conformingTo: .data) else { throw Conversion.unsupported }
            target = .init(uti.identifier)
            value = board.data(forType: type) ?? board.data(forType: target)
        } else {
            target = type
            value = original.data(forType: type)
        }
        // WPS Writer advertises Qt descriptors even when neither name
        // provides bytes. Only omit these unreadable legacy promises.
        if value == nil && isWPSDescriptor(type.rawValue) { continue }
        guard let value, backup.setData(value, forType: target),
              replacement.setData(value, forType: target) else { throw Conversion.unsupported }
    }
    guard replacement.setString(result, forType: .html), stillActive(), board.changeCount == version else {
        throw Conversion.changed
    }
    let cleared = board.clearContents()
    if !board.writeObjects([replacement]) {
        if board.changeCount == cleared { _ = board.writeObjects([backup]) }
        throw Conversion.write
    }
}

#if !TEST
@MainActor func session(browser: String) {
    let workspace = NSWorkspace.shared
    let board = NSPasteboard.general
    let expires = Date().addingTimeInterval(600)
    var state = CopySession(browser: browser)
    let switched: @MainActor @Sendable (String?) -> Void = { app in
        let count = board.changeCount
        guard state.activate(app, generation: count) else { return }
        do {
            try translate(board, version: count) {
                Date() < expires && workspace.frontmostApplication?.bundleIdentifier == browser
            }
            print("已转换 WPS 图文，可以粘贴。")
            fflush(stdout)
        } catch Conversion.write {
            print("剪贴板写入失败，请从 WPS 重新复制。")
            fflush(stdout)
        } catch {
            // Plain text and unrelated or unsupported copies pass through.
        }
    }
    let token = workspace.notificationCenter.addObserver(
        forName: NSWorkspace.didActivateApplicationNotification, object: nil, queue: .main
    ) { notification in
        let app = notification.userInfo?[NSWorkspace.applicationUserInfoKey] as? NSRunningApplication
        MainActor.assumeIsolated { switched(app?.bundleIdentifier) }
    }
    defer { workspace.notificationCenter.removeObserver(token) }
    switched(workspace.frontmostApplication?.bundleIdentifier)
    print("限时 10 分钟。仅从 WPS 复制后直接切到 \(browser) 时尝试转换。")
    print("适用于该浏览器的所有标签页。会替换剪贴板中的 HTML，部分 WPS 私有格式可能丢失。按 Control+C 提前结束。")
    fflush(stdout)
    RunLoop.main.run(until: expires)
    print("转换已结束。")
}

let args = Array(CommandLine.arguments.dropFirst())
if !args.isEmpty {
    let browsers = [
        "chrome": "com.google.Chrome", "edge": "com.microsoft.edgemac",
        "safari": "com.apple.Safari", "firefox": "org.mozilla.firefox",
        "chrome-test": "com.google.chrome.for.testing",
    ]
    guard args.count == 2, args[0] == "--session", let browser = browsers[args[1]] else {
        print("swift scripts/wps-clipboard.swift [--session chrome|edge|safari|firefox|chrome-test]")
        exit(2)
    }
    MainActor.assumeIsolated { session(browser: browser) }
    exit(0)
}

do {
    try translate(.general, version: NSPasteboard.general.changeCount)
    print("已将 WPS 图片嵌入剪贴板。现在可在 Docs 中粘贴。")
} catch {
    switch error {
    case Conversion.changed: print("剪贴板已变化，请重新复制。")
    case Conversion.write: print("剪贴板写入失败，请从 WPS 重新复制。")
    default: print("无法核对 WPS 图文，剪贴板未修改。请复制更小的片段或直接导入 DOCX。")
    }
    exit(1)
}
#endif
#if TEST
// swift -D TEST scripts/wps-clipboard.swift (never accesses the general pasteboard)
let pixel = "89504e470d0a1a0a0000000d4948445200000001000000010804000000b51c0c020000000b4944415478da6364f80f00010501012718e3660000000049454e44ae426082"
let data = #"\pict \picscalex100 \picscaley100 \picwgoal1440 \pichgoal720 \pngblip "# + pixel + #"}{\sn wzDescription}{\sv \'e5\'9b\'be}}{\pict }"#
let img = #"<img width="72" height="36" src="file:///unread.png" >"#
func translateFixture(_ html: String, _ fields: String) -> String? {
    try? converted(html, rtf: Data((#"{\rtf1 "# + fields + "}").utf8))
}
let inline = translateFixture("甲&#55357;&#56898;" + img + "中" + img + "乙", data + data)!
precondition(inline.hasPrefix("甲🙂<img") && inline.contains("中<img") && inline.hasSuffix("乙"))
precondition(inline.contains("alt=\"图\"") && !inline.contains("file:"))
precondition(inline.components(separatedBy: "data:image/png;base64,").count == 3)
let floatTag = img.replacingOccurrences(of: " >", with: " align=\"left\" >")
let positioned = #"\shpleft480 \shptop240 \shpbxcolumn \shpbypara \shpwr2 \shpwrk0 "#
precondition(translateFixture(floatTag, positioned + data)!.contains("float:left;margin-top:12.0pt;margin-left:24.0pt"))
precondition(translateFixture(floatTag, positioned.replacingOccurrences(of: "wrk0", with: "wrk1") + data)!.contains("float:right"))
precondition(translateFixture(img, data + data) == nil)
precondition(translateFixture(img + img, data) == nil)
precondition(translateFixture(img, data.replacingOccurrences(of: "89504e47", with: "00000000")) == nil)
precondition(translateFixture(img, data.replacingOccurrences(of: "goal1440", with: "goal720")) == nil)
precondition(translateFixture(img.replacingOccurrences(of: "file:", with: "https:"), data) == nil)
precondition(translateFixture(floatTag, data) == nil)
precondition(translateFixture(img, "\\bin4 " + data) == nil)
var gate = CopySession(browser: "browser")
precondition(!gate.activate("browser", generation: 1))
precondition(!gate.activate(CopySession.wps, generation: 1))
precondition(!gate.activate("browser", generation: 1))
precondition(!gate.activate(CopySession.wps, generation: 1))
precondition(!gate.activate("other", generation: 2))
precondition(!gate.activate("browser", generation: 2))
precondition(!gate.activate(CopySession.wps, generation: 2))
precondition(gate.activate("browser", generation: 3))
precondition(!gate.activate("browser", generation: 4))

let board = NSPasteboard.withUniqueName()
defer { board.releaseGlobally() }
let rtf = Data((#"{\rtf1 "# + data + "}").utf8)
let legacy = Data("private-format".utf8)
let unavailable = NSPasteboard.PasteboardType("com.trolltech.anymime.Kingsoft Data Descriptor")
precondition(isWPSDescriptor(unavailable.rawValue))
precondition(!isWPSDescriptor(wpsRTF.rawValue))
precondition(!isWPSDescriptor("Other App Descriptor"))
let dynamic = UTType(tag: unavailable.rawValue, tagClass: pasteboardTag(), conformingTo: .data)!
precondition(isWPSDescriptor(dynamic.identifier))
board.declareTypes([unavailable, .html, .string, wpsFormat, wpsRTF], owner: nil)
precondition(board.setString(img, forType: .html))
precondition(board.setString("保留原文", forType: .string))
precondition(board.setData(legacy, forType: wpsFormat))
precondition(board.setData(rtf, forType: wpsRTF))
precondition(board.data(forType: unavailable) == nil)
let version = board.changeCount
let digest = SHA256.hash(data: Data(img.utf8)).map { String(format: "%02x", $0) }.joined()
precondition((try? pastedHTML(board, digest: String(repeating: "0", count: 64))) == nil)
let paste = try pastedHTML(board, digest: digest)
precondition(String(decoding: paste, as: UTF8.self).contains("data:image/png;base64,"))
precondition(board.changeCount == version && board.string(forType: .html) == img)
precondition(board.data(forType: wpsRTF) == rtf)
do {
    try translate(board, version: version - 1)
    fatalError("stale clipboard")
} catch Conversion.changed {}
var calls = 0
do {
    try translate(board, version: version) { calls += 1; return calls == 1 }
    fatalError("browser changed")
} catch Conversion.changed {}
precondition(board.changeCount == version)
try translate(board, version: version)
precondition(board.string(forType: .html)?.contains("data:image/png;base64,") == true)
precondition(board.string(forType: .string) == "保留原文")
precondition(board.data(forType: wpsFormat) == legacy)
precondition(board.data(forType: wpsRTF) == rtf)
let convertedVersion = board.changeCount
do {
    try translate(board, version: convertedVersion)
    fatalError("duplicate paste")
} catch Conversion.unsupported {}
precondition(board.changeCount == convertedVersion)
board.clearContents()
board.setString("其他应用", forType: .string)
do {
    try translate(board, version: board.changeCount)
    fatalError("unrelated clipboard")
} catch Conversion.unsupported {}
precondition(board.string(forType: .string) == "其他应用")
if CommandLine.arguments.last == "--emit-paste-fixture" {
    // Exercise the real converter without touching the user's general pasteboard.
    let html = "<p>开头</p>" + img.replacingOccurrences(of: "unread.png", with: "wps01.png") + "<p>结尾</p>"
    board.clearContents()
    board.declareTypes([.html, wpsFormat, wpsRTF], owner: nil)
    precondition(board.setString(html, forType: .html))
    precondition(board.setData(legacy, forType: wpsFormat))
    precondition(board.setData(rtf, forType: wpsRTF))
    let hash = SHA256.hash(data: Data(html.utf8)).map { String(format: "%02x", $0) }.joined()
    let converted = try pastedHTML(board, digest: hash)
    let record = ["html": html, "converted": String(decoding: converted, as: UTF8.self)]
    FileHandle.standardOutput.write(try JSONEncoder().encode(record))
} else {
    print("WPS clipboard conversion, session and private pasteboard checks passed.")
}
#endif
#endif

