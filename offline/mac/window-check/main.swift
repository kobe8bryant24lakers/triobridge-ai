import AppKit
import WebKit

// Opens the packaged window's page and worker, from the same source files as the shipped program,
// and does what offline/mac/window-driver.mjs asks for, one line of JSON at a time. WKWebView
// can't be driven from outside, and the shipped program should have no way to be. Nothing shows
// on the screen.
if ProcessInfo.processInfo.environment["UNPREPARED"] == nil { Workbench.prepare() }
if CommandLine.arguments[1] == "--windows" {
    // How many windows of a program are on the screen: the shipped one is only watched.
    let all = CGWindowListCopyWindowInfo([.optionOnScreenOnly, .excludeDesktopElements], 0)
    let ours = (all as? [[CFString: Any]] ?? []).filter {
        "\($0[kCGWindowOwnerPID] ?? 0)" == CommandLine.arguments[2]
            && $0[kCGWindowLayer] as? Int == 0
            && ($0[kCGWindowBounds] as? [String: Double])?["Height"] ?? 0 > 300
    }
    print(ours.count)
    exit(0)
}
NSApplication.shared.setActivationPolicy(.prohibited)
let page = PageWindow(
    host: CommandLine.arguments[2], package: Package(app: URL(fileURLWithPath: CommandLine.arguments[1])))
// Leaves nothing in the account that runs the check.
page.memory = .nonPersistent()
page.rules = WKContentRuleListStore(url: FileManager.default.temporaryDirectory)
var chosen: [URL] = []
var offered: [String: Any] = [:]
page.ask = { panel, done in
    offered = [
        "message": panel.message ?? "", "name": panel.nameFieldStringValue,
        "types": panel.allowedContentTypes.compactMap(\.preferredFilenameExtension),
        "folders": (panel as? NSOpenPanel)?.canChooseDirectories ?? false,
    ]
    done(chosen)
}
func answer(_ id: Any, _ values: [String: Any]) {
    let line = values.merging(["id": id]) { $1 }
    guard let data = try? JSONSerialization.data(withJSONObject: line, options: .fragmentsAllowed)
    else { return answer(id, ["error": "The answer isn’t JSON."]) }
    FileHandle.standardOutput.write(data + Data("\n".utf8))
}
func handle(_ message: [String: Any]) {
    let id = message["id"] ?? 0
    if let files = message["files"] as? [String] {
        chosen = files.map(URL.init(fileURLWithPath:))
        answer(id, [:])
    } else if message["asked"] != nil {
        answer(id, ["value": offered])
    } else if let text = message["type"] as? String {
        page.window.makeFirstResponder(page.view)
        // One key after another: that is when a Mac changes what was typed.
        for key in text { page.view.insertText(String(key)) }
        answer(id, [:])
    } else if let path = message["picture"] as? String {
        page.view.takeSnapshot(with: nil) { image, error in
            let bitmap = image?.tiffRepresentation.flatMap(NSBitmapImageRep.init(data:))
            try? bitmap?.representation(using: .png, properties: [:])?
                .write(to: URL(fileURLWithPath: path))
            answer(id, error.map { ["error": "\($0)"] } ?? [:])
        }
    } else if let script = message["script"] as? String {
        page.view.callAsyncJavaScript(
            "return JSON.stringify(await (\(script))) ?? 'null'", arguments: [:], in: nil, in: .page
        ) { result in
            switch result {
            case .success(let value): answer(id, ["json": value as? String ?? "null"])
            case .failure(let error):
                let reason = (error as NSError).userInfo["WKJavaScriptExceptionMessage"]
                answer(id, ["error": reason as? String ?? "\(error)"])
            }
        }
    }
}
page.ready = { answer("ready", ["title": page.window.title]) }
page.closed = { exit(1) }
page.open()
Thread.detachNewThread {
    while let line = readLine() {
        guard let message = (try? JSONSerialization.jsonObject(with: Data(line.utf8))) as? [String: Any]
        else { continue }
        DispatchQueue.main.async { handle(message) }
    }
    // As when the person closes the window: the worker has to end with it.
    DispatchQueue.main.async {
        page.closed = {}
        page.window.close()
        DispatchQueue.main.asyncAfter(deadline: .now() + 2) { exit(0) }
    }
}
NSApplication.shared.run()
