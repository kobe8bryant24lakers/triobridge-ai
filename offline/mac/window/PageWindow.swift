import AppKit
import UniformTypeIdentifiers
import WebKit

/// Gives the page its own files, at triobridge://app/, and nothing else.
final class PageFiles: NSObject, WKURLSchemeHandler {
    static let scheme = "triobridge"
    private static let types = [
        "html": "text/html; charset=utf-8", "js": "text/javascript", "mjs": "text/javascript",
        "css": "text/css", "svg": "image/svg+xml", "png": "image/png", "wasm": "application/wasm",
    ]
    private let folder: URL

    init(folder: URL) { self.folder = folder.standardizedFileURL.resolvingSymlinksInPath() }

    func webView(_ view: WKWebView, start task: WKURLSchemeTask) {
        guard let url = task.request.url, url.host == "app",
            case let file = folder.appendingPathComponent(url.path).standardizedFileURL
                .resolvingSymlinksInPath(),
            file.path.hasPrefix(folder.path + "/"),
            let type = Self.types[file.pathExtension],
            let data = try? Data(contentsOf: file),
            let response = HTTPURLResponse(
                url: url, statusCode: 200, httpVersion: "HTTP/1.1",
                headerFields: ["Content-Type": type, "Content-Length": String(data.count)])
        else {
            task.didFailWithError(URLError(.fileDoesNotExist))
            return
        }
        task.didReceive(response)
        task.didReceive(data)
        task.didFinish()
    }
    func webView(_ view: WKWebView, stop task: WKURLSchemeTask) {}
}

/// The web view, without the menu entries that would leave or reload the page and lose its work.
final class PageView: WKWebView {
    private static let kept = ["Copy", "Cut", "Paste", "LookUp", "SelectAll"]
    override func willOpenMenu(_ menu: NSMenu, with event: NSEvent) {
        super.willOpenMenu(menu, with: event)
        for item in menu.items {
            let name = item.identifier?.rawValue ?? ""
            if name.hasPrefix("WKMenuItemIdentifier"),
                !Self.kept.contains(where: { name.hasSuffix($0) })
            {
                menu.removeItem(item)
            }
        }
    }
}

/// One Office app's workbench: a window, its page, and the worker behind it.
final class PageWindow: NSObject {
    static let page = PageFiles.scheme + "://app/offline.html"
    private static let actions: [String: Set<String>] = [
        "model": ["state", "language", "complete", "activate", "delete", "import", "upsert"],
        "office": [
            "release", "file", "selection", "target", "presentation", "presentationOverview",
            "presentationSlides", "presentationDetails", "presentationCopy", "presentationTarget",
            "write", "edit", "create", "append", "duplicate", "remove", "restore",
            "writeTexts", "eraseShapes", "workbook", "workbookRun", "document", "documentRun",
        ],
        "app": ["state", "check", "daily", "install"],
        "kept": ["list", "read", "write", "delete", "settings", "save", "forget"],
    ]
    let host: String
    let window: NSWindow
    private(set) var view: PageView!
    private let package: Package
    private let worker: Worker
    private var loaded = false
    private var title: NSKeyValueObservation?
    private var fileTypes: [UTType] = []
    private var downloads: [ObjectIdentifier: (part: URL, target: URL)] = [:]
    private(set) var english = false { didSet { if english != oldValue { languageChanged() } } }
    /// Where the page keeps what it remembers, such as saved deck themes.
    var memory = WKWebsiteDataStore.default()
    var rules = WKContentRuleListStore.default()
    /// Shows a file dialog and hands back what was chosen, nothing when it was cancelled. The
    /// check of the packaged window (offline/mac/window-check) answers in its place.
    var ask: (NSSavePanel, @escaping ([URL]) -> Void) -> Void = { _, done in done([]) }
    var languageChanged: () -> Void = {}
    var ready: () -> Void = {}
    var closed: () -> Void = {}
    var restart: () -> Void = {}

    init(host: String, package: Package) {
        self.host = host
        self.package = package
        worker = Worker(package: package, host: host)
        window = NSWindow(
            contentRect: NSRect(x: 0, y: 0, width: 1000, height: 790),
            styleMask: [.titled, .closable, .miniaturizable, .resizable],
            backing: .buffered, defer: true)
        super.init()
        window.title = "三桥 AI · 本地工作台"
        window.minSize = NSSize(width: 390, height: 530)
        window.isReleasedWhenClosed = false
        window.tabbingMode = .disallowed
        window.delegate = self
        // On a small screen the request box, at the bottom, would be out of view.
        if let area = NSScreen.main?.visibleFrame.size {
            let size = window.frame.size
            window.setFrame(
                NSRect(
                    x: 0, y: 0, width: min(size.width, area.width),
                    height: min(size.height, area.height)), display: false)
        }
        window.center()
        ask = { [weak window] panel, done in
            guard let window else { return done([]) }
            panel.beginSheetModal(for: window) { answer in
                let chosen = (panel as? NSOpenPanel)?.urls ?? [panel.url].compactMap { $0 }
                done(answer == .OK ? chosen : [])
            }
        }
        worker.saveDeck = { [weak self] done in self?.chooseDeck(done) }
        worker.restart = { [weak self] in self?.restart() }
    }

    func open() {
        worker.send("{\"method\":\"start\"}") { [weak self] _, message in
            guard let self else { return }
            let value = message["value"] as? [String: Any]
            self.english = value?["english"] as? Bool ?? false
            self.load(first: value?["script"] as? String ?? "")
        }
    }

    /// Shows the window in front of the Office app it was asked for from, not behind it.
    func bringForward() {
        if window.isMiniaturized { window.deminiaturize(nil) }
        window.makeKeyAndOrderFront(nil)
        NSApplication.shared.activate(ignoringOtherApps: true)
    }

    private func load(first script: String) {
        // The page's own policy keeps it off the network. This holds if that ever fails.
        let blocked = ["^http", "^ws", "^ftp", "^file"].map {
            "{\"trigger\":{\"url-filter\":\"\($0)\"},\"action\":{\"type\":\"block\"}}"
        }
        rules?.compileContentRuleList(
            forIdentifier: "offline",
            encodedContentRuleList: "[" + blocked.joined(separator: ",") + "]"
        ) { [weak self] list, _ in
            guard let self, let list else {
                self?.fail()
                return
            }
            let settings = WKWebViewConfiguration()
            settings.websiteDataStore = self.memory
            settings.setURLSchemeHandler(
                PageFiles(folder: self.package.page), forURLScheme: PageFiles.scheme)
            settings.userContentController.add(list)
            for source in [script, Self.bridge(host: self.host)] {
                settings.userContentController.addUserScript(
                    WKUserScript(
                        source: source, injectionTime: .atDocumentStart, forMainFrameOnly: true))
            }
            settings.userContentController.addScriptMessageHandler(
                Calls(self), contentWorld: .page, name: "trio")
            let view = PageView(frame: self.window.contentLayoutRect, configuration: settings)
            view.navigationDelegate = self
            view.uiDelegate = self
            view.autoresizingMask = [.width, .height]
            self.title = view.observe(\.title) { [weak self] view, _ in
                if let title = view.title, !title.isEmpty { self?.window.title = title }
            }
            self.window.contentView = view
            self.view = view
            view.load(URLRequest(url: URL(string: Self.page)!))
        }
    }

    /// What the page calls, as in the Windows pane (offline/windows/WebPage.cs).
    static func bridge(host: String) -> String {
        """
        (() => {
          'use strict';
          if (window !== window.top || location.href.split('#')[0] !== '\(page)') return;
          const channel = window.webkit.messageHandlers.trio;
          const tell = (message) => channel.postMessage(JSON.stringify(message));
          const invoke = async (message) => {
            const reply = JSON.parse(await tell(message));
            if (reply.ok !== true) throw new Error(reply.message || '工作台未能完成操作。');
            return reply.value;
          };
          Object.defineProperty(window, 'trioWorkbench', { value: Object.freeze({
            host: '\(host)',
            model: (requestId, action, payload) => invoke({ method: 'model', requestId, action, payload }),
            cancel: (requestId) => { void tell({ method: 'cancel', requestId }); },
            office: (action, data) => invoke({ method: 'office', action, data }),
            app: (action, data) => invoke({ method: 'app', action, data }),
            kept: (action, data) => invoke({ method: 'kept', action, data }),
          }), writable: false, configurable: false });
          // The system's file dialog isn't told which files an input takes.
          addEventListener('click', ({ target }) => {
            if (target instanceof HTMLInputElement && target.type === 'file')
              void tell({ method: 'accept', types: target.accept });
          }, true);
        })();
        """
    }

    /// A call from the page, if it is one the bridge makes. It becomes a line for the worker, so
    /// it must be one line, and an `id`, `reply` or `call` of its own would pass for the window's.
    static func accepted(_ text: String) -> [String: Any]? {
        guard text.first == "{", !text.utf8.contains(10), !text.utf8.contains(13),
            let message = (try? JSONSerialization.jsonObject(with: Data(text.utf8)))
                as? [String: Any],
            let method = message["method"] as? String
        else { return nil }
        let keys = Set(message.keys)
        let request = (message["requestId"] as? String).flatMap(UUID.init(uuidString:))
        let known = actions[method]?.contains(message["action"] as? String ?? "") ?? false
        switch method {
        case "cancel": return keys == ["method", "requestId"] && request != nil ? message : nil
        case "accept":
            return keys == ["method", "types"] && message["types"] is String ? message : nil
        case "model":
            return keys == ["method", "requestId", "action", "payload"] && known && request != nil
                && message["payload"] is String ? message : nil
        case "office", "app", "kept":
            return keys.isSubset(of: ["method", "action", "data"]) && known ? message : nil
        default: return nil
        }
    }

    fileprivate func call(_ text: String, done: @escaping (String?, String?) -> Void) {
        guard let message = Self.accepted(text) else { return done(nil, "未知的工作台请求。") }
        switch message["method"] as? String {
        case "accept":
            let names = (message["types"] as? String ?? "").split(separator: ",").map {
                $0.trimmingCharacters(in: .whitespaces)
            }
            let types = names.compactMap { name in
                name == "image/*" ? UTType.image
                    : name.hasPrefix(".") ? UTType(filenameExtension: String(name.dropFirst()))
                        : UTType(mimeType: name)
            }
            // One that the system doesn't know must not hide its files.
            fileTypes = types.count == names.count ? types : []
            done("{}", nil)
        case "cancel":
            worker.send(text)
            done("{}", nil)
        default:
            if worker.isBusy { return done(nil, "请求繁忙，请稍后重试。") }
            worker.send(text) { [weak self] line, reply in
                guard let line else { return done(nil, reply["message"] as? String) }
                let body = (reply["value"] as? [String: Any])?["body"] as? [String: Any]
                if let language = body?["uiLanguage"] as? String {
                    self?.english = language == "en"
                }
                done(line, nil)
            }
        }
    }

    private func chooseDeck(_ done: @escaping (String?) -> Void) {
        let panel = NSSavePanel()
        panel.message = english ? "Save and open in PowerPoint" : "保存并在 PowerPoint 中打开"
        panel.nameFieldStringValue = english ? "TrioBridge presentation.pptx" : "三桥演示稿.pptx"
        panel.allowedContentTypes = [UTType(filenameExtension: "pptx")].compactMap { $0 }
        ask(panel) { done($0.first?.path) }
    }

    private func fail() {
        let alert = NSAlert()
        alert.messageText = english ? "TrioBridge AI couldn’t open its page" : "无法打开三桥 AI 的界面"
        alert.informativeText =
            english ? "Run Install.command again, then try once more." : "请重新运行 Install.command，然后再试一次。"
        alert.runModal()
        window.close()
        closed()
    }
}

/// The page's end of the bridge. The controller keeps it, so it must not keep the window.
private final class Calls: NSObject, WKScriptMessageHandlerWithReply {
    private weak var owner: PageWindow?
    init(_ owner: PageWindow) { self.owner = owner }

    func userContentController(
        _ controller: WKUserContentController, didReceive message: WKScriptMessage,
        replyHandler: @escaping (Any?, String?) -> Void
    ) {
        let page = message.frameInfo.request.url?.absoluteString.split(separator: "#").first
        guard let owner, message.frameInfo.isMainFrame, page.map(String.init) == PageWindow.page,
            let text = message.body as? String
        else { return replyHandler(nil, "无效的窗口。") }
        owner.call(text) { replyHandler($0, $1) }
    }
}

extension PageWindow: NSWindowDelegate {
    func windowWillClose(_ notification: Notification) {
        worker.stop()
        closed()
    }
}

extension PageWindow: WKNavigationDelegate, WKUIDelegate, WKDownloadDelegate {
    func webView(
        _ view: WKWebView, decidePolicyFor action: WKNavigationAction,
        decisionHandler: @escaping (WKNavigationActionPolicy) -> Void
    ) {
        let url = action.request.url
        if action.shouldPerformDownload, url?.scheme == "blob" { return decisionHandler(.download) }
        let first = !loaded && action.targetFrame?.isMainFrame == true
        decisionHandler(first && url?.absoluteString == Self.page ? .allow : .cancel)
    }
    func webView(_ view: WKWebView, didFinish navigation: WKNavigation!) {
        loaded = true
        ready()
    }
    func webView(
        _ view: WKWebView, didFailProvisionalNavigation navigation: WKNavigation!,
        withError error: Error
    ) {
        if !loaded { fail() }
    }
    func webViewWebContentProcessDidTerminate(_ view: WKWebView) {
        loaded = false
        view.load(URLRequest(url: URL(string: Self.page)!))
    }

    func webView(
        _ view: WKWebView, runOpenPanelWith parameters: WKOpenPanelParameters,
        initiatedByFrame frame: WKFrameInfo, completionHandler: @escaping ([URL]?) -> Void
    ) {
        let panel = NSOpenPanel()
        panel.allowsMultipleSelection = parameters.allowsMultipleSelection
        panel.canChooseDirectories = parameters.allowsDirectories
        panel.canChooseFiles = !parameters.allowsDirectories
        if !parameters.allowsDirectories, !fileTypes.isEmpty { panel.allowedContentTypes = fileTypes }
        ask(panel) { completionHandler($0.isEmpty ? nil : $0) }
    }

    func webView(
        _ view: WKWebView, navigationAction: WKNavigationAction, didBecome download: WKDownload
    ) {
        download.delegate = self
    }
    func download(
        _ download: WKDownload, decideDestinationUsing response: URLResponse,
        suggestedFilename: String, completionHandler: @escaping (URL?) -> Void
    ) {
        let panel = NSSavePanel()
        panel.message = english ? "Save file" : "保存文件"
        panel.nameFieldStringValue = suggestedFilename
        ask(panel) { [weak self] chosen in
            guard let self, let target = chosen.first else { return completionHandler(nil) }
            // A download can't write over a file, even one the person has agreed to replace. It
            // goes beside it first, so a failed one leaves the old file alone.
            let part = target.deletingLastPathComponent()
                .appendingPathComponent(".triobridge-" + UUID().uuidString)
            self.downloads[ObjectIdentifier(download)] = (part, target)
            completionHandler(part)
        }
    }
    func downloadDidFinish(_ download: WKDownload) {
        guard let (part, target) = downloads.removeValue(forKey: ObjectIdentifier(download)) else {
            return
        }
        do {
            _ = try FileManager.default.replaceItemAt(target, withItemAt: part)
        } catch {
            try? FileManager.default.removeItem(at: part)
            NSAlert(error: error).beginSheetModal(for: window)
        }
    }
    func download(_ download: WKDownload, didFailWithError error: Error, resumeData: Data?) {
        guard let (part, _) = downloads.removeValue(forKey: ObjectIdentifier(download)) else {
            return
        }
        try? FileManager.default.removeItem(at: part)
        NSAlert(error: error).beginSheetModal(for: window)
    }
}
