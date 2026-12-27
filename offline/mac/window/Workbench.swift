import AppKit

/// One program holds every window. A second start, as from the Services menu, asks the first one
/// for its window and ends (offline/mac/service/Opener.swift).
enum Handover {
    private static let identifier = Bundle.main.bundleIdentifier ?? "ai.triobridge.workbench"
    private static let asked = Notification.Name(identifier + ".open")
    private static let answered = Notification.Name(identifier + ".opened")
    /// The argument of a start that takes over from a version that was just replaced.
    static let update = "--updated"

    /// Whether this start is the first. It then holds the lock for as long as it runs. After an
    /// update the version before is still closing, and this waits for it.
    static func isFirst(waiting seconds: TimeInterval) -> Bool {
        let folder = FileManager.default.homeDirectoryForCurrentUser
            .appendingPathComponent("Library/Application Support/TrioBridge AI")
        try? FileManager.default.createDirectory(at: folder, withIntermediateDirectories: true)
        let lock = Darwin.open(
            folder.appendingPathComponent(identifier + ".lock").path, O_CREAT | O_RDWR | O_CLOEXEC,
            0o600)
        let end = Date().addingTimeInterval(seconds)
        while lock >= 0, flock(lock, LOCK_EX | LOCK_NB) != 0 {
            guard Date() < end else { return false }
            usleep(100_000)
        }
        return true
    }

    /// Asks until the first start answers: it may be starting itself.
    static func passOn(_ host: String?) {
        let center = DistributedNotificationCenter.default()
        let request = (host ?? "") + " " + UUID().uuidString
        var done = false
        let observer = center.addObserver(forName: answered, object: request, queue: .main) { _ in
            done = true
        }
        let end = Date().addingTimeInterval(10)
        while !done, Date() < end {
            center.postNotificationName(
                asked, object: request, userInfo: nil, deliverImmediately: true)
            RunLoop.main.run(until: Date().addingTimeInterval(0.2))
        }
        center.removeObserver(observer)
    }

    static func listen(_ open: @escaping (String?) -> Void) {
        let center = DistributedNotificationCenter.default()
        var last = ""
        center.addObserver(forName: asked, object: nil, queue: .main) { notification in
            guard let request = notification.object as? String else { return }
            center.postNotificationName(
                answered, object: request, userInfo: nil, deliverImmediately: true)
            guard request != last else { return }
            last = request
            let host = request.split(separator: " ").first.map(String.init)
            open(host.flatMap { Workbench.hosts.contains($0) ? $0 : nil })
        }
    }
}

final class Workbench: NSObject, NSApplicationDelegate {
    static let hosts = ["word", "excel", "powerpoint"]
    private let package: Package
    private let first: [String]
    private var windows: [String: PageWindow] = [:]
    private var choosing = false

    /// Settings for the whole program, before it does anything.
    static func prepare() {
        // A worker that has just ended must not take the window with it.
        signal(SIGPIPE, SIG_IGN)
        // What is typed goes to a model or into a formula as it is: no curly quotes, no
        // corrections. These are WebKit's names for what a Mac does to typed text.
        let typing = ["QuoteSubstitution", "DashSubstitution", "SpellingCorrection", "TextReplacement"]
        for name in typing { UserDefaults.standard.register(defaults: ["WebAutomatic\(name)Enabled": false]) }
    }

    /// The Office apps named by a start's `--office=word`.
    static func hosts(in arguments: [String]) -> [String] {
        hosts.filter { arguments.contains("--office=" + $0) }
    }

    init(package: Package, first: [String]) {
        self.package = package
        self.first = first
    }

    func applicationDidFinishLaunching(_ notification: Notification) {
        speak(english: false)
        Handover.listen { [weak self] in self?.open($0) }
        if first.isEmpty { open(nil) }
        first.forEach { open($0) }
    }
    func applicationShouldTerminateAfterLastWindowClosed(_ sender: NSApplication) -> Bool { true }
    func applicationSupportsSecureRestorableState(_ app: NSApplication) -> Bool { true }

    func open(_ host: String?) {
        guard let host else { return choose() }
        if let page = windows[host] {
            if page.window.isVisible || page.window.isMiniaturized { page.bringForward() }
            return
        }
        let page = PageWindow(host: host, package: package)
        windows[host] = page
        page.languageChanged = { [weak self, weak page] in
            self?.speak(english: page?.english ?? false)
        }
        page.ready = { [weak page] in
            guard let page, !page.window.isVisible, !page.window.isMiniaturized else { return }
            page.bringForward()
        }
        page.restart = { [weak self] in self?.restart() }
        page.closed = { [weak self] in
            self?.windows[host] = nil
            // A window that never came up doesn't count as the last one closed.
            if self?.windows.isEmpty == true {
                DispatchQueue.main.async { NSApplication.shared.terminate(nil) }
            }
        }
        page.open()
    }

    /// After an update: opens the version that is on the disk now, with the same windows, and ends.
    private func restart() {
        let settings = NSWorkspace.OpenConfiguration()
        settings.createsNewApplicationInstance = true
        settings.arguments = [Handover.update] + windows.keys.map { "--office=" + $0 }
        NSWorkspace.shared.openApplication(at: Bundle.main.bundleURL, configuration: settings) { _, error in
            if let error { NSLog("The new version could not be opened: %@", "\(error)") }
            DispatchQueue.main.async { NSApplication.shared.terminate(nil) }
        }
    }

    /// Started by itself, as from Finder, it asks which Office app it is for.
    private func choose() {
        guard !choosing else { return }
        choosing = true
        let worker = Worker(package: package, host: "word")
        worker.send("{\"method\":\"start\"}") { [weak self] _, message in
            worker.stop()
            let english = (message["value"] as? [String: Any])?["english"] as? Bool ?? false
            self?.speak(english: english)
            let alert = NSAlert()
            alert.messageText = english ? "Choose the Office app you are using" : "选择正在使用的 Office 应用"
            for name in ["Word", "Excel", "PowerPoint", english ? "Cancel" : "取消"] {
                alert.addButton(withTitle: name)
            }
            NSApplication.shared.activate(ignoringOtherApps: true)
            let index =
                alert.runModal().rawValue - NSApplication.ModalResponse.alertFirstButtonReturn.rawValue
            self?.choosing = false
            if Self.hosts.indices.contains(index) {
                self?.open(Self.hosts[index])
            } else if self?.windows.isEmpty == true {
                NSApplication.shared.terminate(nil)
            }
        }
    }

    @objc private func actualSize() { zoom { _ in 1 } }
    @objc private func zoomIn() { zoom { min($0 * 1.1, 3) } }
    @objc private func zoomOut() { zoom { max($0 / 1.1, 0.5) } }
    private func zoom(_ next: (CGFloat) -> CGFloat) {
        guard let view = windows.values.first(where: { $0.window.isKeyWindow })?.view else { return }
        view.pageZoom = next(view.pageZoom)
    }

    /// The menus, which also give the page its shortcuts for copying and pasting.
    private func speak(english: Bool) {
        let name = english ? "TrioBridge AI" : "三桥 AI"
        let bar = NSMenu()
        func menu(_ title: String, _ items: [NSMenuItem]) -> NSMenu {
            let menu = NSMenu(title: title)
            items.forEach(menu.addItem)
            let item = NSMenuItem()
            item.submenu = menu
            bar.addItem(item)
            return menu
        }
        func item(
            _ chinese: String, _ inEnglish: String, _ action: Selector, _ key: String = "",
            _ modifiers: NSEvent.ModifierFlags = .command, to target: AnyObject? = nil
        ) -> NSMenuItem {
            let item = NSMenuItem(
                title: english ? inEnglish : chinese, action: action, keyEquivalent: key)
            item.keyEquivalentModifierMask = modifiers
            item.target = target
            return item
        }
        let app = NSApplication.self
        let window = NSWindow.self
        let text = NSText.self
        _ = menu(
            name,
            [
                item("关于 \(name)", "About \(name)", #selector(app.orderFrontStandardAboutPanel(_:))),
                .separator(),
                item("隐藏 \(name)", "Hide \(name)", #selector(app.hide(_:)), "h"),
                item(
                    "隐藏其他", "Hide Others", #selector(app.hideOtherApplications(_:)), "h",
                    [.command, .option]),
                item("全部显示", "Show All", #selector(app.unhideAllApplications(_:))),
                .separator(),
                item("退出 \(name)", "Quit \(name)", #selector(app.terminate(_:)), "q"),
            ])
        _ = menu(
            english ? "File" : "文件",
            [item("关闭窗口", "Close Window", #selector(window.performClose(_:)), "w")])
        _ = menu(
            english ? "Edit" : "编辑",
            [
                item("撤销", "Undo", Selector(("undo:")), "z"),
                item("重做", "Redo", Selector(("redo:")), "z", [.command, .shift]),
                .separator(),
                item("剪切", "Cut", #selector(text.cut(_:)), "x"),
                item("拷贝", "Copy", #selector(text.copy(_:)), "c"),
                item("粘贴", "Paste", #selector(text.paste(_:)), "v"),
                item("全选", "Select All", #selector(text.selectAll(_:)), "a"),
            ])
        let larger = item("放大", "Zoom In", #selector(zoomIn), "=", to: self)
        larger.isHidden = true
        larger.allowsKeyEquivalentWhenHidden = true
        _ = menu(
            english ? "View" : "显示",
            [
                item("实际大小", "Actual Size", #selector(actualSize), "0", to: self),
                item("放大", "Zoom In", #selector(zoomIn), "+", to: self),
                larger,
                item("缩小", "Zoom Out", #selector(zoomOut), "-", to: self),
                .separator(),
                item(
                    "进入全屏幕", "Enter Full Screen", #selector(window.toggleFullScreen(_:)), "f",
                    [.command, .control]),
            ])
        NSApplication.shared.windowsMenu = menu(
            english ? "Window" : "窗口",
            [
                item("最小化", "Minimize", #selector(window.performMiniaturize(_:)), "m"),
                item("缩放", "Zoom", #selector(window.performZoom(_:))),
                .separator(),
                item("前置全部窗口", "Bring All to Front", #selector(app.arrangeInFront(_:))),
            ])
        NSApplication.shared.mainMenu = bar
    }
}
