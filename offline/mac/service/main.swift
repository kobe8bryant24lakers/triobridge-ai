import AppKit

/// macOS stops an app that isn't from the App Store or notarized until it is allowed once, and
/// asks for the helper and for the workspace separately.
func explain(_ error: Error?) {
    let chinese = Locale.preferredLanguages.first?.hasPrefix("zh") ?? true
    let alert = NSAlert()
    alert.messageText = chinese ? "没能打开三桥 AI" : "TrioBridge AI didn’t open"
    alert.informativeText =
        (chinese
            ? "macOS 可能拦截了它。请打开“系统设置 → 隐私与安全性”，在“安全性”中找到 TrioBridge AI，点“仍要打开”，再从服务菜单重试。那里没有这一项时，请重新运行 Install.command。"
            : "macOS may have stopped it. In System Settings → Privacy & Security, find TrioBridge AI under Security, choose Open Anyway, then try the Services menu again. If it isn’t listed there, run Install.command again.")
        + (error.map { "\n\n" + $0.localizedDescription } ?? "")
    alert.addButton(withTitle: chinese ? "打开系统设置" : "Open System Settings")
    alert.addButton(withTitle: chinese ? "好" : "OK")
    NSApplication.shared.activate(ignoringOtherApps: true)
    guard alert.runModal() == .alertFirstButtonReturn,
        let page = URL(
            string: "x-apple.systempreferences:com.apple.settings.PrivacySecurity.extension?Security")
    else { return }
    NSWorkspace.shared.open(page)
}

/// 服务 → 打开三桥 AI（Word）, （Excel） and （PowerPoint）.
final class Provider: NSObject {
    private let opener = Opener(
        app: FileManager.default.homeDirectoryForCurrentUser
            .appendingPathComponent("Applications/TrioBridge AI.app"),
        identifier: "ai.triobridge.workbench",
        explain: explain)

    @objc func openWorkbench(
        _ pasteboard: NSPasteboard, userData: String?,
        error: AutoreleasingUnsafeMutablePointer<NSString?>
    ) {
        guard let host = userData, ["word", "excel", "powerpoint"].contains(host) else {
            error.pointee = "请在 Word、Excel 或 PowerPoint 中打开三桥 AI。"
            return
        }
        opener.open(host)
    }
}
let application = NSApplication.shared
let provider = Provider()
application.setActivationPolicy(.accessory)
application.servicesProvider = provider
NSUpdateDynamicServices()
application.run()
