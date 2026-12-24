import AppKit

/// Opens the workspace for an Office app, in front of it. When macOS won't open it, `explain` is
/// told: a start refused by the system otherwise ends without a word.
final class Opener {
    private let app: URL
    private let identifier: String
    private let explain: (Error?) -> Void

    init(app: URL, identifier: String, explain: @escaping (Error?) -> Void) {
        self.app = app
        self.identifier = identifier
        self.explain = explain
    }

    func open(_ host: String) {
        let arguments = ["--office=" + host]
        let open = NSRunningApplication.runningApplications(withBundleIdentifier: identifier)
        if let running = open.first(where: { !$0.isTerminated }) {
            pass(arguments, to: running)
            return
        }
        // Asked for an app that isn't there, macOS would put up a message of its own beside ours.
        guard FileManager.default.fileExists(atPath: app.path) else {
            explain(CocoaError(.fileNoSuchFile, userInfo: [NSFilePathErrorKey: app.path]))
            return
        }
        // Through the system, as from Finder: it asks about a new app, puts it in front, and
        // reports back.
        let configuration = NSWorkspace.OpenConfiguration()
        configuration.arguments = arguments
        configuration.activates = true
        NSWorkspace.shared.openApplication(at: app, configuration: configuration) { opened, error in
            DispatchQueue.main.async {
                if let opened { self.bringForward(opened) } else { self.explain(error) }
            }
        }
    }

    /// The system gives arguments only to an app it starts. A second start of one that is open
    /// hands them over and ends (offline/app/main.mjs).
    private func pass(_ arguments: [String], to running: NSRunningApplication) {
        let second = Process()
        second.executableURL =
            Bundle(url: app)?.executableURL
            ?? app.appendingPathComponent("Contents/MacOS/TrioBridge AI")
        second.arguments = arguments
        second.terminationHandler = { ended in
            guard ended.terminationReason == .uncaughtSignal else { return }
            DispatchQueue.main.async { self.explain(nil) }
        }
        do { try second.run() } catch {
            explain(error)
            return
        }
        bringForward(running)
    }

    /// Choosing the menu item put this helper in front of the Office app. It hands that on, since
    /// an app may no longer put itself there.
    private func bringForward(_ application: NSRunningApplication) {
        if #available(macOS 14.0, *) {
            NSApplication.shared.yieldActivation(to: application)
            application.activate(from: .current, options: [])
        } else {
            application.activate(options: .activateIgnoringOtherApps)
        }
    }
}
