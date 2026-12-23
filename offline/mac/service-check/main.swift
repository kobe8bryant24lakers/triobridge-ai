import AppKit

// Drives the helper's Opener against a stub (offline/verify-service.mjs): a first start, a second
// request while it is open, and an app that can't be opened. Nothing shows on the screen.
let folder = URL(fileURLWithPath: CommandLine.arguments[1])
let identifier = CommandLine.arguments[2]
let notes = folder.appendingPathComponent("starts.txt")
func starts() -> [String] {
    ((try? String(contentsOf: notes, encoding: .utf8)) ?? "").split(separator: "\n").map(String.init)
}
func wait(_ what: String, until done: () -> Bool) {
    let end = Date().addingTimeInterval(15)
    while !done() {
        guard Date() < end else {
            print("Timed out: \(what). Starts so far: \(starts())")
            exit(1)
        }
        RunLoop.main.run(until: Date().addingTimeInterval(0.05))
    }
    print("ok", what)
}
NSApplication.shared.setActivationPolicy(.prohibited)
var explained = 0
let stub = Opener(app: folder.appendingPathComponent("Stub.app"), identifier: identifier) { error in
    print("Refused:", error?.localizedDescription ?? "stopped by the system")
    exit(1)
}
stub.open("excel")
wait("a first start asks for its app") { starts() == ["--office=excel"] }
wait("and stays open") {
    !NSRunningApplication.runningApplications(withBundleIdentifier: identifier).isEmpty
}
stub.open("powerpoint")
wait("a second request reaches it") { starts() == ["--office=excel", "--office=powerpoint"] }
let missing = Opener(
    app: folder.appendingPathComponent("Missing.app"), identifier: identifier + ".missing"
) { _ in explained += 1 }
missing.open("word")
wait("an app that can't be opened is explained") { explained == 1 }
NSRunningApplication.runningApplications(withBundleIdentifier: identifier).forEach {
    $0.forceTerminate()
}
