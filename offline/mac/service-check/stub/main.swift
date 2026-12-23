import AppKit

// Stands in for the workspace: notes what each start was asked for, beside its bundle. The first
// one stays open for a while without a window; a later one leaves, as the workspace's does.
let notes = Bundle.main.bundleURL.deletingLastPathComponent().appendingPathComponent("starts.txt")
let earlier = (try? String(contentsOf: notes, encoding: .utf8)) ?? ""
let start = CommandLine.arguments.dropFirst().joined(separator: " ")
try (earlier + start + "\n").write(to: notes, atomically: true, encoding: .utf8)
guard earlier.isEmpty else { exit(0) }
NSApplication.shared.setActivationPolicy(.prohibited)
DispatchQueue.main.asyncAfter(deadline: .now() + 30) { exit(0) }
NSApplication.shared.run()
