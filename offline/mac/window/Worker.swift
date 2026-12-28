import Foundation

/// The files the window works with, inside the installed app.
struct Package {
    let node: URL
    let script: URL
    let page: URL

    init(app: URL) {
        let resources = app.appendingPathComponent("Contents/Resources/app")
        node = app.appendingPathComponent("Contents/Helpers/node")
        script = resources.appendingPathComponent("window-worker.mjs")
        page = resources.appendingPathComponent("ui")
    }
}

/// The Node process that does a window's work: models, keys, files and Office. Both sides write
/// one line of JSON at a time (offline/app/pane-session.mjs). Used from the main thread only.
final class Worker {
    typealias Reply = (_ line: String?, _ message: [String: Any]) -> Void

    static let stopped = "工作台后台进程已断开，请重试。"
    private let package: Package
    private let host: String
    private let writing = DispatchQueue(label: "ai.triobridge.worker.input")
    private var process: Process?
    private var input: FileHandle?
    private var waiting: [Int: Reply] = [:]
    private var last = 0
    /// Asks where to save a deck; nil when the person cancels.
    var saveDeck: (@escaping (String?) -> Void) -> Void = { $0(nil) }
    /// A newer version has taken this one's place on the disk.
    var restart: () -> Void = {}

    var isBusy: Bool { waiting.count >= 32 }

    init(package: Package, host: String) {
        self.package = package
        self.host = host
    }

    /// Sends `message`, the text of a JSON object, and hands back the line that answers it. A
    /// worker that has ended is started again: a page left open works on.
    func send(_ message: String, reply: Reply? = nil) {
        do {
            try startIfNeeded()
        } catch {
            reply?(nil, ["message": Self.stopped])
            return
        }
        var line = message
        if let reply {
            last += 1
            waiting[last] = reply
            line = "{\"id\":\(last)," + message.dropFirst()
        }
        write(line)
    }

    /// Ends the worker, which then lets go of what it still had to do.
    func stop() {
        guard let process else { return }
        self.process = nil
        let input = self.input
        self.input = nil
        writing.async { try? input?.close() }
        giveUp()
        DispatchQueue.main.asyncAfter(deadline: .now() + 1.5) {
            if process.isRunning { process.terminate() }
        }
    }

    private func write(_ line: String) {
        guard let input else { return }
        // A large deck fills the pipe, and the window must not wait for it.
        writing.async { try? input.write(contentsOf: Data((line + "\n").utf8)) }
    }

    private func startIfNeeded() throws {
        if process != nil { return }
        let process = Process()
        process.executableURL = package.node
        process.arguments = [package.script.path, host]
        // Settings for other people's Node programs must not load code into this one.
        process.environment = ProcessInfo.processInfo.environment.filter {
            !["NODE_OPTIONS", "NODE_PATH"].contains($0.key)
        }
        let (input, output) = (Pipe(), Pipe())
        process.standardInput = input
        process.standardOutput = output
        process.standardError = FileHandle.nullDevice
        try process.run()
        self.process = process
        self.input = input.fileHandleForWriting
        Thread.detachNewThread { [weak self] in
            Worker.lines(of: output.fileHandleForReading) { line in
                let message = (try? JSONSerialization.jsonObject(with: line)) as? [String: Any]
                let text = String(decoding: line, as: UTF8.self)
                DispatchQueue.main.async { self?.receive(text, message ?? [:], from: process) }
            }
            DispatchQueue.main.async { self?.ended(process) }
        }
    }

    private static func lines(of output: FileHandle, each: (Data) -> Void) {
        var rest = Data()
        while case let chunk = output.availableData, !chunk.isEmpty {
            var start = chunk.startIndex
            while let end = chunk[start...].firstIndex(of: 10) {
                rest.append(chunk[start..<end])
                each(rest)
                rest = Data()
                start = end + 1
            }
            rest.append(chunk[start...])
        }
    }

    private func receive(_ line: String, _ message: [String: Any], from process: Process) {
        guard process === self.process else { return }
        if let id = message["id"] as? Int {
            waiting.removeValue(forKey: id)?(line, message)
        } else if let call = message["call"] as? String {
            let answer: (String?) -> Void = { [weak self] value in
                let reply: [String: Any] = ["reply": call, "ok": true, "value": value ?? NSNull()]
                guard let data = try? JSONSerialization.data(withJSONObject: reply) else { return }
                self?.write(String(decoding: data, as: UTF8.self))
            }
            switch message["op"] as? String {
            case "saveDeck": saveDeck(answer)
            case "restart":
                answer(nil)
                restart()
            default: break
            }
        }
    }

    private func ended(_ process: Process) {
        guard process === self.process else { return }
        self.process = nil
        input = nil
        giveUp()
    }

    /// Whoever is still waiting hears that no answer will come.
    private func giveUp() {
        let replies = waiting.values
        waiting.removeAll()
        for reply in replies { reply(nil, ["message": Self.stopped]) }
    }
}
