import AppKit

Workbench.prepare()
let host = Workbench.host(in: CommandLine.arguments)
guard Handover.isFirst() else {
    Handover.passOn(host)
    exit(0)
}
let application = NSApplication.shared
let workbench = Workbench(package: Package(app: Bundle.main.bundleURL), first: host)
application.delegate = workbench
application.run()
