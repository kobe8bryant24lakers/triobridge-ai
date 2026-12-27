import AppKit

Workbench.prepare()
let hosts = Workbench.hosts(in: CommandLine.arguments)
guard Handover.isFirst(waiting: CommandLine.arguments.contains(Handover.update) ? 20 : 0) else {
    if hosts.isEmpty { Handover.passOn(nil) }
    hosts.forEach { Handover.passOn($0) }
    exit(0)
}
let application = NSApplication.shared
let workbench = Workbench(package: Package(app: Bundle.main.bundleURL), first: hosts)
application.delegate = workbench
application.run()
