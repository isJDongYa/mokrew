// Only act on a newly started process recorded for this disposable copy.
// This helper never enumerates contents of other documents or quits by app name.
import AppKit
import CoreGraphics

let args = CommandLine.arguments
let appURL = URL(fileURLWithPath: "/Applications/wpsoffice.app")
let directory = URL(fileURLWithPath: FileManager.default.currentDirectoryPath, isDirectory: true)
let token = directory.appendingPathComponent("running.json")
func fail(_ message: String) -> Never {
    FileHandle.standardError.write(Data((message + "\n").utf8))
    exit(2)
}
guard args.count == 4, args[2].range(of: #"^mkwps-P[a-z0-9-]+$"#, options: .regularExpression) != nil,
      args[3].range(of: #"^9912[0-9]+$"#, options: .regularExpression) != nil else {
    fail("Expected an isolated fixture name and output token")
}
let name = args[2] + ".pptx"
let after = args[3] + ".pptx"
if args[1] == "open" {
    let file = directory.appendingPathComponent(name)
    let manager = FileManager.default
    guard manager.fileExists(atPath: file.path), !manager.fileExists(atPath: token.path),
          !manager.fileExists(atPath: directory.appendingPathComponent(after).path) else {
        fail("Missing test copy or a previous session is still present")
    }
    let current = NSWorkspace.shared.runningApplications.map { $0.processIdentifier }
    let config = NSWorkspace.OpenConfiguration()
    config.createsNewApplicationInstance = true
    config.activates = true
    let start = Date().timeIntervalSince1970
    NSWorkspace.shared.open([file], withApplicationAt: appURL, configuration: config) { program, _ in
        guard let app = program, let birth = app.launchDate?.timeIntervalSince1970,
              app.bundleURL?.path == appURL.path, !current.contains(app.processIdentifier),
              birth >= start - 0.05 else { fail("Launch did not yield a new, identifiable WPS instance") }
        let result: [String: Any] = ["pid": app.processIdentifier, "birth": birth, "start": start,
            "file": name, "outputFile": after, "new": true]
        do { try JSONSerialization.data(withJSONObject: result).write(to: token, options: .atomic) }
        catch {
            _ = app.terminate()
            fail("Could not record the private process")
        }
        exit(0)
    }
    RunLoop.main.run()
}

guard let bytes = try? Data(contentsOf: token),
      let record = (try? JSONSerialization.jsonObject(with: bytes)) as? [String:Any],
      record["new"] as? Bool == true, let pid = record["pid"] as? Int32,
      record["file"] as? String == name, record["outputFile"] as? String == after,
      let born = record["birth"] as? Double else { fail("No matching launch record") }
func hasExited() -> Bool { kill(pid, 0) != 0 && errno == ESRCH }
if hasExited() {
    if args[1] == "quit" { exit(0) }
    fail("The test instance exited early")
}
guard let app = NSRunningApplication(processIdentifier: pid),
      app.launchDate?.timeIntervalSince1970 == born,
      app.bundleURL?.path == appURL.path else { fail("PID identity changed") }

typealias Window = [String: Any]
func title(_ w: Window) -> String { w["kCGWindowName"] as? String ?? "" }
func document(_ w: Window) -> String? { [name, after].first { title(w).contains($0) } }
let rows = CGWindowListCopyWindowInfo([.optionAll,.excludeDesktopElements],kCGNullWindowID) as? [Window] ?? []
let owned = rows.filter { $0["kCGWindowOwnerPID"] as? Int32 == pid }
for row in owned where document(row) == nil {
    // Do not act if any unrelated document was routed to the new PID.
    if title(row).range(of: #"\.(doc|xls|ppt|wps|dps|et|pdf|txt|rtf|csv|odt|odp|ods)"#,
                        options: [.regularExpression,.caseInsensitive]) != nil {
        fail("Unexpected document in private process")
    }
}
// Only the on-screen query guarantees front-to-back compositing order.
let screen = CGWindowListCopyWindowInfo([.optionOnScreenOnly,.excludeDesktopElements],kCGNullWindowID) as? [Window] ?? []
let visible = screen.filter {
    $0["kCGWindowOwnerPID"] as? Int32 == pid &&
    (($0["kCGWindowBounds"] as? [String:Double])?["Width"] ?? 0) > 160
}
let isOurs = visible.contains { document($0) != nil }

switch args[1] {
case "status":
    let windows = visible.map { w -> Window in
        let type = document(w) ?? (["另存为", "Save As"].contains(title(w)) ? "save" : "dialog")
        return ["id": w["kCGWindowNumber"]!, "type": type, "bounds": w["kCGWindowBounds"]!]
    }
    let result: Window = ["active": app.isActive, "windows": windows, "pid": pid]
    print(String(data: try JSONSerialization.data(withJSONObject: result), encoding:.utf8)!)
case "focus":
    guard isOurs else { fail("Private editor is not visible") }
    if !app.isActive { _ = app.activate(options: []) }
case "quit":
    if app.isActive && isOurs, let first = visible.first, document(first) == nil {
        // Dismiss a save sheet without confirming any overwrite or repair.
        for _ in 1...3 {
            for down in [true,false] {
                CGEvent(keyboardEventSource: nil, virtualKey: 53, keyDown: down)?.postToPid(pid)
            }
            usleep(200000)
        }
    }
    guard app.terminate() || app.isTerminated else { fail("Standard quit declined") }
    for _ in 1...140 {
        if hasExited() { exit(0) }
        RunLoop.main.run(until: Date(timeIntervalSinceNow: 0.1))
    }
    fail("Standard quit still pending. No more tests may start")
default:
    fail("Unknown command")
}
