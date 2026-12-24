/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import AppKit
import ApplicationServices

struct Panel {
    let role: String
    let labels: [String]
    let cancel: AXUIElement
}

func printPanel(_ app: AXUIElement) -> Panel? {
    let windows = attribute(app, kAXWindowsAttribute) as? [AXUIElement] ?? []
    for window in windows {
        for node in visit(window).reversed() where [kAXWindowRole, kAXSheetRole, "AXDialog"].contains(role(node)) {
            let controls = visit(node)
            let labels = controls.map(title).filter { !$0.isEmpty }
            guard labels.contains("PDF"), labels.contains(where: { ["打印", "Print"].contains($0) }),
                  let cancel = controls.first(where: { role($0) == kAXButtonRole && ["取消", "Cancel"].contains(title($0)) })
            else { continue }
            return Panel(role: role(node), labels: labels, cancel: cancel)
        }
    }
    return nil
}

// A presentation can open its panel in a native child process of this test desktop.
func presentationPrinter(_ parent: pid_t) -> pid_t? {
    var children = [pid_t](repeating: 0, count: 128)
    let capacity = Int32(children.count * MemoryLayout<pid_t>.size)
    guard proc_listchildpids(parent, &children, capacity) > 0 else { return nil }
    for child in children where child > 0 {
        var path = [CChar](repeating: 0, count: 4096)
        if proc_pidpath(child, &path, UInt32(path.count)) > 0,
           String(cString: path).hasSuffix("/print-slides-macos") {
            return child
        }
    }
    return nil
}

@main
enum PrintProbe {
    static func main() throws {
        let desktop = testDesktop()
        let pid = desktop.processIdentifier
        let expected = CommandLine.arguments.count == 3 ? Int(CommandLine.arguments[2]) : nil
        let deadline = Date(timeIntervalSinceNow: 17)
        while Date() < deadline {
            let owner = expected == nil ? pid : presentationPrinter(pid) ?? pid
            let app = AXUIElementCreateApplication(owner)
            if let panel = printPanel(app) {
                let ready = expected.map { count in
                    let total = "All\\s*\(count)\\s*pages|所有\\s*\(count)\\s*页"
                    return panel.labels.contains { $0.range(of: total, options: [.regularExpression, .caseInsensitive]) != nil }
                } ?? true
                if ready || deadline.timeIntervalSinceNow < 0.3 {
                    guard AXUIElementPerformAction(panel.cancel, kAXPressAction as CFString) == .success else { exit(2) }
                    let finish = Date(timeIntervalSinceNow: 4)
                    while Date() < finish && printPanel(app) != nil {
                        RunLoop.current.run(until: Date(timeIntervalSinceNow: 0.1))
                    }
                    let result: [String: Any] = [
                        "role": panel.role, "pid": pid, "owner": owner, "controls": panel.labels,
                        "pdf": panel.labels.contains("PDF"), "print": true, "cancelled": printPanel(app) == nil
                    ]
                    let data = try JSONSerialization.data(withJSONObject: result, options: [.sortedKeys])
                    print(String(decoding: data, as: UTF8.self))
                    return
                }
            }
            RunLoop.current.run(until: Date(timeIntervalSinceNow: 0.12))
        }
        FileHandle.standardError.write(Data("No native print panel found for the test document.\n".utf8))
        exit(3)
    }
}
