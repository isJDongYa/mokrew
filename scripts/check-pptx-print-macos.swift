import AppKit
import ApplicationServices
import Foundation

func attribute(_ node: AXUIElement, _ name: String) -> CFTypeRef? {
    var value: CFTypeRef?
    return AXUIElementCopyAttributeValue(node, name as CFString, &value) == .success ? value : nil
}

func role(_ node: AXUIElement) -> String {
    attribute(node, kAXRoleAttribute) as? String ?? ""
}

func label(_ node: AXUIElement) -> String {
    for name in [kAXTitleAttribute, kAXDescriptionAttribute, kAXHelpAttribute, kAXValueAttribute] {
        if let caption = attribute(node, name) as? String, !caption.isEmpty { return caption }
    }
    return ""
}

func descendants(_ node: AXUIElement, depth: Int = 0) -> [AXUIElement] {
    guard depth < 12, role(node) != "AXWebArea" else { return [] }
    let children = attribute(node, kAXChildrenAttribute) as? [AXUIElement] ?? []
    return [node] + children.flatMap { descendants($0, depth: depth + 1) }
}

func printPanels(_ app: AXUIElement) -> [(role: String, controls: [String], cancel: AXUIElement)] {
    let windows = attribute(app, kAXWindowsAttribute) as? [AXUIElement] ?? []
    return windows.flatMap { window in
        descendants(window).compactMap { panel in
            let nativeRole = role(panel)
            guard [kAXWindowRole, kAXSheetRole, "AXDialog"].contains(nativeRole) else { return nil }
            let nodes = descendants(panel)
            let controls = nodes.map(label).filter { !$0.isEmpty }
            guard controls.contains(where: { $0 == "Print" || $0 == "打印" }), controls.contains("PDF"),
                  let cancel = nodes.first(where: { role($0) == kAXButtonRole && ["Cancel", "取消"].contains(label($0)) })
            else { return nil }
            return (nativeRole, controls, cancel)
        }
    }
}

guard CommandLine.arguments.count == 3,
      let pid = Int32(CommandLine.arguments[1]),
      let expected = Int(CommandLine.arguments[2]),
      let process = NSRunningApplication(processIdentifier: pid), AXIsProcessTrusted() else {
    FileHandle.standardError.write(Data("The print panel probe requires native accessibility access.\n".utf8))
    exit(1)
}

// Only inspect the native helper launched by this particular desktop.
func printApplication(_ parent: pid_t) -> AXUIElement? {
    var children = [pid_t](repeating: 0, count: 128)
    let bytes = proc_listchildpids(parent, &children, Int32(128 * MemoryLayout<pid_t>.size))
    guard bytes > 0 else { return nil }
    for child in children where child > 0 {
        var path = [CChar](repeating: 0, count: 4096)
        if proc_pidpath(child, &path, UInt32(path.count)) > 0,
           String(cString: path).hasSuffix("/print-slides-macos") {
            return AXUIElementCreateApplication(child)
        }
    }
    return nil
}

var app = AXUIElementCreateApplication(pid)
_ = process.activate()
let deadline = Date(timeIntervalSinceNow: 12)
var observed: (role: String, controls: [String], cancel: AXUIElement)?
while Date() < deadline {
    if let helper = printApplication(pid) { app = helper }
    if let panel = printPanels(app).last {
        observed = panel
        let total = "All\\s*\(expected)\\s*pages|所有\\s*\(expected)\\s*页"
        if panel.controls.contains(where: { $0.range(of: total, options: [.regularExpression, .caseInsensitive]) != nil }) { break }
    }
    RunLoop.current.run(until: Date(timeIntervalSinceNow: 0.15))
}
if let panel = observed {
    let pressed = AXUIElementPerformAction(panel.cancel, kAXPressAction as CFString) == .success
    let dismissal = Date(timeIntervalSinceNow: 4)
    while pressed && Date() < dismissal && !printPanels(app).isEmpty {
        RunLoop.current.run(until: Date(timeIntervalSinceNow: 0.1))
    }
    let result: [String: Any] = ["role": panel.role, "controls": panel.controls,
                                "cancelled": pressed && printPanels(app).isEmpty]
    let json = try JSONSerialization.data(withJSONObject: result, options: [.sortedKeys])
    print(String(decoding: json, as: UTF8.self))
    exit(0)
}
let windows = attribute(app, kAXWindowsAttribute) as? [AXUIElement] ?? []
let visible = windows.flatMap { descendants($0) }.prefix(45).map { role($0) + " " + label($0) }
FileHandle.standardError.write(Data((visible.joined(separator: "\n") + "\n").utf8))
FileHandle.standardError.write(Data("The native presentation print panel was not found.\n".utf8))
exit(2)
