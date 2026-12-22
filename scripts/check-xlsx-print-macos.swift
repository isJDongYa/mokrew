import AppKit
import ApplicationServices
import Foundation

// Print via the desktop's ordinary worksheet controls. Observe only the caller's
// native sheets. Never interact with buttons other than the native Cancel button.
func attribute(_ node: AXUIElement, _ name: String) -> CFTypeRef? {
    var value: CFTypeRef?
    guard AXUIElementCopyAttributeValue(node, name as CFString, &value) == .success else { return nil }
    return value
}
func role(_ node: AXUIElement) -> String { attribute(node, kAXRoleAttribute) as? String ?? "" }
func title(_ node: AXUIElement) -> String {
    for key in [kAXTitleAttribute, kAXDescriptionAttribute, kAXValueAttribute] {
        if let value = attribute(node, key) as? String, !value.isEmpty { return value }
    }
    return ""
}
func visit(_ node: AXUIElement, _ depth: Int = 0) -> [AXUIElement] {
    guard depth < 14 && role(node) != "AXWebArea" else { return [] }
    let children = attribute(node, kAXChildrenAttribute) as? [AXUIElement] ?? []
    return [node] + children.flatMap { visit($0, depth + 1) }
}
guard [2,3].contains(CommandLine.arguments.count), let pid = Int32(CommandLine.arguments[1]),
      let process = NSRunningApplication(processIdentifier: pid), AXIsProcessTrusted() else {
    FileHandle.standardError.write(Data("The worksheet print probe requires accessibility access.\n".utf8))
    exit(1)
}
let app = AXUIElementCreateApplication(pid)
_ = process.activate()
// The optional third argument checks a single test file revealed by the inactive workbook tab.
// Inspect only the window whose directory matches the temporary test project.
if CommandLine.arguments.count == 3 {
    let target = URL(fileURLWithPath: CommandLine.arguments[2]).resolvingSymlinksInPath()
    let project = target.deletingLastPathComponent()
    guard target.pathExtension == "xlsx", project.lastPathComponent == "Project files",
          project.deletingLastPathComponent().lastPathComponent.hasPrefix("mokrew-desktop-"),
          let finder = NSRunningApplication.runningApplications(withBundleIdentifier:"com.apple.finder").first else { exit(4) }
    let owner = AXUIElementCreateApplication(finder.processIdentifier)
    let deadline = Date(timeIntervalSinceNow: 9)
    var seen = Set<String>()
    func matches(_ element:AXUIElement) -> Bool {
        if title(element) == target.lastPathComponent { return true }
        if let url = attribute(element,kAXURLAttribute) as? URL { return url.resolvingSymlinksInPath().path == target.path }
        return false
    }
    while Date() < deadline {
        for window in attribute(owner,kAXWindowsAttribute) as? [AXUIElement] ?? [] where title(window) == project.lastPathComponent {
            seen.insert("Project files window")
            let doc = attribute(window,kAXDocumentAttribute)
            let uri = (doc as? URL)?.absoluteString ?? (doc as? String ?? "")
            if uri.contains("mokrew-desktop-") { seen.insert(uri) }
            let entries = visit(window)
            let sameDirectory = URL(string:uri)?.resolvingSymlinksInPath().path == project.path
            let sameURL = entries.contains { n in
                let v=attribute(n,kAXURLAttribute)
                let link=(v as? URL) ?? (v as? String).flatMap(URL.init(string:))
                return link?.resolvingSymlinksInPath().path == target.path
            }
            guard sameDirectory || sameURL else { continue }
            seen.insert("target directory")
            for node in visit(window) where matches(node) {
                seen.insert("file present")
                var current = node
                while role(current) != "AXWindow" {
                    if (attribute(current,kAXSelectedAttribute) as? Bool) == true {
                        if let button = attribute(window,kAXCloseButtonAttribute) {
                            _ = AXUIElementPerformAction(button as! AXUIElement,kAXPressAction as CFString)
                        }
                        _ = process.activate()
                        print("selected")
                        exit(0)
                    }
                    guard let parent = attribute(current,kAXParentAttribute) else { break }
                    current = parent as! AXUIElement
                }
            }
        }
        RunLoop.current.run(until:Date(timeIntervalSinceNow:0.16))
    }
    FileHandle.standardError.write(Data(("Finder selection unconfirmed. "+seen.sorted().joined(separator:", ")+"\n").utf8))
    exit(5)
}
func findPanel() -> (AXUIElement, String, Bool)? {
    let windows = attribute(app, kAXWindowsAttribute) as? [AXUIElement] ?? []
    for window in windows {
        for panel in visit(window).reversed() where ["AXSheet", "AXDialog", "AXWindow"].contains(role(panel)) {
            let nodes = visit(panel)
            let buttons = nodes.filter { role($0) == "AXButton" }
            guard buttons.contains(where: { ["打印","Print"].contains(title($0)) }),
                  let cancel = buttons.first(where: { ["取消","Cancel"].contains(title($0)) }) else { continue }
            return (cancel, role(panel), nodes.contains(where: { title($0) == "PDF" }))
        }
    }
    return nil
}
let deadline = Date(timeIntervalSinceNow: 18)
while Date() < deadline {
    if let (button,kind,pdf) = findPanel() {
        guard AXUIElementPerformAction(button, kAXPressAction as CFString) == .success else { exit(2) }
        let finish = Date(timeIntervalSinceNow: 4)
        while Date() < finish && findPanel() != nil {
            RunLoop.current.run(until: Date(timeIntervalSinceNow: 0.08))
        }
        let data = try JSONSerialization.data(withJSONObject: [
            "role":kind,"pid":pid,"print":true,"pdf":pdf,"cancelled":findPanel() == nil
        ] as [String:Any], options: [.sortedKeys])
        print(String(decoding:data,as:UTF8.self))
        exit(0)
    }
    RunLoop.current.run(until: Date(timeIntervalSinceNow: 0.12))
}
FileHandle.standardError.write(Data("No native print panel found in the test desktop.\n".utf8))
exit(3)
