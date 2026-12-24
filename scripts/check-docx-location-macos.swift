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

// Observe Finder only while it points at the newly created test folder.
// Keep pre-existing windows intact, including when Finder reuses a tab.
let args = CommandLine.arguments
guard args.count == 3, let pid = pid_t(args[2]),
      let app = NSRunningApplication(processIdentifier: pid),
      let finder = NSRunningApplication.runningApplications(withBundleIdentifier: "com.apple.finder").first,
      AXIsProcessTrusted() else { exit(60) }
let file = URL(fileURLWithPath: args[1]).standardizedFileURL
let folder = file.deletingLastPathComponent()
guard file.lastPathComponent == "docx-01-operations-handbook.docx",
      folder.lastPathComponent.range(of: "^(First|Second)-[a-f0-9]{12}$",options:.regularExpression) != nil,
      folder.deletingLastPathComponent().lastPathComponent == "Project files",
      FileManager.default.fileExists(atPath: file.path) else { exit(61) }
let root = AXUIElementCreateApplication(finder.processIdentifier)
func attr(_ item: AXUIElement, _ name: String) -> CFTypeRef? {
    var value: CFTypeRef?
    return AXUIElementCopyAttributeValue(item, name as CFString, &value) == .success ? value : nil
}
func element(_ parent: AXUIElement, _ name: String) -> AXUIElement? {
    guard let x = attr(parent, name), CFGetTypeID(x) == AXUIElementGetTypeID() else { return nil }
    return (x as! AXUIElement)
}
func list(_ item: AXUIElement, _ name: String) -> [AXUIElement] {
    attr(item, name) as? [AXUIElement] ?? []
}
func path(_ value: CFTypeRef?) -> String? {
    if let url = value as? URL { return url.standardizedFileURL.path }
    guard let text = value as? String, let url = URL(string:text), url.isFileURL else { return nil }
    return url.standardizedFileURL.path
}
let prior = attr(root, kAXWindowsAttribute) as? [AXUIElement]
func inFolder(_ win: AXUIElement) -> Bool {
    // Finder may omit AXDocument. The test assigns unique folder titles to both copies.
    if let target = path(attr(win, kAXDocumentAttribute)) { return target == folder.path }
    return attr(win,kAXTitleAttribute) as? String == folder.lastPathComponent
}
var roles = Set<String>()
func selected(_ node: AXUIElement, _ depth: Int, _ parentSelected: Bool) -> Bool {
    guard depth < 13 else { return false }
    let role = attr(node,kAXRoleAttribute) as? String ?? "unknown"
    roles.insert(role)
    if ["AXToolbar","AXSidebar","AXMenuBar","AXTabGroup"].contains(role) { return false }
    let isSelected = parentSelected || attr(node,kAXSelectedAttribute) as? Bool == true
    if isSelected {
        if path(attr(node,kAXURLAttribute)) == file.path { return true }
        let names = [kAXValueAttribute,kAXTitleAttribute,kAXFilenameAttribute].compactMap { attr(node,$0) as? String }
        if names.contains(file.lastPathComponent) || names.contains(file.deletingPathExtension().lastPathComponent) { return true }
    }
    let rows = list(node,kAXSelectedRowsAttribute)
    let picks = rows.isEmpty ? list(node,kAXSelectedChildrenAttribute) : rows
    if !picks.isEmpty {
        return picks.count == 1 && selected(picks[0],depth+1,true)
    }
    return list(node,kAXChildrenAttribute).contains { selected($0,depth+1,isSelected) }
}
print("ready")
fflush(stdout)
guard readLine() == "check" else { exit(62) }
var matched = false, active = false, window = false, titled = false, url = false, document = false
for _ in 0..<55 {
    RunLoop.current.run(until: Date().addingTimeInterval(0.1))
    guard finder.isActive else { continue }
    active = true
    guard let win = element(root,kAXFocusedWindowAttribute) else { continue }
    window = true
    titled = attr(win, kAXTitleAttribute) as? String == folder.lastPathComponent
    document = attr(win, kAXDocumentAttribute) != nil
    url = path(attr(win, kAXURLAttribute)) == folder.path
    guard inFolder(win) else { continue }
    matched = true
    roles.removeAll()
    guard selected(win,0,false) else { continue }
    var closed = false
    if let prior = prior, !prior.contains(where:{ CFEqual($0,win) }),
       inFolder(win), list(win,kAXTabsAttribute).count < 2,
       let button = element(win,kAXCloseButtonAttribute) {
        closed = AXUIElementPerformAction(button,kAXPressAction as CFString) == .success
    }
    guard app.activate(options:[]) else {exit(64)}
    print("selected \(folder.lastPathComponent) \(closed ? "closed" : "kept")")
    exit(0)
}
print("active \(active) window \(window) titled \(titled) url \(url) doc \(document) Target folder matched: \(matched). Roles: \(roles.sorted())")
exit(63)
