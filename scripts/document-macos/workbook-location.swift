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

@main
enum WorkbookLocation {
    static func main() {
        guard CommandLine.arguments.count == 3 else { exit(2) }
        let process = testDesktop()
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
}
