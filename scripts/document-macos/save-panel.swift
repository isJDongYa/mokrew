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

// Inspect only the launched test app's sheet. Never address a global window,
// post a keystroke, change input sources, or ask for accessibility permissions.
func string(_ node: AXUIElement, _ key: String) -> String {
    return attribute(node, key) as? String ?? ""
}
func children(_ node: AXUIElement, _ key: String = "AXChildren") -> [AXUIElement] {
    return attribute(node,key) as? [AXUIElement] ?? []
}
func now() -> Double { Date().timeIntervalSince1970 * 1000 }
func fail(_ message: String) -> Never {
    FileHandle.standardError.write(Data((message + "\n").utf8))
    exit(1)
}
func emit(_ line: String) {
    FileHandle.standardOutput.write(Data((line + "\n").utf8))
}
func traverse(_ root: AXUIElement, depth: Int = 0) -> [AXUIElement] {
    let role = string(root,"AXRole")
    if depth >= 10 || ["AXWebArea","AXOutline","AXTable","AXBrowser","AXList"].contains(role) { return [root] }
    return [root] + children(root).flatMap { traverse($0,depth:depth+1) }
}
func press(_ control: AXUIElement, expectingAlert: Bool = false) {
    let result = AXUIElementPerformAction(control,kAXPressAction as CFString)
    // AppKit can enter a nested modal loop while processing Save. In that case
    // a separate matching alert and its Replace button must still be witnessed.
    if expectingAlert && (result == .cannotComplete || result == .attributeUnsupported) {
        emit("nestedResponse \(result.rawValue)")
        return
    }
    if result != .success { fail("Press failed \(result.rawValue), alert expected \(expectingAlert)") }
}
@main
struct SavePanel {
    static func main() {
        let target = testDesktop()
        let pid = target.processIdentifier
        let args = Array(CommandLine.arguments.dropFirst())
        guard args.count == 3, args[1].hasPrefix("pptx-native-\(pid)-"),
              args[1] == (args[1] as NSString).lastPathComponent, args[1].hasSuffix(".pptx"),
              ["cancel", "conflict", "save"].contains(args[2]) else { fail("Unknown document test") }
        let app = AXUIElementCreateApplication(pid)
        AXUIElementSetMessagingTimeout(app,1)
        let stem = (args[1] as NSString).deletingPathExtension
        func sheets() -> [AXUIElement] {
            let windows = children(app,"AXWindows")
            return windows.flatMap { children($0,"AXSheets") } + windows.flatMap { children($0) + [$0] }.filter {
                ["AXSheet","AXDialog"].contains(string($0,"AXRole"))
            }
        }
        func button(_ nodes: [AXUIElement], _ names: [String]) -> AXUIElement? {
            nodes.first { string($0,"AXRole") == "AXButton" && names.contains(string($0,"AXTitle")) &&
                (attribute($0,"AXEnabled") as? Bool) == true }
        }
        emit("ready")
        let deadline = now()+9000
        var seen = 0.0
        var pressed = false
        var roles = [String:Int]()
        var named = false
        var location = false
        while now() < deadline && !target.isTerminated {
            for sheet in sheets() {
                if seen == 0 { seen = now(); emit("sheet \(seen)") }
                let nodes = traverse(sheet)
                roles = Dictionary(grouping:nodes,by:{ string($0,"AXRole") }).mapValues { $0.count }
                let currentName = nodes.contains {
                    string($0,"AXRole") == "AXTextField" && [stem,args[1]].contains(string($0,"AXValue"))
                }
                let currentLocation = nodes.contains { node in
                    ["AXPopUpButton","AXMenuButton","AXButton","AXPathControl"].contains(string(node,"AXRole")) &&
                    ["AXTitle","AXValue","AXDescription"].contains { key in string(node,key) == "Project files" }
                }
                named = named || currentName
                location = location || currentLocation
                if !pressed && currentName && (currentLocation || args[2] == "cancel") {
                    let names = args[2] == "cancel" ? ["取消","Cancel"] : ["存储","保存","Save"]
                    if now() - seen >= 340, let action = button(nodes,names), target.isActive {
                        emit("confirmed \(now())")
                        press(action, expectingAlert: args[2] == "conflict")
                        if args[2] != "conflict" { exit(0) }
                        pressed = true
                    }
                }
                if pressed && args[2] == "conflict" && target.isActive {
                    for alert in children(sheet,"AXSheets") + [sheet] {
                        let alertNodes = traverse(alert)
                        if alertNodes.contains(where:{ string($0,"AXRole") == "AXStaticText" && string($0,"AXValue").contains(stem) }),
                           let replace = button(alertNodes,["替换","Replace"]) {
                            emit("replaced \(now())")
                            press(replace)
                            exit(0)
                        }
                    }
                }
            }
            Thread.sleep(forTimeInterval:0.009)
        }
        fail("Timed out. Sheets \(seen != 0), name \(named), project \(location), button \(pressed), roles \(roles)")

    }
}
