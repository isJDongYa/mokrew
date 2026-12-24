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

func get(_ node: AXUIElement, _ key: String) -> CFTypeRef? {
    var value: CFTypeRef?
    return AXUIElementCopyAttributeValue(node, key as CFString, &value) == .success ? value : nil
}
func caption(_ node: AXUIElement) -> String {
    for key in [kAXTitleAttribute, kAXValueAttribute, kAXDescriptionAttribute] {
        if let text = get(node, key) as? String, !text.isEmpty { return text }
    }
    return ""
}
func nodes(_ node: AXUIElement, depth: Int = 0) -> [AXUIElement] {
    guard depth < 10, get(node, kAXRoleAttribute) as? String != "AXWebArea" else { return [] }
    let children = get(node, kAXChildrenAttribute) as? [AXUIElement] ?? []
    return [node] + children.flatMap { nodes($0, depth: depth+1) }
}
guard CommandLine.arguments.count == 3, let pid = Int32(CommandLine.arguments[1]),
      let running = NSRunningApplication(processIdentifier: pid), AXIsProcessTrusted() else { exit(2) }
let app = AXUIElementCreateApplication(pid)
running.activate()
if CommandLine.arguments[2] == "focus" { exit(0) }
let chooseCards = CommandLine.arguments[2] == "cards"
let denied = CommandLine.arguments[2] == "denied"
guard denied || chooseCards || CommandLine.arguments[2] == "cancel" else { exit(5) }
let label = chooseCards ? "Mokrew QA display (1600 × 1000)" : "取消"
let stop = Date(timeIntervalSinceNow: 8)
while Date() < stop {
    for window in get(app, kAXWindowsAttribute) as? [AXUIElement] ?? [] {
        let elements = nodes(window)
        let candidates = elements.filter { get($0,kAXRoleAttribute) as? String == kAXButtonRole && caption($0) == label }
        let prompt = denied ? "尚未获得屏幕录制权限" : "允许截取一次所选屏幕？"
        guard elements.contains(where: { caption($0) == prompt }), candidates.count == 1 else { continue }
        if denied && !elements.contains(where: { caption($0) == "请求系统权限" }) { exit(7) }
        let hidden = elements.contains(where: { caption($0).contains("暂时隐藏当前窗口") })
        if chooseCards {
            let targets = NSScreen.screens.filter { $0.localizedName == "Mokrew QA display" }
            guard targets.count==1, let screen=targets.first, screen.backingScaleFactor==1,
                  screen.frame.size==NSSize(width:1600,height:1000),
                  let id=screen.deviceDescription[NSDeviceDescriptionKey("NSScreenNumber")] as? UInt32,
                  id != CGMainDisplayID(), CGDisplayIsInMirrorSet(id)==0 else {exit(6)}
        }
        guard AXUIElementPerformAction(candidates[0], kAXPressAction as CFString) == .success else { exit(3) }
        print(hidden ? "hidden" : "visible")
        exit(0)
    }
    RunLoop.current.run(until: Date(timeIntervalSinceNow: 0.12))
}
exit(4)
