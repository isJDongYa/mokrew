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

let mode = CommandLine.arguments[2]
guard ["record-show","record-screen","cancel-show","cancel-screen"].contains(mode) else {exit(4)}
let screen = mode.hasSuffix("-screen")
let prompt = screen ? "选择要分享的屏幕" : "允许录制此窗口中的放映区域？"
let label = mode.hasPrefix("cancel-") ? "取消" : screen ? "Mokrew QA display (1600 × 1000)" : "允许录制放映"
let stop = Date(timeIntervalSinceNow: 9)
while Date() < stop {
    for window in get(app,kAXWindowsAttribute) as? [AXUIElement] ?? [] {
        let elements = nodes(window)
        guard elements.contains(where: { caption($0) == prompt }) else {continue}
        let matches = elements.filter { get($0,kAXRoleAttribute) as? String == kAXButtonRole && caption($0)==label }
        guard matches.count==1 else {continue}
        if mode=="record-screen" {
            let candidates=NSScreen.screens.filter { $0.localizedName == "Mokrew QA display" }
            guard candidates.count==1, let target=candidates.first, target.backingScaleFactor==1,
                  target.frame.size==NSSize(width:1600,height:1000),
                  let id=target.deviceDescription[NSDeviceDescriptionKey("NSScreenNumber")] as? UInt32,
                  id != CGMainDisplayID(), CGDisplayIsInMirrorSet(id)==0 else {exit(5)}
        }
        guard AXUIElementPerformAction(matches[0], kAXPressAction as CFString) == .success else {exit(3)}
        print(label)
        exit(0)
    }
    Thread.sleep(forTimeInterval:0.05)
}
exit(6)
