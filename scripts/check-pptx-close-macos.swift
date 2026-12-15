import AppKit
import ApplicationServices

func value(_ node: AXUIElement, _ key: String) -> CFTypeRef? {
    var reply: CFTypeRef?
    return AXUIElementCopyAttributeValue(node, key as CFString, &reply) == .success ? reply : nil
}
func children(_ node: AXUIElement) -> [AXUIElement] {
    value(node,kAXChildrenAttribute) as? [AXUIElement] ?? []
}
guard CommandLine.arguments.count==2, let pid=Int32(CommandLine.arguments[1]),
      let app=NSRunningApplication(processIdentifier:pid), AXIsProcessTrusted() else { exit(2) }
app.activate()
for _ in 0..<120 {
    if app.isActive {break}
    usleep(12000)
}
guard app.isActive, let ref=value(AXUIElementCreateApplication(pid),kAXMenuBarAttribute) else { exit(3) }
let bar=ref as! AXUIElement
guard let file=children(bar).first(where:{value($0,kAXTitleAttribute) as? String=="文件"}),
      let submenu=children(file).first,
      let close=children(submenu).first(where:{value($0,kAXTitleAttribute) as? String=="关闭"}),
      value(close,kAXMenuItemCmdCharAttribute) as? String=="W",
      value(close,kAXEnabledAttribute) as? Bool==true else { exit(4) }
for (key,pressed) in [(55,true),(13,true),(13,false),(55,false)] {
    guard let event=CGEvent(keyboardEventSource:nil,virtualKey:CGKeyCode(key),keyDown:pressed) else {exit(5)}
    event.flags = key==55 && !pressed ? [] : .maskCommand
    usleep(50000)
    event.postToPid(pid)
}
print("Command-W")
