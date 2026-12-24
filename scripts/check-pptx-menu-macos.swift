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

func get(_ node: AXUIElement, _ name: String) -> CFTypeRef? {
    var value: CFTypeRef?
    return AXUIElementCopyAttributeValue(node, name as CFString, &value) == .success ? value : nil
}
func title(_ item: AXUIElement) -> String { get(item,kAXTitleAttribute) as? String ?? "" }
func children(_ item: AXUIElement) -> [AXUIElement] { get(item,kAXChildrenAttribute) as? [AXUIElement] ?? [] }
func output(_ items: [AXUIElement]) {
    let data = items.map { item -> [String:Any] in
        ["title": title(item), "enabled": get(item,kAXEnabledAttribute) as? Bool ?? false,
         "mark": get(item,kAXMenuItemMarkCharAttribute) as? String ?? "",
         "key": get(item,kAXMenuItemCmdCharAttribute) as? String ?? ""]
    }
    if let json=try? JSONSerialization.data(withJSONObject:data) { FileHandle.standardOutput.write(json) }
}
let args=Array(CommandLine.arguments.dropFirst())
guard args.count>=2, let pid=Int32(args[0]), AXIsProcessTrusted(), let process=NSRunningApplication(processIdentifier:pid) else { exit(2) }
let app=AXUIElementCreateApplication(pid)
guard let raw=get(app,kAXMenuBarAttribute) else {exit(3)}
let bar=raw as! AXUIElement
let path=Array(args.dropFirst(2))
if path.isEmpty { output(children(bar));exit(0) }
if !process.isActive { process.activate(options:[]) }
for _ in 0..<180 {
    if process.isActive { break }
    usleep(10000)
}
guard process.isActive else { exit(4) }
if args[1]=="key" {
    guard let name=path.first,let code=["redo":6,"undo":6,"save":1,"start":96,"current":96][name] else {exit(9)}
    var flags:CGEventFlags=code==96 ? [.maskSecondaryFn] : [.maskCommand]
    if name=="redo" || name=="current" {flags.insert(.maskShift)}
    var keys:[(Int,Bool)]=[(code,true),(code,false)]
    if code != 96 {
        if name=="redo" { keys=[(56,true)]+keys+[(56,false)] }
        keys=[(55,true)]+keys+[(55,false)]
    }
    for (k,down) in keys {
        guard process.isActive,let event=CGEvent(keyboardEventSource:nil,virtualKey:CGKeyCode(k),keyDown:down) else {exit(10)}
        event.flags=k==55 ? (down ? [.maskCommand] : []) : flags
        event.postToPid(pid)
        usleep(50000)
    }
    output([])
    exit(0)
}
var menu=bar
var root:AXUIElement?
for (i,name) in path.enumerated() {
    guard let entry=children(menu).first(where:{title($0)==name}) else {
        if let root=root { AXUIElementPerformAction(root,kAXCancelAction as CFString) }
        output(children(menu))
        exit(5)
    }
    if i==path.count-1 && args[1]=="press" {
        guard get(entry,kAXEnabledAttribute) as? Bool == true else {exit(6)}
        let result=AXUIElementPerformAction(entry,kAXPressAction as CFString)
        output([entry])
        exit(result == .success ? 0 : 7)
    }
    AXUIElementPerformAction(entry,kAXPressAction as CFString)
    usleep(60000)
    guard let nested=children(entry).first else {exit(8)}
    menu=nested
    if i==0 {root=menu}
}
output(children(menu))
if let root=root { AXUIElementPerformAction(root,kAXCancelAction as CFString) }
