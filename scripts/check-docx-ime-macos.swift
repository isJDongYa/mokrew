import AppKit
import ApplicationServices
import Carbon
import Foundation

enum InputTestError: Error {
    case unavailable, focus, creation, inputSource
}

func identifier(_ source: TISInputSource) -> String? {
    guard let property = TISGetInputSourceProperty(source, kTISPropertyInputSourceID) else { return nil }
    return Unmanaged<CFString>.fromOpaque(property).takeUnretainedValue() as String
}

func focus(_ app: NSRunningApplication) throws {
    if foreground(app) { return }
    let element = AXUIElementCreateApplication(app.processIdentifier)
    _ = AXUIElementSetAttributeValue(element, kAXFrontmostAttribute as CFString, kCFBooleanTrue)
    _ = app.activate(options: [.activateAllWindows])
    for _ in 0..<60 {
        if foreground(app) { return }
        RunLoop.current.run(until: Date(timeIntervalSinceNow: 0.05))
    }
    throw InputTestError.focus
}

func foreground(_ app: NSRunningApplication) -> Bool {
    guard NSWorkspace.shared.frontmostApplication?.processIdentifier == app.processIdentifier else { return false }
    let element = AXUIElementCreateApplication(app.processIdentifier)
    var value: CFTypeRef?
    return AXUIElementCopyAttributeValue(element, kAXFrontmostAttribute as CFString, &value) == .success
        && (value as? Bool) == true
}

func postKey(_ key: CGKeyCode, target: NSRunningApplication, flags: CGEventFlags = []) throws {
    guard foreground(target) else {
        throw InputTestError.focus
    }
    guard let down = CGEvent(keyboardEventSource: nil, virtualKey: key, keyDown: true),
          let up = CGEvent(keyboardEventSource: nil, virtualKey: key, keyDown: false) else {
        throw InputTestError.creation
    }
    down.flags = flags
    up.flags = flags
    down.post(tap: .cghidEventTap)
    usleep(20_000)
    up.post(tap: .cghidEventTap)
    RunLoop.current.run(until: Date(timeIntervalSinceNow: 0.095))
}

// Only the whitelisted menu routes below can be invoked. Resolve them in the
// same test application's accessibility hierarchy at every step.
func pressMenu(_ route: [String], app: NSRunningApplication) throws {
    func attribute(_ element: AXUIElement, _ name: CFString) throws -> CFTypeRef {
        var value: CFTypeRef?
        guard foreground(app),
              AXUIElementCopyAttributeValue(element, name, &value) == .success,
              let value else { throw InputTestError.unavailable }
        return value
    }
    func children(_ element: AXUIElement) throws -> [AXUIElement] {
        try attribute(element, kAXChildrenAttribute as CFString) as? [AXUIElement] ?? []
    }
    let root = AXUIElementCreateApplication(app.processIdentifier)
    let bar = try attribute(root, kAXMenuBarAttribute as CFString)
    guard CFGetTypeID(bar) == AXUIElementGetTypeID() else { throw InputTestError.unavailable }
    var level = bar as! AXUIElement
    for (index, name) in route.enumerated() {
        let option = try children(level).first { item in
            (try? attribute(item, kAXTitleAttribute as CFString) as? String) == name
        }
        guard let option, foreground(app),
              try attribute(option, kAXEnabledAttribute as CFString) as? Bool == true,
              AXUIElementPerformAction(option, kAXPressAction as CFString) == .success else { throw InputTestError.unavailable }
        if index + 1 < route.count {
            guard let submenu = try children(option).first else { throw InputTestError.unavailable }
            level = submenu
        }
    }
}

func output(_ line: String) {
    print(line)
    fflush(stdout)
}

func inputWindows(_ pid: Int32) throws -> String {
    let entries = CGWindowListCopyWindowInfo([.optionOnScreenOnly, .excludeDesktopElements], kCGNullWindowID)
        as? [[String: Any]] ?? []
    let windows = entries.compactMap { entry -> [String: Any]? in
        guard let owner = entry[kCGWindowOwnerPID as String] as? Int32,
              let bounds = entry[kCGWindowBounds as String] as? [String: Double] else { return nil }
        let bundle = NSRunningApplication(processIdentifier: owner)?.bundleIdentifier ?? ""
        guard owner == pid || bundle.hasPrefix("com.apple.inputmethod.") || bundle.hasPrefix("com.apple.TextInput") else { return nil }
        return ["target": owner == pid, "bundle": bundle, "bounds": bounds]
    }
    let json = try JSONSerialization.data(withJSONObject: windows)
    return String(decoding: json, as: UTF8.self)
}

func run() throws {
    guard CommandLine.arguments.count == 2, let pid = Int32(CommandLine.arguments[1]),
          let app = NSRunningApplication(processIdentifier: pid),
          app.executableURL?.resolvingSymlinksInPath().path == ProcessInfo.processInfo.environment["DOCX_LOCAL_ELECTRON"], AXIsProcessTrusted(), CGPreflightPostEventAccess() else { throw InputTestError.unavailable }
    let previousApplication = NSWorkspace.shared.frontmostApplication
    let previous = TISCopyCurrentKeyboardInputSource().takeRetainedValue()
    let previousIdentifier = identifier(previous) ?? ""
    defer {
        _ = TISSelectInputSource(previous)
        if let previousApplication, previousApplication.processIdentifier != pid {
            _ = previousApplication.activate(options: [])
        }
        let restored = identifier(TISCopyCurrentKeyboardInputSource().takeRetainedValue()) ?? ""
        output("restored " + restored)
    }
    try focus(app)
    let pinyinID = "com.apple.inputmethod.SCIM.ITABC"
    let properties = [kTISPropertyInputSourceID as String: pinyinID] as CFDictionary
    guard let sources = TISCreateInputSourceList(properties, false)?.takeRetainedValue() as? [TISInputSource],
          let pinyin = sources.first, TISSelectInputSource(pinyin) == noErr else {
        throw InputTestError.inputSource
    }
    RunLoop.current.run(until: Date(timeIntervalSinceNow: 0.25))
    guard identifier(TISCopyCurrentKeyboardInputSource().takeRetainedValue()) == pinyinID else {
        throw InputTestError.inputSource
    }
    output("ready " + previousIdentifier)
    let pinyinKeys: [CGKeyCode] = [6, 4, 31, 45, 5, 13, 14, 45]
    while let command = readLine() {
        switch command {
        case "compose", "jiaojie", "jiaodui", "jixu":
            guard identifier(TISCopyCurrentKeyboardInputSource().takeRetainedValue()) == pinyinID else {
                throw InputTestError.inputSource
            }
            let spellings: [String: [CGKeyCode]] = [
                "jiaojie": [38, 34, 0, 31, 38, 34, 14],
                "jiaodui": [38, 34, 0, 31, 2, 32, 34],
                "jixu": [38, 34, 7, 32]
            ]
            for key in spellings[command] ?? pinyinKeys { try postKey(key, target: app) }
        case let request where request.hasPrefix("click:"):
            let coords = request.split(separator: ":").dropFirst().compactMap { Double($0) }
            guard foreground(app), coords.count == 2, let previousPoint = CGEvent(source:nil)?.location else { throw InputTestError.focus }
            let point = CGPoint(x:coords[0], y:coords[1])
            var element:AXUIElement?
            AXUIElementCopyElementAtPosition(AXUIElementCreateSystemWide(), Float(point.x), Float(point.y), &element)
            var owner:Int32 = 0
            guard let element, AXUIElementGetPid(element,&owner) == .success, owner == pid else { throw InputTestError.focus }
            defer { CGWarpMouseCursorPosition(previousPoint) }
            for kind: CGEventType in [.mouseMoved, .leftMouseDown, .leftMouseUp] {
                guard foreground(app), let event = CGEvent(mouseEventSource:nil,mouseType:kind,mouseCursorPosition:point,mouseButton:.left) else { throw InputTestError.focus }
                event.setIntegerValueField(.mouseEventClickState,value:1)
                event.post(tap:.cghidEventTap)
                RunLoop.current.run(until: Date(timeIntervalSinceNow:0.06))
            }
        case "menuClose":
            try pressMenu(["文件", "关闭"], app: app)
        case "menuCloseAll":
            try pressMenu(["文件", "关闭所有文档"], app: app)
        case "menuSaveAll":
            try pressMenu(["文件", "保存所有文档"], app: app)
        case "menuSaveAs":
            try pressMenu(["文件", "另存为"], app: app)
        case "menuTemplate":
            try pressMenu(["文件", "本机上的模板…"], app: app)
        case "menuNew":
            try pressMenu(["文件", "新建…"], app: app)
        case "menuOpen":
            try pressMenu(["文件", "打开"], app: app)
        case "shortcutClose":
            try postKey(13, target: app, flags: .maskCommand)
        case "shortcutNew":
            try postKey(45, target: app, flags: .maskCommand)
        case "shortcutOpen":
            try postKey(31, target: app, flags: .maskCommand)
        case "menuSettings":
            try pressMenu(["Electron", "设置…"], app: app)
        case "shortcutSettings":
            try postKey(43, target: app, flags: .maskCommand)
        case "menuHelp":
            try pressMenu(["帮助", "快捷键操作"], app: app)
        case "menuSearch":
            try pressMenu(["帮助", "查找命令"], app: app)
        case "menuHide", "shortcutHide":
            if command == "menuHide" {
                try pressMenu(["Electron", "Hide Electron"], app: app)
            } else {
                try postKey(4, target: app, flags: .maskCommand)
            }
            for _ in 0..<40 where !app.isHidden {
                RunLoop.current.run(until: Date(timeIntervalSinceNow: 0.05))
            }
            guard app.isHidden, !foreground(app) else { throw InputTestError.unavailable }
            _ = app.unhide()
            try focus(app)
            guard !app.isHidden else { throw InputTestError.focus }
        case "menuQuit":
            try pressMenu(["Electron", "Quit Electron"], app: app)
        case "menuUndo":
            try pressMenu(["编辑", "撤销"], app: app)
        case "menuRedo":
            try pressMenu(["编辑", "重做"], app: app)
        case "menuSave":
            try pressMenu(["文件", "保存"], app: app)
        case "menuBold":
            try pressMenu(["格式", "字体", "加粗"], app: app)
        case "shortcutUndo":
            try postKey(6, target: app, flags: .maskCommand)
        case "shortcutRedo":
            try postKey(16, target: app, flags: .maskCommand)
        case "shortcutSave":
            try postKey(1, target: app, flags: .maskCommand)
        case "nextChar":
            try postKey(124, target: app)
        case "prevChar":
            try postKey(123, target: app)
        case "backspace":
            try postKey(51, target: app)
        case "candidateSecond":
            try postKey(19, target: app)
        case "candidateThird":
            try postKey(20, target: app)
        case "confirm":
            try postKey(49, target: app)
        case "confirmFirst":
            try postKey(18, target: app)
        case "candidateDown":
            try postKey(125, target: app)
        case "candidateUp":
            try postKey(126, target: app)
        case "confirmReturn":
            try postKey(36, target: app)
        case "cancel":
            try postKey(53, target: app)
        case "geometry":
            output("done geometry " + (try inputWindows(pid)))
            continue
        case "stop":
            return
        default:
            throw InputTestError.unavailable
        }
        output("done " + command)
    }
}

do { try run() } catch {
    print("failure " + String(describing: error))
    exit(1)
}
