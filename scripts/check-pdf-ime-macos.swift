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
    if NSWorkspace.shared.frontmostApplication?.processIdentifier == app.processIdentifier { return true }
    let element = AXUIElementCreateApplication(app.processIdentifier)
    var value: CFTypeRef?
    return AXUIElementCopyAttributeValue(element, kAXFrontmostAttribute as CFString, &value) == .success
        && (value as? Bool) == true
}

func postKey(_ key: CGKeyCode, target: NSRunningApplication, modifiers: CGEventFlags = []) throws {
    guard foreground(target) else {
        throw InputTestError.focus
    }
    guard let down = CGEvent(keyboardEventSource: nil, virtualKey: key, keyDown: true),
          let up = CGEvent(keyboardEventSource: nil, virtualKey: key, keyDown: false) else {
        throw InputTestError.creation
    }
    down.flags = modifiers
    up.flags = modifiers
    down.post(tap: .cghidEventTap)
    usleep(20_000)
    up.post(tap: .cghidEventTap)
    RunLoop.current.run(until: Date(timeIntervalSinceNow: 0.095))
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

func inputWindows(for pid: pid_t) -> [[String: Any]] {
    let options: CGWindowListOption = [.optionOnScreenOnly, .excludeDesktopElements]
    let windows = CGWindowListCopyWindowInfo(options, kCGNullWindowID) as? [[String: Any]] ?? []
    return windows.compactMap { window in
        guard let owner = window[kCGWindowOwnerPID as String] as? pid_t,
              let bounds = window[kCGWindowBounds as String],
              let number = window[kCGWindowNumber as String],
              let layer = window[kCGWindowLayer as String] else { return nil }
        let process = NSRunningApplication(processIdentifier: owner)?.bundleIdentifier ?? ""
        let name = window[kCGWindowOwnerName as String] as? String ?? ""
        let source = (process + " " + name).lowercased()
        let inputProcess = ["scim", "textinputui", "cursoruiviewservice", "inputmethodkit", "candidate"]
            .contains { source.contains($0) }
        guard owner == pid || inputProcess else { return nil }
        return ["id": number, "owner": owner == pid ? "editor" : "input", "process": process.isEmpty ? name : process,
                "layer": layer, "bounds": bounds]
    }
}

func movePointer(_ point: CGPoint, target: NSRunningApplication) throws {
    guard foreground(target), inputWindows(for: target.processIdentifier).contains(where: { window in
        guard window["owner"] as? String == "editor", let bounds = window["bounds"] as? [String: Double],
              let x = bounds["X"], let y = bounds["Y"], let width = bounds["Width"], let height = bounds["Height"]
        else { return false }
        return CGRect(x: x, y: y, width: width, height: height).contains(point)
    }) else { throw InputTestError.focus }
    guard let motion = CGEvent(mouseEventSource: nil, mouseType: .mouseMoved, mouseCursorPosition: point, mouseButton: .left)
    else { throw InputTestError.creation }
    motion.post(tap: .cghidEventTap)
    RunLoop.current.run(until: Date(timeIntervalSinceNow: 0.095))
}

func dragScrollbar(_ app: NSRunningApplication, start: CGPoint, end: CGPoint) throws {
    let previous = NSWorkspace.shared.frontmostApplication
    let pointer = CGEvent(source: nil)?.location
    defer {
        if let pointer { CGWarpMouseCursorPosition(pointer) }
        if let previous, previous.processIdentifier != app.processIdentifier { _ = previous.activate(options: []) }
    }
    try focus(app)
    let windows = CGWindowListCopyWindowInfo([.optionOnScreenOnly, .excludeDesktopElements], kCGNullWindowID)
        as? [[String: Any]] ?? []
    guard let window = windows.first(where: {
        $0[kCGWindowOwnerPID as String] as? Int32 == app.processIdentifier && $0[kCGWindowLayer as String] as? Int == 0
    }), let dictionary = window[kCGWindowBounds as String] as? NSDictionary,
        let bounds = CGRect(dictionaryRepresentation: dictionary as CFDictionary),
        bounds.width > 500 && bounds.height > 400 else { throw InputTestError.unavailable }
    let start = CGPoint(x: bounds.minX + start.x, y: bounds.minY + start.y)
    let end = CGPoint(x: bounds.minX + end.x, y: bounds.minY + end.y)
    guard bounds.contains(start), bounds.contains(end) else { throw InputTestError.unavailable }
    func post(_ type: CGEventType, at point: CGPoint) throws {
        guard foreground(app), CGDisplayBounds(CGMainDisplayID()).contains(point),
              let event = CGEvent(mouseEventSource: nil, mouseType: type, mouseCursorPosition: point, mouseButton: .left)
        else { throw InputTestError.focus }
        event.flags = []
        event.setIntegerValueField(.mouseEventClickState, value: 1)
        event.post(tap: .cghidEventTap)
        RunLoop.current.run(until: Date(timeIntervalSinceNow: 0.045))
    }
    try post(.mouseMoved, at: start)
    try post(.leftMouseDown, at: start)
    if start != end {
        for index in 1...12 {
            let fraction = CGFloat(index) / 12
            try post(.leftMouseDragged, at: CGPoint(x: start.x + (end.x - start.x) * fraction,
                                                    y: start.y + (end.y - start.y) * fraction))
        }
    }
    try post(.leftMouseUp, at: end)
    output("done scrollbar")
}

func dismissReaderWelcome(stop: Bool) throws {
    guard let app = NSWorkspace.shared.runningApplications.first(where: {
        $0.bundleURL?.lastPathComponent == "VoiceOver Quickstart.app"
    }) else { return }
    func press(_ element: AXUIElement, depth: Int) -> Bool {
        var title: CFTypeRef?
        if AXUIElementCopyAttributeValue(element, kAXTitleAttribute as CFString, &title) == .success,
           let label = title as? String,
           (stop ? ["关闭旁白", "Turn Off VoiceOver"] : ["使用旁白", "Use VoiceOver"]).contains(label) {
            _ = AXUIElementPerformAction(element, kAXPressAction as CFString)
            return true
        }
        var list: CFTypeRef?
        guard depth > 0, AXUIElementCopyAttributeValue(element, kAXChildrenAttribute as CFString, &list) == .success,
              let nodes = list as? [AXUIElement] else { return false }
        return nodes.contains { press($0, depth: depth-1) }
    }
    if press(AXUIElementCreateApplication(app.processIdentifier), depth: 6) { output("started") }
}

func withClipboard(_ testValues: Set<String>) throws {
    let clipboard = NSPasteboard.general
    let count = clipboard.changeCount
    let items = try (clipboard.pasteboardItems ?? []).map { item in
        let snapshot = NSPasteboardItem()
        for type in item.types {
            guard let bytes = item.data(forType: type), snapshot.setData(bytes, forType: type) else {
                throw InputTestError.unavailable
            }
        }
        return snapshot
    }
    guard clipboard.changeCount == count else { throw InputTestError.unavailable }
    defer {
        if clipboard.changeCount != count, let text = clipboard.string(forType: .string), testValues.contains(text) {
            clipboard.clearContents()
            if !items.isEmpty { clipboard.writeObjects(items) }
        }
    }
    output("ready clipboard")
    while let command = readLine(), command != "stop" {
        guard testValues.contains(command) else { throw InputTestError.unavailable }
        output(clipboard.string(forType: .string) == command ? "matched clipboard" : "different clipboard")
    }
}

func geometry(_ app: NSRunningApplication) -> String {
    func attribute(_ element: AXUIElement, _ name: String) -> CFTypeRef? {
        var value: CFTypeRef?
        return AXUIElementCopyAttributeValue(element, name as CFString, &value) == .success ? value : nil
    }
    func rectangle(_ bounds: CGRect) -> [String: CGFloat] {
        ["x": bounds.minX, "y": bounds.minY, "width": bounds.width, "height": bounds.height]
    }
    let windowInfo = CGWindowListCopyWindowInfo([.optionOnScreenOnly, .excludeDesktopElements], kCGNullWindowID)
        as? [[String: Any]] ?? []
    let candidates = windowInfo.compactMap { window -> [String: Any]? in
        guard let owner = window[kCGWindowOwnerName as String] as? String,
              ["SCIM", "CursorUIViewService", "InputMethodKit", "TextInput"].contains(where: { owner.contains($0) }),
              let bounds = window[kCGWindowBounds as String] as? NSDictionary,
              let rect = CGRect(dictionaryRepresentation: bounds as CFDictionary) else { return nil }
        return ["owner": owner, "number": window[kCGWindowNumber as String] ?? 0,
                "layer": window[kCGWindowLayer as String] ?? 0, "bounds": rectangle(rect)]
    }
    let element = AXUIElementCreateApplication(app.processIdentifier)
    var result: [String: Any] = ["candidates": candidates]
    for window in windowInfo {
        guard window[kCGWindowOwnerPID as String] as? Int32 == app.processIdentifier,
              (window[kCGWindowLayer as String] as? Int) == 0,
              let bounds = window[kCGWindowBounds as String] as? NSDictionary,
              let rect = CGRect(dictionaryRepresentation: bounds as CFDictionary),
              rect.width > 500, rect.height > 400 else { continue }
        result["window"] = rectangle(rect)
        break
    }
    if let focused = attribute(element, kAXFocusedUIElementAttribute), CFGetTypeID(focused) == AXUIElementGetTypeID() {
        let input = unsafeBitCast(focused, to: AXUIElement.self)
        result["role"] = attribute(input, kAXRoleAttribute) as? String
        if let selection = attribute(input, kAXSelectedTextRangeAttribute), CFGetTypeID(selection) == AXValueGetTypeID() {
            let axRange = unsafeBitCast(selection, to: AXValue.self)
            var range = CFRange()
            if AXValueGetValue(axRange, .cfRange, &range) {
                result["offset"] = range.location
                range.length = 0
                if let caretRange = AXValueCreate(.cfRange, &range) {
                    var value: CFTypeRef?
                    let status = AXUIElementCopyParameterizedAttributeValue(input,
                        kAXBoundsForRangeParameterizedAttribute as CFString, caretRange, &value)
                    result["boundsStatus"] = status.rawValue
                    if status == .success, let value, CFGetTypeID(value) == AXValueGetTypeID() {
                        var rect = CGRect.zero
                        if AXValueGetValue(unsafeBitCast(value, to: AXValue.self), .cgRect, &rect) {
                            result["caret"] = rectangle(rect)
                        }
                    }
                }
            }
        }
    }
    guard let data = try? JSONSerialization.data(withJSONObject: result, options: [.sortedKeys]),
          let json = String(data: data, encoding: .utf8) else { return "{}" }
    return json
}

func run() throws {
    if CommandLine.arguments == [CommandLine.arguments[0], "--frontmost"] {
        output(String(NSWorkspace.shared.frontmostApplication?.processIdentifier ?? 0))
        return
    }
    if CommandLine.arguments.count == 3, CommandLine.arguments[1] == "--activate",
       let pid = Int32(CommandLine.arguments[2]), let app = NSRunningApplication(processIdentifier: pid),
       AXIsProcessTrusted() {
        try focus(app)
        output(String(pid))
        return
    }
    if CommandLine.arguments.count == 4, CommandLine.arguments[1] == "--move-screen",
       let pid = Int32(CommandLine.arguments[2]), let app = NSRunningApplication(processIdentifier: pid),
       let index = Int(CommandLine.arguments[3]), AXIsProcessTrusted() {
        try focus(app)
        let screens = NSScreen.screens
        guard screens.indices.contains(index), let main = screens.first else { throw InputTestError.unavailable }
        let bounds = screens[index].visibleFrame
        let application = AXUIElementCreateApplication(pid)
        var focused: CFTypeRef?
        guard AXUIElementCopyAttributeValue(application, kAXFocusedWindowAttribute as CFString, &focused) == .success,
              let focused, CFGetTypeID(focused) == AXUIElementGetTypeID() else { throw InputTestError.unavailable }
        let window = unsafeBitCast(focused, to: AXUIElement.self)
        var size = CGSize(width:min(1280, bounds.width-48),height:min(860,bounds.height-70))
        var origin = CGPoint(x:bounds.minX+24,y:main.frame.height-bounds.maxY+24)
        guard let shape = AXValueCreate(.cgSize,&size), let position = AXValueCreate(.cgPoint,&origin),
              AXUIElementSetAttributeValue(window,kAXSizeAttribute as CFString,shape) == .success,
              AXUIElementSetAttributeValue(window,kAXPositionAttribute as CFString,position) == .success else {
            throw InputTestError.unavailable
        }
        let report:[String:Any] = ["screen":screens[index].localizedName, "left":bounds.minX,
            "right":bounds.maxX, "scale":screens[index].backingScaleFactor]
        output(String(decoding:try JSONSerialization.data(withJSONObject:report),as:UTF8.self))
        return
    }
    if CommandLine.arguments.count == 3, CommandLine.arguments[1] == "--focused-accessibility",
       let pid = Int32(CommandLine.arguments[2]), let app = NSRunningApplication(processIdentifier: pid),
       AXIsProcessTrusted(), foreground(app) {
        let application = AXUIElementCreateApplication(pid)
        var focused: CFTypeRef?
        guard AXUIElementCopyAttributeValue(application, kAXFocusedUIElementAttribute as CFString, &focused) == .success,
              let focused, CFGetTypeID(focused) == AXUIElementGetTypeID() else { throw InputTestError.unavailable }
        let element = unsafeBitCast(focused, to: AXUIElement.self)
        var focusedPid: pid_t = 0
        guard AXUIElementGetPid(element, &focusedPid) == .success, focusedPid == pid else { throw InputTestError.focus }
        var settings: [String: String] = [:]
        for name in [kAXRoleAttribute, kAXSubroleAttribute, kAXTitleAttribute, kAXDescriptionAttribute,
                     kAXValueAttribute, kAXHelpAttribute, "AXDOMIdentifier", "AXLanguage"] {
            var value: CFTypeRef?
            if AXUIElementCopyAttributeValue(element, name as CFString, &value) == .success, let string = value as? String {
                settings[name] = string
            }
        }
        let data = try JSONSerialization.data(withJSONObject: settings, options: [.sortedKeys])
        guard let json = String(data: data, encoding: .utf8) else { throw InputTestError.unavailable }
        output(json)
        return
    }
    if CommandLine.arguments.count == 2, ["--reader-welcome","--reader-exit"].contains(CommandLine.arguments[1]), AXIsProcessTrusted() {
        try dismissReaderWelcome(stop: CommandLine.arguments[1] == "--reader-exit")
        return
    }
    if CommandLine.arguments.count > 2, CommandLine.arguments[1] == "--test-clipboard" {
        try withClipboard(Set(CommandLine.arguments.dropFirst(2)))
        return
    }
    if CommandLine.arguments.count == 5, CommandLine.arguments[1] == "--navigation-key",
       let pid = Int32(CommandLine.arguments[2]), let app = NSRunningApplication(processIdentifier: pid),
       let key = UInt16(CommandLine.arguments[3]), [8,36,53,115,119,123,124,125,126].contains(key),
       let mask = UInt8(CommandLine.arguments[4]), mask <= 15,
       AXIsProcessTrusted(), CGPreflightPostEventAccess() {
        let previous = NSWorkspace.shared.frontmostApplication
        defer {
            if let previous, previous.processIdentifier != app.processIdentifier { _ = previous.activate(options: []) }
        }
        var flags: CGEventFlags = []
        if mask & 1 != 0 { flags.insert(.maskAlternate) }
        if mask & 2 != 0 { flags.insert(.maskControl) }
        if mask & 4 != 0 { flags.insert(.maskCommand) }
        if mask & 8 != 0 { flags.insert(.maskShift) }
        try focus(app)
        try postKey(key, target: app, modifiers: flags)
        output("done navigation key")
        return
    }
    if CommandLine.arguments.count == 7, CommandLine.arguments[1] == "--scrollbar",
       let pid = Int32(CommandLine.arguments[2]), let app = NSRunningApplication(processIdentifier: pid),
       let x = Double(CommandLine.arguments[3]), let y = Double(CommandLine.arguments[4]),
       let endX = Double(CommandLine.arguments[5]), let endY = Double(CommandLine.arguments[6]),
       AXIsProcessTrusted(), CGPreflightPostEventAccess() {
        try dragScrollbar(app, start: CGPoint(x: x, y: y), end: CGPoint(x: endX, y: endY))
        return
    }
    guard CommandLine.arguments.count == 2, let pid = Int32(CommandLine.arguments[1]),
          let app = NSRunningApplication(processIdentifier: pid),
          AXIsProcessTrusted(), CGPreflightPostEventAccess() else { throw InputTestError.unavailable }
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
        case "compose", "shortProbe", "jiaojie", "jiaodui", "jixu":
            if !foreground(app) { try focus(app) }
            guard identifier(TISCopyCurrentKeyboardInputSource().takeRetainedValue()) == pinyinID else {
                throw InputTestError.inputSource
            }
            let spellings: [String: [CGKeyCode]] = [
                "shortProbe": [6],
                "jiaojie": [38, 34, 0, 31, 38, 34, 14],
                "jiaodui": [38, 34, 0, 31, 2, 32, 34],
                "jixu": [38, 34, 7, 32]
            ]
            for key in spellings[command] ?? pinyinKeys { try postKey(key, target: app) }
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
        case "caretLeft":
            try postKey(123, target: app)
        case "candidateNextPage":
            try postKey(121, target: app)
        case "candidatePriorPage":
            try postKey(116, target: app)
        case "confirmReturn", "finish":
            try postKey(36, target: app)
        case "cancel":
            try postKey(53, target: app)
        case "geometry":
            output("done geometry " + (try inputWindows(pid)))
            continue
        case "windows":
            let data = try JSONSerialization.data(withJSONObject: inputWindows(for: pid), options: [.sortedKeys])
            output("windows " + String(decoding: data, as: UTF8.self))
        case "pdfGeometry":
            output("done pdfGeometry " + geometry(app))
            continue
        case "stop":
            return
        default:
            let words = command.split(separator: " ")
            guard words.count == 3, words[0] == "move", let x = Double(words[1]), let y = Double(words[2]),
                  x.isFinite, y.isFinite else { throw InputTestError.unavailable }
            try movePointer(CGPoint(x: x, y: y), target: app)
        }
        output("done " + command)
    }
}

do { try run() } catch {
    print("failure " + String(describing: error))
    exit(1)
}
