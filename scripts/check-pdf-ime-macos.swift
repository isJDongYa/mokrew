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

func postKey(_ key: CGKeyCode, target: NSRunningApplication) throws {
    guard foreground(target) else {
        throw InputTestError.focus
    }
    guard let down = CGEvent(keyboardEventSource: nil, virtualKey: key, keyDown: true),
          let up = CGEvent(keyboardEventSource: nil, virtualKey: key, keyDown: false) else {
        throw InputTestError.creation
    }
    down.flags = []
    up.flags = []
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

func run() throws {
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
        case "compose", "jiaojie", "jiaodui", "jixu":
            if !foreground(app) { try focus(app) }
            guard identifier(TISCopyCurrentKeyboardInputSource().takeRetainedValue()) == pinyinID else {
                throw InputTestError.inputSource
            }
            let spellings: [String: [CGKeyCode]] = [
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
