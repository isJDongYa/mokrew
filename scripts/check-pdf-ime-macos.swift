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
        case "compose":
            guard identifier(TISCopyCurrentKeyboardInputSource().takeRetainedValue()) == pinyinID else {
                throw InputTestError.inputSource
            }
            for key in pinyinKeys { try postKey(key, target: app) }
        case "confirm":
            try postKey(49, target: app)
        case "finish":
            try postKey(36, target: app)
        case "cancel":
            try postKey(53, target: app)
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
