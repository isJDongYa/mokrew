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
import Carbon.HIToolbox
import CoreGraphics
import Foundation
import ImageIO
import ScreenCaptureKit
import UniformTypeIdentifiers

private struct DesktopError: LocalizedError {
    let message: String
    var errorDescription: String? { message }
    init(_ message: String) { self.message = message }
}

private let displayLimit = 32
private let screenshotSide = 1920
private let windowLimit = 120
private let accessibilityNodeLimit = 120
private let accessibilityDepthLimit = 6
private let accessibilityChildLimit = 24

private struct Display {
    let id: CGDirectDisplayID
    let bounds: CGRect
    var object: [String: Any] {
        var result = rectangle(bounds)
        result["id"] = String(id)
        result["primary"] = id == CGMainDisplayID()
        return result
    }
}

private struct DesktopWindow {
    let id: CGWindowID
    let pid: pid_t
    let title: String
    let app: String
    let bounds: CGRect
}

private func rectangle(_ rect: CGRect) -> [String: Any] {
    ["x": Double(rect.minX), "y": Double(rect.minY), "width": Double(rect.width), "height": Double(rect.height)]
}

private func displayList() -> [Display] {
    var ids = Array(repeating: CGDirectDisplayID(0), count: displayLimit)
    var count: UInt32 = 0
    guard CGGetActiveDisplayList(UInt32(displayLimit), &ids, &count) == .success else { return [] }
    return ids.prefix(Int(count)).compactMap { id in
        let bounds = CGDisplayBounds(id)
        return bounds.isEmpty || bounds.isInfinite ? nil : Display(id: id, bounds: bounds)
    }
}

private func desktopSessionAvailable() -> Bool {
    guard let session = CGSessionCopyCurrentDictionary() as? [String: Any] else { return false }
    // The window server publishes the lock flag when supported. Session switches
    // also stop desktop actions as soon as the user leaves the console.
    return session[kCGSessionOnConsoleKey as String] as? Bool != false
        && session[kCGSessionLoginDoneKey as String] as? Bool != false
        && session["CGSSessionScreenIsLocked"] as? Bool != true
}

private func requireDesktopSession() throws {
    guard desktopSessionAvailable(), !displayList().isEmpty else {
        throw DesktopError("请在已解锁的 macOS 图形桌面运行 mokrew。")
    }
}

private func number(_ value: Any?) -> Double? {
    guard let value = value as? NSNumber, CFGetTypeID(value) != CFBooleanGetTypeID(),
          value.doubleValue.isFinite else { return nil }
    return value.doubleValue
}

private func point(_ request: [String: Any], _ x: String, _ y: String) throws -> CGPoint {
    guard let x = number(request[x]), let y = number(request[y]) else {
        throw DesktopError("请输入有效的桌面坐标。")
    }
    let point = CGPoint(x: x, y: y)
    guard displayList().contains(where: { $0.bounds.contains(point) }) else {
        throw DesktopError("坐标超出当前屏幕。请重新截图后再操作。")
    }
    return point
}

private func desktopWindows() throws -> [DesktopWindow] {
    try requireDesktopSession()
    guard let values = CGWindowListCopyWindowInfo([.optionOnScreenOnly, .excludeDesktopElements], kCGNullWindowID)
        as? [[String: Any]] else { throw DesktopError("当前进程无法访问 macOS 桌面会话。") }
    return Array(values.compactMap { value -> DesktopWindow? in
        guard value[kCGWindowLayer as String] as? Int == 0,
              let id = value[kCGWindowNumber as String] as? UInt32,
              let pid = value[kCGWindowOwnerPID as String] as? Int32, pid > 0,
              let bounds = value[kCGWindowBounds as String] as? NSDictionary,
              let rect = CGRect(dictionaryRepresentation: bounds as CFDictionary),
              rect.width > 1, rect.height > 1 else { return nil }
        let app = value[kCGWindowOwnerName as String] as? String ?? ""
        let title = value[kCGWindowName as String] as? String ?? ""
        return DesktopWindow(id: id, pid: pid, title: title, app: app, bounds: rect)
    }.prefix(windowLimit))
}

@MainActor
private func foregroundWindow(_ windows: [DesktopWindow]) -> DesktopWindow? {
    let pid = NSWorkspace.shared.frontmostApplication?.processIdentifier
    return windows.first { $0.pid == pid }
}

private func selectedWindow(_ value: Any?) throws -> DesktopWindow {
    guard let value = value as? String, let id = UInt32(value),
          let result = try desktopWindows().first(where: { $0.id == id }) else {
        throw DesktopError("找不到该窗口。请重新列出窗口。")
    }
    return result
}

private func attribute(_ element: AXUIElement, _ name: String) -> CFTypeRef? {
    var value: CFTypeRef?
    return AXUIElementCopyAttributeValue(element, name as CFString, &value) == .success ? value : nil
}

private func elementAttribute(_ element: AXUIElement, _ name: String) -> AXUIElement? {
    guard let value = attribute(element, name), CFGetTypeID(value) == AXUIElementGetTypeID() else { return nil }
    return (value as! AXUIElement)
}

private func axRect(_ element: AXUIElement) -> CGRect? {
    guard let position = attribute(element, kAXPositionAttribute), CFGetTypeID(position) == AXValueGetTypeID(),
          let size = attribute(element, kAXSizeAttribute), CFGetTypeID(size) == AXValueGetTypeID() else { return nil }
    var point = CGPoint.zero
    var bounds = CGSize.zero
    guard AXValueGetValue(position as! AXValue, .cgPoint, &point),
          AXValueGetValue(size as! AXValue, .cgSize, &bounds),
          point.x.isFinite, point.y.isFinite, bounds.width.isFinite, bounds.height.isFinite else { return nil }
    return CGRect(origin: point, size: bounds)
}

private func matchWindow(_ window: DesktopWindow, in app: AXUIElement) throws -> AXUIElement {
    let values = attribute(app, kAXWindowsAttribute) as? [AXUIElement] ?? []
    let matches = values.filter { element in
        guard let rect = axRect(element),
              abs(rect.minX - window.bounds.minX) <= 2, abs(rect.minY - window.bounds.minY) <= 2,
              abs(rect.width - window.bounds.width) <= 2, abs(rect.height - window.bounds.height) <= 2 else { return false }
        let title = attribute(element, kAXTitleAttribute) as? String ?? ""
        return window.title.isEmpty || title.isEmpty || window.title == title
    }
    guard matches.count == 1, let result = matches.first else {
        throw DesktopError("无法从应用的辅助功能接口确认该窗口。请使用截图定位可见窗口。")
    }
    return result
}

private func requireAccessibility() throws {
    try requireDesktopSession()
    guard AXIsProcessTrusted() else {
        throw DesktopError("请在 macOS「隐私与安全性 > 辅助功能」中允许 mokrew。")
    }
}

private func eventSource() throws -> CGEventSource {
    try requireAccessibility()
    guard CGPreflightPostEventAccess(), !displayList().isEmpty,
          let source = CGEventSource(stateID: .hidSystemState) else {
        throw DesktopError("macOS 未允许当前进程操作桌面。请检查辅助功能权限和登录会话。")
    }
    return source
}

@MainActor
private func focusWindow(_ window: DesktopWindow) throws {
    try requireAccessibility()
    let app = AXUIElementCreateApplication(window.pid)
    AXUIElementSetMessagingTimeout(app, 0.5)
    let selected = try matchWindow(window, in: app)
    let raised = AXUIElementPerformAction(selected, kAXRaiseAction as CFString)
    let front = AXUIElementSetAttributeValue(app, kAXFrontmostAttribute as CFString, kCFBooleanTrue)
    if front != .success {
        _ = NSRunningApplication(processIdentifier: window.pid)?.activate(options: [])
    }
    _ = AXUIElementSetAttributeValue(selected, kAXMainAttribute as CFString, kCFBooleanTrue)
    for _ in 0..<8 {
        if NSWorkspace.shared.frontmostApplication?.processIdentifier == window.pid,
           let focused = elementAttribute(app, kAXFocusedWindowAttribute), CFEqual(focused, selected) { return }
        RunLoop.current.run(until: Date().addingTimeInterval(0.025))
    }
    guard raised == .success,
          NSWorkspace.shared.frontmostApplication?.processIdentifier == window.pid,
          elementAttribute(app, kAXFocusedWindowAttribute) == nil else {
        throw DesktopError("macOS 未能把选定窗口切换到前台。")
    }
}

private struct AccessibilitySnapshot {
    var remaining = accessibilityNodeLimit
    var truncated = false
    var visited = Set<AXUIElement>()
    let deadline = ProcessInfo.processInfo.systemUptime + 2.0

    mutating func visit(_ element: AXUIElement, depth: Int = 0) -> [String: Any]? {
        guard depth <= accessibilityDepthLimit, remaining > 0, ProcessInfo.processInfo.systemUptime < deadline else {
            truncated = true
            return nil
        }
        guard visited.insert(element).inserted else { return nil }
        remaining -= 1
        let role = attribute(element, kAXRoleAttribute) as? String ?? ""
        let subrole = attribute(element, kAXSubroleAttribute) as? String ?? ""
        let secure = role == "AXSecureTextField" || subrole == "AXSecureTextField"
        var result: [String: Any] = ["role": role]
        for (key, name) in [("title", kAXTitleAttribute), ("description", kAXDescriptionAttribute)] {
            if let value = attribute(element, name) as? String, !value.isEmpty {
                result[key] = String(value.prefix(240))
            }
        }
        if let bounds = axRect(element) { result["bounds"] = rectangle(bounds) }
        if let enabled = attribute(element, kAXEnabledAttribute) as? Bool { result["enabled"] = enabled }
        if secure { result["protected"] = true; return result }
        let rawValue = attribute(element, kAXValueAttribute)
        if let value = rawValue as? String, !value.isEmpty {
            result["value"] = String(value.prefix(360))
        } else if let value = number(rawValue) { result["value"] = value }

        var count = 0
        guard AXUIElementGetAttributeValueCount(element, kAXChildrenAttribute as CFString, &count) == .success,
              count > 0 else { return result }
        guard depth < accessibilityDepthLimit, remaining > 0 else { truncated = true; return result }
        let maximum = min(count, accessibilityChildLimit, remaining)
        if maximum < count { truncated = true }
        var raw: CFArray?
        guard AXUIElementCopyAttributeValues(element, kAXChildrenAttribute as CFString, 0, maximum, &raw) == .success,
              let children = raw as? [AXUIElement] else { return result }
        let visible = children.compactMap { visit($0, depth: depth + 1) }
        if !visible.isEmpty { result["children"] = visible }
        return result
    }
}

@MainActor
private func inspectWindow(_ requested: Any?) throws -> [String: Any] {
    try requireAccessibility()
    let app: AXUIElement
    let element: AXUIElement
    if let requested {
        let window = try selectedWindow(requested)
        app = AXUIElementCreateApplication(window.pid)
        AXUIElementSetMessagingTimeout(app, 0.5)
        element = try matchWindow(window, in: app)
    } else {
        guard let front = NSWorkspace.shared.frontmostApplication else { throw DesktopError("当前没有前台应用。") }
        app = AXUIElementCreateApplication(front.processIdentifier)
        AXUIElementSetMessagingTimeout(app, 0.5)
        guard let window = elementAttribute(app, kAXFocusedWindowAttribute) ?? elementAttribute(app, kAXMainWindowAttribute) else {
            throw DesktopError("前台应用没有公开可读取的辅助功能窗口。")
        }
        element = window
    }
    var snapshot = AccessibilitySnapshot()
    guard let tree = snapshot.visit(element), tree["role"] as? String != "" else {
        throw DesktopError("该窗口没有公开可读取的辅助功能结构。")
    }
    return ["tree": tree, "truncated": snapshot.truncated]
}

private func outputSize(_ width: Int, _ height: Int, maximum: (Int, Int)) -> (Int, Int) {
    let scale = min(1, Double(maximum.0) / Double(max(1, width)), Double(maximum.1) / Double(max(1, height)))
    return (max(1, Int(Double(width) * scale)), max(1, Int(Double(height) * scale)))
}

private func resized(_ image: CGImage, maximum: (Int, Int)) throws -> CGImage {
    let (width, height) = outputSize(image.width, image.height, maximum: maximum)
    if width == image.width && height == image.height { return image }
    guard let context = CGContext(data: nil, width: width, height: height,
                                  bitsPerComponent: 8, bytesPerRow: 0,
                                  space: CGColorSpace(name: CGColorSpace.sRGB)!,
                                  bitmapInfo: CGImageAlphaInfo.noneSkipLast.rawValue) else {
        throw DesktopError("无法调整截图尺寸。")
    }
    context.interpolationQuality = .high
    context.draw(image, in: CGRect(x: 0, y: 0, width: width, height: height))
    guard let result = context.makeImage() else { throw DesktopError("无法生成缩放后的截图。") }
    return result
}

private func screenshot(_ display: Display, maximum: (Int, Int)) async throws -> CGImage {
    if #available(macOS 14, *) {
        let content = try await SCShareableContent.excludingDesktopWindows(false, onScreenWindowsOnly: true)
        guard let source = content.displays.first(where: { $0.displayID == display.id }) else {
            throw DesktopError("当前显示器不可截图。")
        }
        let configuration = SCStreamConfiguration()
        let (width, height) = outputSize(CGDisplayPixelsWide(display.id), CGDisplayPixelsHigh(display.id), maximum: maximum)
        configuration.width = width
        configuration.height = height
        configuration.showsCursor = true
        let filter = SCContentFilter(display: source, excludingWindows: [])
        return try await SCScreenshotManager.captureImage(contentFilter: filter, configuration: configuration)
    }
    // Earlier systems offer the same preflight permission and Quartz region coordinates.
    let working = FileManager.default.temporaryDirectory.appendingPathComponent(UUID().uuidString, isDirectory: true)
    try FileManager.default.createDirectory(at: working, withIntermediateDirectories: false, attributes: [.posixPermissions: 0o700])
    defer { try? FileManager.default.removeItem(at: working) }
    let temporary = working.appendingPathComponent("screen.png")
    let rect = display.bounds
    let region = [rect.minX, rect.minY, rect.width, rect.height].map { String(Int($0)) }.joined(separator: ",")
    let process = Process()
    process.executableURL = URL(fileURLWithPath: "/usr/sbin/screencapture")
    process.arguments = ["-x", "-R", region, "-t", "png", temporary.path]
    process.standardOutput = FileHandle.nullDevice
    process.standardError = FileHandle.nullDevice
    try process.run()
    process.waitUntilExit()
    let options = [kCGImageSourceCreateThumbnailFromImageAlways: true, kCGImageSourceThumbnailMaxPixelSize: max(maximum.0, maximum.1)] as CFDictionary
    guard process.terminationStatus == 0, let input = CGImageSourceCreateWithURL(temporary as CFURL, nil),
          let image = CGImageSourceCreateThumbnailAtIndex(input, 0, options) else {
        throw DesktopError("macOS 截图失败。请检查当前桌面和屏幕录制权限。")
    }
    return try resized(image, maximum: maximum)
}

@available(macOS 14, *)
private func screenshot(_ window: DesktopWindow, maximum: (Int, Int)) async throws -> (CGImage, CGRect) {
    let content = try await SCShareableContent.excludingDesktopWindows(true, onScreenWindowsOnly: true)
    guard let source = content.windows.first(where: { $0.windowID == window.id && $0.owningApplication?.processID == window.pid }) else {
        throw DesktopError("该窗口已最小化、离开当前桌面或无法截图。")
    }
    let filter = SCContentFilter(desktopIndependentWindow: source)
    let size = filter.contentRect.size
    let scale = CGFloat(filter.pointPixelScale)
    guard size.width > 0, size.height > 0, scale > 0 else {
        throw DesktopError("macOS 未提供所选窗口的截图尺寸。")
    }
    let (width, height) = outputSize(Int((size.width * scale).rounded()), Int((size.height * scale).rounded()), maximum: maximum)
    let configuration = SCStreamConfiguration()
    configuration.width = width
    configuration.height = height
    configuration.showsCursor = false
    configuration.ignoreShadowsSingleWindow = true
    let image = try await SCScreenshotManager.captureImage(contentFilter: filter, configuration: configuration)
    return (image, CGRect(origin: .zero, size: size))
}

@MainActor
private func capture(_ request: [String: Any]) async throws -> [String: Any] {
    try requireDesktopSession()
    guard CGPreflightScreenCaptureAccess() else {
        throw DesktopError("请在 macOS「隐私与安全性 > 屏幕与系统录音」中允许 mokrew。")
    }
    guard let destination = request["path"] as? String, destination.hasPrefix("/") else {
        throw DesktopError("缺少运行端提供的截图位置。")
    }
    let width = request["maxWidth"] == nil ? Double(screenshotSide) : number(request["maxWidth"])
    let height = request["maxHeight"] == nil ? Double(screenshotSide) : number(request["maxHeight"])
    guard let width, let height, width >= 16, height >= 16,
          width <= Double(screenshotSide), height <= Double(screenshotSide) else {
        throw DesktopError("截图尺寸必须在 16 到 1920 像素之间。")
    }
    let maximum = (Int(width), Int(height))
    let activeBefore = foregroundWindow(try desktopWindows())?.id
    let image: CGImage
    let bounds: CGRect
    let window: DesktopWindow?
    if let requested = request["windowId"] {
        guard request["display"] == nil else { throw DesktopError("只能选择一个显示器或一个窗口截图。") }
        guard #available(macOS 14, *) else { throw DesktopError("单窗口截图需要 macOS 14 或更新版本。") }
        let target = try selectedWindow(requested)
        (image, bounds) = try await screenshot(target, maximum: maximum)
        window = target
    } else {
        let displays = displayList()
        let display: Display?
        if let requested = request["display"] {
            let requestedID = (requested as? String).flatMap(UInt32.init)
            display = displays.first { $0.id == requestedID }
        } else {
            display = displays.first { $0.id == CGMainDisplayID() } ?? displays.first
        }
        guard let display else { throw DesktopError("找不到所选显示器。请刷新显示器列表。") }
        image = try await screenshot(display, maximum: maximum)
        bounds = display.bounds
        window = nil
    }
    try requireDesktopSession()
    let activeAfter = foregroundWindow(try desktopWindows())?.id
    guard window != nil || activeBefore == activeAfter else {
        throw DesktopError("截图时前台窗口已改变，请重新截图。")
    }
    guard let png = CGImageDestinationCreateWithURL(URL(fileURLWithPath: destination) as CFURL,
                                                    UTType.png.identifier as CFString, 1, nil) else {
        throw DesktopError("无法创建截图文件。")
    }
    CGImageDestinationAddImage(png, image, nil)
    guard CGImageDestinationFinalize(png) else { throw DesktopError("无法写入截图文件。") }
    var result = rectangle(bounds)
    result["pixelWidth"] = image.width
    result["pixelHeight"] = image.height
    result["activeWindow"] = activeAfter.map(String.init) as Any? ?? NSNull()
    if let window {
        result["coordinateSpace"] = "window"
        result["windowId"] = String(window.id)
    }
    return result
}

private func mouse(_ source: CGEventSource, _ type: CGEventType, _ point: CGPoint,
                   _ button: CGMouseButton) throws -> CGEvent {
    guard let event = CGEvent(mouseEventSource: source, mouseType: type, mouseCursorPosition: point, mouseButton: button) else {
        throw DesktopError("无法创建鼠标事件。")
    }
    return event
}

private func click(_ request: [String: Any], source: CGEventSource) throws {
    let location = try point(request, "x", "y")
    let button: CGMouseButton
    let down: CGEventType
    let up: CGEventType
    switch request["button"] as? String ?? "left" {
    case "left": (button, down, up) = (.left, .leftMouseDown, .leftMouseUp)
    case "right": (button, down, up) = (.right, .rightMouseDown, .rightMouseUp)
    case "middle": (button, down, up) = (.center, .otherMouseDown, .otherMouseUp)
    default: throw DesktopError("鼠标按键必须是 left、right 或 middle。")
    }
    let count = request["count"] == nil ? 1 : number(request["count"])
    guard let count, count == 1 || count == 2 else { throw DesktopError("单击次数必须是 1 或 2。") }
    let move = try mouse(source, .mouseMoved, location, button)
    let pairs = try (1...Int(count)).map { index -> (CGEvent, CGEvent) in
        let press = try mouse(source, down, location, button)
        let release = try mouse(source, up, location, button)
        for event in [press, release] { event.setIntegerValueField(.mouseEventClickState, value: Int64(index)) }
        return (press, release)
    }
    move.post(tap: .cghidEventTap)
    for (press, release) in pairs {
        press.post(tap: .cghidEventTap)
        Thread.sleep(forTimeInterval: 0.02)
        release.post(tap: .cghidEventTap)
        if pairs.count == 2 { Thread.sleep(forTimeInterval: 0.045) }
    }
}

private func drag(_ request: [String: Any], source: CGEventSource) throws {
    let start = try point(request, "x", "y")
    let finish = try point(request, "toX", "toY")
    let move = try mouse(source, .mouseMoved, start, .left)
    let down = try mouse(source, .leftMouseDown, start, .left)
    let up = try mouse(source, .leftMouseUp, finish, .left)
    let steps = try (1...10).map { index in
        let offset = CGFloat(index) / 10
        let position = CGPoint(x: start.x + (finish.x - start.x) * offset, y: start.y + (finish.y - start.y) * offset)
        return try mouse(source, .leftMouseDragged, position, .left)
    }
    move.post(tap: .cghidEventTap)
    down.post(tap: .cghidEventTap)
    defer { up.post(tap: .cghidEventTap) }
    for event in steps {
        Thread.sleep(forTimeInterval: 0.012)
        event.post(tap: .cghidEventTap)
    }
}

private func scroll(_ request: [String: Any], source: CGEventSource) throws {
    let location = try point(request, "x", "y")
    let dx = request["deltaX"] == nil ? 0 : number(request["deltaX"])
    let dy = request["deltaY"] == nil ? 0 : number(request["deltaY"])
    guard let dx, let dy, abs(dx) <= 120, abs(dy) <= 120,
          dx.rounded() == dx, dy.rounded() == dy, dx != 0 || dy != 0 else {
        throw DesktopError("滚动步数必须为整数，两个方向不能同时为零。")
    }
    let move = try mouse(source, .mouseMoved, location, .left)
    guard let event = CGEvent(scrollWheelEvent2Source: source, units: .line, wheelCount: 2,
                              wheel1: -3 * Int32(dy), wheel2: -3 * Int32(dx), wheel3: 0) else {
        throw DesktopError("无法创建滚动事件。")
    }
    event.location = location
    move.post(tap: .cghidEventTap)
    event.post(tap: .cghidEventTap)
}

private let modifiers: [String: CGEventFlags] = [
    "control": .maskControl, "alt": .maskAlternate, "shift": .maskShift, "meta": .maskCommand,
]

private let keyCodes: [String: Int] = [
    "a": kVK_ANSI_A, "b": kVK_ANSI_B, "c": kVK_ANSI_C, "d": kVK_ANSI_D, "e": kVK_ANSI_E,
    "f": kVK_ANSI_F, "g": kVK_ANSI_G, "h": kVK_ANSI_H, "i": kVK_ANSI_I, "j": kVK_ANSI_J,
    "k": kVK_ANSI_K, "l": kVK_ANSI_L, "m": kVK_ANSI_M, "n": kVK_ANSI_N, "o": kVK_ANSI_O,
    "p": kVK_ANSI_P, "q": kVK_ANSI_Q, "r": kVK_ANSI_R, "s": kVK_ANSI_S, "t": kVK_ANSI_T,
    "u": kVK_ANSI_U, "v": kVK_ANSI_V, "w": kVK_ANSI_W, "x": kVK_ANSI_X, "y": kVK_ANSI_Y, "z": kVK_ANSI_Z,
    "0": kVK_ANSI_0, "1": kVK_ANSI_1, "2": kVK_ANSI_2, "3": kVK_ANSI_3, "4": kVK_ANSI_4,
    "5": kVK_ANSI_5, "6": kVK_ANSI_6, "7": kVK_ANSI_7, "8": kVK_ANSI_8, "9": kVK_ANSI_9,
    "enter": kVK_Return, "escape": kVK_Escape, "tab": kVK_Tab, "space": kVK_Space,
    "up": kVK_UpArrow, "down": kVK_DownArrow, "left": kVK_LeftArrow, "right": kVK_RightArrow,
    "backspace": kVK_Delete, "delete": kVK_ForwardDelete, "home": kVK_Home, "end": kVK_End,
    "pageup": kVK_PageUp, "pagedown": kVK_PageDown, "f1": kVK_F1, "f2": kVK_F2, "f3": kVK_F3,
    "f4": kVK_F4, "f5": kVK_F5, "f6": kVK_F6, "f7": kVK_F7, "f8": kVK_F8, "f9": kVK_F9,
    "f10": kVK_F10, "f11": kVK_F11, "f12": kVK_F12, "control": kVK_Control, "alt": kVK_Option,
    "shift": kVK_Shift, "meta": kVK_Command, "-": kVK_ANSI_Minus, "=": kVK_ANSI_Equal,
    ",": kVK_ANSI_Comma, ".": kVK_ANSI_Period, "/": kVK_ANSI_Slash, ";": kVK_ANSI_Semicolon,
    "'": kVK_ANSI_Quote, "[": kVK_ANSI_LeftBracket, "]": kVK_ANSI_RightBracket,
    "\\": kVK_ANSI_Backslash, "`": kVK_ANSI_Grave,
]

private func keyboard(_ source: CGEventSource, _ code: Int, _ pressed: Bool) throws -> CGEvent {
    guard let event = CGEvent(keyboardEventSource: source, virtualKey: CGKeyCode(code), keyDown: pressed) else {
        throw DesktopError("无法创建键盘事件。")
    }
    return event
}

private func press(_ request: [String: Any], source: CGEventSource) throws {
    guard let supplied = request["keys"] as? [String], !supplied.isEmpty, supplied.count <= 5 else {
        throw DesktopError("请提供 1 到 5 个构成快捷键的按键。")
    }
    let keys = supplied.map { $0.lowercased() }
    guard Set(keys).count == keys.count, keys.filter({ modifiers[$0] == nil }).count <= 1 else {
        throw DesktopError("快捷键最多包含一个普通按键。")
    }
    let ordered = keys.filter { modifiers[$0] != nil } + keys.filter { modifiers[$0] == nil }
    var flags: CGEventFlags = []
    var downs: [CGEvent] = []
    var ups: [(String, CGEvent)] = []
    for key in ordered {
        guard let code = keyCodes[key] else { throw DesktopError("macOS 不支持此按键：\(key)") }
        if let flag = modifiers[key] { flags.insert(flag) }
        let down = try keyboard(source, code, true)
        down.flags = flags
        downs.append(down)
        ups.append((key, try keyboard(source, code, false)))
    }
    for event in downs {
        event.post(tap: .cghidEventTap)
        Thread.sleep(forTimeInterval: 0.02)
    }
    for (key, event) in ups.reversed() {
        if let flag = modifiers[key] { flags.remove(flag) }
        event.flags = flags
        event.post(tap: .cghidEventTap)
        Thread.sleep(forTimeInterval: 0.02)
    }
}

private func typeText(_ request: [String: Any], source: CGEventSource) throws {
    guard let text = request["text"] as? String, !text.isEmpty, text.utf8.count <= 8192 else {
        throw DesktopError("请输入不超过 8192 字节的文本。")
    }
    var chunks: [[UInt16]] = []
    var current: [UInt16] = []
    for scalar in text.unicodeScalars {
        let units = Array(String(scalar).utf16)
        if current.count + units.count > 16 { chunks.append(current); current.removeAll(keepingCapacity: true) }
        current.append(contentsOf: units)
    }
    if !current.isEmpty { chunks.append(current) }
    let keyEvents = try chunks.map { units -> (CGEvent, CGEvent) in
        let down = try keyboard(source, kVK_ANSI_A, true)
        let up = try keyboard(source, kVK_ANSI_A, false)
        units.withUnsafeBufferPointer {
            down.keyboardSetUnicodeString(stringLength: $0.count, unicodeString: $0.baseAddress)
            up.keyboardSetUnicodeString(stringLength: $0.count, unicodeString: $0.baseAddress)
        }
        down.flags = []
        up.flags = []
        return (down, up)
    }
    keyEvents.forEach { down, up in
        down.post(tap: .cghidEventTap)
        Thread.sleep(forTimeInterval: 0.005)
        up.post(tap: .cghidEventTap)
        Thread.sleep(forTimeInterval: 0.005)
    }
}

@MainActor
private func status() -> [String: Any] {
    let displays = displayList()
    let graphical = !displays.isEmpty && (try? desktopWindows()) != nil
    let accessibility = graphical && AXIsProcessTrusted()
    let capture = graphical && CGPreflightScreenCaptureAccess()
    let input = accessibility && CGPreflightPostEventAccess()
    let windowCapture: Bool
    if #available(macOS 14, *) { windowCapture = capture }
    else { windowCapture = false }
    var result: [String: Any] = ["platform": "darwin", "capture": capture, "input": input,
                                 "windowList": graphical, "accessibility": accessibility,
                                 "windowCapture": windowCapture, "displays": displays.map(\.object)]
    if !graphical { result["detail"] = "请在已登录的 macOS 图形桌面启动 mokrew 运行端。" }
    else if !capture || !input {
        result["detail"] = "在 macOS「隐私与安全性」中打开屏幕录制与辅助功能权限后重试。"
    }
    return result
}

@MainActor
private func inputSource(_ request: [String: Any]) throws -> CGEventSource {
    let source = try eventSource()
    if let expected = request["expectedWindow"] {
        guard let expected = expected as? String,
              let active = foregroundWindow(try desktopWindows()), String(active.id) == expected else {
            throw DesktopError("前台窗口已经变化。请重新截图或选择窗口后再操作。")
        }
        if request["windowScoped"] as? Bool == true {
            try verifyOwner(active, request)
            switch request["action"] as? String {
            case "click", "scroll": try verifyHit(try point(request, "x", "y"), in: active)
            case "drag":
                try verifyHit(try point(request, "x", "y"), in: active)
                try verifyHit(try point(request, "toX", "toY"), in: active)
            default: break
            }
        }
    }
    return source
}

private func verifyOwner(_ window: DesktopWindow, _ request: [String: Any]) throws {
    if request["windowScoped"] as? Bool == true && request["expectedOwner"] as? String != String(window.pid) {
        throw DesktopError("窗口的所属进程已变化，请重新列出窗口。")
    }
}

private func verifyHit(_ point: CGPoint, in window: DesktopWindow) throws {
    guard window.bounds.contains(point),
          let visible = CGWindowListCopyWindowInfo([.optionOnScreenOnly, .excludeDesktopElements], kCGNullWindowID)
            as? [[String: Any]] else {
        throw DesktopError("坐标需位于已授权窗口内。请重新截图。")
    }
    let first = visible.first { entry in
        guard (entry[kCGWindowAlpha as String] as? Double ?? 1) > 0,
              let bounds = entry[kCGWindowBounds as String] as? NSDictionary,
              let rect = CGRect(dictionaryRepresentation: bounds as CFDictionary) else { return false }
        return rect.contains(point)
    }
    guard first?[kCGWindowNumber as String] as? UInt32 == window.id else {
        throw DesktopError("该位置被其他窗口遮挡，或位于已授权窗口外。")
    }
}

@MainActor
private func run(_ request: [String: Any]) async throws -> [String: Any] {
    switch request["action"] as? String {
    case "status": return status()
    case "request":
        // This operation is available only from an explicit Settings action in mokrew.
        guard desktopSessionAvailable(), !displayList().isEmpty else { return status() }
        switch request["permission"] as? String {
        case "capture":
            if !CGPreflightScreenCaptureAccess() { _ = CGRequestScreenCaptureAccess() }
        case "input":
            if !AXIsProcessTrusted() {
                let settings = [kAXTrustedCheckOptionPrompt.takeUnretainedValue() as String: true] as CFDictionary
                _ = AXIsProcessTrustedWithOptions(settings)
            } else if !CGPreflightPostEventAccess() { _ = CGRequestPostEventAccess() }
        default: throw DesktopError("请选择需要设置的 macOS 权限。")
        }
        return status()
    case "windows":
        let windows = try desktopWindows()
        let active = foregroundWindow(windows)?.id
        return ["windows": windows.map { window -> [String: Any] in
            var result = rectangle(window.bounds)
            result["id"] = String(window.id)
            result["title"] = window.title
            result["app"] = window.app
            result["owner"] = String(window.pid)
            result["active"] = window.id == active
            return result
        }]
    case "screen": return try await capture(request)
    case "inspect": return try inspectWindow(request["id"])
    case "focus":
        let window = try selectedWindow(request["id"])
        try verifyOwner(window, request)
        try focusWindow(window)
    case "click": try click(request, source: inputSource(request))
    case "drag": try drag(request, source: inputSource(request))
    case "scroll": try scroll(request, source: inputSource(request))
    case "press": try press(request, source: inputSource(request))
    case "type": try typeText(request, source: inputSource(request))
    default: throw DesktopError("不支持的 macOS 桌面操作。")
    }
    return ["ok": true]
}

@main
private struct ComputerMacOS {
    static func main() async {
        do {
            let arguments = CommandLine.arguments
            guard arguments.count == 2, arguments[1].utf8.count <= 32_768,
                  let request = try JSONSerialization.jsonObject(with: Data(arguments[1].utf8)) as? [String: Any] else {
                throw DesktopError("桌面助手需要一个 JSON 请求。")
            }
            try writeResponse(await run(request))
        } catch {
            try? writeResponse(["error": error.localizedDescription])
            exit(1)
        }
    }

    private static func writeResponse(_ value: [String: Any]) throws {
        var body = try JSONSerialization.data(withJSONObject: value, options: [.sortedKeys])
        body.append(0x0a)
        try FileHandle.standardOutput.write(contentsOf: body)
    }
}
