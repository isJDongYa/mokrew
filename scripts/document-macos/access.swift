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

func attribute(_ node: AXUIElement, _ name: String) -> CFTypeRef? {
    var value: CFTypeRef?
    return AXUIElementCopyAttributeValue(node, name as CFString, &value) == .success ? value : nil
}

func role(_ node: AXUIElement) -> String {
    attribute(node, kAXRoleAttribute) as? String ?? ""
}

func title(_ node: AXUIElement) -> String {
    for name in [kAXTitleAttribute, kAXDescriptionAttribute, kAXValueAttribute, kAXHelpAttribute] {
        if let value = attribute(node, name) as? String, !value.isEmpty { return value }
    }
    return ""
}

func visit(_ node: AXUIElement, _ depth: Int = 0) -> [AXUIElement] {
    guard depth < 14, role(node) != "AXWebArea" else { return [] }
    let children = attribute(node, kAXChildrenAttribute) as? [AXUIElement] ?? []
    return [node] + children.flatMap { visit($0, depth + 1) }
}

func testDesktop() -> NSRunningApplication {
    guard CommandLine.arguments.count >= 2, let pid = Int32(CommandLine.arguments[1]), pid > 0,
          let process = NSRunningApplication(processIdentifier: pid), AXIsProcessTrusted() else {
        FileHandle.standardError.write(Data("The native document test needs a live desktop and Accessibility access.\n".utf8))
        exit(1)
    }
    process.activate()
    return process
}
