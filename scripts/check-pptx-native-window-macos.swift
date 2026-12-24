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

let args = Array(CommandLine.arguments.dropFirst())
guard args.count == 5, let pid = Int32(args[0]), AXIsProcessTrusted() else { exit(2) }
let app = AXUIElementCreateApplication(pid)
guard let window = (get(app, kAXWindowsAttribute) as? [AXUIElement])?.first else { exit(3) }
guard let x = Double(args[1]), let y = Double(args[2]),
      let width = Double(args[3]), let height = Double(args[4]) else { exit(2) }
var position = CGPoint(x: x, y: y)
var size = CGSize(width: width, height: height)
guard let location = AXValueCreate(.cgPoint, &position), let extent = AXValueCreate(.cgSize, &size),
      AXUIElementSetAttributeValue(window, kAXPositionAttribute as CFString, location) == .success,
      AXUIElementSetAttributeValue(window, kAXSizeAttribute as CFString, extent) == .success else { exit(5) }
