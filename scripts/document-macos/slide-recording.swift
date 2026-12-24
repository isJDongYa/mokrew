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

@main
enum PresentationRecording {
    static func main() {
        guard CommandLine.arguments.count == 3 else { exit(2) }
        let app = AXUIElementCreateApplication(testDesktop().processIdentifier)
        if CommandLine.arguments[2] == "focus" { exit(0) }

        let mode = CommandLine.arguments[2]
        guard ["record-show","record-screen","cancel-show","cancel-screen"].contains(mode) else {exit(4)}
        let screen = mode.hasSuffix("-screen")
        let prompt = screen ? "选择要分享的屏幕" : "允许录制此窗口中的放映区域？"
        let label = mode.hasPrefix("cancel-") ? "取消" : screen ? "Mokrew QA display (1600 × 1000)" : "允许录制放映"
        let stop = Date(timeIntervalSinceNow: 9)
        while Date() < stop {
            for window in attribute(app,kAXWindowsAttribute) as? [AXUIElement] ?? [] {
                let elements = visit(window)
                guard elements.contains(where: { title($0) == prompt }) else {continue}
                let matches = elements.filter { role($0) == kAXButtonRole && title($0)==label }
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
    }
}
