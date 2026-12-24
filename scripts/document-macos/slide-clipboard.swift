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
import Foundation

// Clipboard data never leaves the native process. An unrelated change takes
// precedence over restoring our snapshot. The driver refuses incomplete reads.
@main
struct SlideClipboard {
    static func main() {
        let target = testDesktop()
        guard !target.isTerminated else { exit(1) }
        let board = NSPasteboard.general
        let prior = board.changeCount
        var snapshots = [NSPasteboardItem]()
        for old in board.pasteboardItems ?? [] {
            guard !old.types.isEmpty else { exit(2) }
            let item = NSPasteboardItem()
            for type in old.types {
                guard let data = old.data(forType: type), item.setData(data, forType: type) else { exit(2) }
            }
            snapshots.append(item)
        }
        guard board.changeCount == prior else { exit(3) }
        print("ready")
        fflush(stdout)
        var owned: Int?
        while let line = readLine() {
            if line == "prepare" {
                guard board.changeCount == prior else { exit(3) }
                print("unchanged")
                fflush(stdout)
            } else if line == "published" || line == "published-text" {
                // Chromium can acknowledge writeText before the macOS pasteboard has
                // published its change. Never treat the previous count as our write.
                let deadline = ProcessInfo.processInfo.systemUptime + 0.5
                while board.changeCount == prior && ProcessInfo.processInfo.systemUptime < deadline {
                    Thread.sleep(forTimeInterval: 0.005)
                }
                let current = board.changeCount
                guard current != prior,
                      line != "published-text" || board.string(forType: .string) == "甲乙ok",
                      board.changeCount == current else { exit(5) }
                owned = current
                print("owned")
                fflush(stdout)
            } else if line == "stop" { break }
        }
        if let owned = owned, owned != prior && owned == board.changeCount {
            board.clearContents()
            if !snapshots.isEmpty && !board.writeObjects(snapshots) { exit(4) }
            print("restored")
        } else {
            print("untouched")
        }

    }
}
