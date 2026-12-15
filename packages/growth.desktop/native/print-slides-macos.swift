import AppKit
import PDFKit

// The only input is the already paginated PDF from the authorized webContents.
// No paths, external URLs or printer settings are accepted from the renderer.
let data = FileHandle.standardInput.readDataToEndOfFile()
guard let pdf = PDFDocument(data: data), pdf.pageCount > 0,
      pdf.pageCount == Int(CommandLine.arguments.last ?? "") else {
    exit(2)
}
let app = NSApplication.shared
app.setActivationPolicy(.accessory)
app.finishLaunching()
let info = NSPrintInfo.shared.copy() as! NSPrintInfo
info.dictionary()[NSPrintInfo.AttributeKey.allPages] = true
info.dictionary()[NSPrintInfo.AttributeKey.firstPage] = 1
info.dictionary()[NSPrintInfo.AttributeKey.lastPage] = pdf.pageCount
guard let operation = pdf.printOperation(for: info, scalingMode: .pageScaleToFit, autoRotate: true) else {
    exit(3)
}
operation.showsPrintPanel = true
operation.showsProgressPanel = true
operation.printPanel.options.insert(.showsPreview)
app.activate(ignoringOtherApps: true)
exit(operation.run() ? 0 : 1)
