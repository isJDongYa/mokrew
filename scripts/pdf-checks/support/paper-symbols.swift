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
import CoreImage
import CoreImage.CIFilterBuiltins
import Foundation
import Vision

func decode(_ path: String, type: VNBarcodeSymbology) throws {
    let request = VNDetectBarcodesRequest()
    request.symbologies = [type]
    try VNImageRequestHandler(url: URL(fileURLWithPath: path)).perform([request])
    guard let codes = request.results, codes.count == 1, let value = codes.first?.payloadStringValue else {
        throw CocoaError(.fileReadCorruptFile)
    }
    print(value)
}

func encode417(_ value: String, rows: Float, columns: Float) throws {
    let generator = CIFilter.pdf417BarcodeGenerator()
    generator.message = Data(value.utf8)
    generator.compactStyle = 0
    generator.correctionLevel = 2
    generator.rows = rows
    generator.dataColumns = columns
    guard let symbol = generator.outputImage else { throw CocoaError(.fileReadCorruptFile) }
    let width = Int(symbol.extent.width)
    let height = Int(symbol.extent.height)
    let color = CGColorSpaceCreateDeviceGray()
    var bytes = [UInt8](repeating: 0, count: width * height)
    CIContext().render(symbol, toBitmap: &bytes, rowBytes: width, bounds: symbol.extent,
                       format: .L8, colorSpace: color)
    let modules = (0..<height).map { row -> String in
        let start = row * width
        return String(decoding: bytes[start..<(start + width)].map { UInt8($0 < 128 ? 49 : 48) }, as: UTF8.self)
    }
    print(String(decoding: try JSONEncoder().encode(modules), as: UTF8.self))
}

let args = CommandLine.arguments
if args.count == 3 && ["qr", "pdf417"].contains(args[1]) {
    try decode(args[2], type: args[1] == "qr" ? .qr : .pdf417)
} else if args.count == 5, args[1] == "encode", let rows = Float(args[3]), let columns = Float(args[4]) {
    try encode417(args[2], rows: rows, columns: columns)
} else {
    exit(2)
}
