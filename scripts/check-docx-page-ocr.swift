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
import Vision
import Foundation
for name in CommandLine.arguments.dropFirst(){
    let request = VNRecognizeTextRequest()
    request.recognitionLanguages = ["zh-Hans","en-US"]
    request.recognitionLevel = .accurate
    request.usesLanguageCorrection = false
    try VNImageRequestHandler(url: URL(fileURLWithPath: name),options:[:]).perform([request])
    let lines = (request.results ?? []).compactMap{ obs -> [String:Any]? in
        guard let best = obs.topCandidates(1).first else{return nil}
        return ["text":best.string,"score":best.confidence]
    }
    print(String(decoding:try JSONSerialization.data(withJSONObject: lines),as:UTF8.self))
}
