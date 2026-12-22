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
