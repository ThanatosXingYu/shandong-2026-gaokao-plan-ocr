import Foundation
import Vision
import AppKit

if CommandLine.arguments.count < 2 {
    fputs("usage: vision_ocr_safe.swift IMAGE [fast]\n", stderr)
    exit(2)
}

let path = CommandLine.arguments[1]
let useFast = CommandLine.arguments.dropFirst(2).contains("fast")
let url = URL(fileURLWithPath: path)

guard let image = NSImage(contentsOf: url),
      let tiff = image.tiffRepresentation,
      let rep = NSBitmapImageRep(data: tiff),
      let cg = rep.cgImage else {
    fputs("image load failed\n", stderr)
    exit(3)
}

let request = VNRecognizeTextRequest()
request.recognitionLevel = useFast ? .fast : .accurate
request.usesLanguageCorrection = false
request.recognitionLanguages = ["en-US", "zh-Hans"]

let handler = VNImageRequestHandler(cgImage: cg, options: [:])
do {
    try handler.perform([request])
} catch {
    fputs("vision error: \(error)\n", stderr)
    exit(4)
}

let results = request.results ?? []
let w = Double(cg.width)
let h = Double(cg.height)
for obs in results {
    guard let cand = obs.topCandidates(1).first else { continue }
    let b = obs.boundingBox
    let x = b.origin.x * w
    let y = (1.0 - b.origin.y - b.size.height) * h
    let bw = b.size.width * w
    let bh = b.size.height * h
    let s = cand.string.replacingOccurrences(of: "\n", with: " ")
        .replacingOccurrences(of: "\t", with: " ")
    print(String(format: "%.1f\t%.1f\t%.1f\t%.1f\t%@", x, y, bw, bh, s))
}
