import AppKit
import Foundation
import Vision

guard CommandLine.arguments.count > 1 else {
    fputs("Usage: scan_image_privacy.swift <image-directory>\n", stderr)
    exit(2)
}

let directory = URL(fileURLWithPath: CommandLine.arguments[1])
let files = (try FileManager.default.contentsOfDirectory(
    at: directory,
    includingPropertiesForKeys: nil
)).filter { ["webp", "png", "jpg", "jpeg"].contains($0.pathExtension.lowercased()) }

let sensitivePatterns = [
    try NSRegularExpression(pattern: #"[\w.+-]+@[\w.-]+\.[A-Za-z]{2,}"#, options: [.caseInsensitive]),
    try NSRegularExpression(pattern: #"\+\d[\d\s().-]{7,}\d"#),
    try NSRegularExpression(pattern: #"\b(?:SN|S/N|serial)\s*[:：]?\s*[A-Z0-9-]{5,}"#, options: [.caseInsensitive]),
]

var findings: [[String: Any]] = []
for (index, file) in files.enumerated() {
    autoreleasepool {
        guard let image = NSImage(contentsOf: file),
              let cgImage = image.cgImage(forProposedRect: nil, context: nil, hints: nil) else { return }
        let request = VNRecognizeTextRequest()
        request.recognitionLevel = .accurate
        request.usesLanguageCorrection = false
        request.recognitionLanguages = ["zh-Hans", "en-US"]
        do {
            try VNImageRequestHandler(cgImage: cgImage).perform([request])
            let lines = (request.results ?? []).compactMap { $0.topCandidates(1).first?.string }
            let matched = lines.filter { line in
                let range = NSRange(line.startIndex..<line.endIndex, in: line)
                return sensitivePatterns.contains { $0.firstMatch(in: line, range: range) != nil }
            }
            if !matched.isEmpty {
                findings.append(["file": file.lastPathComponent, "matches": matched])
            }
        } catch {
            findings.append(["file": file.lastPathComponent, "error": error.localizedDescription])
        }
    }
    if (index + 1) % 25 == 0 { fputs("Scanned \(index + 1)/\(files.count)\n", stderr) }
}

let output: [String: Any] = ["scanned": files.count, "findings": findings]
let data = try JSONSerialization.data(withJSONObject: output, options: [.prettyPrinted, .sortedKeys])
print(String(data: data, encoding: .utf8)!)
