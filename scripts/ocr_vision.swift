// ocr_vision.swift — macOS 原生 Vision 框架批量 OCR（支持图片 + PDF 渲染）
// 编译: swiftc -O -parse-as-library -o bin/ocr_vision ocr_vision.swift
// 用法: ocr_vision [--scale 2.5] [--max-pages 3] <文件路径...>
// 输出: JSON 数组 [{file, idx, pages?, text}]
import Foundation
import Vision
import AppKit
import PDFKit

@main
struct OCRTool {
    static func renderPDF(_ url: URL, pageIndex: Int, scale: CGFloat) -> CGImage? {
        guard let doc = PDFDocument(url: url), pageIndex < doc.pageCount,
              let page = doc.page(at: pageIndex) else { return nil }
        let rect = page.bounds(for: .mediaBox)
        let w = Int(rect.width * scale)
        let h = Int(rect.height * scale)
        guard w > 0, h > 0,
              let ctx = CGContext(data: nil, width: w, height: h, bitsPerComponent: 8,
                                  bytesPerRow: 0, space: CGColorSpaceCreateDeviceRGB(),
                                  bitmapInfo: CGImageAlphaInfo.premultipliedFirst.rawValue)
        else { return nil }
        ctx.setFillColor(CGColor(red: 1, green: 1, blue: 1, alpha: 1))
        ctx.fill(CGRect(x: 0, y: 0, width: w, height: h))
        ctx.scaleBy(x: scale, y: scale)
        ctx.translateBy(x: -rect.origin.x, y: -rect.origin.y)
        page.draw(with: .mediaBox, to: ctx)
        return ctx.makeImage()
    }

    static func recognize(_ cg: CGImage, languages: [String]) -> String {
        let req = VNRecognizeTextRequest()
        req.recognitionLevel = .accurate
        req.recognitionLanguages = languages
        req.usesLanguageCorrection = false
        let handler = VNImageRequestHandler(cgImage: cg, options: [:])
        do { try handler.perform([req]) } catch { return "" }
        return (req.results ?? []).compactMap { $0.topCandidates(1).first?.string }
            .joined(separator: "\n")
    }

    static func main() {
        var args = Array(CommandLine.arguments.dropFirst())
        var scale: CGFloat = 2.5
        var maxPages = 3
        var files: [String] = []
        var i = 0
        while i < args.count {
            switch args[i] {
            case "--scale":
                if i + 1 < args.count, let v = Double(args[i + 1]) { scale = CGFloat(v); i += 1 }
            case "--max-pages":
                if i + 1 < args.count, let v = Int(args[i + 1]) { maxPages = v; i += 1 }
            default:
                files.append(args[i])
            }
            i += 1
        }
        guard !files.isEmpty else {
            FileHandle.standardError.write("usage: ocr_vision [--scale 2.5] [--max-pages 3] <file...>\n".data(using: .utf8)!)
            exit(2)
        }

        let langs = ["zh-Hans", "en-US"]
        var out: [[String: Any]] = []
        for (idx, path) in files.enumerated() {
            let url = URL(fileURLWithPath: path)
            var item: [String: Any] = ["file": url.lastPathComponent, "idx": idx]
            let ext = url.pathExtension.lowercased()

            if ext == "pdf" {
                guard let doc = PDFDocument(url: url) else {
                    item["error"] = "pdf_unreadable"
                    out.append(item); continue
                }
                let n = min(doc.pageCount, max(1, maxPages))
                item["pages"] = doc.pageCount
                var chunks: [String] = []
                for p in 0..<n {
                    guard let cg = renderPDF(url, pageIndex: p, scale: scale) else { continue }
                    let t = recognize(cg, languages: langs)
                    if n > 1 { chunks.append("--- page \(p + 1) ---\n\(t)") } else { chunks.append(t) }
                }
                item["text"] = chunks.joined(separator: "\n")
            } else {
                guard let img = NSImage(contentsOf: url),
                      let cg = img.cgImage(forProposedRect: nil, context: nil, hints: nil) else {
                    item["error"] = "image_unreadable"
                    out.append(item); continue
                }
                item["text"] = recognize(cg, languages: langs)
            }
            out.append(item)
        }
        let data = try! JSONSerialization.data(withJSONObject: out, options: [.withoutEscapingSlashes])
        FileHandle.standardOutput.write(data)
    }
}
