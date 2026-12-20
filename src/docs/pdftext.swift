// Dump the text of every PDF page as a JSON array (macOS PDFKit).
// usage: swift pdftext.swift <in.pdf> <out.json>
import Foundation
import PDFKit

let args = CommandLine.arguments
guard args.count == 3, let doc = PDFDocument(url: URL(fileURLWithPath: args[1])) else {
    print("usage: swift pdftext.swift <in.pdf> <out.json>"); exit(1)
}
var pages: [String] = []
for i in 0..<doc.pageCount { pages.append(doc.page(at: i)?.string ?? "") }
let data = try JSONSerialization.data(withJSONObject: pages, options: [])
try data.write(to: URL(fileURLWithPath: args[2]))
print("pages: \(doc.pageCount)")
