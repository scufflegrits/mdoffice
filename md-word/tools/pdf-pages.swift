// Saves each page of a PDF as a PNG picture, using only what comes with macOS.
//
//   swift pdf-pages.swift file.pdf prefix
//
// Writes prefix-1.png, prefix-2.png and so on, at 72 dots per inch.
import AppKit
import PDFKit

let arguments = CommandLine.arguments
guard arguments.count == 3 else {
    FileHandle.standardError.write("Usage: swift pdf-pages.swift file.pdf prefix\n".data(using: .utf8)!)
    exit(1)
}
guard let document = PDFDocument(url: URL(fileURLWithPath: arguments[1])) else {
    FileHandle.standardError.write("Cannot read \(arguments[1])\n".data(using: .utf8)!)
    exit(1)
}
for index in 0..<document.pageCount {
    guard let page = document.page(at: index) else { continue }
    let box = page.bounds(for: .mediaBox)
    let image = page.thumbnail(of: NSSize(width: box.width, height: box.height), for: .mediaBox)
    guard let tiff = image.tiffRepresentation,
          let bitmap = NSBitmapImageRep(data: tiff),
          let png = bitmap.representation(using: .png, properties: [:]) else { exit(1) }
    try png.write(to: URL(fileURLWithPath: "\(arguments[2])-\(index + 1).png"))
}
print("\(document.pageCount) pages")
