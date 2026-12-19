# Tools

Helpers for checking the converter's output. Engineers do not need them.

## Preview a Word file on a Mac

The tests check the Word XML, but they cannot show how a page looks. `pages-preview.sh` opens a converted Word file in Pages, saves it as a PDF, and saves each page as a PNG picture, so the pages can be checked by eye or by Claude:

~~~sh
md-word/tools/pages-preview.sh ./output.docx
~~~

This writes `output.pdf`, `output-1.png`, `output-2.png` and so on beside the Word file.

- **Mac only.** It needs Pages and the Swift that comes with the Xcode command line tools. `pdf-pages.swift` turns the PDF pages into pictures by itself.
- **First run.** macOS asks whether your terminal may control Pages. If it refused before, allow it under System Settings, Privacy & Security, Automation.
- **Other Pages names.** If Pages is installed under another name, set it first, for example `PAGES_APP="Pages Creator Studio"`.

**It is a preview, not proof.** Pages is close to Word, but not the same:

- It does not update Word fields. References and captions show the text the converter wrote, which is what Word shows before Ctrl+A then F9.
- It builds its own table of contents, but leaves the List of Tables and List of Figures without page numbers.
- It draws the draft watermark smaller and off-centre.
- A table inside a step is not indented under it.

Check anything that matters in desktop Word. At work, Word itself can make the PDF through COM, the same way `-Finish` will.

## What it found

Opening `../testdocs/all-formatting.md` and `../testdocs/example.md` this way found Markdown that passes through to Word as typed, with no error. It is listed under "Gaps seen in the older snapshot" in `../CLAUDE.md`, and is fixed in this repository. Do this after every change to the converter.
