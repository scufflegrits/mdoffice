# Posted-template sample

`posted-template.docx` is a made-up Word template laid out like the templates posted for engineers to download. The real ones cannot come to this repository, so this stands in for them when the extractor and converter are tested. Its names and wording are invented.

It has what makes the posted templates different from the bundled samples:

- **No tags, fields for values, or bookmarks.** Values that change between documents are placeholder text: `[TITLE]`, `EX-1XXXXX`, `Rev ###`, `MM/DD/YYYY`, `R###`, `????`, `First Last, XXX-XXX-XXXX`, `[Identifier]` and `YYYY`. Guidance for the writer is highlighted.
- **Four sections.** The cover is page i. The contents and the lists of figures and tables continue in lower-case Roman from ii. The body restarts at 1. The appendices restart at 1, and their footer types the letter before the page number, as "Page A1".
- **Headings.** `Heading 1` to `Heading 6` are numbered 1., 1.1 and so on, and Heading 1 starts a new page. Each appendix has an `Appendix Title` paragraph, then chapters from one family of heading styles per letter, numbered A1., A1.1 and so on. There are families for A to D only. Family C has four levels. Family D's styles below its first name the list but not the level, as a real template does.
- **Captions** numbered by chapter, `Table 1‑1  Sample Table`, with a non-breaking hyphen and two spaces. The List of Figures collects the `Caption Figure` style; the List of Tables collects the `Table` label.
- **Tables** with no table style: centred, sized to their contents, with a bold centred header row that repeats. The `Table Grid` style indents tables by half an inch and is used only by the revision record table.
- **Supplementary Information** last in the body: referenced documents, abbreviations and the revision record table.
- **No styles** for code, commands, notes, cautions, warnings, checklists or sub-steps. A template supplement supplies those.

To make it again after changing the script:

~~~sh
pwsh -NoProfile -File md-word/posted-sample/New-PostedSampleTemplate.ps1
~~~

The script writes the same bytes every time, so a change to the file in git is always a change to the script.

[`testdocs/posted/example.md`](../../testdocs/posted/example.md) is a made-up document for this sample. It has captions in several chapters and appendix chapters, appendices A to D at their deepest levels, uncaptioned tables under the supplementary headings, and a revision record. See "Use a posted template" in the [md-word README](../README.md#use-a-posted-template).
