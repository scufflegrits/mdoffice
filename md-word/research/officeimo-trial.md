# OfficeIMO trial

**Date:** December 2026. **Tested:** PSWriteOffice 3.6.2, which contains OfficeIMO.Word 3.6.2, on PowerShell 7.6 on a Mac. **Script:** [`officeimo-trial.ps1`](officeimo-trial.ps1).

## Question

Could a Word-building library replace the converter's direct XML editing, and make the harder features easier to build?

PSWriteWord, the module that usually comes up first, is archived and replaced by PSWriteOffice. PSWriteOffice is a PowerShell layer over the OfficeIMO .NET libraries, so OfficeIMO was tested.

## Why OfficeIMO looked promising

Its documentation lists most of what md-word needs:

- Opening and editing an existing template, and using its styles
- Content controls, bookmarks, cross-references, captions, a TOC, and lists of tables and figures
- Sections with roman or decimal page numbers that restart
- Multilevel lists, watermarks, footnotes, images and hyperlinks
- No need for Word to be installed

It is MIT-licensed, runs on Windows and Mac, and appears actively maintained.

## What was tested

The hardest item in `../CLAUDE.md`: appendix pages numbered A-1 in the footer and the TOC. The test document had opening pages numbered ii, iii..., a body that restarts at 1, and Appendix A.

## Results

| Test | Result |
| --- | --- |
| Opening pages in roman numerals, starting at ii | Worked through the OfficeIMO API |
| Body restarting at 1 | Worked through the OfficeIMO API |
| A footer with a page number in each section | Worked through the PSWriteOffice commands. The .NET API had no public way to create a footer. |
| Appendix pages numbered A-1 | **Not supported.** Page number settings offer only a start number and a format. Word needs `w:chapStyle` and `w:chapSep` on the section. |
| Adding A-1 through OfficeIMO's Open XML access | **Blocked in practice.** OfficeIMO loads its libraries in a way that hides the Open XML types from PowerShell scripts. |
| Adding A-1 by editing the XML directly | Worked, the same way the md-word converter does it |
| Reopening and saving that file in OfficeIMO | Kept the chapter numbering, the numbering definition and the style link |
| Updating fields without Word | **Partly.** Footer `PAGE` fields and the TOC were left for Word. The TOC page numbers it did fill in were wrong: 1 and 2, instead of ii and 1, because it ignores section restarts and number formats. |
| TOC levels | Its TOC covered heading levels 1 to 3 only, so an appendix heading at level 7 would be left out unless that is changed |

**Not verified:** how Word displays the result. The test machine had no Word, so only the XML was checked.

## Conclusion

**Keep editing the XML directly.** For the hardest feature, OfficeIMO still leaves the XML to be written by hand, which is what the converter already does. It would add a large dependency to install and approve on every PC, without removing that work.

**Look again if** OfficeIMO adds chapter page numbering, or if the direct XML approach becomes too hard to maintain.

## Not tested, worth a look later

- **OfficeIMO.PowerPoint**, for a future md-powerpoint converter. The Word results say nothing about it. Review it for that work: whether it can fill an existing PowerPoint template, use the template's layouts and placeholders, and handle images, tables and speaker notes.
- **OfficeIMO.Word.Markdown**, which may convert Markdown to Word by itself. It is unlikely to match a controlled template the way md-word does, but it could be compared with md-word's output.

## Sources

- [PSWriteOffice: migrate from PSWriteWord](https://evotec.xyz/projects/pswriteoffice/docs/migrate-from-pswriteword/)
- [OfficeIMO on GitHub](https://github.com/EvotecIT/OfficeIMO)
- [OfficeIMO Word support list](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.word-support-matrix.md)
- [OfficeIMO licence](https://github.com/EvotecIT/OfficeIMO/blob/master/LICENSE)
- [PSWriteOffice on GitHub, archived](https://github.com/EvotecIT/PSWriteOffice)
- [DocX 2.0.0 licence](https://packages.nuget.org/packages/DocX/2.0.0/License), the library under PSWriteWord
