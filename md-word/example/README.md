# Example document

[`example.md`](example.md) has two jobs:

- **For engineers:** a finished document to learn from. Copy this folder, change the text, and keep the parts you need.
- **For the converter:** an end-to-end test that uses the formatting engineers need most. Request Tracker is made up. Less common formatting is tested in [`../format-tests/`](../format-tests/README.md), to keep this file easy to learn from.

It describes the finished converter in [`../CLAUDE.md`](../CLAUDE.md), so it will not convert until those features exist. The frontmatter fields are examples too. Change them to match the real template.

## What the Word file should show

### Document

- Cover with the title and a "DRAFT" watermark on every page. The revision is B and the date is 2026-12-12, both from the last `revisions` entry.
- Signature page with two people, and blank signature and date lines.
- Revision history with two rows. Pages affected: "All" for A, and "Section 3, Appendix A" for B.
- A new page starts before Section 3.
- Only one table of contents, the one Word builds. The sibling `example.review.yaml` excludes the Markdown "Contents" list, so neither it nor its heading appears, and it does not affect the numbering. The sidecar matches that exact block in `example.md`.

### Headings

The numbers are typed in the Markdown so it reads well in VS Code. The converter removes them and Word adds its own, so each number must appear **once**, both on the heading and in the table of contents.

Section 4.1 is the exception. Its Markdown heading is `## 2026 request volumes`, with no section number typed. The year is part of the heading and must stay, so Word shows "4.1 2026 request volumes".

| Number | Heading |
| --- | --- |
| 1 | Introduction |
| 1.1 | Who should read this |
| 1.2 | Text formatting |
| 2 | Before you begin |
| 2.1 | Network ports |
| 2.2 | Server size |
| 2.3 | Checklist |
| 3 | Install the server |
| 3.1 | Install the software |
| 3.2 | Configure the service |
| 3.2.1 | Change the port |
| 3.2.2 | Check the result |
| 4 | How requests move |
| 4.1 | 2026 request volumes |
| Appendix A | Error Codes |
| A.1 | Codes and fixes |
| A.2 | Codes by type |
| A.2.1 | Network |
| A.2.2 | Database |
| Appendix B | Other Routes |

### List of Tables

1. Table 1, Required ports
2. Table 2, Server sizes
3. Table 3, Optional settings
4. Table A-1, Code meanings
5. Table B-1, Who handles each route

### List of Figures

1. Figure 1, Normal route
2. Figure B-1, Missing details route

### Cross-references

| In the Markdown | In Word |
| --- | --- |
| `[@error-codes]` | Appendix A |
| `[@install-the-server]` | Section 3 |
| `[@configure-the-service]` | Section 3.2 |
| `[@required-ports]` | Table 1 |
| `[@server-sizes]` | Table 2 |
| `[@code-meanings]` | Table A-1 |
| `[@normal-route]` | Figure 1 |
| `[@missing-details-route]` | Figure B-1 |

### Details to check

| Part | Expected |
| --- | --- |
| Table 2 columns | Left, default, centered, right |
| Table cells | Bold, italic, code and cross-references work. An empty cell stays empty. `open \| closed` shows one vertical bar. |
| Table B-1 | Works without outer vertical bars in the Markdown |
| Table headers | Header row is styled, and repeats if the table runs onto another page |
| Special characters | `<`, `&`, quotes, `°` and `C:\Tracker\logs` are unchanged. `\*like this\*` shows asterisks and no italics. |
| Bullets | Three levels. The long "Workstation" item is one bullet. |
| Commands | Each `>` line is separate and exact, including `*`, `\|`, `>` and straight quotes |
| Line breaks | The support address is one paragraph on three lines |
| First procedure | Steps 1 to 5, unbroken by the commands and output. Step 3 has three sub-steps, and step 5 has two bullets. |
| Second procedure | Restarts at 1, then 2 and 3. The Markdown types `1.` for every step, as many engineers do. |
| Checklist | Two empty boxes and one checked |
| `Note:`, `Caution:`, `Warning:` | Each uses its own template style |
| Second image | Found even though its name contains a space |

## Keeping it useful

When the converter gains a feature that engineers will use often, add it to `example.md` and to the lists above. Put everything else in `../format-tests/`. `example.md` must always pass the check with no problems. Mistakes are tested in `../format-tests/should-stop.md`.
