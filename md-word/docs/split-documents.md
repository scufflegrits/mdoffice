---
title: Working with split documents
release: 1.0
marking: User guide
---

# Working with split documents

Select one Markdown file in the portal to produce one Word document, even when several people maintain the source. The main file holds the document details and reading order. Each author edits a separate section or appendix.

**Try it first.** Keep the entire `example/split-document` folder together. In the portal, select the Operations Report template, choose `architecture.md` from that folder and click **Convert**. Open the DOCX and find the first paragraph under Testing. Its steps refer to two figures and a table defined in three other files.

The example uses Mermaid, so the converter needs Edge on Windows or a configured browser on macOS. The guide itself can be converted by selecting `docs/split-documents.md`.

## Organize the files

The example describes a service desk shared by two offices. Everything needed for the document travels in one folder.

```text
split-document/
├── architecture.md
├── sections/
│   ├── introduction.md
│   ├── requirements.md
│   ├── network-design.md
│   ├── implementation.md
│   └── testing.md
├── appendices/
│   ├── port-list.md
│   ├── equipment-list.md
│   └── error-codes.md
└── assets/
    └── request-handoff.png
```

Folder names are up to you. You can rename a file without changing the order of the document. Update its path in the main file when you do.

## Set the reading order

Open `architecture.md`. The lines between the two sets of dashes are the YAML frontmatter. This is the entire file.

```yaml
---
title: Service Desk Network Architecture
release: 1.0
marking: Example
sections:
  - sections/introduction.md
  - sections/requirements.md
  - sections/network-design.md
  - sections/implementation.md
  - sections/testing.md
appendices:
  - appendices/port-list.md
  - appendices/equipment-list.md
  - appendices/error-codes.md
---
```

The converter reads the sections in the order listed, followed by the appendices. With a `sections` list, put all body text in the listed files. Omit the entire `appendices` list if you have none.

## Write a section

Only the main file has frontmatter. Each section can contain headings, paragraphs, lists, tables and diagrams. The introduction refers to both a later section and an appendix.

```markdown
# Introduction

Two offices share a service desk.

## Scope

See [@network-design] for the design and [@port-list]
for the network ports.
```

Keep each code fence, table and list together in one file. A new file does not automatically start a new Word page.

### Locate images from the section

In `sections/implementation.md`, the two dots take you up one folder from `sections` before you enter `assets`.

```markdown
![Request moves from intake to review and assignment.](../assets/request-handoff.png)
Figure: Request handoff
```

The Mermaid diagram in `sections/network-design.md` needs no image path. Its source and caption stay in the section. Edit the diagram there and convert again.

## Write an appendix

Start each listed appendix file with one top-level heading. Use two through seven hash marks for headings within it in the bundled templates. Include each parent before its children. Here is a shortened version of `appendices/port-list.md`.

```markdown
# Port list

## Required ports

| Destination | Protocol | Port |
| --- | --- | ---: |
| Service desk | TCP | 443 |
Table: Network ports
```

Its position makes it Appendix A. The subsection becomes A.1 and the table becomes Table A-1. Table and figure counts restart independently in each appendix.

## Inspect the assembled document

The Word template supplies the cover, headers and footers. A single set of contents and exhibit lists covers all the files. The outline below shows the main entries with numbered body headings.

```text
architecture.docx
├── Cover
├── Table of Contents
├── List of Tables
├── List of Figures
├── 1 Introduction
│   └── 1.1 Scope
├── 2 Requirements
├── 3 Network design
│   ├── 3.1 Physical architecture
│   └── 3.2 Logical architecture
├── 4 Implementation
├── 5 Testing
├── Appendix A  Port list
│   └── A.1 Required ports
├── Appendix B  Equipment list
└── Appendix C  Error codes
```

The sample templates leave body headings unnumbered. In those templates, expect the heading text in body references. Appendix letters and exhibit numbers still appear. In desktop Word, update fields and check page numbers before distributing the document.

## Refer across files

Use the heading or caption text to build a name. Lowercase the text, remove punctuation and replace spaces with hyphens. Leave out any typed heading number. The reference does not include a filename.

| Markdown | Sample template | Numbered template |
| --- | --- | --- |
| `[@network-design]` | Network design | Section 3 |
| `[@physical-architecture]` | Physical architecture | Section 3.1 |
| `[@request-exchange]` | Figure 1 | Figure 1 |
| `[@request-handoff]` | Figure 2 | Figure 2 |
| `[@port-list]` | Appendix A | Appendix A |
| `[@network-ports]` | Table A-1 | Table A-1 |
| `[@service-responses]` | Table C-1 | Table C-1 |
Table: References in the example

### Try changing the order

1. In a copy of `architecture.md` in the same folder, move `appendices/error-codes.md` above `appendices/port-list.md`.
2. Select the copy in the portal and convert again.
3. Open Testing. The last step should now refer to Table A-1 instead of Table C-1.
4. Check the List of Tables. Network ports should now be Table B-1. The two body figures keep their numbers.

No section text needs editing. If you rename a heading or caption, update references to its name wherever they occur.

## Follow the conversion

```text
                 architecture.md
                        ↓
              Read document details
                        ↓
          Read sections, then appendices
                        ↓
             Check files and Markdown
                        ↓
              Draw Mermaid diagrams
                        ↓
             Resolve named references
                        ↓
              Apply the Word template
                        ↓
                 architecture.docx
```

You can run the same conversion from PowerShell. From the `md-word` directory, run the following command.

```powershell
pwsh -File ./Convert-MarkdownToWord.ps1 `
  -Markdown ./example/split-document/architecture.md `
  -TemplateConfig ../md-portal/templates/operations-report/template.json `
  -Output ./architecture.docx
```

## Resolve problems and collaborate

The converter reports the source filename and line number. In the portal, use **Open in VS Code** to go to the reported location.

| Problem | What to check |
| --- | --- |
| Missing part | Resolve its path from the main file's folder. |
| Repeated part | List each file once across both lists. |
| Missing picture | Resolve its path from the file containing the image. |
| Unknown reference | Compare the name with the current heading or caption. |
| Ambiguous reference | Give the two targets distinct names and update their references. |
| Unexpected frontmatter | Keep document details in the main file only. |
Table: Common checks for split documents

In Git, two engineers can edit the design and testing sections independently. Reviewers can see which section changed and whether the assembly order changed. Include new files and images in the same commit as their references. Before merging, check the main file so the converter can resolve names across everyone's changes.
