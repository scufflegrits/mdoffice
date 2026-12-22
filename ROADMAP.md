# mdoffice development roadmap

Development priorities as of 14 December 2026. The goal is for an engineer to maintain a document in Markdown and produce a Word file ready for review without manual formatting.

Use this page to choose the next milestone. The [converter specification](md-word/CLAUDE.md) and [portal specification](md-portal/CLAUDE.md) define how features should work. The [test matrix](test-matrix.md) records what has actually passed. The [portal roadmap](md-portal/md-portal-roadmap.md) holds detailed ideas for later.

## Current milestone — verify the Windows workflow

The converter and portal support split documents, cross-references, draft watermarks, template supplements and locally rendered Mermaid figures. All three bundled templates now support seven heading levels in both the body and appendices. The contents default to five levels.

The first managed Windows run confirmed setup, sample conversion, shortcut creation on a redirected desktop and draft watermark placement. Both Word startup modes saved a copy but left every index page number at 1 and failed to exit. The unrelated document stayed open. See the [test matrix](test-matrix.md) for the evidence.

Use the [work-PC checklist](work-pc-checks.md) and [acceptance documents](testdocs/README.md) for the next run. Keep machine-specific logs in the work environment.

- Repeat the Operations Report checks with the corrected frontmatter. Verify VS Code opens the selected line when both installations exist.
- With IT security aware, check headless Edge, temporary profile cleanup and existing browser tabs.
- Open a representative DOCX in desktop Word. Check for repair prompts, refresh fields and verify captions, references, indexes, footer totals and enlargement of a diagram on a larger sheet.
- Verify that a separate Word instance can open, update, save and close a test copy without affecting existing documents. Starting Word through COM proves only the first step.

## Current development

1. **Appendices — implemented, pending Word verification.** The converter assigns letters by order and restarts captions and chapter page numbers. Regression tests cover the former “Section 5” error and swapped appendix files. Check the [appendix example](testdocs/appendix-order.md) in Word after updating fields. Verify that the contents and footer both show the chapter prefix.
2. **Table layout — implemented, pending Word verification.** Columns follow their longest cell, and each gets room for its longest word, so addresses and code names do not break mid-word. A long table repeats its header row, never splits a row, and keeps its caption, header row and first row together. Compare a short identifier column with a long description column in portrait and landscape, and a table that runs onto a second page. See [the md-word guide](md-word/README.md#long-tables).
3. **Draft checkbox — implemented.** The portal can add a DRAFT watermark for a review copy. Documents marked `status: draft` always retain their watermark.
4. **Word to Markdown (`word-md`) — in progress.** The goal is that a DOCX made by md-word converts back to Markdown that md-word accepts, without losing meaning.
   - **Done:** cover metadata and draft status, seven heading levels, appendices as `# Appendix: Title`, caption labels and placement, PNG-only image links, and Word comment extraction into a companion YAML sidecar with text-range quotes and context. Incomplete, missing or ambiguous Markdown anchors are retained as unmapped with a warning. The converted output of the `testdocs` operations, minimal, draft, technical-report, appendices and headings examples passes md-word `-Check`. Run the tests with `Invoke-Pester ./word-md/tests` from the repository root.
   - **Done:** cross-references. Word `REF` fields and internal links to headings and captions come back as `[@name]`, named by md-word's rules, with md-word's generated `Section ` prefix taken out. References that cannot be written that way keep their text with a warning. Every reference in the `testdocs` examples above comes back with its name, across all three templates. See [the word-md guide](word-md/README.md#cross-references).
   - **In progress:** review comments. Markdown-authored notes can already be kept out of Word with `word-exclude-begin/end`, and md-word reads a versioned YAML sidecar that carries exclusions and imported comments. Word comment replies and resolved status are kept in the sidecar (replies nested under the comment they answer). Anchor repair after Markdown edits and the review UI remain planned. See the [review comments plan](review-comments-plan.md). Tracked changes are a separate feature.
   - **Done:** automated round-trip tests: Markdown to DOCX with md-word, back with word-md, checked and converted again, across the `testdocs` examples and all three templates. Every supported example passes and comes back identical the second time. Comment sidecars are covered by word-md's own tests, not yet by the round trips.
   - **Done:** formatting. Line breaks, code blocks, commands, inline code, strikethrough, nested lists and list paragraphs, start numbers, checklists, table alignment, plain table headers and landscape pages come back as md-word writes them. `formatting.md` now round-trips exactly in all three templates. See [the word-md formatting guide](word-md/README.md#formatting).
   - **Done:** split output. `-Split` writes md-word's split form, one file per top-level heading, and the portal has a **Split into one file per section** tick box. The split, operations, technical-report and appendices test documents round-trip through it. See [the word-md guide](word-md/README.md#split-into-one-file-per-section).
   - **Built, pending Windows check:** a Word to Markdown tab in md-portal. It runs word-md from the browser, remembers the output folder, asks before replacing the Markdown, sidecar or picture folder, and puts the new files in place as one set with a backup. See [the portal README](md-portal/README.md#word-to-markdown) and the checks in [work-pc-checks.md](work-pc-checks.md#3-the-portal-on-windows).

5. **Templates as posted — in progress.** Approved 2026-12-18. The posted templates are now the target layout, and they win where md-word differs: chapter-numbered captions, appendices with a title and lettered chapters, placeholder text on the cover, a revision record table in the body and no signature page. See "Templates as posted" in [md-word/CLAUDE.md](md-word/CLAUDE.md#12-templates-as-posted). Built on 2026-12-18: a made-up sample template laid out the same way, the extractor that prepares a copy of the posted file, the converter changes, and word-md reading the results back. Built on 2026-12-18 and 2026-12-19: word-md reads a document typed into a posted template by hand (`-TemplateConfig`), and the portal's Word to Markdown tab has **Made from template** for it; `testdocs/posted/cdrl-hand-typed.docx`, typed in desktop Word, tests it. The portal's templates are now sanitized copies of the CDRL and Misc posted templates. Their appendix heading styles had the wrong outline levels; on 2026-12-22 desktop Word put the copies in the layout the template owners have been asked for, with appendix titles in the contents, and template preparation reports either fault. Next: the trial in desktop Word in `work-pc-checks.md`, then adding a template from the portal (see the [portal roadmap](md-portal/md-portal-roadmap.md)).

## Proposed delivery order

Start with the [Word finishing design and COM trial](md-word/docs/finish.md). Both `-Finish` commands and the portal fallback are implemented. Keep production finishing manual until the revised trial demonstrates correct page labels after reopening and safe shutdown.

The first priority is the finishing step once desktop Word is available. Appendix work can proceed independently while that validation is pending.

| Priority | Work | Acceptance check |
| --- | --- | --- |
| 1 | Finish in Word with `-Finish` | Update fields in the body, headers and footers, refresh the contents and exhibit lists, and report broken references. Close only the Word instance started for this job. If automation is unavailable, preserve the DOCX and explain manual finishing. |
| 2 | Appendix numbering and references | Single and split documents assign letters in order. Headings, references and captions follow renumbering. Table and figure counts restart in each appendix. Check chapter page numbers in the footer and contents early. |
| 3 | Opening pages and body pagination | Implemented and checked in XML on Mac and Windows. Verify Roman opening pages, body page 1 and landscape continuity in desktop Word. |
| 4 | Extended document metadata | Confirm the actual template fields and which ones are required. Populate document number, cover, headers and footers consistently. |
| 5 | Revision record | Fill the template's revision record table from the frontmatter `revisions` list. The posted templates have no signature page, so it is dropped. |
| 6 | Table layout | Built; see Current development item 2. Verify in desktop Word: no word broken mid-word, the caption on the same page as its table, and the header row repeated on each page. |
| 7 | Official templates as published | Approved 2026-12-18, in progress; see Current development item 5. Verify that the original stays untouched. |
| 8 | Portal template management | Add or replace validated templates without manual folder edits. |

## Longer term

After the Word workflow has been tried by another engineer, revisit shared template libraries, starter documents, PDF export, and the local Word import/review interface in the [review comments plan](review-comments-plan.md). Prioritize Word import earlier if the first production document requires it. Plan tracked changes separately from comments. Revisit Markdown-to-PowerPoint once the Word workflow is established.
