# Review comments plan

Status: md-word sidecar support and initial Word comment import implemented. Reply/status preservation, anchor repair after edits, and review editing remain planned. This plan covers reviewer notes kept with Markdown, Word comments imported to Markdown, and a future local web interface.

## Goal

Let reviewers leave comments tied to document content without putting those comments into the final Word document. Support a round trip in which Word comments can be imported, reviewed in Markdown or a web UI, and retained as review data while the Markdown is converted back to Word. Let `Convert-MarkdownToWord.ps1` read an optional external review file that identifies Markdown spans to leave out of the DOCX.

Keep Markdown as the canonical document text. Keep review data separate when it needs author, status, reply, or an anchor to a passage. Keep conversion and review data on the user's PC.

## What already works

md-word already supports a simple inline exclusion block:

~~~markdown
<!-- word-exclude-begin -->
Reviewer comment: this section should move between the intake and review sections.
<!-- word-exclude-end -->
~~~

The note remains in the Markdown source and preview. md-word omits the whole block from Word and skips its contents during validation and numbering. Markers must be paired in one file; nested blocks are invalid. The remembered names `bcomment` and `ecomment` are not recognized. See `Skip-ExcludedText` in `md-word/Convert-MarkdownToWord.ps1` and `md-word/tests/Exclude.Tests.ps1`.

This is sufficient for notes authored directly in Markdown. It does not import Word comment bubbles, associate a comment with a precise text range, track replies or resolution, or follow a comment when the surrounding text changes.

## Proposed boundaries

- **md-word:** keep the current exclusion behavior for Markdown-authored notes. Only add a new marker if it provides a clear benefit over `word-exclude`.
- **md-word:** also read an optional review sidecar and exclude the marked source spans before Markdown validation and conversion. Keep current inline exclusion markers working.
- **word-md:** own reading Word comments and mapping them to Markdown text. Emit the Markdown and a companion review-data file; do not put comment text into the document body by default.
- **md-portal:** later provide a local UI to inspect, edit, resolve, and save imported review data alongside the Markdown. Reuse the converters rather than reimplementing DOCX parsing in the portal.
- **Tracked changes:** plan separately. Accept/reject edits change document content and need a different policy from comments that remain outside the final DOCX.

## Proposed delivery phases

### 1. Use the existing inline form now

- [ ] Document `word-exclude-begin/end` as the current form for Markdown-authored reviewer notes, including a small example.
- [ ] Keep the note near the passage it concerns and label it clearly, such as `Reviewer comment:`.
- [ ] Do not add `bcomment/ecomment` aliases unless the current names prove difficult for authors.

### 2. Specify the sidecar model before importing Word comments

- [x] Choose the companion file name and versioned data schema: `<document>.review.yaml`, version 1.
- [x] Choose YAML and `-ReviewFile`; md-word discovers the sibling sidecar by default.
- [x] Use one sidecar for both Markdown-span exclusions and imported Word comments.
- [x] Define exclusion fields (`id`, `file`, `match`) and imported comment fields (`id`, author, initials, date, text, and anchor quote/context). Word replies and resolved status remain future work.
- [x] Read comment ranges across runs, paragraphs and table cells as document-order plain text; store the resulting quote and context without changing Markdown formatting.
- [x] Choose an initial Word-comment anchor: selected plain text plus 40 characters of prefix and suffix, alongside the output Markdown filename. Keep stale and ambiguous states for the review UI; do not attach comments silently.
- [x] Never auto-attach a comment to changed text. The sidecar retains the original quote and context; a future review UI must surface stale or ambiguous anchors for repair.
- [x] Decide how Word replies and resolved/deleted comments are handled. Decided 2026-12-16: replies are nested under the comment they answer, in `replies`, without their own anchor; resolved comments are kept with `resolved: true`; deleted comments and tracked changes stay out of scope. The sidecar stays version 1, because the fields are additive.

### 3. Extend the Word-to-Markdown CLI

- [x] Read the DOCX comments part and relationship; preserve Word comment ID, author, initials, date and text. Keep comment text out of the Markdown body.
- [x] Write a predictable companion `.review.yaml` file, including an empty sidecar for comment-free documents. Allow `-ReviewFile` to select its path.
- [x] Store a text-range quote and surrounding context for complete ranges. Warn and retain comments as unmapped when no complete range exists or quote/context cannot be matched uniquely in generated Markdown.
- [x] Ensure md-word accepts the imported `comments` list while applying any `exclusions` in the same sidecar.
- [x] Test comment-free DOCX files, a formatted Unicode comment, cross-paragraph and table-cell ranges, an omitted selection, repeated ambiguous quotes, and a comment without a range.
- [x] Preserve comment replies and resolved status when Word stores them (`commentsExtended.xml`). Tested with replies, a reply to a reply, a resolved comment, a missing parent, a reply without a range and a document without reply information. Deleted comments are not read.
- [ ] Resolve quotes against edited Markdown and report stale or ambiguous anchors in a review UI.

### 4. Let md-word consume the review sidecar

- [x] Add an optional review-file input; discover the sibling `.review.yaml` file unless `-ReviewFile` or `-NoReviewFile` is supplied.
- [x] Resolve exact, unique complete-line matches before ordinary parsing. Omit matched spans from Word and validation, preserving original diagnostic line numbers.
- [x] Stop clearly when a match is stale or ambiguous. Reject overlapping matches and malformed or unsupported sidecar data.
- [x] Keep `word-exclude-begin/end`; reject sidecar entries that overlap text already removed by inline exclusions.
- [x] Test anchored exclusion, stale and repeated anchors, and noninteractive missing-sidecar behavior. Split files use the same matching path.
- [x] Confirm `-Check`, command-line conversion, and the portal use the same sidecar behavior. The CLI prompts when interactive; noninteractive runs require an explicit opt-out when missing, with the portal asking in its UI.

### 5. Add the local web review workflow

- [ ] Let the user choose a DOCX and an output folder, then show a review preview before saving Markdown and its sidecar.
- [ ] Show each comment beside its matched passage, with author and status. Flag unmapped, stale or ambiguous matches for user repair.
- [ ] Allow comment edits and resolution, with a clear save step for both files.
- [ ] Let users inspect and edit exclusion entries in the sidecar without changing the Markdown body.
- [ ] Keep the existing standalone converters usable without the UI. Do not upload documents or comments.

## Acceptance checks

- Imported Markdown passes md-word `-Check` and converts to Word with no reviewer comment text in the document body.
- A sidecar exclusion removes only its anchored Markdown span from Word and validation; the source Markdown remains unchanged.
- Missing, stale, or ambiguous sidecar anchors stop conversion and identify the affected entry.
- The sidecar retains each imported comment and its intended anchor through an unchanged round trip.
- A changed or ambiguous anchor is surfaced for review and is never silently reassigned.
- The existing inline `word-exclude` behavior remains unchanged, including line reporting and malformed-pair errors.
- The portal presents import, review, and save steps without changing the existing Markdown-to-Word flow.

## Decisions still open

- Should imported comments live only in the sidecar, or should users be able to render selected comments as inline `word-exclude` blocks?
- How should the review UI repair quote/context anchors after ordinary Markdown edits?
- Should Word comments be exported back into Word as comment bubbles, or remain sidecar-only while producing a clean document?
- ~~Which comment states and replies are in scope for the first release?~~ Decided 2026-12-16: replies and resolved status; not deleted comments.
