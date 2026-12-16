# Review comments plan

Status: md-word sidecar support implemented; Word comment import and review editing remain planned. This plan covers reviewer notes kept with Markdown, Word comments imported to Markdown, and a future local web interface.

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
- [ ] Define whether one sidecar holds both Markdown-span exclusions and imported Word comments, or whether those are separate files.
- [ ] Define exclusion fields and comment fields: stable IDs; author, text, status and optional replies; plus the anchor and action (such as `exclude from Word`).
- [ ] Decide how to represent Word comment ranges that span runs, paragraphs, table cells, or formatted text.
- [ ] Choose an anchor strategy. Do not rely on line numbers alone. Evaluate stable hidden IDs in Markdown, or exact quoted text plus heading/context with explicit stale and ambiguous states.
- [ ] Define behavior when the source changes: identify stale or ambiguous anchors and require review; never attach a comment silently to different text.
- [ ] Decide how Word replies and resolved/deleted comments are handled. Keep tracked changes outside this phase.

### 3. Extend the Word-to-Markdown CLI

- [ ] Have `word-md` read DOCX comment parts and relationships, preserve author/text/reply/status where Word stores them, and map each comment to a Markdown anchor.
- [ ] Write review data to a predictable companion file. Keep the Markdown body clean unless the user explicitly selects inline notes.
- [ ] Report comments that cannot be mapped, overlapping or ambiguous anchors, unsupported comment types, and stale anchors.
- [ ] Ensure ordinary Markdown-to-Word conversion does not include sidecar comments in the document body.
- [ ] Test comment-free DOCX files, comments on formatted text, multiple comments on one passage, table comments, Unicode, replies, and comments whose anchor text has changed.

### 4. Let md-word consume the review sidecar

- [x] Add an optional review-file input; discover the sibling `.review.yaml` file unless `-ReviewFile` or `-NoReviewFile` is supplied.
- [x] Resolve exact, unique complete-line matches before ordinary parsing. Omit matched spans from Word and validation, preserving original diagnostic line numbers.
- [x] Stop clearly when a match is stale or ambiguous. Reject overlapping matches and malformed or unsupported sidecar data.
- [x] Keep `word-exclude-begin/end`; reject sidecar entries that overlap text already removed by inline exclusions.
- [x] Test anchored exclusion, stale and repeated anchors, and noninteractive missing-sidecar behavior. Split files use the same matching path.
- [x] Confirm `-Check`, command-line conversion, and the portal use the same sidecar behavior. The CLI prompts when interactive; noninteractive runs require an explicit opt-out when missing, with the portal asking in its UI.

### 5. Add the local web review workflow

- [ ] Let the user choose a DOCX and an output folder, then show a review preview before saving Markdown and its sidecar.
- [ ] Show each comment beside its matched passage, with author and status. Flag stale or ambiguous matches for user repair.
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
- Should the exclusion sidecar also carry imported Word comments, or should comment text and exclusion directives be separate?
- Which anchor strategy is reliable across normal Markdown edits and Word's comment ranges?
- Should Word comments be exported back into Word as comment bubbles, or remain sidecar-only while producing a clean document?
- Which comment states and replies are in scope for the first release?
