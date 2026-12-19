---
title: Linking headings, tables and figures in Word
release: 1.0
marking: User guide
---

# Write a reference that survives renumbering

Suppose the review instructions say “See Table 1.” Someone adds a table near the beginning of the document. The instructions now send the reader to the wrong place.

Use the caption to identify the table. Write `See [@review-criteria].` The converter looks up the name and creates a Word field with the current label and number.

**Try it in this guide.** Select `docs/cross-references.md` in the portal and convert it. Compare the source of the next paragraph with the result in Word.

See [@review-criteria] before following [@request-handoff]. If you cannot assign a request, see [@exceptions].

## Create a target

A heading supplies its own name. A table or picture uses its caption. Put the caption directly below the table or image. The following source creates a table and a reference to it.

```markdown
See [@review-criteria].

| Item | Required information |
| --- | --- |
| Request | A short description |
| Contact | A way to reach the requester |
Table: Review criteria
```

The fenced example above stays code. The real table follows.

| Item | Required information |
| --- | --- |
| Request | A short description |
| Contact | A way to reach the requester |
Table: Review criteria

## Refer to a picture

Give the picture a short, unique caption. Use the alt text to describe the information in the drawing.

![Intake logs the request, review confirms the details, and assignment selects an owner.](../../testdocs/assets/request-handoff.png)
Figure: Request handoff

Use `[@request-handoff]` to refer to this picture. The same syntax works for a Mermaid figure. To see the reference in an ordinary sentence, look back at the opening paragraph that mentions [@request-handoff].

# Build the name

1. Start with the heading text or the words after `Table:` or `Figure:`.
2. Leave out the heading number or appendix prefix.
3. Use lowercase letters, remove punctuation and replace spaces with hyphens.
4. Put the name between `[@` and `]`.

| Target in the source | Reference to write |
| --- | --- |
| `## 3.2 Install the server` | `[@install-the-server]` |
| `## What's new?` | `[@whats-new]` |
| `## 2026 results` | `[@2026-results]` |
| `Table: Review criteria` | `[@review-criteria]` |
| `Figure: Request handoff` | `[@request-handoff]` |
| `# Appendix A: Exceptions` | `[@exceptions]` |
Table: Names derived from document text

A year in `## 2026 results` stays in the name. At the second heading level a section number looks like `3.2`.

## What the reader sees

The template determines how body headings appear. A numbered heading can produce “Section 3.2”. An unnumbered heading without a typed number produces its title. The sample templates use unnumbered body headings. An appendix reference such as [@exceptions] uses an appendix letter in either case.

You can refer forward or backward, including from a table cell. In a split document, use the same name across files. Leave the path and filename out of the reference. Keep references out of headings and captions.

# Test a change

1. Copy this guide in the same directory. Keep the original for comparison.
2. Insert the following table just before the first heading in the copy.

   ```markdown
   | Office | Owner |
   | --- | --- |
   | North | Service desk |
   Table: Office contacts
   ```

3. Convert the copy. The opening reference to Review criteria should change from Table 1 to Table 2. The reference to Request handoff should remain Figure 1.
4. In desktop Word, follow the references and check that they land on the right targets. Refresh fields after changing the Word file.

## Fix a broken reference

| What happened | How to fix it |
| --- | --- |
| No item has that name | Check spelling and punctuation. Look for a renamed heading or caption. |
| More than one item has that name | Use the reported locations to make the titles distinct. A table and a heading can collide. |
| The reference prints literally | Remove the backticks around it. Backticks show examples as code. |
| The target is in another file | Confirm that the main file includes the part and that the target is outside excluded text. |
Table: Troubleshooting references

Changing the order of targets keeps their names intact. Renaming a target changes its name. Search the whole project for the old reference and update all uses in the same edit.

# Appendix: Exceptions

If a request has no contact details, stop before assignment. Return to [@review-criteria] and record a contact before continuing.
