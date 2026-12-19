---
title: Numbering appendices and their contents
release: 1.0
marking: User guide
---

# Put supporting details at the end

A reader needs the review process first and the lookup tables only occasionally. Put the lookup tables in appendices and refer to them by name. The converter assigns the letters from the order in which the appendices appear.

This guide contains two real appendices. Convert `docs/appendices.md` in the portal and follow these references in Word.

- For the handoff, see [@routes] and [@request-route].
- For the retry instructions, see [@codes], [@retries] and [@retry-codes].

## Start an appendix in one file

Place a top-level heading beginning with `Appendix:` after the last body section. Use levels two through seven within the appendix. Include each parent level. For example, the first level-seven heading in Appendix A is A.1.1.1.1.1.1. The contents normally show the first five levels.

```markdown
# Appendix: Codes

## Retries

### Timing

Wait ten minutes before retrying.
```

The converter also accepts a typed heading such as `# Appendix B: Codes`. If the letter disagrees with the order, the converter warns and assigns the letter from the order. Omit the typed letter to make rearranging easier.

After the first appendix, every new top-level heading must start another appendix. To continue the same appendix, use `##`. Put a `##` heading before any `###` heading inside it.

## Use separate appendix files

For a split document, list the files in the main document's YAML. Here is the complete main file for a small example.

```yaml
---
title: Service desk handbook
release: 1.0
marking: Example
sections:
  - overview.md
appendices:
  - routes.md
  - codes.md
---
```

Begin `routes.md` with `# Routes` and `codes.md` with `# Codes`. The list tells the converter which files are appendices. Each file has one top-level heading. Only the main file contains document metadata.

For an example you can run without creating new files, select `testdocs/split-example/architecture.md` in the portal.

# Check the numbering

The first table in each appendix starts at 1, even if the body already contains tables. Figures have a separate count. All of them appear in the document's shared lists.

| Markdown reference | Initial result | After swapping appendices |
| --- | --- | --- |
| `[@routes]` | Appendix A | Appendix B |
| `[@request-route]` | Figure A-1 | Figure B-1 |
| `[@review-steps]` | Table A-1 | Table B-1 |
| `[@codes]` | Appendix B | Appendix A |
| `[@retries]` | Section B.1 | Section A.1 |
| `[@retry-codes]` | Table B-1 | Table A-1 |
Table: Expected references before and after reordering

## Try it yourself

1. Save a copy of this file in the same folder so the relative image path stays valid.
2. Move the entire Codes appendix above Routes. Move the heading and everything under it together.
3. Convert the copy and compare the opening references with [@expected-references-before-and-after-reordering].
4. Check that the links still take you to the intended content. The body table above keeps its own number.

## Check page numbers in Word

Each appendix starts a new section. The converter requests chapter page numbers such as A-1 and B-1. A landscape section inside an appendix continues its page count.

In desktop Word, update the contents, both exhibit lists and the reference fields. Check the footer fields separately. Compare each appendix's first page with the corresponding contents entry. Chapter prefixes still need desktop Word verification. Pages can abbreviate the headings and show only the page number. Separate footer totals for each appendix are still pending.

# Appendix: Routes

## Review process

The desk records a request, checks the information and assigns an owner. Refer to [@review-steps] for the checks before assignment.

![The desk logs the request, confirms the details and routes it to an owner.](../../testdocs/assets/request-handoff.png)
Figure: Request route

| Stage | Check |
| --- | --- |
| Intake | The request has a receipt number. |
| Review | The reviewer can reach the requester. |
| Assignment | The owner can see the request. |
Table: Review steps

# Appendix: Codes

## Retries

Check the last response before submitting another request.

| Code | Meaning | Action |
| --- | --- | --- |
| E01 | Description missing | Add the description and submit again. |
| E02 | Service busy | Wait before checking the receipt. |
Table: Retry codes

### Timing

For E02, wait ten minutes and look up the original receipt. If the request already appears, continue with [@review-steps] instead of submitting it again.
