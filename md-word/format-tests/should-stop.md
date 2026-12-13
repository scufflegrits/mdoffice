---
title: Problem Test
document_number: DOC-0003
marking: Example Only
signatures:
  - role: Prepared by
    name: Example Author
revisions:
  - revision: "A"
    date: 2026-12-12
    affected: All
    change: Initial release
    author: Example Author
---

# Problems

Every item below must be reported. See README.md for the list.

Underlined heading:

Underlined heading
==================

Horizontal line:

---

Footnote:

Text with a footnote.[^1]

Inline image:

Press ![the icon](../example/images/request-handoff.png) to start.

Missing image:

![Missing](images/does-not-exist.png)

Web image:

![On the web](https://example.com/picture.png)

HTML tag:

This is <u>underlined</u> text.

Heading too deep:

###### Level six

Unknown name:

See [@no-such-table].

Name used twice:

See [@same-words].

## Same words

First.

## Same words

Wrong number of cells:

| A | B |
| --- | --- |
| 1 | 2 | 3 |
Table: Wrong number of cells

Table without a caption:

| A | B |
| --- | --- |
| 1 | 2 |

Caption without a table:

Table: Nothing above this

Misspelled marker:

<!-- pagebrake -->

End without a begin:

<!-- word-exclude-end -->

Begin without an end:

<!-- word-exclude-begin -->

Landscape end without a begin:

<!-- landscape-end -->

Landscape begin without an end:

<!-- landscape-begin -->

Mermaid diagram, not drawn yet:

```mermaid
flowchart TD
  A --> B
```
