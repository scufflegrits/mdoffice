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

######## Level eight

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

Mermaid diagram with a syntax error:

```mermaid
---
config:
  # The only built-in theme meant to be customized.
  theme: base
  # Stabilize the shape contract; Mermaid 12 defaults to neo.
  look: classic
  # No layout key: sequence diagrams do not use the layout engines.
  # A white halo behind message and fragment text, so a lifeline passing behind
  # a label mostly disappears there (it can still show in a gap between letters).
  themeCSS: ".messageText, .loopText, .loopText tspan { paint-order: stroke; stroke: #ffffff; stroke-width: 8px; stroke-linejoin: round; }"
  # Full light set for actors, lifelines, messages, boxes, and notes.
  themeVariables:
    darkMode: false
    background: "#ffffff"
    primaryTextColor: "#0f172a"
    textColor: "#0f172a"
    actorBkg: "#eff6ff"
    actorTextColor: "#0f172a"
    actorBorder: "#2563eb"
    actorLineColor: "#64748b"
    signalColor: "#64748b"
    signalTextColor: "#0f172a"
    labelBoxBkgColor: "#f8fafc"
    labelBoxBorderColor: "#64748b"
    labelTextColor: "#0f172a"
    loopTextColor: "#0f172a"
    noteBkgColor: "#fefce8"
    noteTextColor: "#0f172a"
    noteBorderColor: "#a16207"
---
sequenceDiagram
  box rgb(255,255,255)
    participant USER as Reader
    participant TEAM as Team
  end
  rect rgb(255,255,255)
    USER->>TEAM: Request review
    TEAM-->>
  end
```
Figure: Broken reply

Mermaid diagram without a caption:

~~~mermaid
---
config:
  # The only built-in theme meant to be customized.
  theme: base
  # Stabilize the shape contract; Mermaid 12 defaults to neo.
  look: classic
  # No layout key: sequence diagrams do not use the layout engines.
  # A white halo behind message and fragment text, so a lifeline passing behind
  # a label mostly disappears there (it can still show in a gap between letters).
  themeCSS: ".messageText, .loopText, .loopText tspan { paint-order: stroke; stroke: #ffffff; stroke-width: 8px; stroke-linejoin: round; }"
  # Full light set for actors, lifelines, messages, boxes, and notes.
  themeVariables:
    darkMode: false
    background: "#ffffff"
    primaryTextColor: "#0f172a"
    textColor: "#0f172a"
    actorBkg: "#eff6ff"
    actorTextColor: "#0f172a"
    actorBorder: "#2563eb"
    actorLineColor: "#64748b"
    signalColor: "#64748b"
    signalTextColor: "#0f172a"
    labelBoxBkgColor: "#f8fafc"
    labelBoxBorderColor: "#64748b"
    labelTextColor: "#0f172a"
    loopTextColor: "#0f172a"
    noteBkgColor: "#fefce8"
    noteTextColor: "#0f172a"
    noteBorderColor: "#a16207"
---
sequenceDiagram
  box rgb(255,255,255)
    participant USER as Reader
    participant TEAM as Team
  end
  rect rgb(255,255,255)
    USER->>TEAM: Missing caption
    TEAM-->>USER: Confirm
  end
~~~
