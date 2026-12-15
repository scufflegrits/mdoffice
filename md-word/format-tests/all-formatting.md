---
title: Formatting Test
document_number: DOC-0002
marking: Example Only
signatures:
  - role: Prepared by
    name: Example Author
revisions:
  - revision: "1.0"
    date: 2026-12-12
    affected: All
    change: Initial release
    author: Example Author
---

# Text

## Emphasis

Bold: **stars** and __underscores__. Italic: *stars* and _underscores_. Both: ***stars*** and ___underscores___. Mixed: **bold with *italic* inside**. Struck out: ~~old text~~.

These stay as typed: snake_case_name, 2 * 3 * 4, 5 < 10, a & b, $5 and $10.

## Code in a sentence

Plain `code`, code with stars `**not bold**`, and code with a backtick ``a ` b``.

## Escapes and symbols

Escaped: \*stars\*, \_underscores\_, \`backticks\`, \[brackets\], \# and \\.

Entities: &amp; &lt; &copy; &deg;

Typed directly: é, ü, °, ±, µ, Ω, —, “curly quotes” and "straight quotes".

## Line breaks

A backslash breaks the line here,\
two spaces break it here,  
and a plain line end
does not break it.

# Links

An [inline link](https://example.com), one [with a title](https://example.com "Example title"), a <https://example.com/auto> address in angle brackets, a bare https://example.com/bare address, and an email address <help@example.com>.

Links defined at the end of the file: [full form][site], [site][] and [site].

# Headings

## Closing marks are removed ##

### Level three

#### Level four

##### Level five

###### Level six

####### Level seven

## Repeated heading

Nothing refers to this heading, so using the same text twice is allowed.

## Repeated heading

# Lists

## Bullet marks

- Dash one
- Dash two

* Star one
* Star two

+ Plus one
+ Plus two

## Number marks

1) Round bracket one
2) Round bracket two

Typed 1, 1, 1:

1. First
1. Second
1. Third

Typed 1, 2, 5:

1. First
2. Second
5. Third

Starts at four:

4. Fourth
5. Fifth

## Mixed and nested

1. A step with bullets.
   - First bullet
   - Second bullet
     1. A numbered item inside a bullet
     2. Another one
2. A step with a second paragraph.

   This paragraph belongs to step 2.

3. A step with a table and a figure.

   | Item | Count |
   | --- | ---: |
   | Cables | 4 |
   Table: Table inside a step

   ![Three boxes in a row](../example/images/request-handoff.png)
   Figure: Figure inside a step

4. This is still step 4.

This text is not indented, so the list ends.

1. This is a new list, so it starts at 1.

## Checklist

- [ ] Empty
- [x] Checked with a small x
- [X] Checked with a capital X

# Commands

> echo "first line"
> echo 'second line' | sort > "my file.txt"
>
> ls -l ./*_old/ **/temp `date` # [not](a link)
>     four extra spaces at the start

# Code blocks

Backticks:

```json
{ "keep": "# not a heading", "stars": "**not bold**" }
```

Tildes, with text that must not be acted on:

~~~text
<!-- word-exclude-begin -->
Table: not a caption
1. not a step
<!-- pagebreak -->
~~~

Four spaces:

    first line
      second line, two spaces further in

    fourth line, after an empty one

# Tables

| Left | Center | Right | Default |
| :--- | :---: | ---: | --- |
| a | b | c | d |
| **bold** | *italic* | `code` | ~~old~~ |
| [link](https://example.com) | a \| b | `x \| y` | |
Table: Alignment and formatting

Name | Value
--- | ---
No outer bars | 1
Table: No outer bars

| One column |
| --- |
| Only cell |
Table: One column

# Images

![The alt text becomes the caption](../example/images/request-handoff.png)

![Space in the name](<../example/images/exception route.png> "Image title")
Figure: Path in angle brackets

![Defined at the end of the file][route]
Figure: Path defined elsewhere

# Notes

Note: A note with **bold**, `code` and a [link](https://example.com).

Caution: A caution.

Warning: A warning that runs over
two lines in the Markdown file.

# Excluded text

Before.

<!-- word-exclude-begin -->

## This heading must not appear

Neither must [@this-name-does-not-exist] cause a problem, because this text is not checked.

<!-- word-exclude-end -->

Between.

<!-- word-exclude-begin -->
A second block.
<!-- word-exclude-end -->

After.

# Landscape pages

The table below is on a landscape page of its own. The pages before and after it are portrait.

<!-- landscape-begin -->

| Region | Primary site | Backup site | Failover time | Owner | Contact | Queue | Notes |
| --- | --- | --- | --- | --- | --- | --- | --- |
| North | Hall 7 | Hall 2 | 15 minutes | Operations | duty@example.com | NORTH-1 | Needs approval before a test |
Table: Landscape table

<!-- landscape-end -->

<!-- pagebreak -->

# New page

This heading starts a new page.

[site]: https://example.com/defined
[route]: ../example/images/exception%20route.png

# Mermaid figures

See [@request-review].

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
    TEAM-->>USER: Confirm
  end
```
Figure: Request review

1. Submit the draft.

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
       USER->>TEAM: Submit draft
       TEAM-->>USER: Confirm
     end
   ~~~
   Figure: Draft submission

2. Check the response.

<!-- landscape-begin -->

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
    USER->>TEAM: Return changes
    TEAM-->>USER: Confirm
  end
```
Figure: Returned changes

<!-- landscape-end -->

````markdown
```mermaid
flowchart TD
  A --> B
```
````
