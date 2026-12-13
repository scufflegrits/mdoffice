---
Template: classDiagram
Standard: mermaid-standard-r2.5.1.md
Updated: 2026-12-05
Tested: clean on GitHub (Mermaid 12.3.0) and in VS Code 1.149.0 (Mermaid 12.2.0); see eval/FINDINGS.md
Rules: MMD-FM-01 to 06, MMD-LAYOUT-01, 13, MMD-ID-01, MMD-SRC-01, MMD-STY-07, MMD-TYPE-02
---

# Class diagram template

Use for data models, object structures, and type hierarchies. Copy the whole
block, then replace the example: backup jobs, their schedules, retention
policies, targets, and snapshots.

```mermaid
---
config:
  # The only built-in theme meant to be customized.
  theme: base
  # Stabilize the shape contract; Mermaid 12 defaults to neo.
  look: classic
  layout: elk
  # Opaque cardinality labels with dark text. The namespace is the white card:
  # its rectangle is filled white with no border, and its title is hidden.
  themeCSS: ".edgeTerminals .edgeLabel p { background-color: white; color: #0f172a; } .cluster rect { fill: #ffffff; stroke: none; } .cluster-label { display: none; }"
  # Full light set for class boxes and relationship lines.
  themeVariables:
    darkMode: false
    background: "#ffffff"
    primaryColor: "#eef2ff"
    primaryTextColor: "#0f172a"
    primaryBorderColor: "#64748b"
    secondaryColor: "#f1f5f9"
    tertiaryColor: "#f8fafc"
    mainBkg: "#eef2ff"
    nodeBorder: "#64748b"
    textColor: "#0f172a"
    titleColor: "#0f172a"
    lineColor: "#64748b"
    edgeLabelBackground: "#ffffff"
    noteBkgColor: "#fefce8"
    noteTextColor: "#0f172a"
    noteBorderColor: "#a16207"
---
%% Backup jobs, their schedules, retention, targets, and snapshots.
%% Replace with the real model.
classDiagram
  %% 0. White card behind every class, so the diagram reads on a dark page.
  %% Presentational only: declare every class inside it (MMD-STY-05).
  namespace SG_CARD {
    %% 1. Classes: an uppercase ID and a quoted display name. Members only where
    %% they help the reader.
    class BACKUP_JOB["Backup job"] {
      +string name
      +run()
    }
    class SCHEDULE["Schedule"]
    class RETENTION["Retention policy"]
    class TARGET["Target"]
    class DISK_TARGET["Disk target"]
    class OBJECT_TARGET["Object store target"]
    class SNAPSHOT["Snapshot"]
  }

  %% 2. Relationships, each with a cardinality and a label that says what it means.
  BACKUP_JOB --> "1" SCHEDULE : runs on
  BACKUP_JOB --> "1" RETENTION : keeps by
  BACKUP_JOB --> "1..*" TARGET : writes to
  BACKUP_JOB *-- "0..*" SNAPSHOT : produces
  SNAPSHOT --> "1" TARGET : stored on

  %% 3. Inheritance, written from parent to child.
  TARGET <|-- DISK_TARGET
  TARGET <|-- OBJECT_TARGET
```

## Adapt it

1. **Replace the classes** with the real model, each with an uppercase ID and a
   quoted display name (MMD-ID-01).
1. **Declare every class inside `namespace SG_CARD`**, the white card
   (MMD-STY-05); relationships stay outside it. Keep the `themeCSS` rules that
   fill it white and hide its title.
1. **Give every association a cardinality and a label** that states the
   relationship; inheritance needs neither.
1. **Keep the `themeCSS` rule** so cardinalities stay readable on dark pages
   (MMD-TYPE-02).
1. **Render and check** (MMD-VER-01 to 04).

## Checks for this type

- The whole diagram sits on white on `#0d1117`, with no namespace title showing.
- Relationship markers (arrowheads, diamonds, triangles) are visible on both
  backgrounds, and each touches the class it belongs to: the render check
  reports one that points away from its class as `LOOK`.
- 0 crossings under the declared engine.
- A composition or aggregation of a class with itself (`*--`, `--*`, `o--`,
  `--o`) makes the diagram use `layout: dagre` (MMD-LAYOUT-13). Any other
  self-relationship can use ELK, but inspect it. If the render check reports a
  collapsed loop (`LOOK`), try dagre and inspect both; explain a switch in
  front matter, or retain and report the best legible result (MMD-LAYOUT-13).
- A self-relationship's loop attaches at both ends, its diamond or arrowhead is
  visible, and each multiplicity sits by its own end of the loop, apart from
  the other. Run the render check with `--version 11.16.1` too, and report a
  loop segment through another class (`CHECK`) or clipping its corner (`LOOK`).
