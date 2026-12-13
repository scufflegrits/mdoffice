---
Title: Mermaid diagram standard
Version: r2.5.1
Updated: 2026-12-06
Status: current
Audience: AI agents that generate or edit Mermaid diagrams in this repository
Applies to: flowchart, stateDiagram-v2, classDiagram, erDiagram, sequenceDiagram
Tested on:
  - GitHub, Mermaid 12.3.0 (2026-12-04)
  - VS Code 1.149.0 Markdown preview, Mermaid 12.2.0
  - VS Code 1.144.0 Markdown preview, Mermaid 11.17.2 with ELK
  - Mermaid 11.16.1 without ELK (fallback hosts)
Rationale: mermaid-best-practices-r1.1.10.md
Evidence:
  - eval/FINDINGS.md
  - eval/matrix/TEST-MATRIX.md
---

# Mermaid diagram standard

This file is the standard for every new Mermaid diagram in this repository. It
says what to do. Why each rule exists, and the measurements behind it, are in
the [rationale guide](mermaid-best-practices-r1.1.10.md); each rule links to its
section there. When the two disagree, this file wins and the guide is corrected.

## How to use this standard

- **Rules have IDs** (`MMD-LAYOUT-01`). Cite the ID when you explain a choice or
  report a failure. Rule IDs are never reused; a retired rule keeps its ID and is
  marked retired.
- **Levels:** MUST is required. SHOULD is required unless the diagram's front
  matter or header comment records why not. MAY is a permitted option.
- **Check** says how a rule is verified: `lint` (from the source text), `render`
  (from a rendered drawing), or `review` (by reading the diagram against its
  source of truth).
- **Modes:** by default every diagram is linted, rendered, inspected, and
  reviewed for meaning. In **lint-only mode** the render and the inspection
  are left to the user: the user asks for it (to save time or tokens), or no
  renderer can run here. The lint and the meaning review still apply in full
  (MMD-VER-01, MMD-VER-07).
- **Scope:** apply the rules to diagrams you create or were asked to edit. Do not
  convert untouched diagrams; mention what you noticed instead (MMD-GEN-02).
- **Changing a rule** needs evidence: a test in `eval/tests/` and an entry in `eval/FINDINGS.md`, a lesson in
  the rationale guide, then the rule change here with a version bump.

## Rule summary

| Area | IDs | Covers |
| -- | -- | -- |
| General | MMD-GEN-01 to 02 | Self-contained blocks, scope of a change |
| Front matter | MMD-FM-01 to 06 | Position, required keys, colors, comments |
| Layout | MMD-LAYOUT-01 to 14 | Engine per type, direction, edge order, grouping, titles, helpers, the dagre fallback, self-loops |
| Naming | MMD-ID-01 to 07 | Node, subgraph, edge, and class names |
| Source | MMD-SRC-01 to 06 | Block order, formatting, comments |
| Relationships | MMD-REL-01 to 08 | Arrows, labels, meaning |
| Styles | MMD-STY-01 to 09 | Classes, palette, contrast, card, legend, emoji |
| Diagram types | MMD-TYPE-01 to 04 | ER, class, sequence, state specifics |
| Verification | MMD-VER-01 to 08 | Linting, rendering, targets, review, reporting |

## General

### MMD-GEN-01: Keep every diagram self-contained

**MUST** · Check: review · Why: [configuration](mermaid-best-practices-r1.1.10.md#configuration)

Put the diagram's whole configuration (theme, layout, palette, CSS) in its own
YAML front matter. Do not rely on an external `--configFile`, theme JSON, or
host settings.

### MMD-GEN-02: Change only what you were asked to change

**MUST** · Check: review · Why: [do not widen the change](mermaid-best-practices-r1.1.10.md#6-do-not-widen-the-change)

Apply this standard to the diagrams you create or were asked to edit. Leave
older class names, init directives, and formatting in other diagrams alone, and
mention them in your report.

## Front matter

### MMD-FM-01: Start the block with the front matter

**MUST** · Check: lint · Why: [front matter](mermaid-best-practices-r1.1.10.md#front-matter)

The opening `---` is the block's first line. Nothing goes above it, not even a
`%%` comment.

### MMD-FM-02: Set `theme`, `look`, and `layout` explicitly

**MUST** · Check: lint · Why: [front matter](mermaid-best-practices-r1.1.10.md#front-matter)

Set `theme: base` and `look: classic`. Set `layout` as MMD-LAYOUT-01 and
MMD-LAYOUT-02 require. Mermaid 12 changed all three defaults, and hosts differ
in what they fill in.

### MMD-FM-03: Quote six-digit hex colors in `themeVariables`

**MUST** · Check: lint · Why: [color formats](mermaid-best-practices-r1.1.10.md#color-formats-and-background-decisions)

Write color-related theme variables as `"#RRGGBB"`, quoted. An unquoted `#`
starts a YAML comment and silently drops the value. Booleans such as `darkMode`
stay unquoted.

### MMD-FM-04: Set every theme variable the diagram relies on

**MUST** · Check: lint · Why: [front matter](mermaid-best-practices-r1.1.10.md#front-matter)

Copy the whole `themeVariables` set from the template for the diagram's type;
each type uses a different set (sequence diagrams use actor and signal colors,
ER diagrams attribute-row colors). VS Code passes its own theme colors for any
key you leave out, so a partial set can give dark boxes or light text.

### MMD-FM-05: Indent with two spaces and explain settings with `#` comments

**MUST** · Check: lint · Why: [formatting](mermaid-best-practices-r1.1.10.md#formatting)

Two spaces per level, never tabs. Put a `#` comment above any setting whose
reason is not obvious, including every deviation from a template.

### MMD-FM-06: Use one configuration form

**MUST** · Check: lint · Why: [the init directive](mermaid-best-practices-r1.1.10.md#fallback-the-init-directive)

Use front matter, not `%%{init: ...}%%`, and never both in one block. Use the
init directive only for a host older than Mermaid 10.5, with the reason in a
comment.

## Layout

### MMD-LAYOUT-01: Use `layout: elk` for flowchart, class, and state diagrams, and `layout: dagre` for ER diagrams

**MUST** · Check: lint · Why: [layout engine](mermaid-best-practices-r1.1.10.md#layout-engine-elk-or-dagre)

ELK gave no crossings and no edges through nodes on every flowchart, class, and
state test diagram on GitHub and in VS Code. On ER diagrams, ELK put each
relationship label over the cardinality marker at one end of a short line (5 of
5 in the template); dagre left every marker clear, with no crossings. The
exceptions are MMD-LAYOUT-03, 04, 13, and 14.

### MMD-LAYOUT-02: Set no `layout` on other diagram types

**MUST** · Check: lint · Why: [diagram-type styling](mermaid-best-practices-r1.1.10.md#diagram-type-styling-and-minimal-light-examples)

Sequence, mindmap, block, and other types do not use the layout engines.
Forcing `layout: elk` on a mindmap crashed Mermaid 12.2.0.

### MMD-LAYOUT-03: Use the other engine only with a recorded reason

**MUST** · Check: lint · Why: [when dagre is worth keeping](mermaid-best-practices-r1.1.10.md#when-dagre-is-worth-keeping)

Switch a flowchart, class, or state diagram to dagre when it depends on a
subgraph's `direction` (ELK ignores it) or when dagre draws it better after
rendering both. Switch an ER diagram to ELK only when ELK draws it better and
the render check reports no covered marker. Put the reason in a front-matter
comment.

### MMD-LAYOUT-04: Use dagre for a state diagram that must render without ELK

**SHOULD** · Check: review · Why: [state diagrams](mermaid-best-practices-r1.1.10.md#state-diagrams)

A state diagram with `layout: elk` fails to render on Mermaid 11 without ELK
(11.4.0 to 11.17.2). GitHub and VS Code load ELK. When the diagram must also
render on such a host, use `layout: dagre` and split out any composite a
transition runs through.

### MMD-LAYOUT-05: Draw top to bottom

**SHOULD** · Check: lint · Why: [direction](mermaid-best-practices-r1.1.10.md#direction-top-to-bottom-by-default)

Use `flowchart TB`. Use `LR` only for a short linear chain or a subject that
runs left to right, such as a timeline or bracket. A state block that holds a
self-transition is laid out left to right (MMD-LAYOUT-14).

### MMD-LAYOUT-06: Repeat the diagram's direction in every wrapper subgraph

**MUST** · Check: lint · Why: [page-level patterns](mermaid-best-practices-r1.1.10.md#page-level-patterns)

A wrapper such as `SG_CARD` declares the same `direction` as the flowchart, and
an ER card declares `direction TB` (or the ER diagram's own `direction`).
Without it, dagre and any host that falls back to dagre turn the drawing 90°.

### MMD-LAYOUT-07: Write edges from inside a group outward, and source to sink

**SHOULD** · Check: review · Why: [layout](mermaid-best-practices-r1.1.10.md#layout)

Write `SITE_FW_01 <--> INTERNET`, not `INTERNET <--> SITE_FW_01`. The first
node of an edge is ranked above the second, so this keeps shared nodes outside
the groups.

### MMD-LAYOUT-08: Put every node in the group that owns it

**SHOULD** · Check: review · Why: [layout](mermaid-best-practices-r1.1.10.md#layout)

An ungrouped node lands where long edges pass. Group a node only where the
group's meaning is true for it: a site box claims ownership, not isolation.

### MMD-LAYOUT-09: Keep edges out of group titles

**MUST** · Check: render · Why: [layout](mermaid-best-practices-r1.1.10.md#layout)

When an edge entering a group runs through its title, use one of two fixes,
both verified on GitHub and in VS Code:

- **Leave the group untitled** (`SG_DEPLOY[" "]`) and name it in a node label or
  the legend. Works on every host tested.
- **Pad the title on one side** with 20 to 24 `#nbsp;` entities
  (`SG_DEPLOY["Deploy#nbsp;#nbsp;...#nbsp;"]`), which moves the visible text away
  from an edge entering at the center. Use it only when every entering edge
  arrives on the same side. Some third-party editors show the entities as literal
  text.

### MMD-LAYOUT-10: Use invisible links sparingly and label them as layout

**MUST** · Check: lint · Why: [layout](mermaid-best-practices-r1.1.10.md#layout)

Render first; add a `~~~` link only to fix a placement you have seen. Give it a
`layout_` ID, keep it inside the owning group, and assign `layoutOnly`. Never
use one in place of a real relationship. Build legends without chains.

### MMD-LAYOUT-11: Split a diagram that stays tangled

**SHOULD** · Check: render · Why: [too many edges](mermaid-best-practices-r1.1.10.md#when-a-graph-has-too-many-edges)

If the rules above leave crossings, draw the shape (one node per group, edges
between groups) and put the detail in a table, and say which is authoritative.

### MMD-LAYOUT-12: Draw a hub's outcomes on edges, so the dagre copy stays clean

**SHOULD** · Check: render · Why: [hubs under dagre](mermaid-best-practices-r1.1.10.md#hubs-under-dagre-outcomes-on-edges)

Hosts without ELK draw flowcharts with dagre (Mermaid 11 without the ELK
loader, such as SharePoint Mermaid web parts). A hub is one node that exchanges
with three or more nodes (its spokes) in another group. In a hub:

- Draw the replies and failures that end a path as labelled edges, not as nodes
  in the hub's group.
- Put the spokes on one side of the hub and its other neighbours (a datastore,
  the node that queries it) on the other. Write every spoke exchange in the same
  direction; the first node of an edge ranks above the second (MMD-LAYOUT-07).
  If the edges enter the spokes' group from above, leave it untitled
  (MMD-LAYOUT-09).
- Carry a reply to one spoke on that spoke's exchange label, not on an edge of
  its own back to it.

The render check's dagre copy, and a run with `--version 11.16.1`, should show
no edges through nodes and no label overlaps. Edges that meet at a shared end
are reported apart and are not crossings. Evidence: `eval/tests/09`, `10`, and `11`, and variants
`09b`, `10b`, `11b`, and `11c`.

### MMD-LAYOUT-13: Use dagre for a class composition or aggregation with itself

**MUST** · Check: lint, render · Why: [class self-relationships](mermaid-best-practices-r1.1.10.md#class-self-relationships-dagre-for-a-diamond)

Under ELK, a class composition or aggregation with itself (`*--`, `--*`,
`o--`, or `--o`, such as a route that owns child routes) gets a loop whose
diamond points away from the class, so the loop looks unattached: 13 of 13 on
Mermaid 12.3.0. Set `layout: dagre`, with the reason in a front-matter comment
(MMD-LAYOUT-03). The render check reports the marker as `LOOK`.

A self-relationship with no diamond (`--`, `-->`, `<--`, `<-->`, `..`, `..>`)
drew attached under ELK in 13 of 13, but attachment alone does not establish
that the loop is legible. Inspect the screenshot: the render check can report
a collapsed loop as `LOOK`, including for a loop without a marker.

**SHOULD** · Check: render: If a class loop is collapsed, try dagre and inspect
both renderings. If dagre is better, use it and explain the choice in front
matter; if it introduces another defect, retain and report the best legible
rendering.

On Mermaid 11 without ELK, dagre draws a self-relationship as three segments,
which can run through or clip another class. Run the render check with
`--version 11.16.1` and report a segment it flags (`CHECK` through a class,
`LOOK` for a clip). Evidence: `eval/tests/21`, `25`, and variant `21b`.

### MMD-LAYOUT-14: Lay out a state self-transition's block left to right

**MUST** · Check: lint, render · Why: [state self-transitions](mermaid-best-practices-r1.1.10.md#state-self-transitions-left-to-right)

Under ELK, a state that transitions to itself in a block laid out top to
bottom is drawn with a stub, 11 by 5 px, instead of a loop: 7 of 7 on Mermaid
12.3.0. With `direction LR` in the block that holds the state (its composite,
or the diagram's top level), the loop showed in 5 of 5. Setting it on an outer
block does not help. Inside a parallel region no direction helped (3 of 3):
use `layout: dagre` there, with the reason in a front-matter comment. Dagre
drew every loop. The render check reports a stub as `LOOK` (loop collapsed).
Evidence: `eval/tests/26`.

## Naming

### MMD-ID-01: Name nodes in uppercase by scope, role, and number

**MUST** · Check: lint · Why: [naming](mermaid-best-practices-r1.1.10.md#naming)

`SITE_A_SW_01`: ASCII letters, digits, and underscores, starting with a letter.
Never `end`, never order-based names such as `node1`. Keep an ID stable when
its label changes.

### MMD-ID-02: Prefix subgraph IDs with `SG_`

**MUST** · Check: lint · Why: [naming](mermaid-best-practices-r1.1.10.md#naming)

`SG_SITE_A`, `SG_LEGEND`, `SG_CARD`. State composites follow the same rule.

### MMD-ID-03: Name styled edges `edge_` in lowercase, and layout links `layout_`

**MUST** · Check: lint · Why: [naming](mermaid-best-practices-r1.1.10.md#naming)

`edge_site_a_sw_rtr_data`: endpoint roles, then a purpose suffix when two edges
share endpoints. Give an ID only to an edge that needs a class or reference.
Never use `[ ] ( ) { } |` in an edge ID.

### MMD-ID-04: Prefix annotation nodes by purpose

**MUST** · Check: review · Why: [naming](mermaid-best-practices-r1.1.10.md#naming)

`LEGEND_`, `RULE_`, or `NOTE_`, so they are never mistaken for entities.

### MMD-ID-05: Define each node's label once and keep IDs distinct

**MUST** · Check: lint · Why: [review before sharing](mermaid-best-practices-r1.1.10.md#review-before-sharing)

Node, subgraph, and edge IDs never collide within a block.

### MMD-ID-06: Prefix class names by what they style

**MUST** · Check: lint · Why: [naming](mermaid-best-practices-r1.1.10.md#naming)

`node` for roles, `state` for statuses, `edge` for connections, `group` for
subgraphs, each followed by camelCase meaning (`nodeServer`, `statePending`,
`edgeData`, `groupSite`); `layoutOnly` for layout helpers. Name by meaning, not
paint.

### MMD-ID-07: Style edges by ID, not by `linkStyle` index

**MUST** · Check: lint · Why: [naming](mermaid-best-practices-r1.1.10.md#naming)

Use `A edge_a_b@--> B` with `class edge_a_b edgeData`. `linkStyle default` is
allowed for a baseline. Edge IDs need Mermaid 11.5.0 or later; for an older
host, record the constraint in a comment.

## Source

### MMD-SRC-01: Order the block

**MUST** · Check: lint · Why: [source organization](mermaid-best-practices-r1.1.10.md#source-organization)

1. Front matter.
1. A header comment: what the diagram shows, and how to update it if it is
   edited repeatedly.
1. The declaration and direction.
1. Subgraphs and node declarations.
1. Meaningful connections, grouped by path.
1. Layout-only connections, commented.
1. `classDef` statements: node roles, statuses, edges, groups.
1. `class` assignments, in the same grouping.

### MMD-SRC-02: Format one statement per line

**MUST** · Check: lint · Why: [formatting](mermaid-best-practices-r1.1.10.md#formatting)

Two-space indentation, no tabs, no statement semicolons. `A & B --> C` is
allowed only for unnamed, unlabeled edges.

### MMD-SRC-03: Never leave a bare `%%` line

**MUST** · Check: lint · Why: [comments](mermaid-best-practices-r1.1.10.md#comments)

Use `%% ---` as a separator. A bare `%%` before the declaration is a parse
error.

### MMD-SRC-04: Comment intent, not syntax

**SHOULD** · Check: review · Why: [comments](mermaid-best-practices-r1.1.10.md#comments)

Explain layout constraints and unusual relationships in `%%` comments on their
own lines.

### MMD-SRC-05: Keep `;` out of sequence message text

**MUST** · Check: lint · Why: [formatting](mermaid-best-practices-r1.1.10.md#formatting)

Message text cannot be quoted, so `;` ends the statement. Use a comma or "then".

### MMD-SRC-06: Balance `subgraph` and `end`

**MUST** · Check: lint · Why: [review before sharing](mermaid-best-practices-r1.1.10.md#review-before-sharing)

A misplaced `end` silently nests one group inside another.

## Relationships

### MMD-REL-01: Quote every displayed label

**MUST** · Check: lint · Why: [labels and relationships](mermaid-best-practices-r1.1.10.md#labels-and-relationships)

Quote labels wherever the syntax allows it: flowchart node, subgraph, and edge
labels (`["Edge firewall"]`, `|"WAN uplink"|`), state names
(`state "Running" as SVC_RUNNING`), class display names
(`class CHECK["Check"]`), and ER relationship labels with spaces
(`: "member of"`). State transition labels, class relationship labels, and
sequence message text cannot be quoted; they are bare text after `:`, so keep
`;` out of them (MMD-SRC-05). Use `<br/>` for intentional line breaks.

### MMD-REL-02: Choose arrows by meaning and explain them in a legend

**MUST** · Check: review · Why: [labels and relationships](mermaid-best-practices-r1.1.10.md#labels-and-relationships)

`-->` directional flow, `<-->` two-way communication, `---` association,
`-.->` management or initiation, a dashed edge class for planned work. Line
patterns carry the meaning, so it survives without color.

### MMD-REL-03: Merge opposite arrows that are one relationship

**MUST** · Check: review · Why: [one edge per relationship](mermaid-best-practices-r1.1.10.md#one-edge-per-relationship)

Use one two-way edge with both directions in the label. Keep two edges only
when the directions differ in meaning, timing, or protocol.

### MMD-REL-04: Route alternatives through the same shared hops

**MUST** · Check: review · Why: [alternative paths](mermaid-best-practices-r1.1.10.md#alternative-paths)

Fan out only where the routes differ, and number labels when order matters
(`"1 preferred"`).

### MMD-REL-05: Point arrows from what is consumed to what consumes it

**MUST** · Check: review · Why: [direction of configuration](mermaid-best-practices-r1.1.10.md#direction-of-configuration-and-dependency)

`POLICY --> SERVER`, labelled with what flows.

### MMD-REL-06: Keep labels true

**MUST** · Check: review · Why: [labels must stay true](mermaid-best-practices-r1.1.10.md#labels-must-stay-true)

Call a component optional only if the reader can leave it out entirely.

### MMD-REL-07: Do not repeat a label on neighboring edges

**MUST** · Check: lint · Why: [do not repeat a label](mermaid-best-practices-r1.1.10.md#do-not-repeat-a-label-on-neighboring-edges)

Make each label say what differs, or label one edge and explain the pattern in
the legend.

### MMD-REL-08: Aim an edge at a subgraph only for a group-level relationship

**MAY** · Check: review · Why: [labels and relationships](mermaid-best-practices-r1.1.10.md#labels-and-relationships)

An edge to `SG_` claims a relationship with the group, not with each member.

## Styles

### MMD-STY-01: Assign classes only with `class` statements at the bottom

**MUST** · Check: lint · Why: [assign classes](mermaid-best-practices-r1.1.10.md#assign-classes-with-class-statements)

No inline `:::`. Give an element two classes with two statements; never
`class A c1,c2`. Every assignment names an existing element and a defined
class.

### MMD-STY-02: Keep role and status in separate classes

**MUST** · Check: review · Why: [role and status](mermaid-best-practices-r1.1.10.md#role-and-status)

A role class sets fill and text; a status class such as `statePending` sets the
border pattern. Show status in the label too (`PLANNED`).

### MMD-STY-03: Use the default light palette

**MUST** · Check: lint · Why: [choosing a palette](mermaid-best-practices-r1.1.10.md#choosing-a-palette)

Use the template colors. Use the dark canvas only when asked, and never for a
diagram that may appear on a light page.

### MMD-STY-04: Meet the contrast thresholds

**MUST** · Check: lint · Why: [choosing a palette](mermaid-best-practices-r1.1.10.md#choosing-a-palette)

Lines and borders at least 3:1 against both `#ffffff` and `#0d1117`; text at
least 4.5:1 against its own fill.

### MMD-STY-05: Put every diagram on a white card

**MUST** · Check: lint · Why: [a white card for every diagram type](mermaid-best-practices-r1.1.10.md#a-white-card-for-every-diagram-type)

Mermaid leaves the canvas transparent, and no `themeCSS` rule can paint it, so a
white shape inside the diagram does. Use the card for the diagram's type, as the
templates do. The card is presentational and carries no meaning.

| Type | Card |
| -- | -- |
| flowchart | `subgraph SG_CARD[" "]` holding every node and edge, with the flowchart's `direction` (MMD-LAYOUT-06) and `class SG_CARD groupCard` |
| state | `state " " as SG_CARD { state " " as SG_BODY { ... } }` holding every state and transition, with `class SG_CARD,SG_BODY groupCard` and `themeCSS` that hides `.groupCard rect.outer` |
| class | `namespace SG_CARD { ... }` holding every class, with `themeCSS` that fills `.cluster rect` white and hides `.cluster-label` |
| ER | `subgraph SG_CARD[" "]` holding everything, with `direction TB` (MMD-LAYOUT-06) and `class SG_CARD groupCard`; needs Mermaid 11.17.0 or later |
| sequence | `box rgb(255,255,255)` around all participants, plus a white `rect` around the messages; keep text on the rightmost participant short |

Flowchart, state, and ER cards use `classDef groupCard fill:#ffffff,stroke:none`;
class and sequence diagrams use the native forms in the table instead.

An edge routed around the outside of the drawing can put its label on the
card's edge, half on the dark page; the render check reports it as text outside
the card (`LOOK`). Nest an untitled body wrapper, `SG_BODY`, inside the card
with the same class, as the state template does: it can move the drawing in
from the card's edge, but does not always contain an exterior label. In a
flowchart, give it the flowchart's `direction` too. If a label remains outside,
shorten or wrap it and inspect the resulting drawing.

### MMD-STY-06: Build the legend inside the diagram

**SHOULD** · Check: review · Why: [legends](mermaid-best-practices-r1.1.10.md#legends)

With more than three node classes, add a `SG_LEGEND` of swatch nodes that reuse
the role classes, with no invisible chain. Put it inside the white card
(`SG_CARD`, MMD-STY-05) like every other node, or it sits on the host's page.
Explain edge patterns in a prose legend below the diagram.

### MMD-STY-07: Write `classDef` colors as named CSS colors or unquoted hex

**MUST** · Check: lint · Why: [color formats](mermaid-best-practices-r1.1.10.md#color-formats-and-background-decisions)

`rgb()` and other color functions were rejected by the parser.

### MMD-STY-08: Avoid the `>` combinator in `themeCSS`

**MUST** · Check: lint · Why: [subgraph title size](mermaid-best-practices-r1.1.10.md#subgraph-title-size)

It dropped the whole rule without an error. Use descendant selectors.

### MMD-STY-09: Use emoji only as a cue beside matching text

**SHOULD** · Check: lint · Why: [emoji in labels](mermaid-best-practices-r1.1.10.md#emoji-in-labels)

At most one, at the start of a label, from the vocabulary, with words that say
the same thing. Never in IDs or class names, never arrow emoji, shortcodes, or
multi-part sequences.

## Diagram types

### MMD-TYPE-01: ER diagrams

**MUST** · Check: lint · Why: [ER](mermaid-best-practices-r1.1.10.md#er-headers-compartments-relationships-and-markers)

Set `themeCSS: ".labelBkg, .edgeLabel { background-color: white; }"` so
relationship labels stay opaque. Use the `subgraph` card (MMD-STY-05); it needs
Mermaid 11.17.0 or later, which GitHub and VS Code 1.144 and later have. Do not
thicken relationship lines.

### MMD-TYPE-02: Class diagrams

**MUST** · Check: lint · Why: [class diagrams](mermaid-best-practices-r1.1.10.md#class-diagrams-cardinality-labels-on-dark-pages)

Give cardinality labels an opaque background and dark text with the template's
`themeCSS` rule.

### MMD-TYPE-03: Sequence diagrams

**MUST** · Check: review · Why: [sequence](mermaid-best-practices-r1.1.10.md#sequence-native-controls-and-tested-css)

Put all participants in the white `box` and the messages in a white `rect`
region (MMD-STY-05). Show failure paths with `alt` or `opt` when readers rely
on them.

### MMD-TYPE-04: State diagrams

**MUST** · Check: lint · Why: [state diagrams](mermaid-best-practices-r1.1.10.md#state-diagrams)

Declare states as `state "Label" as STATE_ID`, all inside the `SG_CARD` wrapper
composite (MMD-STY-05). Put parallel regions inside one composite with `--`. Never aim a transition at a state inside a nested
composite; aim it at the composite. Avoid nested composites inside parallel
regions.

## Verification

### MMD-VER-08: Lint every block before rendering it

**MUST** · Check: review · Why: [the linter](tools/README.md)

Run `python3 tools/lint_mermaid.py FILE` and fix every MUST finding
before rendering. It checks every rule marked `Check: lint` and prints each
failure as `file:line: RULE-ID LEVEL message`. A clean lint does not prove the
diagram renders or means what it should; MMD-VER-01 to 07 still apply.

### MMD-VER-01: Render every block you created or changed

**MUST** · Check: render · Why: [render every block](mermaid-best-practices-r1.1.10.md#2-render-every-block-you-changed)

Run `~/.venv/bin/python tools/render_check.py FILE` (any Python with
Playwright; see the [toolchain setup](mermaid-toolchain-setup-r1.0.2.md)), or open
`tools/render-check.html` with `?github=1` and "as written + elk +
dagre".

**Lint-only mode** is the exception: the user asks for it, keeping the visual
check for themselves, or no renderer can run here (say which). In that mode,
lint every block and fix every MUST finding, review meaning (MMD-VER-05), and
leave MMD-VER-02 to 04 and every rule checked only by rendering to the user,
through the report (MMD-VER-07). Every renderer here, including a parser such
as `mmdc`, needs a browser, so never call a lint or a parse a render.

### MMD-VER-02: Reach zero layout problems under the declared engine

**MUST** · Check: render · Why: [layout](mermaid-best-practices-r1.1.10.md#layout)

0 edges through nodes and 0 edges through title text. 0 crossings. The render
check reports edges that meet where they reach a shared node, such as two
arrows into one end dot, as shared ends, not crossings; confirm them in the
drawing. If no layout you try reaches 0 without changing what the diagram says,
deliver the version that keeps the meaning, and report each remaining crossing
by its two edges and position, and what you tried (MMD-VER-07). Evidence:
`eval/tests/26`.
The dagre copy of a flowchart is judged by MMD-LAYOUT-12, not here.

### MMD-VER-03: Treat any error as a failure

**MUST** · Check: render · Why: [errors that exit 0](mermaid-best-practices-r1.1.10.md#errors-that-exit-0)

`FAILED`, `CHECK` (a negative size), a printed `Error`, or a console error fails
the block even when a picture appears; the render check reports a console error
as `FAILED`. Some editors keep showing the last good
drawing after an error.

### MMD-VER-04: Look at the drawing on white and on `#0d1117`

**MUST** · Check: render · Why: [render every block](mermaid-best-practices-r1.1.10.md#2-render-every-block-you-changed)

A `clean` result does not replace looking: the counts do not see every problem.
Open every `LOOK` render too: label overlaps, text outside the white card
(MMD-STY-05), covered or detached markers, a shallow clip of a node's corner,
or a collapsed loop. If you cannot view images, say the drawing was not inspected.

### MMD-VER-05: Check meaning against the source of truth

**MUST** · Check: review · Why: [review before sharing](mermaid-best-practices-r1.1.10.md#review-before-sharing)

Compare every arrow and transition with the code, configuration, or system, and
with the surrounding prose. Check that the layout kept every node in its group.

### MMD-VER-06: Make images only with a browser

**MUST** · Check: review · Why: [render every block](mermaid-best-practices-r1.1.10.md#2-render-every-block-you-changed)

Deliver SVG from a Mermaid renderer and PNG from a browser render or screenshot.
Never convert the SVG with a non-browser tool: labels disappear.

### MMD-VER-07: Report what you verified

**MUST** · Check: review · Why: [report what you verified](mermaid-best-practices-r1.1.10.md#5-report-what-you-verified)

Name each renderer and Mermaid version, which blocks were rendered or only
parsed, which checks passed, which rule IDs were waived and why, and what you
could not check. In lint-only mode, begin with "Linted, not rendered", then
give the user the visual checks left to them, as the `mermaid-diagram` skill's
lint-only report lists them.

## Templates

Start every new diagram from the template for its type, and load only that one.
Each template follows every rule above and is part of the regression set in
`eval/` (recorded in `eval/matrix/`).

| Diagram type | Template |
| -- | -- |
| `flowchart` | [templates/flowchart.md](templates/flowchart.md) |
| `stateDiagram-v2` | [templates/state.md](templates/state.md) |
| `classDiagram` | [templates/class.md](templates/class.md) |
| `erDiagram` | [templates/er.md](templates/er.md) |
| `sequenceDiagram` | [templates/sequence.md](templates/sequence.md) |

For another diagram type, follow the front matter rules without a `layout` key
(MMD-LAYOUT-02), render it, and record in your report that no template exists.
