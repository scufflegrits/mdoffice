---
Template: flowchart
Standard: mermaid-standard-r2.5.1.md
Updated: 2026-12-05
Tested: clean on GitHub (Mermaid 12.3.0) and in VS Code 1.149.0 (Mermaid 12.2.0); see eval/FINDINGS.md
Rules: MMD-FM-01 to 06, MMD-LAYOUT-01, 05 to 10, MMD-ID-01 to 07, MMD-SRC-01, MMD-STY-01 to 06
---

# Flowchart template

Use for topology, architecture, workflow, and pipeline diagrams. Copy the whole
block, then replace the example content: two sites joined by a carrier network,
with a management path and a planned backup server. The structure, front matter,
and class section are the template; the devices are placeholders.

```mermaid
---
# Explicit class colors at the bottom supplement the theme; changing only
# the theme will not recolor those classes. Light default: export on white.
# Dark canvas only on request: MMD-STY-03.
config:
  # The only built-in theme meant to be customized.
  theme: base
  # Stabilize the selector/shape contract; Mermaid 12 defaults to neo.
  look: classic
  # ELK is the default; also check a dagre copy, which Mermaid 11 hosts
  # without ELK draw instead. No curve is set: ELK ignores it.
  layout: elk
  # Hex colors are quoted: an unquoted # starts a YAML comment.
  # Set every variable the diagram relies on: hosts such as VS Code pass their
  # own theme colors, and front matter overrides only the keys it names.
  themeVariables:
    darkMode: false
    background: "#ffffff"
    primaryColor: "#eff6ff"
    primaryTextColor: "#0f172a"
    primaryBorderColor: "#2563eb"
    secondaryColor: "#f1f5f9"
    tertiaryColor: "#f8fafc"
    mainBkg: "#eff6ff"
    nodeBorder: "#2563eb"
    textColor: "#0f172a"
    titleColor: "#0f172a"
    lineColor: "#64748b"
    edgeLabelBackground: "#ffffff"
    clusterBkg: "#f8fafc"
    clusterBorder: "#64748b"
    noteBkgColor: "#fefce8"
    noteTextColor: "#0f172a"
    noteBorderColor: "#a16207"
  flowchart:
    nodeSpacing: 35
    rankSpacing: 55
---
%% Two sites joined by a carrier network, with a management path and a
%% planned backup server. Replace with verified topology before use.
flowchart TB
  %% 0. White card behind everything, so the diagram reads on a dark page.
  %% Presentational only: it carries no ownership or network meaning.
  subgraph SG_CARD[" "]
    %% Repeat the flowchart's direction: dagre turns a wrapper without one.
    direction TB

    %% 1. Ownership: declare each full node label once inside its site.
    %% Change quoted labels freely; keep IDs stable for edges and class assignments.
    %% SG_ identifies a boundary, not another device or a security guarantee.
    subgraph SG_SITE_A["Site A - application services"]
      SITE_A_ADMIN_01["Admin workstation"]
      SITE_A_SW_01["Access switch"]
      SITE_A_FW_01["Edge firewall / router"]
      SITE_A_APP_01["Application server"]
      SITE_A_DB_01[("Application database")]
    end

    %% The carrier is outside both sites; its internal topology is out of scope.
    WAN_CARRIER["Carrier network"]

    subgraph SG_SITE_B["Site B - backup services"]
      SITE_B_FW_01["Edge firewall / router"]
      SITE_B_SW_01["Access switch"]
      SITE_B_BACKUP_01["Backup server - PLANNED"]
    end

    %% Legend swatches reuse the device role classes below. No invisible chain:
    %% under dagre a chain stretched the legend across every rank; without one
    %% the swatches packed compactly under both engines.
    subgraph SG_LEGEND["Node roles"]
      direction TB
      LEGEND_NETWORK["Network"]
      LEGEND_SERVER["Server"]
      LEGEND_STORAGE[("Storage")]
      LEGEND_OPERATOR["Operator"]
      LEGEND_EXTERNAL["External"]
    end

    %% 2. Data path: solid double arrows mean bidirectional connectivity.
    %% Labels describe link purpose, not measured speed or verified access policy.
    %% Name edges that share styles; names survive unrelated edge insertions.
    %% Each chain is written from inside a site toward the carrier, so both WAN
    %% links leave through the bottom of their site and never cross a site title.
    SITE_A_APP_01 edge_site_a_app_sw_data@<-->|"Service network"| SITE_A_SW_01
    SITE_A_DB_01 edge_site_a_db_sw_data@<-->|"Database network"| SITE_A_SW_01
    SITE_A_SW_01 edge_site_a_sw_fw_data@<-->|"LAN transit"| SITE_A_FW_01
    SITE_A_FW_01 edge_site_a_fw_carrier_data@<-->|"Site A uplink"| WAN_CARRIER
    SITE_B_FW_01 edge_site_b_fw_carrier_data@<-->|"Site B uplink"| WAN_CARRIER
    SITE_B_SW_01 edge_site_b_sw_fw_data@<-->|"LAN transit"| SITE_B_FW_01

    %% 3. Logical management path: dotted arrow identifies the initiating host.
    %% It does not imply a separate cable or the absence of return traffic.
    SITE_A_ADMIN_01 edge_site_a_admin_fw_management@-.->|"HTTPS / SSH management"| SITE_A_FW_01

    %% 4. Planned connection: the dashed line and label both indicate future work.
    %% Do not imply that backups already run merely because this node is present.
    SITE_B_BACKUP_01 edge_site_b_backup_sw_planned@---|"Planned attachment"| SITE_B_SW_01
  end

  %% 5. Layout helpers: none are needed here. Add them only after rendering.
  %% Keep any future ~~~ links in the owning group, name them layout_*, and
  %% assign classDef layoutOnly opacity:0 if global strokes make them visible.
  %% A layout link must never substitute for an actual prerequisite or data path.

  %% 6. Node roles: pale fill, dark text (8.7:1 or better), mid-tone border.
  %% Status is separate below; role classes deliberately leave dash patterns unset.
  classDef nodeNetwork fill:#eff6ff,stroke:#2563eb,color:#1e3a8a,stroke-width:2px
  classDef nodeServer fill:#f0fdfa,stroke:#0f766e,color:#134e4a,stroke-width:2px
  classDef nodeStorage fill:#f5f3ff,stroke:#7c3aed,color:#4c1d95,stroke-width:2px
  classDef nodeOperator fill:#ecfeff,stroke:#0e7490,color:#164e63,stroke-width:2px
  classDef nodeExternal fill:#f1f5f9,stroke:#64748b,color:#1e293b,stroke-width:2px

  %% Status changes the border pattern without replacing the server's role colors.
  %% When commissioned, remove both this class assignment and the PLANNED label.
  classDef statePending stroke-dasharray:6 4

  %% Edge meaning: preserve labels and patterns so meaning does not rely on color.
  %% Mid-tone strokes stay 3:1 or better on white and on a #0d1117 dark page.
  classDef edgeData stroke:#64748b,stroke-width:2px
  classDef edgeManagement stroke:#0e7490,stroke-width:2px
  classDef edgePlanned stroke:#b45309,stroke-width:2px,stroke-dasharray:6 4
  classDef groupCard fill:#ffffff,stroke:none
  classDef groupSite fill:#f8fafc,stroke:#64748b,stroke-width:1px
  classDef groupLegend fill:#ffffff,stroke:#64748b,stroke-width:1px

  %% 7. Assignments: keep these synchronized when deleting or renaming elements.
  %% A node may have a role and a status, each in its own class statement.
  class SITE_A_SW_01,SITE_A_FW_01,SITE_B_FW_01,SITE_B_SW_01 nodeNetwork
  class SITE_A_APP_01,SITE_B_BACKUP_01 nodeServer
  class SITE_A_DB_01 nodeStorage
  class SITE_A_ADMIN_01 nodeOperator
  class WAN_CARRIER nodeExternal
  class SITE_B_BACKUP_01 statePending
  class SG_CARD groupCard
  class SG_SITE_A,SG_SITE_B groupSite
  class LEGEND_NETWORK nodeNetwork
  class LEGEND_SERVER nodeServer
  class LEGEND_STORAGE nodeStorage
  class LEGEND_OPERATOR nodeOperator
  class LEGEND_EXTERNAL nodeExternal
  class SG_LEGEND groupLegend

  class edge_site_a_app_sw_data,edge_site_a_db_sw_data,edge_site_a_sw_fw_data edgeData
  class edge_site_a_fw_carrier_data,edge_site_b_fw_carrier_data,edge_site_b_sw_fw_data edgeData
  class edge_site_a_admin_fw_management edgeManagement
  class edge_site_b_backup_sw_planned edgePlanned
```

**Legend:** solid double arrows show bidirectional data connectivity; the dotted
arrow shows management initiation; the dashed line shows a planned attachment. Line
patterns carry the meaning, so it survives without color. The backup server's dashed
border and `PLANNED` label describe its status, not its role. Site boxes group
ownership; they do not establish network isolation.

## Adapt it

1. **Replace the topology** with verified nodes and relationships. Keep the ID
   pattern (`SCOPE_ROLE_NN`, MMD-ID-01) and one `subgraph SG_*` per ownership
   boundary (MMD-LAYOUT-08).
1. **Keep everything inside `SG_CARD`**, which repeats `direction TB`
   (MMD-STY-05, MMD-LAYOUT-06).
1. **Write each edge from inside its group outward** (MMD-LAYOUT-07), give
   styled edges an `edge_` ID (MMD-ID-03), and label them with what differs
   (MMD-REL-07).
1. **Draw failures and replies as edges.** A path that ends in a failure or a
   reply goes back to the node that receives it as a labelled edge, not as an
   outcome node, with a failure class such as
   `classDef edgeFailure stroke:#dc2626,stroke-width:2px,stroke-dasharray:6 4`
   (MMD-LAYOUT-12; outcome nodes beside a hub put edges through nodes under
   dagre).
1. **Keep only the classes you use,** and update every `class` line when you add,
   rename, or delete an element (MMD-STY-01). Keep the legend's swatches in step
   with the role classes (MMD-STY-06); delete the legend if the diagram uses
   three node classes or fewer.
1. **Render and check** (MMD-VER-01 to 04). If an edge runs through a group
   title, apply MMD-LAYOUT-09.

## Checks for this type

- Every node and edge is inside `SG_CARD`; `SG_CARD` has `direction TB`.
- Every edge label sits on white, its background as well as its text: a
  wrapped label's background is wider than its words. The render check reports
  either outside the card as `LOOK`. If an inner `SG_BODY` does not contain a
  label, shorten or wrap the label and inspect the result (MMD-STY-05).
- No `:::`, no `linkStyle` indexes, no bare `%%` lines.
- 0 crossings, 0 edges through nodes, 0 edges through titles under ELK, and
  readable in a dagre copy.
- A hub (one node exchanging with three or more nodes in another group) draws
  its replies and failures as edges, keeps its spokes on one side and its other
  neighbours on the other, and carries a reply to one spoke on that spoke's
  exchange. Its dagre copy and a `--version 11.16.1` run show no edges through
  nodes and no label overlaps (MMD-LAYOUT-12).
