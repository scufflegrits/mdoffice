---
Template: erDiagram
Standard: mermaid-standard-r2.5.1.md
Updated: 2026-12-05
Tested: clean on GitHub (Mermaid 12.3.0) and in VS Code 1.149.0 (Mermaid 12.2.0), 2026-12-05; see eval/FINDINGS.md
Rules: MMD-FM-01 to 06, MMD-LAYOUT-01, 06, MMD-SRC-01, MMD-STY-05, MMD-TYPE-01
---

# ER diagram template

Use for database schemas and inventories. Copy the whole block, then replace the
example: sites hold racks, racks hold hosts, hosts run services.

```mermaid
---
config:
  # The only built-in theme meant to be customized.
  theme: base
  # Stabilize the shape contract; Mermaid 12 defaults to neo.
  look: classic
  # Dagre keeps cardinality markers clear of relationship labels; ELK lets a
  # label cover a marker on short lines (MMD-LAYOUT-01).
  layout: dagre
  # Opaque relationship labels on dark pages (the default is translucent gray).
  themeCSS: ".labelBkg, .edgeLabel { background-color: white; }"
  # Full light set for entities, attribute rows, and relationship lines.
  themeVariables:
    darkMode: false
    background: "#ffffff"
    primaryColor: "#eff6ff"
    primaryTextColor: "#0f172a"
    primaryBorderColor: "#2563eb"
    mainBkg: "#eff6ff"
    nodeBorder: "#2563eb"
    textColor: "#0f172a"
    lineColor: "#64748b"
    edgeLabelBackground: "#ffffff"
    attributeBackgroundColorOdd: "#ffffff"
    attributeBackgroundColorEven: "#f1f5f9"
---
%% Asset inventory: sites hold racks, racks hold hosts, hosts run services.
%% Replace with the real schema.
erDiagram
  %% 0. White card behind everything, so the diagram reads on a dark page.
  %% Needs Mermaid 11.17.0 or later (MMD-TYPE-01).
  subgraph SG_CARD[" "]
    %% The card repeats the direction, or dagre draws left to right (MMD-LAYOUT-06).
    direction TB
    %% 1. Relationships, parent first, each labelled with a verb.
    SITE ||--o{ RACK : contains
    RACK ||--o{ HOST : mounts
    HOST ||--o{ SERVICE : runs
    HOST }o--o{ VLAN : "member of"
    SERVICE }o--|| OWNER_TEAM : "owned by"

    %% 2. Entities with their keys first.
    SITE {
      string site_code PK
      string city
    }
    RACK {
      string rack_id PK
      string site_code FK
    }
    HOST {
      string hostname PK
      string rack_id FK
      string os_release
    }
    SERVICE {
      string service_id PK
      string hostname FK
      int port
    }
    VLAN {
      int vlan_id PK
      string purpose
    }
    OWNER_TEAM {
      string team_id PK
      string on_call
    }
  end

  %% 3. The card style and its assignment.
  classDef groupCard fill:#ffffff,stroke:none
  class SG_CARD groupCard
```

## Adapt it

1. **Replace the entities** with uppercase names, keys first, marked `PK` and
   `FK`.
1. **Label every relationship with a verb** read from the left entity (`HOST runs SERVICE`); quote labels with spaces.
1. **Keep the `themeCSS` rule** and leave relationship lines at their default
   width: thicker lines enlarge the crow's-foot markers over the labels
   (MMD-TYPE-01).
1. **Keep every entity and relationship inside `SG_CARD`**, the white card
   (MMD-STY-05). The ER `subgraph` needs Mermaid 11.17.0 or later; on 11.16.1
   the whole block fails to render. GitHub (12.3.0) and VS Code 1.144 or later
   (11.17.2 and up) render it.
1. **Render and check** (MMD-VER-01 to 04).

## Checks for this type

- The whole diagram sits on white on `#0d1117`.
- Cardinality markers are visible, whole, and not covered by a relationship
  label: the render check reports a covered marker as `LOOK`.
- 0 crossings under the declared engine: dagre, or ELK where its reason is in a
  front-matter comment (MMD-LAYOUT-03).
- The drawing runs top to bottom: `SG_CARD` declares `direction TB`
  (MMD-LAYOUT-06).
