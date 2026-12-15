---
title: Infrastructure diagrams
release: 1.0
marking: Example
---

# Site connections diagram

See [@site-connections].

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
flowchart TB
  subgraph SG_CARD[" "]
    direction TB

    subgraph SG_SITE_A["Site A - application services"]
      SITE_A_ADMIN_01["Admin workstation"]
      SITE_A_SW_01["Access switch"]
      SITE_A_FW_01["Edge firewall / router"]
      SITE_A_APP_01["Application server"]
      SITE_A_DB_01[("Application database")]
    end

    WAN_CARRIER["Carrier network"]

    subgraph SG_SITE_B["Site B - backup services"]
      SITE_B_FW_01["Edge firewall / router"]
      SITE_B_SW_01["Access switch"]
      SITE_B_BACKUP_01["Backup server - PLANNED"]
    end

    subgraph SG_LEGEND["Node roles"]
      direction TB
      LEGEND_NETWORK["Network"]
      LEGEND_SERVER["Server"]
      LEGEND_STORAGE[("Storage")]
      LEGEND_OPERATOR["Operator"]
      LEGEND_EXTERNAL["External"]
    end

    SITE_A_APP_01 edge_site_a_app_sw_data@<-->|"Service network"| SITE_A_SW_01
    SITE_A_DB_01 edge_site_a_db_sw_data@<-->|"Database network"| SITE_A_SW_01
    SITE_A_SW_01 edge_site_a_sw_fw_data@<-->|"LAN transit"| SITE_A_FW_01
    SITE_A_FW_01 edge_site_a_fw_carrier_data@<-->|"Site A uplink"| WAN_CARRIER
    SITE_B_FW_01 edge_site_b_fw_carrier_data@<-->|"Site B uplink"| WAN_CARRIER
    SITE_B_SW_01 edge_site_b_sw_fw_data@<-->|"LAN transit"| SITE_B_FW_01

    SITE_A_ADMIN_01 edge_site_a_admin_fw_management@-.->|"HTTPS / SSH management"| SITE_A_FW_01

    SITE_B_BACKUP_01 edge_site_b_backup_sw_planned@---|"Planned attachment"| SITE_B_SW_01
  end


  classDef nodeNetwork fill:#eff6ff,stroke:#2563eb,color:#1e3a8a,stroke-width:2px
  classDef nodeServer fill:#f0fdfa,stroke:#0f766e,color:#134e4a,stroke-width:2px
  classDef nodeStorage fill:#f5f3ff,stroke:#7c3aed,color:#4c1d95,stroke-width:2px
  classDef nodeOperator fill:#ecfeff,stroke:#0e7490,color:#164e63,stroke-width:2px
  classDef nodeExternal fill:#f1f5f9,stroke:#64748b,color:#1e293b,stroke-width:2px

  classDef statePending stroke-dasharray:6 4

  classDef edgeData stroke:#64748b,stroke-width:2px
  classDef edgeManagement stroke:#0e7490,stroke-width:2px
  classDef edgePlanned stroke:#b45309,stroke-width:2px,stroke-dasharray:6 4
  classDef groupCard fill:#ffffff,stroke:none
  classDef groupSite fill:#f8fafc,stroke:#64748b,stroke-width:1px
  classDef groupLegend fill:#ffffff,stroke:#64748b,stroke-width:1px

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
Figure: Site connections

<!-- pagebreak -->

# Session exchange diagram

See [@session-exchange].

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
    participant USER as Admin
    participant IDP as Identity provider
    participant CA as SSH CA
    participant HOST as Linux host
  end

  rect rgb(255,255,255)
    USER->>IDP: Sign in with MFA
    alt MFA accepted
      IDP-->>USER: ID token
      USER->>CA: Request cert with token and public key
      CA->>CA: Check group and principal policy
      break Policy denies the principal
        CA-->>USER: Refused, principal not allowed
      end
      CA-->>USER: Certificate valid 8 hours
      USER->>HOST: SSH with certificate
      HOST->>HOST: Verify certificate
      alt Certificate valid
        HOST-->>USER: Shell session
        loop Every 15 s until the session closes
          USER->>HOST: Keepalive
          HOST-->>USER: Keepalive reply
        end
      else Expired or wrong principal
        HOST-->>USER: Permission denied
      end
    else MFA rejected
      IDP-->>USER: Sign-in failed
    end
    Note over USER,HOST: No long-lived keys are stored on the host
  end
```
Figure: Session exchange

<!-- pagebreak -->

# Backup jobs diagram

See [@backup-jobs].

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
classDiagram
  namespace SG_CARD {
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

  BACKUP_JOB --> "1" SCHEDULE : runs on
  BACKUP_JOB --> "1" RETENTION : keeps by
  BACKUP_JOB --> "1..*" TARGET : writes to
  BACKUP_JOB *-- "0..*" SNAPSHOT : produces
  SNAPSHOT --> "1" TARGET : stored on

  TARGET <|-- DISK_TARGET
  TARGET <|-- OBJECT_TARGET
```
Figure: Backup jobs

<!-- pagebreak -->

# Asset inventory diagram

See [@asset-inventory].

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
erDiagram
  subgraph SG_CARD[" "]
    direction TB
    SITE ||--o{ RACK : contains
    RACK ||--o{ HOST : mounts
    HOST ||--o{ SERVICE : runs
    HOST }o--o{ VLAN : "member of"
    SERVICE }o--|| OWNER_TEAM : "owned by"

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

  classDef groupCard fill:#ffffff,stroke:none
  class SG_CARD groupCard
```
Figure: Asset inventory

<!-- pagebreak -->

# Service lifecycle diagram

See [@service-lifecycle].

```mermaid
---
config:
  # The only built-in theme meant to be customized.
  theme: base
  # Stabilize the shape contract; Mermaid 12 defaults to neo.
  look: classic
  # ELK routes transitions around composites. It fails on Mermaid 11 hosts
  # without ELK; if the diagram must render there, see MMD-LAYOUT-04.
  layout: elk
  # Full light set; hosts such as VS Code pass their own theme colors for any
  # key left out.
  # The card composites draw no border or title strip (MMD-STY-05).
  themeCSS: ".groupCard rect.outer { stroke: none; fill: #ffffff; }"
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
---
stateDiagram-v2
  state " " as SG_CARD {
    state " " as SG_BODY {
      state "Inactive" as SVC_INACTIVE
      state "Starting" as SVC_STARTING
      state "Stopping" as SVC_STOPPING
      state "Failed" as SVC_FAILED

      state "Running" as SG_RUNNING {
        state "Health: OK" as HEALTH_OK
        state "Health: degraded" as HEALTH_DEGRADED
        [*] --> HEALTH_OK
        HEALTH_OK --> HEALTH_DEGRADED: probe fails
        HEALTH_DEGRADED --> HEALTH_OK: probe passes
        --
        state "Load: normal" as LOAD_NORMAL
        state "Load: throttled" as LOAD_THROTTLED
        [*] --> LOAD_NORMAL
        LOAD_NORMAL --> LOAD_THROTTLED: queue over limit
        LOAD_THROTTLED --> LOAD_NORMAL: queue drained
      }

      [*] --> SVC_INACTIVE
      SVC_INACTIVE --> SVC_STARTING: start
      SVC_STARTING --> SG_RUNNING: ready
      SG_RUNNING --> SVC_STOPPING: stop
      SVC_STOPPING --> SVC_INACTIVE: stopped
      SVC_STARTING --> SVC_FAILED: exit before ready
      SG_RUNNING --> SVC_FAILED: crash
      SVC_FAILED --> SVC_STARTING: restart, backoff
      SVC_FAILED --> SVC_INACTIVE: reset-failed
    }
  }

  classDef stateError fill:#fef2f2,stroke:#dc2626,color:#7f1d1d
  classDef stateWarning fill:#fefce8,stroke:#a16207,color:#713f12
  classDef groupCard fill:#ffffff,stroke:none

  class SVC_FAILED stateError
  class HEALTH_DEGRADED,LOAD_THROTTLED stateWarning
  class SG_CARD,SG_BODY groupCard
```
Figure: Service lifecycle
