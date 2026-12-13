---
Template: stateDiagram-v2
Standard: mermaid-standard-r2.5.1.md
Updated: 2026-12-05
Tested: clean on GitHub (Mermaid 12.3.0) and in VS Code 1.149.0 (Mermaid 12.2.0), 2026-12-05; see eval/FINDINGS.md
Rules: MMD-FM-01 to 06, MMD-LAYOUT-01, 04, 14, MMD-ID-01, 02, MMD-SRC-01, MMD-STY-01, 02, 05, MMD-TYPE-04
---

# State diagram template

Use for lifecycles and modes: a service, a job, a device, an approval. Copy the
whole block, then replace the example: a service lifecycle whose `Running`
state has two parallel regions.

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
%% Service lifecycle. Running has two regions that change independently:
%% health and load. Replace with the states the real system has.
stateDiagram-v2
  %% 0. White card behind everything, so the diagram reads on a dark page.
  %% Presentational only: every state goes inside it (MMD-STY-05).
  state " " as SG_CARD {
    %% The body: an untitled composite inside the card, so transitions routed
    %% around the outside keep their labels on white (MMD-STY-05).
    state " " as SG_BODY {
      %% 1. States: an uppercase ID and a quoted label, declared once.
      state "Inactive" as SVC_INACTIVE
      state "Starting" as SVC_STARTING
      state "Stopping" as SVC_STOPPING
      state "Failed" as SVC_FAILED

      %% 2. A composite is named like a subgraph. Parallel regions go inside one
      %% composite, separated by --. Never aim an outside transition at a state
      %% inside it; aim it at the composite (MMD-TYPE-04).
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

      %% 3. Transitions, happy path first, then failure paths. Label each with its
      %% trigger; no two neighboring transitions share a label.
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

  %% 4. Status classes and the card; the theme colors every other state.
  classDef stateError fill:#fef2f2,stroke:#dc2626,color:#7f1d1d
  classDef stateWarning fill:#fefce8,stroke:#a16207,color:#713f12
  classDef groupCard fill:#ffffff,stroke:none

  %% 5. Assignments.
  class SVC_FAILED stateError
  class HEALTH_DEGRADED,LOAD_THROTTLED stateWarning
  class SG_CARD,SG_BODY groupCard
```

## Adapt it

1. **Replace the states** with the real system's, each declared once as
   `state "Label" as STATE_ID` (MMD-TYPE-04). Use `SG_` IDs for composites.

1. **Keep every state and transition inside `SG_CARD`**, the white card
   (MMD-STY-05). It has no title and no meaning.

1. **Show failure paths** the reader relies on, not only the happy path
   (MMD-VER-05).

1. **Keep parallel regions inside one composite** with `--`. Avoid composites
   nested inside a region; use flat states with prefixed labels
   (`Health: degraded`) instead.

1. **Keep the status in the label** as well as the class (MMD-STY-02).

1. **For a state that transitions to itself**, add `direction LR` to the block
   that holds it, its composite or `SG_BODY`, right after the opening line.
   Top to bottom, ELK draws the loop as a stub (MMD-LAYOUT-14). Inside a
   parallel region no direction helps: use `layout: dagre` there, with the
   reason in a front-matter comment. `eval/tests/26` is a worked example:

   ```text
   state " " as SG_BODY {
     direction LR
     ...
     SVC_STOPPING --> SVC_STOPPING: timeout, SIGKILL
   ```

1. **Render and check** (MMD-VER-01 to 04).

## If the diagram must render on Mermaid 11 without ELK

Some hosts run Mermaid 11 without ELK, and a state diagram with `layout: elk`
fails there. For such a diagram, set `layout: dagre` with a front-matter comment
saying why, and draw `Running` as a simple state
(`state "Running<br/>(see detail diagram)" as SVC_RUNNING`) with its regions in a
second diagram. Under dagre, a transition otherwise runs through the composite
(MMD-LAYOUT-04).

## Checks for this type

- Every state has an ID and a quoted label; composites use `SG_`.
- No transition from outside a composite targets a state inside it.
- 0 crossings and 0 transitions through states under ELK. Two arrows into one
  end dot are reported as a shared end, not a crossing.
- A self-transition is a visible loop beside its state, with its label next to
  it; the render check reports a stub as `LOOK` (loop collapsed).
- Every state, including the outer start dot, is inside `SG_BODY` inside
  `SG_CARD`, so the whole diagram sits on white on `#0d1117`, and no transition
  label sits on the card's edge (the render check reports one as `LOOK`).
- Neither card composite shows a border or a title strip.
