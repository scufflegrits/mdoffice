# Network design

## Physical architecture

Each office has a workstation and an access switch. The shared service runs at the central site. See [@equipment-list] for the inventory.

## Logical architecture

The browser resolves the service name and submits a request over HTTPS. The service returns a receipt after saving the request. See [@network-ports] for the connections.

```mermaid
---
config:
  theme: base
  look: classic
  themeCSS: ".messageText, .loopText, .loopText tspan { paint-order: stroke; stroke: #ffffff; stroke-width: 8px; stroke-linejoin: round; }"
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
    participant CLIENT as Browser
    participant DESK as Service desk
  end
  rect rgb(255,255,255)
    CLIENT->>DESK: Submit request
    DESK-->>CLIENT: Return receipt number
  end
```
Figure: Request exchange
