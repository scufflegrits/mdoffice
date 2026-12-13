---
Template: sequenceDiagram
Standard: mermaid-standard-r2.5.1.md
Updated: 2026-12-05
Tested: clean on GitHub (Mermaid 12.3.0) and in VS Code 1.149.0 (Mermaid 12.2.0); see eval/FINDINGS.md
Rules: MMD-FM-01 to 06, MMD-LAYOUT-02, MMD-ID-01, MMD-SRC-01, 05, MMD-TYPE-03
---

# Sequence diagram template

Use for protocols, request flows, and authentication exchanges. Copy the whole
block, then replace the example: an admin gets a short-lived SSH certificate,
then logs in to a host.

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
%% An admin obtains a short-lived SSH certificate, then logs in to a host.
%% Replace with the real exchange.
sequenceDiagram
  %% 1. Participants: an uppercase ID and a readable name, in left-to-right order.
  %% The white box behind them is the card: it paints every participant and
  %% lifeline (MMD-STY-05).
  box rgb(255,255,255)
    participant USER as Admin
    participant IDP as Identity provider
    participant CA as SSH CA
    participant HOST as Linux host
  end

  %% 2. Messages, inside a white region. Keep text on the rightmost participant
  %% short: a wider label stretches the frames past the white box. Message text
  %% cannot be quoted, so it never contains a semicolon.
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

## Adapt it

1. **Replace the participants** with uppercase IDs and readable names, in the
   order the reader should scan them.
1. **Use `->>` for requests and `-->>` for responses.**
1. **Show the failure paths** the reader relies on with `alt`, `else`, `opt`,
   and `break` (MMD-TYPE-03). A message after an `opt` block happens on both
   paths, so `opt` is only for a step that may or may not happen while the rest
   goes on regardless. Use `break` for a failure that ends the exchange (nothing
   after the block happens on that path), and `alt` and `else` for outcomes that
   each continue, with everything that belongs to one outcome inside its branch.
   Use `loop` for steps that repeat, with a label saying what ends the loop
   (`until the session closes`); put a step that happens only once the loop
   ends after its `end`.
1. **Keep every participant inside the white `box`** and every message inside
   the white `rect` region (MMD-STY-05). Keep self-messages and notes on the
   rightmost participant short, so frames do not stretch past the box, and keep
   `;` out of message text (MMD-SRC-05).
1. **Render and check** (MMD-VER-01 to 04).

## Checks for this type

- No `layout` key in the front matter (MMD-LAYOUT-02).
- No `;` in any message.
- The whole diagram sits on white on `#0d1117`, with no dark notch at the left
  or right edge (the render check reports a white region past the participant
  box as `LOOK`).
- Every message and fragment label can be read where a lifeline passes behind
  it, and no label sits on another. The render check does not measure sequence
  text; inspect it. The halo can leave lifeline specks in text gaps.
  `tools/diag/lifeline_text.py FILE` measures visible lifeline rows behind
  crossed labels; interpret its measurements alongside the screenshot.
- Each `loop` label says what ends the loop, and each outcome's messages sit
  inside its own `alt` or `else` branch.
