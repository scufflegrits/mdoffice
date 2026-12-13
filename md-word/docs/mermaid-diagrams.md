---
title: Creating Mermaid diagrams in Word
release: 1.0
marking: User guide
---

# Create your first figure

A service desk has changed its process. The browser now receives a tracking link along with the receipt number. You can update the diagram by editing one line of Markdown. The next conversion redraws the picture and keeps its caption and references together.

## Try this guide in the portal

1. Choose the Operations Report template and select `docs/mermaid-diagrams.md`.
2. Click **Convert**. In the Word file, find [@request-exchange] and its entry in the List of Figures.
3. Save a copy of the Markdown file. In the diagram below, change `Return receipt number` to `Return receipt and tracking link`. Update the description on the `accDescr` line too.
4. Convert the copy. Check the reply arrow and the picture's alt text in Word. The reference still points to the same figure because its caption stayed the same.

## Working example

The browser sends one request. The service desk replies after saving it. The two arrows show the direction of each message.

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
  accDescr: The browser submits a request and the service desk returns a receipt number.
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

## Copy a diagram into another document

Open the Markdown source of this guide. Copy the entire block from the opening Mermaid fence through the closing fence and the `Figure: Request exchange` line. Keep the two lines of three dashes and the configuration between them inside the fence. Those settings belong to the diagram.

Put the caption immediately below the closing fence, with no blank line. In a numbered step, indent the opening fence, diagram, closing fence and caption to line up with the step text.

In a paragraph, write `See [@request-exchange].` Word supplies the figure number. If you use the same diagram twice, give each occurrence a distinct caption so readers can refer to either one.

# Choose a starting point

The folder `vendor/mermaid-guides/templates/` under `md-word` contains five starting points. Copy the fenced diagram from the relevant file, replace the example content and add your caption.

| What the reader needs to see | Template |
| --- | --- |
| A decision, workflow or network path | `flowchart.md` |
| Messages exchanged in time order | `sequence.md` |
| States and the events that change them | `state.md` |
| Classes, methods and relationships | `class.md` |
| Data entities and relationships | `er.md` |
Table: Choosing a diagram template

Start with the reader's question. A sequence diagram answers “Who replies to the browser?” A state diagram answers “When can a request be closed?”

## Describe the result

Use `accDescr` to explain the main point for someone who cannot see the picture. The converter uses that description for Word alt text. If it is absent, the converter tries `accTitle` and then the caption.

# Make labels readable

Inspect the Word file at the intended print size. For a wide diagram, put the entire fenced block and its caption between the landscape markers shown here. Replace the middle line with your complete example.

```text
<!-- landscape-begin -->

Insert the diagram and its caption here.

<!-- landscape-end -->
```

The sample templates allow about 6.7 by 8.5 inches for a portrait figure and 9.2 by 6 inches for a landscape figure. A tall diagram often reads better in portrait. If labels are still small, split the drawing into an overview and a detail figure.

The converter draws directly from SVG to a white PNG. It targets at least 4,800 pixels on the long edge, subject to browser limits. A 4,800-pixel picture enlarged to 16 inches provides 300 pixels per inch. In Word, keep the aspect ratio locked when enlarging a picture. Custom templates may compress pictures when saved.

# Resolve conversion problems

| Symptom | What to check |
| --- | --- |
| Missing caption | Put `Figure:` and a title on the line just below the fence. |
| A rule such as `MMD-FM-01` | Compare the diagram with the complete template, including its settings. |
| Syntax error | Open the reported Markdown file and inspect the indicated line and the line before it. |
| Diagram appears as code | Check for an enclosing example fence or four spaces of extra indentation. |
| Style checks skipped | Restore the project Python using the setup instructions. |
| Browser failed to start | On a managed PC, ask IT to check Edge policies and the reported browser paths. |
Table: Diagram troubleshooting

## How the picture reaches Word

PowerShell sends the diagram to a temporary headless browser on the same computer. The bundled Mermaid library lays it out. Canvas renders the PNG, and PowerShell embeds it in a copy of the template. No manual PNG export or external rendering service is needed.

Windows uses Edge. On macOS, set `MDWORD_BROWSER` to the executable inside Brave or Chrome before starting the portal or converter. For a command-line conversion you can also supply `-BrowserPath`. The portal can reuse pictures during one check-and-save job. Future jobs read the Markdown again.
