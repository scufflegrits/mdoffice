# md-portal page

Served by `../server.py`. Opened straight from disk, it runs without the server and only pretends to convert. The dark bar at the top is not part of the real page. It chooses which outcome to pretend happened.

| File | Purpose |
| --- | --- |
| `index.html`, `style.css`, `app.js` | The page |
| `portal.js` | Connects the page to the server, or loads `mock.js` when opened from disk |
| `mock.js` | Pretends to be the server |

## Functions

`app.js` reaches everything outside the browser through these `portal` functions. Keep `portal.js` and `mock.js` in sync for shared functions. The mock never returns a diagram ID, so it omits `releaseDiagrams`.

| Function | Returns |
| --- | --- |
| `start()` | `{ templates: [{ id, name, cover, supplement }], rememberedTemplateId, editor, warnings }`. `cover` is an image address. `supplement` is true when the template has a template supplement beside it, and the page then shows a **Use supplement** tick box under its cover. `editor` is `'VS Code'`, or `null` if it is not installed, which hides the buttons that open it. `warnings` lists templates that were skipped and why. |
| `rememberTemplate(templateId)` | Nothing. Saves the template to select next time, or forgets it if given `null`. |
| `chooseFile()` | `{ name, folder, path }`, or `null` if cancelled |
| `useExample()` | Selects the example document without opening a window, and returns the same as `chooseFile()` |
| `openProblem(index)` | Nothing. Opens the file at the line of that problem, counting from 0 in the latest list. |
| `chooseFolder()` | The folder path, or `null` if cancelled |
| `openInWord(resultId)`, `openFolder(resultId)` | Nothing. They act on the latest conversion only. |
| `releaseDiagrams(diagramId)` | `{ ok: true }` even if the pictures have already expired. The browser sends `{ diagramId }` to the server. |
| `quit()` | Nothing. The server stops. |

## Steps

`checkSetup` runs when the page opens. `checkMarkdown` runs as soon as a document and a template are chosen, when either changes, and when **Check again** is clicked. It runs in the background, one at a time. If a choice changes during a check, the old result is not shown. The converter looks for `<document>.review.yaml` beside the Markdown. When it is missing, the portal asks before proceeding without sidecar exclusions; the user's choice is remembered for that selected file. A present sidecar is always applied and stale or ambiguous matches stop the check.

**Convert** always checks again, because the file may have changed, then runs the last two steps. It stays available when there are problems. It stops at the first step that fails:

| Step on the page | Function | Success | Failure |
| --- | --- | --- | --- |
| PowerShell | `checkSetup()` | `{ ok: true }` | `{ ok: false, message }` |
| Markdown | `checkMarkdown({ templateId, file, folder, supplement, forConversion, noReviewFile })` | `{ ok: true, supplement?, warnings?, review?, diagramId? }` | `{ ok: false, problems: [{ file, line, message }], supplement?, warnings? }`, `{ ok: false, reviewFileMissing: true, message }`, or `{ ok: false, message }` |
| Word file | `createWord({ templateId, file, folder, supplement, draft, diagramId, replace, noReviewFile })` | `{ ok: true, name, folder, resultId }` | `{ ok: false, message }` or `{ ok: false, exists: true, name, folder, diagramId? }` |
| Page numbers | `updatePages(resultId)` | `{ ok: true }` | `{ ok: false, message, unavailable? }` |

- `checkSetup` covers everything the portal needs: PowerShell 7, the converter script and the template folder.
- `checkMarkdown` lists every problem, not just the first. `file` and `line` can be left out of a problem. In the result, `supplement` says what the template supplement changes, as a sentence. It is left out when there is none. In the job, `supplement: false` means **Use supplement** is cleared; `checkMarkdown` and `createWord` then pass `-NoSupplement` to the converter.
- Result fields followed by `?` are optional. `warnings` is an array of strings, for example when Mermaid style checks were skipped. The page shows warnings on the Markdown step when the check passes. They do not block conversion.
- `review` reports the sidecar filename and number of excluded spans. `noReviewFile: true` means the user explicitly accepted the portal prompt to proceed while the sidecar was missing; the server passes `-NoReviewFile` to md-word. If a sidecar appears after that choice, the server requires a fresh check.
- Only `createWord` receives `draft`. Selecting **Add DRAFT watermark** sends `draft: true` and passes `-Draft` to the converter. An older converter without that switch reports an error before writing the file. Clearing the box omits the switch. A document marked `status: draft` still gets the watermark. Choosing another file clears the box.
- If the Word file is open in Word, `createWord` fails with a message saying so.
- `updatePages` uses the saved result ID from `createWord`. The server checks the ID and file, then returns manual guidance without launching PowerShell. Once automatic finishing is enabled, the server supplies the path to `-Finish -Document`. A manual or review result keeps the file buttons and shows the reason and instructions. A stale ID or missing file returns `unavailable: true` and hides those buttons.

### Diagram reuse and replacement

1. Automatic checks and **Check again** send `forConversion: false`. **Convert** sends `true`. If the converter supports reuse and the successful check saved pictures, the server returns a temporary `diagramId`.
2. The page passes that ID to `createWord` when present, keeping the same template, file, folder and supplement choice. The first call uses `replace: false`. If the file exists, the page keeps any updated ID from the response and asks whether to replace the file. On confirmation it retries with `replace: true` and the same draft choice.
3. The page calls `releaseDiagrams(diagramId)` in `finally` whenever it has an ID, including after cancellation or failure. The server also expires pictures after 15 minutes. If the ID expires during the overwrite prompt, the server checks the document again before writing.

### Progress and errors

A running step shows a spinner, and after 5 seconds the time so far. There is no percentage, because the converter does not report one.

All functions are asynchronous. Outside the four steps, a failure throws a `PortalError` whose message can be shown as it is. The page does not yet restore the last save folder; `start()` can supply it when that is added.
