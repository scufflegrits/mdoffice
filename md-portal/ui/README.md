# md-portal page

Served by `../server.py`. Opened straight from disk, it runs without the server and only pretends to convert. The dark bar at the top is not part of the real page. It chooses which outcome to pretend happened.

| File | Purpose |
| --- | --- |
| `index.html`, `style.css`, `app.js` | The page |
| `portal.js` | Connects the page to the server, or loads `mock.js` when opened from disk |
| `mock.js` | Pretends to be the server |

## Functions

`app.js` reaches everything outside the browser through these `portal` functions. `portal.js` and `mock.js` both provide them, so change both together.

| Function | Returns |
| --- | --- |
| `start()` | `{ templates: [{ id, name, cover, supplement }], rememberedTemplateId, editor, warnings }`. `cover` is an image address. `supplement` is true when the template has a template supplement beside it, and the page then shows a **Use supplement** tick box under its cover. `editor` is `'VS Code'`, or `null` if it is not installed, which hides the buttons that open it. `warnings` lists templates that were skipped and why. |
| `rememberTemplate(templateId)` | Nothing. Saves the template to select next time, or forgets it if given `null`. |
| `chooseFile()` | `{ name, folder, path }`, or `null` if cancelled |
| `useExample()` | Selects the example document without opening a window, and returns the same as `chooseFile()` |
| `openProblem(index)` | Nothing. Opens the file at the line of that problem, counting from 0 in the latest list. |
| `chooseFolder()` | The folder path, or `null` if cancelled |
| `openInWord()`, `openFolder()` | Nothing. They act on the latest conversion only. |
| `quit()` | Nothing. The server stops. |

## Steps

`checkSetup` runs when the page opens. `checkMarkdown` runs as soon as a document and a template are chosen, when either changes, and when **Check again** is clicked. It runs in the background, one at a time. If a choice changes during a check, the old result is not shown.

**Convert** always checks again, because the file may have changed, then runs the last two steps. It stays available when there are problems. It stops at the first step that fails:

| Step on the page | Function | Success | Failure |
| --- | --- | --- | --- |
| PowerShell | `checkSetup()` | `{ ok: true }` | `{ ok: false, message }` |
| Markdown | `checkMarkdown({ templateId, file, folder, supplement })` | `{ ok: true, supplement }` | `{ ok: false, problems: [{ file, line, message }], supplement }` |
| Word file | `createWord({ templateId, file, folder, replace })` | `{ ok: true, name, folder }` | `{ ok: false, message }` |
| Page numbers | `updatePages()` | `{ ok: true }` | `{ ok: false }` |

- `checkSetup` covers everything the portal needs: PowerShell 7, the converter script and the template folder.
- `checkMarkdown` lists every problem, not just the first. `file` and `line` can be left out of a problem. In the result, `supplement` says what the template supplement changes, as a sentence. It is left out when there is none. In the job, `supplement: false` means **Use supplement** is cleared; `checkMarkdown` and `createWord` then pass `-NoSupplement` to the converter.
- If the Word file exists and `replace` is false, `createWord` returns `{ ok: false, exists: true, name, folder }`. The page asks, then calls it again with `replace: true`.
- If the Word file is open in Word, `createWord` fails with a message saying so.
- `updatePages` works on the file just saved. If it fails, the page shows a warning with the manual steps, because the Word file is still usable.

A running step shows a spinner, and after 5 seconds the time so far. There is no percentage, because the converter does not report one.

All functions are asynchronous. Outside the four steps, a failure throws a `PortalError` whose message can be shown as it is. The page does not yet restore the last save folder; `start()` can supply it when that is added.
