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
| `start()` | `{ templates: [{ id, name, cover }], lastTemplateId, editor, warnings }`. `cover` is an image address. `editor` is `'VS Code'`, or `null` if it is not installed, which hides the buttons that open it. `warnings` lists templates that were skipped and why. |
| `chooseFile()` | `{ name, folder, path }`, or `null` if cancelled |
| `copyExample()` | Asks for a folder, puts a copy of the example document in it, and returns the same as `chooseFile()` |
| `openProblem(index)` | Nothing. Opens the file at the line of that problem, counting from 0 in the latest list. |
| `chooseFolder()` | The folder path, or `null` if cancelled |
| `openInWord()`, `openFolder()` | Nothing. They act on the latest conversion only. |
| `quit()` | Nothing. The server stops. |

Convert runs four steps in order. `app.js` calls one function for each, and stops at the first that fails. **Check only** runs just the first two:

| Step on the page | Function | Success | Failure |
| --- | --- | --- | --- |
| PowerShell | `checkSetup()` | `{ ok: true }` | `{ ok: false, message }` |
| Markdown | `checkMarkdown({ templateId, file, folder })` | `{ ok: true }` | `{ ok: false, problems: [{ file, line, message }] }` |
| Word file | `createWord({ templateId, file, folder, replace })` | `{ ok: true, name, folder }` | `{ ok: false, message }` |
| Page numbers | `updatePages()` | `{ ok: true }` | `{ ok: false }` |

- `checkSetup` covers everything the portal needs: PowerShell 7, the converter script and the template folder.
- `checkMarkdown` lists every problem, not just the first. `file` and `line` can be left out of a problem.
- If the Word file exists and `replace` is false, `createWord` returns `{ ok: false, exists: true, name, folder }`. The page asks, then calls it again with `replace: true`.
- If the Word file is open in Word, `createWord` fails with a message saying so.
- `updatePages` works on the file just saved. If it fails, the page shows a warning with the manual steps, because the Word file is still usable.

All functions are asynchronous. Outside the four steps, a failure throws a `PortalError` whose message can be shown as it is. The page does not yet restore the last save folder; `start()` can supply it when that is added.
