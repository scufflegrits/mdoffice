# md-portal page

A visual prototype. Open `index.html` in a browser to try it. Nothing is converted or saved. The dark bar at the top is not part of the real page. It chooses which outcome to pretend happened when you click Convert.

| File | Purpose | Keep it? |
| --- | --- | --- |
| `index.html`, `style.css`, `app.js` | The page | Yes |
| `mock.js` | Pretends to be the server, and adds the dark bar | No, replace it |
| `sample-covers/` | Made-up template covers | No, use real covers |

## Connecting it

Write a script that defines the same `portal` functions by calling the Python server, and load it in `index.html` instead of `mock.js`. `app.js` should need no changes.

| Function | Returns |
| --- | --- |
| `start()` | `{ templates: [{ id, name, cover }], lastTemplateId, editor }`. `cover` is an image address. `editor` is `'VS Code'`, or `null` if it is not installed, which hides the buttons that open it. |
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

All functions are asynchronous. The page does not yet restore the last save folder; `start()` can supply it when that is added.
