# md-portal page

A visual prototype. Open `index.html` in a browser to try it. Nothing is converted or saved. The dark bar at the bottom is not part of the real page. It chooses which outcome to pretend happened when you click Convert.

| File | Purpose | Keep it? |
| --- | --- | --- |
| `index.html`, `style.css`, `app.js` | The page | Yes |
| `mock.js` | Pretends to be the server, and adds the dark bar | No, replace it |
| `sample-covers/` | Made-up template covers | No, use real covers |

## Connecting it

Write a script that defines the same `portal` functions by calling the Python server, and load it in `index.html` instead of `mock.js`. `app.js` should need no changes.

| Function | Returns |
| --- | --- |
| `start()` | `{ templates: [{ id, name, cover }], lastTemplateId, problem }`. `cover` is an image address. `problem` is a message that blocks converting, such as PowerShell missing, or `null`. |
| `chooseFile()` | `{ name, folder, path }`, or `null` if cancelled |
| `chooseFolder()` | The folder path, or `null` if cancelled |
| `convert({ templateId, file, folder, replace })` | One of the results below |
| `openInWord()`, `openFolder()` | Nothing. They act on the latest conversion only. |
| `quit()` | Nothing. The server stops. |

Results from `convert`:

| `status` | Other values | When |
| --- | --- | --- |
| `done` | `name`, `folder`, `finished` | Saved. `finished` is false if page numbers still need updating in Word. |
| `exists` | `name`, `folder` | The Word file exists and `replace` is false. The page asks, then calls again with `replace: true`. |
| `locked` | `name` | The Word file is open in Word |
| `problems` | `problems: [{ file, line, message }]` | Something in the Markdown needs fixing. `file` and `line` can be left out. |
| `failed` | `message` | Anything else |

All functions are asynchronous. The page does not yet restore the last save folder; `start()` can supply it when that is added.
