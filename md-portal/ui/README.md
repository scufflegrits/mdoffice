# md-portal page

Served by `../server.py`. Opened straight from disk, it runs without the server and only pretends to convert. The dark bar at the top is not part of the real page. It chooses which outcome to pretend happened.

| File | Purpose |
| --- | --- |
| `index.html`, `style.css`, `app.js` | The page, and the Markdown to Word tab |
| `word-md.js` | The Word to Markdown tab, and switching between the tabs |
| `portal.js` | Connects the page to the server, or loads `mock.js` when opened from disk |
| `mock.js` | Pretends to be the server |

## Functions

`app.js` reaches everything outside the browser through these `portal` functions. Keep `portal.js` and `mock.js` in sync for shared functions. The mock never returns a diagram ID, so it omits `releaseDiagrams`.

| Function | Returns |
| --- | --- |
| `start()` | `{ templates: [{ id, name, cover, supplement, posted }], rememberedTemplateId, editor, warnings, wordMd: { folder } }`. `wordMd.folder` is the Word to Markdown output folder chosen last time, or `null` if there is none or it has gone. `cover` is an image address. `supplement` is true when the template has a template supplement beside it, and the page then shows a **Use supplement** tick box under its cover. `posted` is true for a template prepared from one as posted; those are listed under **Made from template** on the Word to Markdown tab. `editor` is `'VS Code'`, or `null` if it is not installed, which hides the buttons that open it. `warnings` lists templates that were skipped and why. |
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

## Word to Markdown

The second tab runs word-md. It has two steps along the bottom, **PowerShell** and **Markdown files**, and its own result, so the Markdown to Word result and its buttons are not replaced.

| Function | Returns |
| --- | --- |
| `chooseWordFile()` | `{ name, folder, path }` for a `.docx`, or `null` if cancelled |
| `chooseMarkdownFolder()` | The folder path, or `null`. The server remembers it for next time. |
| `useSourceFolder(file)` | The Word document's folder, which the server also remembers. `file` must be the path `chooseWordFile` returned. |
| `checkWordMdSetup()` | `{ ok: true }` or `{ ok: false, message }`. Runs the first time the tab opens. |
| `convertToMarkdown({ file, folder, extractImages, split, replace, confirmed, templateId })` | See below. `templateId` names a posted template (`posted: true` in `start()`), whose config word-md's `-TemplateConfig` reads a hand-typed document with, or is `null`. |
| `removeBackup(backupId)` | `{ ok: true }`. Removes a leftover backup folder the last answer listed. |
| `openMarkdown(resultId)`, `openMarkdownFolder(resultId)` | Nothing. VS Code with the Markdown file, or the folder with the file selected. Latest Word to Markdown result only. |
| `useMarkdownResult(resultId)` | `{ name, folder, path }` for the Markdown file, as `chooseFile()` returns. **Convert back to Word** calls it, then shows the Markdown to Word tab with that file selected. It converts nothing and does not change the remembered Markdown folder. Latest Word to Markdown result only. |

- **Output folder.** It starts as `wordMd.folder` from `start()`. Without one, the page shows the Word document's folder and sends that; it is not remembered until **Browse** or **Use the Word document's folder** is clicked. Choosing another Word document does not change the folder.
- **Output set.** `<stem>.md`, `<stem>.review.yaml`, with **Extract images** `<stem>_media`, and with **Split into one file per section** (`split`) `<stem>_parts`: the converter's own names. Nothing else in the folder is touched. With an option off, its folder is not part of the set and is left as it is.
- **Split.** With `split`, `<stem>.md` holds the frontmatter and the `sections:` and `appendices:` lists, and each top-level heading starts a file in `<stem>_parts`, md-word's split form. A converter without `-Split` gets `{ ok: false, message }`.
- **Asking first.** `convertToMarkdown` with `replace: false` returns `{ ok: false, exists: true, folder, items: [{ name, folder }], backups }` when any of the set is there, before converting anything. `folder: true` marks the picture or parts folder, which is replaced as a whole, or removed if the new document has none. After the person agrees, the page sends `replace: true` and `confirmed`, the item names it showed. The server converts into a staging folder, then checks again; anything that appeared and was not confirmed gets another `exists` answer, and nothing changes.
- **Success.** `{ ok: true, resultId, folder, markdown, reviewFile, media, mediaLeftInPlace, parts, partsLeftInPlace, warnings, backups }`. `media` is the picture folder's name, or `null` when there were no pictures or **Extract images** was off. `mediaLeftInPlace` is true when **Extract images** was off and a picture folder was already there. `parts` and `partsLeftInPlace` say the same of the parts folder; `parts` is also `null` when the document had no top-level heading to split at, which comes with a warning. `warnings` holds the converter's notes, such as placeholders on the cover or comments it could not place; they do not mean failure.
- **Failure.** `{ ok: false, message }`. The output folder is as it was. If the old files could not all be put back after a failed replacement, the message gives the backup folder that holds them.
- **Leftovers.** A crash can leave `.word-md-staging-*` and `.word-md-backup-*` folders in the output folder. The server deletes staging folders when it next converts there. Backup folders are listed in `backups` as `{ id, name, path }`, and the page offers to remove each one, because it may hold the only copy of earlier files.
- **One at a time.** A check or conversion of either kind is refused while another runs, with a message saying so.
