# Work PC validation checklist

Purpose: establish which current `mdoffice` features work on the managed Windows PC, record reproducible evidence, and identify the next code changes. This checklist is intended to sync with the repo. Keep raw machine-specific output, screenshots, and generated files in a local private folder; put only sanitized summaries here.

Use the public [work PC checklist](work-pc-checks.md) for the full setup inventory and detailed Word observations. Use the [acceptance instructions](testdocs/README.md) for test expectations. This file is the run order and status tracker.

## How to record results

For every unchecked item, fill in a status and evidence. Use `PASS`, `FAIL`, `BLOCKED`, or `SKIPPED`.

```text
Result:
Date:
Evidence (command output, result file, screenshot, or Word observation):
Issue / next action:
```

Copy short results here. Keep full logs, `results.csv`, and any work-specific details in a local work PC folder. Do not paste passwords, tokens, or data that should not be stored here.

## Known baseline

These were reported in the earlier work PC notes on 2026-12-14 unless noted.

- Windows 11 Enterprise; PowerShell 7.7.1; `powershell-yaml` 0.4.12; Edge 159; Word 16.
- Project Python 3.12.16 and Tkinter worked. The converter checked and created a sample DOCX. The portal shortcut was created on the redirected OneDrive desktop.
- Draft watermark looked good behind images.
- Both VS Code installations are present and `code` on PATH points to the system install. The user installed the user copy on 2026-12-15 and reports it works. The portal's actual **Open in VS Code** navigation still needs a check.
- Both Word trial startup switches (`/a` and `/w`) left a blank Word window, did not open the trial copy, and failed to exit within 10 seconds. The unrelated document stayed open. Opening the saved copy manually showed `1` for every contents and exhibit-list page number, despite a stable five-page count.
- The old formatting-fixture run rejected metadata and level four. This conflicts with the current repo, which supports seven levels and has `testdocs/`. Do not treat those failures as current-code results until the work PC revision is identified.
- A local Word → Markdown → Word → Markdown smoke test passed on macOS using a converted Operations Report and `-ExtractImages`. YAML metadata, two images, two table captions and two figure captions survived; md-word `-Check` returned no problems. Desktop Word rendering is not verified by that test.
- Current development verification: the word-md Pester suite passes 73 tests, including review sidecar output, comment text/context anchors, and unmapped comments. This sidecar work is currently uncommitted and must be included in the selected work PC snapshot before validating it there.

## 0. Match the code before testing — blocking

The development checkout is based on commit `3d612e2`; the Word-to-Markdown sidecar implementation and documentation are currently uncommitted. Validate the exact staged or copied snapshot on the work PC rather than relying on the base commit alone.

- [ ] In the work PC project folder, record:

  ```powershell
  git rev-parse --short HEAD
  git status --short --branch
  Test-Path ./testdocs/Test-WorkPC.ps1
  ```

- [ ] Record the exact development snapshot intended for this run: commit/hash or dated ZIP, and whether it includes the word-md warning fix and the Operations Report sample supplement.
- [ ] Compare the work PC copy with that snapshot. If it differs, preserve any local work before updating it. Do not run acceptance and call it a current-code result until it matches.
- [ ] Record branch, hash, dirty files, and testdocs presence below.

```text
Work PC branch/hash:
Work PC status:
Development snapshot tested:
Result:
Evidence:
Issue / next action:
```

## 1. Recheck setup only if the snapshot or PC changed

The initial setup worked, so repeat only to confirm a changed dependency or diagnose a later failure. Full expected results are in [`work-pc-checks.md`](work-pc-checks.md#2-setup-checklist).

- [ ] Confirm PowerShell 7, `powershell-yaml`, project Python 3.12.16/Tkinter, sample `-Check`, sample conversion, and shortcut launch.
- [ ] Record any difference from the baseline and the exact failing command/output.

```text
Result:
Evidence:
Issue / next action:
```

## 2. Test Word → Markdown → Word → Markdown

Run this after the work PC has the intended snapshot. This tests both directions on an existing project DOCX and checks that the output is accepted by md-word.

- [ ] From the repo root, convert the example to Word, then extract it and its images to a temporary folder:

  ```powershell
  $out = Join-Path $env:TEMP 'mdoffice-wordmd-roundtrip'
  New-Item -ItemType Directory -Force $out | Out-Null
  pwsh ./md-word/Convert-MarkdownToWord.ps1 -Markdown ./testdocs/example.md `
      -TemplateConfig ./md-portal/templates/operations-report/template.json `
      -Output (Join-Path $out 'example.docx') -Force
  pwsh ./word-md/Convert-WordDocumentToMarkdown.ps1 `
      (Join-Path $out 'example.docx') `
      (Join-Path $out 'roundtrip.md') -ExtractImages -Force
  ```

- [ ] Check the Markdown begins with `title`, `release`, and `marking` YAML fields; images use paths under `roundtrip_media`; captions are `Figure:`/`Table:` lines directly after their exhibits.
- [ ] Check the generated `roundtrip.review.yaml`; it should contain `version: 1`, `exclusions: []`, and a `comments` entry for each Word comment. Confirm each comment has author, date, text, and a quote/context anchor, or an `unmappedReason` warning when it cannot be matched safely.
- [ ] Check the generated Markdown with md-word, then convert it back to DOCX. md-word reads exclusions and leaves the imported comment records in the sidecar; it does not embed comment bubbles or comment text in the DOCX:

  ```powershell
  pwsh ./md-word/Convert-MarkdownToWord.ps1 -Check `
      -Markdown (Join-Path $out 'roundtrip.md') `
      -TemplateConfig ./md-portal/templates/operations-report/template.json
  pwsh ./md-word/Convert-MarkdownToWord.ps1 `
      -Markdown (Join-Path $out 'roundtrip.md') `
      -TemplateConfig ./md-portal/templates/operations-report/template.json `
      -Output (Join-Path $out 'roundtrip.docx') -Force
  ```

- [ ] Convert `roundtrip.docx` back to a separate Markdown file with `-ExtractImages`; confirm the metadata, images, tables, and captions still appear and md-word `-Check` reports no problems. Its sidecar should be empty unless that DOCX independently contains Word comments; md-word does not carry sidecar comments into Word.

  ```powershell
  pwsh ./word-md/Convert-WordDocumentToMarkdown.ps1 `
      (Join-Path $out 'roundtrip.docx') `
      (Join-Path $out 'roundtrip-again.md') -ExtractImages
  Get-Content (Join-Path $out 'roundtrip-again.review.yaml')
  ```
- [ ] Record warnings, omitted content, and exact outputs. Open the returned DOCX in Word if visual/layout acceptance is needed; this script-level round trip does not prove desktop rendering.

```text
Result:
Frontmatter values:
Images / tables / captions:
md-word -Check result:
Warnings or losses:
Evidence folder:
Issue / next action:
```

## 3. Run the current acceptance suite

- [ ] Run the current [51-case test suite](testdocs/README.md#read-the-results):

  ```powershell
  pwsh -NoProfile -File ./testdocs/Test-WorkPC.ps1
  ```

- [ ] Record total passes/failures and inspect `results.csv` for every failed row. Keep the results folder locally.
- [ ] Verify current expected behavior: seven heading levels; 20 errors without the supplement and 19 with it for `should-stop.md`; the suite totals 51 cases across three templates.
- [ ] If any earlier formatting-fixture failures recur, record the exact checkout hash and output separately; do not merge old-fixture results with the current acceptance results.

```text
Result (passes/failures):
Checkout hash:
Failed rows / causes:
Results folder:
Issue / next action:
```

## 4. Smoke-test the portal and VS Code

Detailed portal checks are in [`work-pc-checks.md`](work-pc-checks.md#3-the-portal-on-windows).

- [ ] Launch the **Markdown to Word** shortcut. Confirm no console window, the portal opens, and PowerShell is green.
- [ ] Run Check and Convert on a sample; verify file picker, Word, Explorer, restart, quit, and security-software behavior.
- [ ] Open the level-eight problem in `testdocs/should-stop.md`. Confirm VS Code opens the right file at line 42, in front of the portal, using the user install. Record which executable actually launches.
- [ ] If safely available, verify the system-install fallback separately. Do not uninstall or alter managed software just to test fallback.
- [ ] For the supplement trial, place the sample `supplement.json` and `supplement.docx` beside the Operations Report `template.json`, restart the portal, and confirm **Use supplement** appears checked. Check its explanatory note. Remove the sample files afterward unless intentionally adopting them.
- [ ] Test Quit and confirm the portal has stopped and no `pythonw.exe` remains.

```text
Result:
VS Code executable and observed navigation:
Supplement checkbox / note:
Issues:
Evidence:
Issue / next action:
```

## 5. Check generated documents in desktop Word

Use the generated files from the current acceptance run. Follow [`testdocs/README.md`](testdocs/README.md#desktop-word) and the manual field instructions in [`md-word/docs/finish.md`](md-word/docs/finish.md#manual-steps).

- [ ] Open representative reports from all three templates without repair prompts.
- [ ] Refresh the contents, List of Tables, List of Figures, cross-references, and headers/footers. Save, close, reopen, and verify destinations and page labels.
- [ ] Check portrait/landscape table widths, appendix numbers and A-1/B-1 page numbering, seven heading levels, and the draft watermark behind images.
- [ ] Check the supplement's Group Divider and Note styles in Word, with it enabled and disabled.
- [ ] Record visual failures with the file, page, expected result, actual result, and screenshot or trial document path.

```text
Result:
Files/templates reviewed:
Field and page-number results:
Layout/style issues:
Evidence:
Issue / next action:
```

## 6. Repeat the separate Word finishing trial

The first work PC trial failed. Current procedure and safeguards are in [`md-word/docs/finish.md`](md-word/docs/finish.md#first-windows-trial).

- [ ] Keep an unrelated unsaved Word document open. Use a fresh appendix example and run the current trial script with `/a`, then `/w` as a separate run.
- [ ] For each run, inspect the saved copy before manually refreshing fields. Check all contents/list page labels against their destinations, the process exit, blank windows, and the unrelated document's unsaved text.
- [ ] Repeat on the swapped appendix output. Record warnings, PIDs, page counts, labels, shutdown result, and any changes after manual F9 separately.
- [ ] Keep production finishing manual until these checks pass reliably.

```text
Result by switch (/a, /w):
Saved-copy labels and destinations:
Trial process exited / blank window:
Unrelated document unchanged:
Swapped appendix result:
Logs:
Issue / next action:
```

## 7. Check managed Edge and Mermaid

- [ ] Record the Edge policy registry output and review `edge://policy` for proxy, developer tools, remote debugging, and headless settings. Earlier registry output showed `DeveloperToolsAvailability: 0`; confirm on the current run.
- [ ] Coordinate with IT security before testing. Stop and consult IT if policy or security software blocks the trial.
- [ ] With Edge already open on several tabs, run the Mermaid prototype and confirm the existing tabs remain unchanged.
- [ ] Run a multi-diagram document through the portal and command line. Record timing and confirm temporary profiles/job files are cleaned up.
- [ ] Open the output in Word; check repair prompts, image legibility, references, figure numbering, and List of Figures.

```text
Result:
Edge policy summary:
IT/security observations:
Timing and cleanup:
Word result:
Evidence:
Issue / next action:
```

## 8. Answer the usage questions

- [ ] Search the group's existing Markdown for horizontal rules and footnotes using the commands in [`work-pc-checks.md`](work-pc-checks.md#6-questions-to-answer). Record whether either feature is used and examples/locations if allowed.
- [ ] Ask whether the group needs a template supplement. If yes, record the styles/features to add or override and who owns the Word template.

```text
Horizontal rules used? Evidence:
Footnotes used? Evidence:
Supplement needed? Desired styles/features and owner:
```

## 9. Close out and hand back findings

- [ ] Mark every section above `PASS`, `FAIL`, `BLOCKED`, or `SKIPPED` and give each failure a next action.
- [ ] Keep detailed machine output and generated files local. Add only sanitized, useful summaries to this synced checklist.
- [ ] Update the development [test matrix](test-matrix.md) only with verified, non-sensitive summaries. Keep machine-specific details out of tracked files.
- [ ] Send the development session the tested revision/snapshot, completed checklist, logs/results folder location, and the highest-priority failure.

## Decisions and implementation already completed

- [x] Repository-root `testdocs/` acceptance suite created; current suite covers 51 cases across three templates.
- [x] All three templates and the converter support seven heading levels. Contents default to five and can show seven.
- [x] Portal selection prefers the user VS Code install and falls back to the system install; automated tests cover the paths. Actual Windows navigation/focus still needs verification.
- [x] The revised Word trial logs labels before save and on reopen, and only quits a verified empty instance. Windows validation remains pending.
- [x] Word → Markdown smoke test with `-ExtractImages`, Markdown check, conversion back, and second extraction passed locally for the Operations Report sample. The initial sidecar was generated; comment import is covered by word-md Pester tests. Desktop Word rendering remains unverified.
