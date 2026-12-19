# Finish a converted document in Word

Both commands below are available. They currently report that manual updating is needed and leave the saved document in place. Follow the [manual steps](#manual-steps). The working-copy and replacement logic is exercised with a simulated worker. The live Word worker, timeout enforcement and field checks are pending the Windows trial.

## First Windows trial

On 14 December both startup modes left a blank Word window open on the work PC. Every saved index page label read 1 even though the page count stayed at five. The unrelated document stayed open. The revised trial below still needs verification with the [acceptance documents](../../testdocs/README.md#desktop-word).

Before enabling automatic finishing, run a small COM trial in the signed-in desktop session. Use a disposable copy of the appendix example with a table, a figure and footer totals. Keep an unrelated, unsaved Word document open. Record the existing Word process IDs and windows. Start a separate Word instance, update the copy, save, close and reopen it. Confirm the existing document stayed open and unchanged and that the new process exited. A successful version query alone is insufficient.

From `md-word`, run the [trial script](../research/word-finish-trial.ps1) in PowerShell 7 with a trusted, locally generated example. Close the example first. Leave the unrelated document open. Keep the console output on the work PC.

~~~powershell
./research/word-finish-trial.ps1 ./appendices.docx
~~~

The trial starts Word with `/a` to suppress automatic loading of add-ins and global templates. [Microsoft supports only one startup switch at a time](https://support.microsoft.com/en-au/office/lifecycle/command-line-switches-for-microsoft-office-products). For a separate comparison with normal startup add-ins, run `./research/word-finish-trial.ps1 ./appendices.docx -StartupSwitch /w`. Record the two modes separately. There is no automatic fallback. If `/a` shows only the start screen or hands off to another process, record the failed startup.

Both modes use [AccessibleObjectFromWindow](https://learn.microsoft.com/en-us/windows/win32/api/oleacc/nf-oleacc-accessibleobjectfromwindow) to reach only the launched process. A window may briefly appear. The trial accepts only the untouched blank document at startup. If ownership cannot be verified, inspect the reported PID manually. Do not close the unrelated document. The trial retains its uniquely named copy for inspection. It does not replace the original, implement the production watchdog or diagnose every broken reference.

The trial selects Print Layout and repaginates before building the lists. Compare the page labels printed before save and on reopen. Each label identifies the collection, list number and row. The trial warns about missing labels, changes on reopen or a multi-page sample with every entry on page 1. Matching labels alone cannot prove the destinations are correct.

Word sometimes discards the blank startup document. After closing the copy, the trial requests shutdown only when the verified instance has no documents or just the original untouched blank. If it skips shutdown, inspect the reported process and remaining documents.

Check the references in the overview against the later captions after reordering appendices. Check footer totals after repagination, including any bookmark-based `PAGEREF` fields. Delete the generated `word-trial-<guid>.docx` copies after inspection.

Repeat during normal work. Record total attempts, successful runs, startup conflicts and other failures separately. Report conflicts as a count over total attempts. Check that the unrelated window still contains its unsaved text after each run.

### Print Preview experiment

Use a second fresh copy with visibly stale header and footer fields. Record expected values and current results, including totals in landscape and appendix sections. Note the original **File → Options → Display → Update fields before printing** setting. Enable it, open **File → Print**, wait for preview and return without printing. Save and reopen. Compare each distinct header and footer against the expected values, including first and even pages. Restore the original setting. If no stale fields were present, mark the result inconclusive. Keep the manual steps below until this works reliably on the target templates.

## Commands

~~~powershell
# Convert and then finish the new output.
./Convert-MarkdownToWord.ps1 -Markdown ../testdocs/sample.md -TemplateConfig ../md-portal/templates/operations-report/template.json -Output ./review.docx -Finish

# Finish the existing output without reading Markdown or regenerating figures.
./Convert-MarkdownToWord.ps1 -Finish ./review.docx
~~~

Conversion is the default. Only the Markdown and template paths can be positional during conversion. Name all other options, including `-Output`. With `-Finish`, a lone DOCX path selects finish-only mode, equivalent to `-Finish -Document ./review.docx`. Conversion options are invalid in that mode. Use `-Check` and `-Finish` separately.

## Design for the desktop Word worker

1. Record the output hash and create a unique sibling copy. Work on that copy so a failed update cannot damage the converted file. Never open the template for editing.
2. Run Word in a dedicated PowerShell worker on Windows. Record existing Word process IDs before activation. Verify that the new application window belongs to a newly created process with no user documents (only the initial blank document when using `/w`) before changing settings or opening the copy. If ownership is uncertain, release the reference and stop. Never attach to the active Word session or quit an unverified instance.
3. Hide the owned instance, suppress alerts, disable macros and automatic external link updates, and open the copy without adding it to recent files. Stop if Word opens it read-only or requests repair. Skip external data and linked-file fields. Report skipped fields that require review.
4. Update numbering and caption fields before dependent references. Visit the main story and follow each story's linked ranges, including primary, first-page and even-page headers and footers. Refresh the contents, List of Tables and List of Figures. Repaginate, refresh index page numbers and page-dependent fields, including footer totals. Allow one additional pass if pagination changes. Report unstable pagination.
5. Check REF and PAGEREF targets against bookmarks and inspect field results for errors. Report the story, field type and missing target when known. Avoid matching ordinary prose or relying solely on English error text. Treat an empty exhibit list separately from a broken reference.
6. Save only after a clean update. In a finally block, close the copy without further saves, quit only the verified instance and release COM references. Bound the worker runtime below the portal's 30-minute timeout. On a hang, stop only the worker and a positively identified, still-owned Word process. Never terminate Word by process name.
   - **Word is not a child of the converter.** Word started through COM is launched by Windows, not by the PowerShell process. When the portal's timeout stops the converter, or anything kills its process tree, an owned Word instance keeps running, possibly with the copy locked. Only the converter can clean it up, so the converter must enforce its own deadline: run the worker as a separate process that the converter supervises, record the verified Word PID, and on a hang stop the worker and then that PID if it is still the same process. Keep the converter's deadline, including cleanup, clearly below the portal's 30-minute timeout, so the portal never has to stop it first. Report any Word process it could not stop with its PID. The same rule applies to any later converter that drives an Office app, such as PowerPoint.
7. Reopen the saved ZIP and check its main document part. If the original changed, is locked, or replacement fails, leave it alone and report the reason. Otherwise replace it atomically on the same volume. Remove job files after cleanup and report any leftovers.

## Portal and failure handling

After `createWord` succeeds, the page calls `updatePages(resultId)`. While `WORD_FINISH_ENABLED` is false, the server validates the result ID and file, then returns manual instructions without launching PowerShell. Once enabled, the server holds the conversion lock, checks that the ID still matches the latest saved file and passes its own path to the converter. The browser cannot supply a path. The saved-file buttons use the same ID. Older converters without both `Finish` and `Document` fall back to the manual steps.

Manual and review results also include an `instructions` string. The finish-only command writes one JSON object to the success stream. The portal wrapper discards PowerShell warning and information streams, so carry diagnostics in the result. A planned wrapper change will capture warnings for the Word to Markdown tab, but the md-word screen will not show them, so the result stays the place for finishing diagnostics. Parse the wrapper's `output` and check the inner status even when the process succeeds.

| Outcome | Finish-only result | Portal action |
| --- | --- | --- |
| Saved and verified | `{"status":"updated","issues":[]}` | Mark page numbers updated. |
| Word missing, COM blocked, timeout, lock or save failure | `{"status":"manual","issues":["reason"]}` | Keep the saved file available. Show an amber warning, reason and manual steps. |
| Broken references or unstable pagination | `{"status":"review","issues":["details"]}` | Preserve the original. Show the findings and manual steps. |
| Invalid input or missing output | Nonzero exit with a clear error | Report the missing or invalid file. Do not claim that it is ready to open. |

For combined conversion, a successful conversion stays successful when finishing needs manual work. Print the saved path and diagnostics. Preserve existing conversion failures. In the portal, pass findings through to the saved-file view so users can see more than a generic page-number warning.

## Manual steps

Open the saved file in desktop Word. In the main text press Ctrl+A, then F9. Choose **Update entire table** for the contents and each exhibit list. Open each distinct header and footer, including first-page and even-page variants, and select and update its fields with F9. Check appendix prefixes, page totals and cross-references. Save and reopen the file.

## Acceptance checks

- Enable automatic finishing in one commit: the converter's Word worker in `Invoke-WordFinish` and `WORD_FINISH_ENABLED = True` in `md-portal/server.py`. If only the worker is enabled, the portal keeps showing the manual steps without any error. Test the portal against the enabled converter before pushing.
- With a fake Word worker, cover success, unavailable COM, timeout, read-only output, failed save, changed original and broken bookmarks. Compare the original hash on every unsuccessful path. Check cleanup and that an existing Word instance never receives Quit.
- Exercise both command forms, the incompatible switches, older converters, malformed worker output and two portal tabs. Confirm the portal retains the saved-file buttons after a manual outcome.
- On Windows with desktop Word, repeat the first trial with reordered appendices, landscape sections and a draft watermark. Verify all three lists, chapter numbers, page totals and watermark persistence after reopening. Remove a referenced bookmark in a disposable copy and confirm the report identifies it. Repeat with the output locked.
