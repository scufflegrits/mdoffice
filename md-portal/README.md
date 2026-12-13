# md-portal

A small web page that turns a Markdown file into a Word document matching an approved template. Pick a template by its cover, pick your file, and click Convert.

It is the front end for [md-word](../md-word/README.md), the PowerShell converter that does the actual work.

**Status:** visual prototype. The page can be clicked through, but it does not convert anything yet.

## Why

md-word lets engineers write in Markdown and leave the Word formatting to the template. That saves hours of fixing styles, footers and lists by hand. But opening PowerShell and typing commands feels like extra work, especially to administrators and new engineers.

md-portal removes that step.

## Goals

- **Easy for a first-time user.** No PowerShell, no commands and no training.
- **Same result as the command line.** The portal runs the md-word converter and has no conversion rules of its own.
- **Files stay on the PC.** Nothing is uploaded. The Word file is saved straight to the folder you choose.
- **Clear problems.** If something in the Markdown needs fixing, the page shows the file, the line and what to do.
- **Safe.** An existing Word file is never replaced without asking.

## How it will work

1. Start the portal from a desktop shortcut or the command line. It opens in your browser.
2. Click the cover of the template you want.
3. Browse to your Markdown file, or start from a copy of the [example document](../md-word/example/README.md). Images are found where they already are.
4. Choose where to save, or keep the same folder as the Markdown file.
5. Click Convert. The page shows each step as it happens: PowerShell, Markdown, Word file, page numbers. The Markdown is always checked first, and every problem is listed with a button to open it in VS Code. **Check only** stops there, for when you are still writing.
6. Open the result in Word.

Behind the page, a Python server running only on your PC opens the file windows and runs the converter. It will need Windows, Python, PowerShell 7 and md-word. Word is needed to open the result and update its page numbers.

## Try the prototype

Open [`ui/index.html`](ui/index.html) in a browser. The dark bar at the top is not part of the real page. It chooses which outcome to pretend happened when you click Convert.

## What is not included

The first version is a proof of concept for one person's PC, with templates stored locally. Ideas such as shared templates, filling in document details on the page, PowerPoint and running on a server are in the [roadmap](md-portal-roadmap.md).

## Files

| File | Purpose |
| --- | --- |
| [`ui/`](ui/README.md) | The page, and how to connect it to the server |
| [`md-portal-roadmap.md`](md-portal-roadmap.md) | Ideas for later |
| [`CLAUDE.md`](CLAUDE.md) | Requirements and decisions, for Claude Code |
| [`prompt.md`](prompt.md) | First message for Claude Code when starting development |
