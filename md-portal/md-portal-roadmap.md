# md-portal roadmap

Good ideas that are **not** part of the proof of concept. `CLAUDE.md` describes what to build now. Nothing here gets built until the user picks it.

An idea is ready to move when the proof of concept works, someone other than the user has tried it, and the idea fixes a problem that person really had.

See the [project roadmap](../ROADMAP.md) for priorities across the portal and converter.

## Delivered in the proof of concept

- **Word to Markdown.** A second tab runs word-md: choose a `.docx` and a remembered output folder, confirm before anything is replaced, and get the Markdown, its review sidecar and its pictures as one set.
- **Mermaid figures.** The converter renders diagrams locally. The portal reports check results and reuses the pictures during the same conversion job.
- **Template supplements.** The portal identifies available supplements, lets the user leave one out and shows the changes reported by the converter. Current support covers paragraph and character styles.

## Ideas

| Idea | Why it helps | Why it waits |
| --- | --- | --- |
| Add or replace a template | Engineers bring in a new or updated template without editing folders by hand | Needs the md-word extractor to handle templates as posted |
| Shared template folder | Everyone converts with the current template | The proof of concept needs only local copies |
| Import and review Word comments | Reviewers can bring Word comment bubbles into Markdown, exclude anchored spans from DOCX output, and manage notes beside the text they refer to | Word comment text, contextual anchors, replies and resolved status now go to a sidecar; anchor repair and review editing remain; see the [review comments plan](../review-comments-plan.md) |
| Fill in document details on the page | No YAML to type | Typing frontmatter works today |
| Web and SharePoint images | Documents can use images stored online | Sign-in needs to be worked out |
| Starter document for each template | New engineers do not begin with a blank page | Needs a settled set of frontmatter fields |
| Stop when idle | The portal stops by itself after some hours with no page open, since the desktop shortcut gives it no window to close | It uses almost nothing while waiting, and Quit, signing out or restarting stops it |
| PowerPoint | Slides from Markdown | Needs its own converter |
| Run on a server | Nothing to install on each PC | Needs a host, and changes how files get in and out |
| Style the **Made from template** list | The Word to Markdown tab's only drop-down list matches the page, in the light and dark themes | Low priority: it works, and only its look differs. See below |

## Details

### Add or replace a template

**Decided**

- The engineer saves the template from the SharePoint site to their PC, then clicks a button on the page and chooses that file with a Browse window, like the Markdown file. Nothing is uploaded. The portal puts the result in its own template folder.
- The downloaded template has no tagged content controls or bookmarks. The md-word extractor must work on it as posted. See "Templates as posted" in `../md-word/CLAUDE.md`. Never write that work in Python.
- It can add a new template or replace one already listed.

**Default**

1. Choose the downloaded `.docx`, then **New template** or **Replace**, choosing which one.
2. The portal runs the extractor in its mode that asks nothing, into a temporary folder. The template list does not change yet.
3. The page shows what the extractor found, its questions, and the template gaps. The engineer answers, and the extractor runs again with the answers.
4. The portal converts the included example with the new template and shows the result, with **Open in Word**.
5. **Add template** moves it into place:
   - A new template gets a folder name made from its display name, and never takes an existing folder's name.
   - A replaced template keeps its folder name, so **Remember my selection** still works. The old version goes to a dated archive folder, so it can be put back.
6. `portal.json` records the original file name, the date it was added and a hash of the downloaded file, so a later SharePoint check can tell whether a newer version is posted.

- **Cover picture.** Show a plain tile with the template's name until there is a picture. Making one needs Word, so it may come with the finishing step. The engineer can also choose a picture.
- **Safety.** This is the first page action that changes the template folder. It needs the same token and address checks as the rest. The folder name comes from the server, never from a path the page sends.
- **Code.** Keep template management in its own file and functions, apart from converting, so it can move or be removed cleanly.

**Later: pulling from SharePoint.** Downloading by hand is the first step. Next, try syncing the template library with OneDrive, so the portal reads it as a folder and shows when a newer template is posted. Signing in to SharePoint directly is the last resort, because it needs an app registration and IT approval. It is the same sign-in problem as "Web and SharePoint images".

**Not decided:** whether every engineer can add templates, or only one person. Once templates are shared, adding one changes it for everyone.

### Shared template folder

Today every PC has its own copy of the templates, so old ones will creep back in. The goal is one location, controlled by the group that owns the templates. Engineers can read it but not change it, which is enough.

- A SharePoint library synced with OneDrive looks like a local folder, so this may need only a change to the template folder setting.
- Show each template's date on the page, so an old one is easier to notice.
- Decide who creates the JSON, `portal.json` and cover image when a template changes, and where those files live.

### Fill in document details on the page

A form for the title, signers, revision history and other frontmatter values.

The user's idea is that values typed on the page override the frontmatter. One problem to solve: if they go only into the Word file, the Markdown still holds the old values, and the next conversion brings them back.

**Proposed:**

- The form opens already filled in from the frontmatter.
- What the engineer types wins, and is saved back to the Markdown file.
- The page shows the changes before saving them.

Markdown then stays the master copy. Not yet agreed with the user.

### Web and SharePoint images

The user expects that if Edge or Chrome can show an image, the tool can use it. That is not always so. The browser carries the engineer's sign-in, but Python and PowerShell do not share it automatically.

| Source | Likely result |
| --- | --- |
| File share or mapped drive | Works with the Windows sign-in |
| Older internal site using Windows sign-in | Usually works, if the request uses the Windows account, such as `Invoke-WebRequest -UseDefaultCredentials` |
| SharePoint Online | Usually refused, because it needs its own sign-in |
| SharePoint library synced through OneDrive | Works, because it looks like a local folder |

None of this has been tested at work. First step: try one image from each source.

Fetching images belongs in the md-word converter, not the portal, so the command line gets it too. A sign-in page returned in place of an image must count as an error, not be embedded.

### PowerPoint

The portal is structured so that another converter can sit behind it: md-word and word-md already share the wrapper. A converter takes an input file and explicit output paths, plus a template where it needs one (word-md does not), and returns a finished file, warnings, or a list of problems. See "Converter contract" in `CLAUDE.md`.

Slides need their own Markdown rules, such as a new slide at each heading. A long document will not turn into a good slide deck by itself.

Before building it, review OfficeIMO's PowerPoint library. It was rejected for Word, but its PowerPoint support was not tested. See `../md-word/research/officeimo-trial.md`.

### Run on a server

- Choosing a file becomes an upload, so images and split documents need a folder or ZIP.
- Saving becomes a download.
- Microsoft does not support automating Word on a server, so `-Finish` would not be available. The file could be set to have Word offer to update its fields when opened.
- Keep it on the internal network, and delete uploads after conversion.

### Style the Made from template list

**Low priority.** Seen in headless Brave on 2026-12-22: `style.css` has no rule for `select`, so the list is the browser's own control, with smaller text and a white box that stands out on the dark theme.

- **Fix.** A `select` rule in `ui/style.css` like the one for buttons: the page's font and size, the button height, padding and corners, `--panel`, `--ink` and `--line` for its colours, the `--accent` border on hover and focus, and the faded look when disabled.
- **Test first.** The portal's tests cover only the server. Add a browser test that needs only the standard library: a small HTML file in `tests/` loads the real `style.css` with a button and a list, measures both with `getComputedStyle` and writes the results into the page, and the test reads them from headless Brave or Edge with `--dump-dom`. Compare the list with the button in the light and dark themes. Skip when no browser is found. Check first that a start-up flag can force the dark theme in a `--dump-dom` run; if not, set it over the DevTools connection, as the Mermaid renderer does.
- Take a screenshot in each theme before and after, since the test compares values, not looks.

## Adding an idea

Add a row to the table with why it helps and why it waits. Add a details section only if there is something worth remembering.
