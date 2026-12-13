# md-portal roadmap

Good ideas that are **not** part of the proof of concept. `CLAUDE.md` describes what to build now. Nothing here gets built until the user picks it.

An idea is ready to move when the proof of concept works, someone other than the user has tried it, and the idea fixes a problem that person really had.

## Ideas

| Idea | Why it helps | Why it waits |
| --- | --- | --- |
| Shared template folder | Everyone converts with the current template | The proof of concept needs only local copies |
| Fill in document details on the page | No YAML to type | Typing frontmatter works today |
| Web and SharePoint images | Documents can use images stored online | Sign-in needs to be worked out |
| Starter document for each template | New engineers do not begin with a blank page | Needs a settled set of frontmatter fields |
| Draft checkbox | Easy review copies | Not part of the proof of concept. The converter in this repository has `-Draft`; check that the development copy does too. |
| PowerPoint | Slides from Markdown | Needs its own converter |
| Run on a server | Nothing to install on each PC | Needs a host, and changes how files get in and out |

## Details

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

The portal is named and structured so that another converter can sit behind it. Each converter takes a Markdown file and a template, and returns a finished file or a list of problems.

Slides need their own Markdown rules, such as a new slide at each heading. A long document will not turn into a good slide deck by itself.

Before building it, review OfficeIMO's PowerPoint library. It was rejected for Word, but its PowerPoint support was not tested. See `../md-word/research/officeimo-trial.md`.

### Run on a server

- Choosing a file becomes an upload, so images and split documents need a folder or ZIP.
- Saving becomes a download.
- Microsoft does not support automating Word on a server, so `-Finish` would not be available. The file could be set to have Word offer to update its fields when opened.
- Keep it on the internal network, and delete uploads after conversion.

## Adding an idea

Add a row to the table with why it helps and why it waits. Add a details section only if there is something worth remembering.
