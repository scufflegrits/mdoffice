# mdoffice

Write a document in Markdown and turn it into an editable Word document using an existing Word template. The project includes a converter, a local browser portal, and a pinned Python runtime for supporting tools.

## Get started

For a new Windows PC, follow the [setup checklist](SETUP.md). It installs or checks the prerequisites, prepares the project Python, converts a sample document, and starts the portal.

To choose what to work on next, see the [development roadmap](ROADMAP.md). The [test matrix](test-matrix.md) records which workflows have been checked and where.

## Components

| Component | Purpose | Start here |
| --- | --- | --- |
| `md-word` | Converts Markdown into a Word document using a template. | [User guide](md-word/README.md) |
| `word-md` | Converts Word documents into Markdown, optionally split into one file per section, and saves review comments, replies and resolved status in a companion YAML sidecar. | [User guide](word-md/README.md) |
| `md-portal` | Provides a local browser interface for checking and converting documents. | [User guide](md-portal/README.md) |
| `runtime` | Fetches the pinned Python build used by the portal and supporting tools. | [Runtime guide](runtime/README.md) |

The converter and portal each have a `CLAUDE.md` with implementation requirements and project decisions. For component-specific future ideas, see the [portal roadmap](md-portal/md-portal-roadmap.md). The [Windows work-PC checklist](work-pc-checks.md) is for recording validation in that environment.

## Repository map

| Path | Contents |
| --- | --- |
| `md-word/docs/` | Guides for split documents, appendices, cross-references and Mermaid diagrams. |
| `md-word/example/` | A finished sample document and a multi-file example. |
| [`testdocs/`](testdocs/README.md) | Work PC acceptance suite for all three Word templates and a sample technical report. |
| `md-word/format-tests/` | Markdown fixtures for converter behavior and edge cases. |
| `md-portal/docs/` | Guidance for portal-specific documentation. |
| `runtime/` | The Python pin and setup script. The downloaded runtime is kept local. |

