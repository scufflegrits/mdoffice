# Python for this project

**Planned. Build only when the user asks.** md-portal, md-word's diagram linter and the future md-powerpoint should all run on one known Python, the one they were tested with, instead of whichever Python a PC happens to have first on its path.

## Decided

- **Version:** Python **3.12.16** from Astral's python-build-standalone, release **20261211** (11 December 2026). Python 3.12 and uv are on the approved software list at work. 3.12 gets security fixes until October 2028.
- **Builds:** the `install_only_stripped` builds. They unpack into a folder and run with no installer or administrator rights.

  | Platform | File | Size | SHA-256 |
  | --- | --- | --- | --- |
  | Windows x64 (work PCs) | `cpython-3.12.16+20261211-x86_64-pc-windows-msvc-install_only_stripped.tar.gz` | 22,405,108 bytes | `7e10570ab4d0c7b21560f86ddf8b2214f4192a9ec4428c57b8250adab68755cd` |
  | macOS Apple silicon (planning Mac) | `cpython-3.12.16+20261211-aarch64-apple-darwin-install_only_stripped.tar.gz` | 22,738,866 bytes | `3bd0bed8be496ce15ab7cd4e6d0426a43d72c238c3e101a618f078b8204ce937` |

  The sizes and hashes were read from GitHub's release listing on 2026-12-13. Check them again when the pin file is written.
- **Same Python for every tool.** md-portal, md-word and md-powerpoint use the same version. Tests run against it, here and at work.
- **Both ways of getting it.** The user chose both:
  - **A pin file and a fetch script.** A small pin file in this repository records:
    - the version
    - the release tag
    - each platform's file name, size and SHA-256
    - two download addresses: this repository's snapshot release (below), and Astral's release

    The fetch script downloads the right build for the PC, from the snapshot first and Astral second. It refuses any file whose SHA-256 does not match, and unpacks it into an ignored folder, such as `runtime/python/`.
  - **A snapshot release.** Attach the two archives to a GitHub release of this repository, tagged for example `python-3.12.16-20261211`. Do this once for each Python version. That way the exact build the tools were tested against is always available, even if Astral removes or replaces it. A new Python version gets a new release, and old releases are never changed.
- **The archive is never committed to git.** Every update would add about 22 MB to the history for good. If the work network cannot download from GitHub releases, ask the user before committing it.

## Default

- Each tool looks for the project's Python first, at the path the fetch script uses. If it is missing, the tool stops with a message to run the fetch script. It never falls back to another Python without saying so.
- The archive includes Python's licence and the licences of what it bundles, such as OpenSSL. Keep them with the unpacked folder.
- md-portal today runs on whatever Python 3.9 or later the PC has. Switching it to this Python is part of building this.
- To move to a newer Python:
  1. Check that the version is on the approved list at work.
  2. Update the pin file.
  3. Make the new snapshot release.
  4. Run every test.
  5. Record the change in `test-matrix.md`.

## Not decided

- Whether a PC with no internet access to GitHub gets the archive some other way, for example from a file share at work.
