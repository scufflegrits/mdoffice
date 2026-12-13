# Python for this project

md-portal, md-word's diagram linter and the future md-powerpoint should all run on one known Python, the one they were tested with, instead of whichever Python a PC happens to have first on its path.

**Built:** the pin file, the fetch script, and `runtime/README.md`, which is the page engineers follow. **Switched over:** md-portal, on 2026-12-13. **Not yet:** md-word's diagram linter, which waits for Mermaid diagrams, and md-powerpoint. Switch each tool over only when the user asks.

## Getting it

In PowerShell 7, from the top of this repository:

~~~powershell
pwsh runtime/Get-Python.ps1
~~~

It prints the path of the Python executable, `runtime\python\python.exe` on Windows or `runtime/python/bin/python3` on a Mac. `runtime/python/` is ignored by git.

1. The script reads `runtime/python.json`, the pin file.
2. It picks the build for this PC: Windows x64 or macOS Apple silicon. On any other PC it stops and lists the pinned ones.
3. It downloads the build from Astral's python-build-standalone release, and from nowhere else. If the download fails, it names the file and the address, and says to get the file another way and run the script with `-Archive <path>`.
4. With `-Archive`, it uses that file instead of downloading, and leaves the file where it is.
5. Either way, it refuses the file if its size or SHA-256 differs, says what it expected and what it got, and exits with 1.
6. It unpacks the archive with `tar`, which Windows 10 and later and macOS include, and checks the version the new Python reports.
7. Only then does it replace `runtime/python/`, writing `mdoffice-pin.json` there.
8. Run again, it does nothing if the pinned build is already in place. Use `-Force` to download it again.

**Tried on 2026-12-13**

- On the planning Mac: a fresh fetch took 2 seconds, and a second run did nothing. A wrong SHA-256 was refused. mermaid-guides' linter ran on this Python and found the five templates clean.
- On a Windows 11 lab VM with PowerShell 7.7.1: a fresh fetch, check and unpack took about 6 seconds. The unpacked Python reported 3.12.16 with OpenSSL 3.5.10. `-Archive` with a copied file worked and left the file in place, and `Get-FileHash` gave the pinned hash.
- `-Archive` on the Mac: the right file worked; the Windows file was refused as not matching; a missing file was reported. A blocked download printed the `-Archive` advice and exited with 1.
- At work, the user downloaded Astral's Windows file on 2026-12-13, so the work network can reach Astral's release. The script itself has not been run on a work PC yet.

## Decided

- **Version:** Python **3.12.16** from Astral's python-build-standalone, release **20261211** (11 December 2026). Python 3.12 and uv are on the approved software list at work. 3.12 gets security fixes until October 2028.
- **Builds:** the `install_only_stripped` builds. They unpack into a folder and run with no installer or administrator rights.

  | Platform | File | Size | SHA-256 |
  | --- | --- | --- | --- |
  | Windows x64 (work PCs) | `cpython-3.12.16+20261211-x86_64-pc-windows-msvc-install_only_stripped.tar.gz` | 22,405,108 bytes | `7e10570ab4d0c7b21560f86ddf8b2214f4192a9ec4428c57b8250adab68755cd` |
  | macOS Apple silicon (planning Mac) | `cpython-3.12.16+20261211-aarch64-apple-darwin-install_only_stripped.tar.gz` | 22,738,866 bytes | `3bd0bed8be496ce15ab7cd4e6d0426a43d72c238c3e101a618f078b8204ce937` |

  The sizes and hashes were read from Astral's release listing on 2026-12-13, and match the downloaded files.
- **Same Python for every tool.** md-portal, md-word and md-powerpoint use the same version. Tests run against it, here and at work.
- **Getting it.** The pin file, `runtime/python.json`, records the version, the build, Astral's release address, and each platform's file name, size and SHA-256. The fetch script, `runtime/Get-Python.ps1`, downloads only from Astral's release. See "Getting it" above.
- **The archive is never committed to git.** Every update would add about 22 MB to the history for good. If the work network cannot download from GitHub releases, ask the user before committing it.

## Default

- Each tool looks for the project's Python first, at the path the fetch script uses. If it is missing, the tool stops with a message to run the fetch script. It never falls back to another Python without saying so.
- The archive includes Python's licence and the licences of what it bundles, such as OpenSSL. Keep them with the unpacked folder.
- md-portal: `server.py` starts itself again on this Python when started with another, and stops with the fetch command when it is missing. `start-portal.cmd` runs this Python directly. `--any-python` skips the check, and says so. Both builds include `tkinter`, which the file windows need: Tk 9.0 on the Mac, Tk 8.6 on Windows.
- To move to a newer Python:
  1. Check that the version is on the approved list at work.
  2. Read each platform's file name, size and SHA-256 from Astral's release.
  3. Update `runtime/python.json`: version, build, release address and each platform's file, size and SHA-256.
  4. Run the fetch script with `-Force` on a Mac and on Windows, then every test.
  5. Record the change in `test-matrix.md`.

## Not decided

- Where a team without GitHub access keeps the file, such as a file share. The script takes it from anywhere with `-Archive`.
