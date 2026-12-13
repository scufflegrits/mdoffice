# Getting the project's Python

The tools in this project are tested with one exact Python: **3.12.16**, from Astral's python-build-standalone release 20261211. This folder holds a script that puts that Python in `runtime/python/`, beside it. It installs nothing on the PC, changes no settings and needs no administrator rights.

You need PowerShell 7. For setting up a whole PC, including PowerShell 7, see the checklist in [`../SETUP.md`](../SETUP.md). The script works on Windows on x64 PCs and on Apple silicon Macs.

## Get it

From the top of the project folder:

~~~powershell
pwsh runtime/Get-Python.ps1
~~~

It downloads about 22 MB from Astral's release on GitHub, checks it, unpacks it, and prints where Python is:

~~~text
Checked https://github.com/astral-sh/python-build-standalone/releases/download/20261211/cpython-3.12.16%2B20261211-x86_64-pc-windows-msvc-install_only_stripped.tar.gz
Python 3.12.16 is ready.
C:\...\runtime\python\python.exe
~~~

Running it again does nothing if Python is already there. To unpack it again from scratch, add `-Force`.

## If the download is blocked

The error message names the file and the address it tried. Get that file another way, then give it to the script:

1. Download it in a browser from the address in the message, or copy it from wherever your team keeps it, such as a file share.
2. Run the script with the file:

   ~~~powershell
   pwsh runtime/Get-Python.ps1 -Archive C:\Downloads\cpython-3.12.16+20261211-x86_64-pc-windows-msvc-install_only_stripped.tar.gz
   ~~~

The script checks a file you give it exactly as it checks a download. It leaves your file where it is.

## How it checks the file

Before using a file, the script compares its size and SHA-256 hash with the values recorded in `runtime/python.json`. If either differs, it refuses the file and says what it expected and what it got. After unpacking, it also checks that Python reports version 3.12.16.

To check a file yourself, for example before putting it on a file share for others:

~~~powershell
Get-FileHash -Algorithm SHA256 .\cpython-3.12.16+20261211-x86_64-pc-windows-msvc-install_only_stripped.tar.gz
~~~

| PC | File | Size | SHA-256 |
| --- | --- | --- | --- |
| Windows x64 | `cpython-3.12.16+20261211-x86_64-pc-windows-msvc-install_only_stripped.tar.gz` | 22,405,108 bytes | `7e10570ab4d0c7b21560f86ddf8b2214f4192a9ec4428c57b8250adab68755cd` |
| Mac, Apple silicon | `cpython-3.12.16+20261211-aarch64-apple-darwin-install_only_stripped.tar.gz` | 22,738,866 bytes | `3bd0bed8be496ce15ab7cd4e6d0426a43d72c238c3e101a618f078b8204ce937` |

`Get-FileHash` prints the hash in capital letters. Compare it with the table, ignoring case.

## Problems

| Message | What to do |
| --- | --- |
| `Could not download Python from …` | The PC cannot reach GitHub. Follow "If the download is blocked" above. |
| `… does not match the pinned Python for this PC` | The file is incomplete, the wrong one, or for another kind of PC. Check its name against the table, and download it again. |
| `No Python build is pinned for this PC` | The script supports only Windows x64 and Apple silicon Macs. |
| `tar could not unpack …` | The file is damaged, or `tar` is missing. Windows 10 and later include `tar`. |

The plan behind this, and how to move to a newer Python, are in `../python-runtime.md`.
