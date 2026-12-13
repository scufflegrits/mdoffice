#!/bin/zsh
# Turns a converted Word file into a PDF and one PNG picture per page, using Pages on a Mac.
#
#   md-word/tools/pages-preview.sh ./output.docx
#
# Writes output.pdf, output-1.png, output-2.png and so on beside the Word file.
# Pages does not update Word fields and may draw some things differently from Word, so this is a preview,
# not proof. See README.md in this folder.
set -euo pipefail

if [[ $# -ne 1 || ! -f $1 ]]; then
    print -u2 "Usage: $0 file.docx"
    exit 1
fi

input=${1:A}
pdf=${input:r}.pdf
app=${PAGES_APP:-Pages}

if [[ $app == *[\"\\]* ]]; then
    print -u2 "PAGES_APP must not contain quotes or backslashes."
    exit 1
fi

# AppleScript needs the app's name when it compiles the script, so the name goes into the script text.
# The file names go in as arguments, never inside the script text, so any file name works.
osascript - "$input" "$pdf" <<APPLESCRIPT
on run argv
    set inputFile to POSIX file (item 1 of argv)
    set outputFile to POSIX file (item 2 of argv)
    tell application "$app"
        set d to open inputFile
        delay 4
        export d to outputFile as PDF
        close d saving no
    end tell
end run
APPLESCRIPT

swift "${0:A:h}/pdf-pages.swift" "$pdf" "${input:r}"
print "Created $pdf and its page pictures."
