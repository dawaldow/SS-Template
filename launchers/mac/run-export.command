#!/bin/bash
# Double-click to run the export. The window stays open, so that errors can be read.
cd "$(dirname "$0")" || exit 1

if [ ! -f .env ]; then
    echo "There are no settings yet. Double-click settings.command first."
    exit 1
fi

[ -x ss_export ] || chmod +x ss_export   # some sync tools drop this permission

if ./ss_export; then
    echo
    echo "Done. Your files are in the output folder."
else
    echo
    echo "The export did not finish. The reason is in the lines above."
    exit 1
fi
