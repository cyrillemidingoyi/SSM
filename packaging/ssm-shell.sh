#!/bin/sh
# Opens a shell in which `ssm` is a command.
#
# Run it, or double-click it on macOS where it is named
# `ssm-shell.command`. Nothing is installed and nothing outside this
# shell is changed: the PATH is set for this shell only.
#
# The folder is found from the script's own location, so moving or
# renaming it breaks nothing: the executable and data/workbooks travel
# with it.
set -e
dir=$(CDPATH= cd -- "$(dirname -- "$0")" && pwd)
PATH="$dir:$PATH"
export PATH
cd "$HOME"
printf '\n  ssm is ready in this shell.\n\n'
printf '  Results are written under the current folder, now %s.\n\n' "$HOME"
printf '  Try:  ssm list\n        ssm run SSM_nlm_layer --out ./essai\n        ssm --help\n\n'
exec "${SHELL:-/bin/sh}"
