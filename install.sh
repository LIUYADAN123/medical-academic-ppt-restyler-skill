#!/usr/bin/env bash
# Install medical-academic-ppt-restyler into ~/.claude/skills
set -e
DEST="$HOME/.claude/skills/medical-academic-ppt-restyler"
mkdir -p "$DEST"
cp -r "$(dirname "$0")"/. "$DEST/"
echo "Installed to $DEST"
echo "Python deps: pip install -r \"$DEST/requirements.txt\""
