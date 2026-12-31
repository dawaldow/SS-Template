#!/bin/bash
# Double-click to fill in or change your token and Asset IDs. The first time, this makes .env from env.example.
# Finder doesn't show files that start with a dot, so this is the easiest way to reach it.
cd "$(dirname "$0")" || exit 1

[ -f .env ] || cp env.example .env || exit 1
open -e .env

echo "Your settings are open in TextEdit. Save them, close TextEdit, then double-click run-export.command."
