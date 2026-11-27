#!/bin/sh
# Usage: ./build-manifest.sh https://your-host/path   (no trailing slash)
# Writes manifest.xml pointing at where you host this folder.
set -e
BASE="${1:?Give the HTTPS address where this folder is hosted, e.g. https://localhost:3000}"
BASE="${BASE%/}"
cd "$(dirname "$0")"
sed "s#{{BASE}}#$BASE#g" manifest.template.xml > manifest.xml
echo "manifest.xml written for $BASE"
