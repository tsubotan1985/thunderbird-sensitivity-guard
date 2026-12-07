#!/usr/bin/env bash
# Builds dist/sensitivity-label-guard-<version>.xpi from the tracked sources.
# Uses python3 only, so it behaves the same in WSL and in CI (no zip binary).
set -euo pipefail
cd "$(dirname "$0")"

VERSION="$(node -p "require('./manifest.json').version")"
NAME="sensitivity-label-guard-${VERSION}.xpi"

rm -rf dist
mkdir -p dist

python3 - "$NAME" <<'PY'
import os
import sys
import zipfile

name = sys.argv[1]
target = os.path.join("dist", name)
roots = ["manifest.json", "src", "icons", "README.md", "README.ja.md", "LICENSE"]

with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as archive:
    for root in roots:
        if os.path.isdir(root):
            for dirpath, dirnames, filenames in os.walk(root):
                dirnames.sort()
                for filename in sorted(filenames):
                    path = os.path.join(dirpath, filename)
                    archive.write(path, path)
        else:
            archive.write(root, root)

print("built %s (%d bytes)" % (target, os.path.getsize(target)))
PY

python3 -c "import zipfile,sys; z=zipfile.ZipFile(sys.argv[1]); print('entries:', len(z.namelist()), '| first:', z.namelist()[0])" "dist/${NAME}"
