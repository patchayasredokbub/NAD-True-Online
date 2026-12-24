#!/bin/sh
# Stamp a new version on every script link, then commit and push. Open pages update themselves (see checkVersion in app.js).
set -e
V=$(date +%y%m%d%H%M%S)
sed -i -E "s/\.js\?v=[0-9]+/.js?v=$V/g" index.html app.js worker.js
git add -A && git commit -qm "$1" && git push
echo "version $V"
