#!/usr/bin/env bash
# Publish the repo's guides to Google Docs in the Admin "Automation" folder.
# Usage: scripts/publish-docs.sh staging|production
# Each guide replaces the content of its existing Doc (same link); see apps-script/Docs.js.
set -euo pipefail
cd "$(dirname "$0")/.."
env="${1:?usage: scripts/publish-docs.sh staging|production}"
project=".clasp.${env}.json"
[ -f "$project" ] || { echo "No $project" >&2; exit 1; }

publish() { # key title file
  local params
  params=$(node -e 'const fs=require("fs");process.stdout.write(JSON.stringify([process.argv[1],process.argv[2],fs.readFileSync(process.argv[3],"utf8")]))' "$1" "$2" "$3")
  npx -y @google/clasp@3.4.1 -P "$project" run publishDoc -p "$params"
}

publish admin-guide "UUCLV Events: Admin Guide" docs/admin-guide.md
