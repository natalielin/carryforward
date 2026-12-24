#!/bin/bash
# Creates the "Merge tags" helper script bound to the email templates doc, then pushes the code.
# Runs clasp in an empty temp folder so it does not pick up the sheet's .clasp.json in the repo root.
set -euo pipefail
DOC_ID=YOUR_TEMPLATES_DOC_ID
REPO="$(cd "$(dirname "$0")/.." && pwd)"
if [ -f "$REPO/doc-addon/.clasp.json" ]; then
  echo "doc-addon/.clasp.json already exists: the helper is set up. Use npm run doc:push to update it."
else
  TMP="$(mktemp -d)"
  (cd "$TMP" && clasp create-script --type docs --title "School template helper" --parentId "$DOC_ID")
  SCRIPT_ID="$(node -e "console.log(require('$TMP/.clasp.json').scriptId)")"
  printf '{\n  "scriptId": "%s",\n  "rootDir": "build"\n}\n' "$SCRIPT_ID" > "$REPO/doc-addon/.clasp.json"
  rm -rf "$TMP"
  echo "Created the helper script ($SCRIPT_ID) on the templates doc."
fi
cd "$REPO" && npm run doc:push
