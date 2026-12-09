#!/usr/bin/env bash
set -euo pipefail

driver=$(cd -- "$(dirname -- "$0")" && pwd)
pins="$EVIDENCE/pins.json"
assistant=$(jq -r '.assistant.version' "$pins")
obsidian=$(jq -r '.assistant.obsidian_version' "$pins")
[[ "$assistant" =~ ^[0-9]+\.[0-9]+\.[0-9]+$ && "$obsidian" =~ ^[0-9]+\.[0-9]+\.[0-9]+$ ]]

if [[ ! -f "$RUNNER_TEMP/obsidian/opt/Obsidian/obsidian" ]]; then
  sudo apt-get update
  sudo apt-get install --yes --no-install-recommends xdotool xvfb xauth x11-utils xdg-utils dbus-x11 fonts-noto-core
  curl --fail --location --retry 3 --output "$RUNNER_TEMP/obsidian.deb" \
    "https://github.com/obsidianmd/obsidian-releases/releases/download/v$obsidian/obsidian_${obsidian}_amd64.deb"
  echo "$(jq -r '.assistant.obsidian_deb_sha256' "$pins")  $RUNNER_TEMP/obsidian.deb" | sha256sum --check --strict
  dpkg-deb -x "$RUNNER_TEMP/obsidian.deb" "$RUNNER_TEMP/obsidian"
fi

if [[ $# -eq 0 ]]; then
  kind=immutable-release
  label=assistant-frozen
  commit=$(jq -r '.assistant.release_commit' "$pins")
  assets="$RUNNER_TEMP/assistant-assets"
  curl --fail --location --retry 3 --output "$RUNNER_TEMP/assistant.zip" \
    "https://github.com/ZHYX91/obsidian-docwen-assistant/releases/download/$assistant/docwen-assistant-$assistant.zip"
  echo "$(jq -r '.assistant.archive_sha256' "$pins")  $RUNNER_TEMP/assistant.zip" | sha256sum --check --strict
  python3 -B - "$pins" "$RUNNER_TEMP/assistant.zip" "$assets" <<'PY'
import hashlib
import json
from pathlib import Path, PurePosixPath
import sys
from zipfile import ZipFile

pins, archive, output = map(Path, sys.argv[1:])
checksums = json.loads(pins.read_text(encoding='utf-8'))['assistant']['files']
output.mkdir()
with ZipFile(archive) as package:
    files = [item for item in package.infolist() if not item.is_dir()]
    assert len(files) == len(checksums)
    assert {PurePosixPath(item.filename).name for item in files} == set(checksums)
    for item in files:
        name = PurePosixPath(item.filename).name
        content = package.read(item)
        assert hashlib.sha256(content).hexdigest() == checksums[name], name
        (output / name).write_bytes(content)
PY
else
  kind=frozen-source-built-plugin
  label=assistant-candidate
  checkout=$1
  commit=$(jq -r '.assistant.candidate_commit' "$pins")
  test "$(git -C "$checkout" rev-parse HEAD)" = "$commit"
  (
    cd "$checkout"
    package_manager=$(node -p 'require("./package.json").packageManager')
    [[ "$package_manager" =~ ^npm@[0-9]+\.[0-9]+\.[0-9]+$ ]]
    npm install --global "$package_manager" --no-audit --no-fund
    npm ci --no-audit --no-fund
    npm run build
    git diff --exit-code
  )
  assets="$checkout/dist"
fi

report="$EVIDENCE/$label"
mkdir "$report"
jq -n --arg kind "$kind" --arg commit "$commit" --arg host "$obsidian" \
  --arg main "$(sha256sum "$assets/main.js" | cut -d' ' -f1)" \
  --arg manifest "$(sha256sum "$assets/manifest.json" | cut -d' ' -f1)" \
  --arg styles "$(sha256sum "$assets/styles.css" | cut -d' ' -f1)" \
  '{$kind,$commit,$host,$main,$manifest,$styles}' > "$report/plugin.json"
export DOCWEN_DATA_DIR="$RUNNER_TEMP/$label/core-data"
export DOCWEN_CONFIG_DIR="$RUNNER_TEMP/$label/core-config"
export DOCWEN_RUNTIME_ROOT="$RUNNER_TEMP/$label/core-runtime"
export DOCWEN_LOG_DIR="$RUNNER_TEMP/$label/core-log"
if [[ "$label" == assistant-candidate ]]; then
  export DOCWEN_CHECK_LATE_EDIT=1
fi
dbus-run-session -- xvfb-run -a --server-args="-screen 0 1440x1000x24" node "$driver/assistant.mjs" \
  "$RUNNER_TEMP/obsidian/opt/Obsidian/obsidian" "$assets" "$FIXTURES" \
  "$RUNNER_TEMP/$label" "$report" "$CORE_CLI"
status=0
for case in inline linked navigation; do
  python3 -B "$driver/fixtures.py" inspect "$case" "$report/assistant.docx" > "$report/$case.json" || status=1
done
if [[ "$label" == assistant-candidate && "$status" -eq 0 ]]; then
  python3 -B - "$report/assistant.docx" > "$report/late-edit.json" <<'PY'
import json
import sys
from xml.etree import ElementTree
from zipfile import ZipFile

with ZipFile(sys.argv[1]) as docx:
    root = ElementTree.fromstring(docx.read('word/document.xml'))
uri = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
paragraphs = [
    ''.join(node.text or '' for node in paragraph.iter(f'{{{uri}}}t'))
    for paragraph in root.iter(f'{{{uri}}}p')
]
assert paragraphs.count('Edited during template selection.') == 1
print(json.dumps({'edit_during_template_selection_exported': True}))
PY
fi
exit "$status"
