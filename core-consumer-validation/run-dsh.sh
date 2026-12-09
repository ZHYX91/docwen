#!/usr/bin/env bash
set -euo pipefail

driver=$(cd -- "$(dirname -- "$0")" && pwd)
consumer=$1
pins="$EVIDENCE/pins.json"
cd "$consumer"
test "$(git rev-parse HEAD)" = "$(jq -r '.dsh.commit' "$pins")"
test "$(git rev-parse 'HEAD^{tree}')" = "$(jq -r '.dsh.tree' "$pins")"
npm ci --no-audit --no-fund

mkdir "$RUNNER_TEMP/dsh-package"
package_name=$(npm pack --ignore-scripts --json --pack-destination "$RUNNER_TEMP/dsh-package" | jq -er '.[0].filename')
test "$package_name" = zhyx91-docwen-dsh-0.2.0.tgz
export DOCWEN_DSH_TEST_PACKAGE="$RUNNER_TEMP/dsh-package/$package_name"
echo "$(jq -r '.dsh.package_sha256' "$pins")  $DOCWEN_DSH_TEST_PACKAGE" | sha256sum --check --strict

npm install --prefix "$RUNNER_TEMP/dsh-host" --no-audit --no-fund @deepseek-ai/dsh@0.2.3-alpha.3 pnpm@11.28.5
export DSH_BIN="$RUNNER_TEMP/dsh-host/node_modules/@deepseek-ai/dsh/lib/bin.js"
export PATH="$RUNNER_TEMP/dsh-host/node_modules/.bin:$PATH"
export DOCWEN_DSH_EXECUTABLE="$CORE_CLI"
export DOCWEN_DSH_EXPECT_PROOFREAD=available

status=0
node scripts/host-smoke.mjs | tee "$EVIDENCE/stock-host.log" || status=1
node "$driver/dsh.mjs" "$consumer" "$FIXTURES" "$EVIDENCE" || status=1
for case in linked navigation; do
  python3 -B "$driver/fixtures.py" inspect "$case" "$EVIDENCE/$case.docx" > "$EVIDENCE/$case.json" || status=1
done
for stage in initial restored; do
  python3 -B "$driver/fixtures.py" inspect escaped-alt "$EVIDENCE/escaped-alt-$stage.docx" > "$EVIDENCE/escaped-alt-$stage.json" || status=1
done

npm install --prefix "$RUNNER_TEMP/browser" --no-audit --no-fund --save-exact playwright@1.62.1
node "$RUNNER_TEMP/browser/node_modules/playwright/cli.js" install chromium
export NODE_PATH="$RUNNER_TEMP/browser/node_modules"
export DOCWEN_DSH_BROWSER_EVIDENCE="$EVIDENCE/chromium"
node scripts/browser-smoke.mjs | tee "$EVIDENCE/stock-browser.log" || status=1
git diff --exit-code
exit "$status"
