#!/usr/bin/env bash
set -euo pipefail

driver=$(cd -- "$(dirname -- "$0")" && pwd)
consumer=$1
cd "$consumer"
test "$(git rev-parse HEAD)" = "$(jq -r '.gateway.commit' "$EVIDENCE/pins.json")"
npm install --global npm@11.17.0 --no-audit --no-fund
test "$(npm --version)" = 11.17.0
npm ci
npm run build
export DOCWEN_TEST_GATEWAY_PACKAGE="$RUNNER_TEMP/gateway-package"
export npm_execpath="$(readlink -f "$(command -v npm)")"
node --input-type=module - <<'JS'
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { packAndVerify } from './scripts/release-package-lib.mjs';
const destination = process.env.DOCWEN_TEST_GATEWAY_PACKAGE;
const result = packAndVerify(process.cwd(), destination, process.env.npm_execpath, process.env);
const pins = JSON.parse(readFileSync(join(process.env.EVIDENCE, 'pins.json'), 'utf8'));
assert.equal(result.sha256, pins.gateway.package_sha256, 'Rebuilt archive differs from the previously reviewed plugin');
const git = argument => execFileSync('git', ['rev-parse', argument], { encoding: 'utf8' }).trim();
writeFileSync(join(destination, 'SOURCE_PACKAGE.json'), JSON.stringify({
  kind: 'source-integration-package', commit: git('HEAD'), tree: git('HEAD^{tree}'),
  version: JSON.parse(readFileSync('package.json', 'utf8')).version,
  package: { name: basename(result.tarballPath), sha256: result.sha256 },
}), { flag: 'wx' });
JS
cp "$DOCWEN_TEST_GATEWAY_PACKAGE/SOURCE_PACKAGE.json" "$EVIDENCE/gateway-package.json"
python3 -B "$driver/gateway.py" "$consumer" "$DOCWEN_TEST_GATEWAY_PACKAGE" "$CORE_CLI" "$CORE_VERSION" "$FIXTURES" "$EVIDENCE/gateway"
git diff --exit-code
