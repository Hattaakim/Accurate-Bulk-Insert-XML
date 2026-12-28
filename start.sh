#!/usr/bin/env bash
set -euo pipefail

timed() {
  /usr/bin/time -p "$@"
}

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd -P)"
PROJECT_DIR="$(cd "${PROJECT_DIR:-$SCRIPT_DIR}" && pwd -P)"
cd "$PROJECT_DIR"

PORT="${PORT:-${APP_PORT:-3000}}"
OPENCODE_WEB_DIR="${OPENCODE_WEB_DIR:-/home/runner/work/_temp/omgithub-web}"
BUILD_DIR="$PROJECT_DIR/dist"

timed mkdir -p "$OPENCODE_WEB_DIR"

# Install dependencies only when the project actually declares some.
if [[ -f package.json ]]; then
  if timed node -e '
    const fs = require("fs");
    const pkg = JSON.parse(fs.readFileSync("package.json", "utf8"));
    const deps = { ...(pkg.dependencies || {}), ...(pkg.devDependencies || {}) };
    process.exit(Object.keys(deps).length ? 0 : 1);
  '; then
    if [[ -f package-lock.json ]]; then
      timed npm ci --no-audit --no-fund
    else
      timed npm install --no-audit --no-fund
    fi
  else
    echo "No npm dependencies declared; skipping install."
  fi
fi

# Build a self-contained static deployment inside the project directory.
timed rm -rf "$BUILD_DIR"
timed mkdir -p "$BUILD_DIR"
timed cp -R \
  index.html \
  app-meta.json \
  manifest.webmanifest \
  service-worker.js \
  favicon.svg \
  css \
  js \
  vendor \
  assets \
  icons \
  data \
  "$BUILD_DIR"/
timed test -f "$BUILD_DIR/index.html"

timed node -e '
  const fs = require("fs");
  const out = process.argv[1];
  const project = process.argv[2];
  const directory = process.argv[3];
  fs.writeFileSync(out, JSON.stringify({ project, directory }));
' "$OPENCODE_WEB_DIR/deployment-output.json" "$PROJECT_DIR" "$BUILD_DIR"

echo "Serving static build from $BUILD_DIR on http://0.0.0.0:$PORT"
exec /usr/bin/time -p python3 -m http.server "$PORT" --bind 0.0.0.0 --directory "$BUILD_DIR"
