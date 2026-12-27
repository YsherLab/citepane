#!/usr/bin/env bash
# CitePane Zero-Dependency One-Click Installer for Google Antigravity (macOS / Linux)
# Usage: bash scripts/install.sh

set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
REPO_ROOT="$(cd "${SCRIPT_DIR}/.." && pwd)"
PLUGIN_DIR="${HOME}/.gemini/config/plugins/citepane"

echo "==> Installing CitePane (slim zero-dependency bundle) into ${PLUGIN_DIR}"

if ! command -v node >/dev/null 2>&1; then
  echo "Error: Node.js (>= 22) is required. Install from https://nodejs.org/" >&2
  exit 1
fi

if [ ! -f "${REPO_ROOT}/dist/app.html" ] || [ ! -f "${REPO_ROOT}/dist/server.mjs" ] || [ ! -d "${REPO_ROOT}/assets/pdfjs/cmaps" ]; then
  cd "${REPO_ROOT}"
  if [ ! -d "node_modules" ]; then
    echo "==> Installing build dependencies..."
    npm install
  fi
  echo "==> Building zero-dependency UI + Server bundles..."
  npm run build
fi

mkdir -p "${PLUGIN_DIR}"
rm -rf "${PLUGIN_DIR}/node_modules" "${PLUGIN_DIR}/server"

for item in plugin.json mcp_config.json LICENSE assets dist rules skills; do
  if [ -e "${REPO_ROOT}/${item}" ]; then
    rm -rf "${PLUGIN_DIR:?}/${item}"
    cp -R "${REPO_ROOT}/${item}" "${PLUGIN_DIR}/${item}"
  fi
done

echo ""
echo "CitePane installed successfully (zero runtime node_modules required)!"
echo "Next steps:"
echo "  1. Open Antigravity -> Customizations / Plugins -> enable 'CitePane'"
echo "  2. Click '+' in the side pane and choose 'CitePane' (try the built-in Sample Paper!)"
