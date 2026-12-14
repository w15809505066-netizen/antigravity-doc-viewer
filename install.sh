#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
TARGET_DIR="${HOME}/.gemini/config/plugins/doc-viewer"

echo "Installing Antigravity Doc Viewer plugin to: ${TARGET_DIR}"
mkdir -p "${TARGET_DIR}"

for item in plugin.json mcp_config.json README.md LICENSE assets rules skills server sidecars ui; do
  if [ -e "${SCRIPT_DIR}/${item}" ]; then
    rm -rf "${TARGET_DIR}/${item}"
    cp -R "${SCRIPT_DIR}/${item}" "${TARGET_DIR}/${item}"
  fi
done

echo ""
echo "Done! Installed to ${TARGET_DIR}."
echo "Antigravity will discover the plugin automatically (restart or toggle in Customizations if already running)."
