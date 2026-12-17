#!/usr/bin/env bash
set -euo pipefail

# Downloads a pinned version of @azure/msal-browser via npm pack and copies
# the minified UMD bundles into assets/.
#
# Usage:
#   ./tool/update_msal.sh 5.31.2

if [[ $# -ne 1 ]]; then
  echo "Usage: $0 <version>" >&2
  echo "Example: $0 5.31.2" >&2
  exit 1
fi

VERSION="$1"
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
ROOT_DIR="$(cd "${SCRIPT_DIR}/.." && pwd)"
ASSETS_DIR="${ROOT_DIR}/assets"
TMP_DIR="$(mktemp -d)"

cleanup() {
  rm -rf "${TMP_DIR}"
}
trap cleanup EXIT

echo "Downloading @azure/msal-browser@${VERSION}..."
TARBALL="$(cd "${TMP_DIR}" && npm pack "@azure/msal-browser@${VERSION}" --silent | tail -n 1)"

tar -xzf "${TMP_DIR}/${TARBALL}" -C "${TMP_DIR}"

MAIN_BUNDLE="${TMP_DIR}/package/lib/msal-browser.min.js"
BRIDGE_BUNDLE="${TMP_DIR}/package/lib/redirect-bridge/msal-redirect-bridge.min.js"

if [[ ! -f "${MAIN_BUNDLE}" ]]; then
  echo "Error: expected ${MAIN_BUNDLE} not found in tarball." >&2
  exit 1
fi

mkdir -p "${ASSETS_DIR}"
cp "${MAIN_BUNDLE}" "${ASSETS_DIR}/msal-browser.min.js"

if [[ -f "${BRIDGE_BUNDLE}" ]]; then
  cp "${BRIDGE_BUNDLE}" "${ASSETS_DIR}/msal-redirect-bridge.min.js"
else
  echo "Warning: redirect-bridge bundle not found (expected for v5+)." >&2
fi

echo ""
echo "Updated @azure/msal-browser to version ${VERSION}"
echo "SHA-256 checksums:"
if command -v shasum >/dev/null 2>&1; then
  shasum -a 256 "${ASSETS_DIR}/msal-browser.min.js"
  if [[ -f "${ASSETS_DIR}/msal-redirect-bridge.min.js" ]]; then
    shasum -a 256 "${ASSETS_DIR}/msal-redirect-bridge.min.js"
  fi
elif command -v sha256sum >/dev/null 2>&1; then
  sha256sum "${ASSETS_DIR}/msal-browser.min.js"
  if [[ -f "${ASSETS_DIR}/msal-redirect-bridge.min.js" ]]; then
    sha256sum "${ASSETS_DIR}/msal-redirect-bridge.min.js"
  fi
fi

echo ""
echo "Next steps:"
echo "  1. Update the pinned version and SHA-256 checksums in THIRD_PARTY_NOTICES.md."
echo "  2. Update CHANGELOG.md and README.md if behaviour changed."
echo "  3. Run 'flutter test' and 'flutter test --platform chrome'."
