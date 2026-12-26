#!/usr/bin/env bash
# ===========================================================================
# startup.sh – Azure App Service (Linux) startup script
#
# Installs PowerShell and the ExchangeOnlineManagement module on first
# run. Both are cached in /home to survive application restarts.
# Azure App Service free/shared tiers persist /home across restarts.
#
# Set this as the startup command in App Service:
#   bash /home/site/wwwroot/startup.sh
# ===========================================================================

set -euo pipefail

SITE_ROOT="/home/site/wwwroot"
PWSH_DIR="${SITE_ROOT}/.pwsh"
PS_MODULE_DIR="${SITE_ROOT}/.ps-modules"
PWSH_BIN="${PWSH_DIR}/pwsh"

# Pinned versions and SHA-256 checksums. The Dockerfile pins the same versions.
# ExchangeOnlineManagement 3.10.0 and later need PowerShell 7.6.
PWSH_VERSION="7.6.11"
PWSH_SHA256="8c0150127a24e1d2058b725d205fde9c64217934f9ff7bb1b5e14ccc68a2d798"
EXO_MODULE_VERSION="3.11.1"
EXO_MODULE_SHA256="0b412656b758d8ea57978af3ea6cd28db8443318c86cf52375545d4341e97591"
EXO_MODULE_DIR="${PS_MODULE_DIR}/ExchangeOnlineManagement/${EXO_MODULE_VERSION}"

echo "=== EXO Tools startup ==="

# ---------------------------------------------------------------------------
# 1. Install PowerShell if this version is not present yet
# ---------------------------------------------------------------------------
if [ "$("${PWSH_BIN}" -v 2>/dev/null || true)" != "PowerShell ${PWSH_VERSION}" ]; then
    echo "[startup] Installing PowerShell ${PWSH_VERSION}..."
    wget -q \
        "https://github.com/PowerShell/PowerShell/releases/download/v${PWSH_VERSION}/powershell-${PWSH_VERSION}-linux-x64.tar.gz" \
        -O /tmp/pwsh.tar.gz
    echo "${PWSH_SHA256}  /tmp/pwsh.tar.gz" | sha256sum -c -
    # Unpack next to the target and rename, so an interrupted start leaves no partial install.
    rm -rf "${PWSH_DIR}.tmp"
    mkdir -p "${PWSH_DIR}.tmp"
    tar -xzf /tmp/pwsh.tar.gz -C "${PWSH_DIR}.tmp"
    chmod +x "${PWSH_DIR}.tmp/pwsh"
    rm -rf "${PWSH_DIR}"
    mv "${PWSH_DIR}.tmp" "${PWSH_DIR}"
    rm -f /tmp/pwsh.tar.gz
    echo "[startup] PowerShell installed at ${PWSH_BIN}"
fi

# ---------------------------------------------------------------------------
# 2. Install the ExchangeOnlineManagement module if this version is not present yet
# ---------------------------------------------------------------------------
if [ ! -d "${EXO_MODULE_DIR}" ]; then
    echo "[startup] Installing ExchangeOnlineManagement ${EXO_MODULE_VERSION}..."
    wget -q \
        "https://www.powershellgallery.com/api/v2/package/ExchangeOnlineManagement/${EXO_MODULE_VERSION}" \
        -O /tmp/exo-module.nupkg
    echo "${EXO_MODULE_SHA256}  /tmp/exo-module.nupkg" | sha256sum -c -
    # A .nupkg is a zip file; PowerShell unpacks it because unzip may not be installed.
    rm -rf "${PS_MODULE_DIR}"
    mkdir -p "$(dirname "${EXO_MODULE_DIR}")"
    "${PWSH_BIN}" -NonInteractive -NoProfile -Command \
        "[IO.Compression.ZipFile]::ExtractToDirectory('/tmp/exo-module.nupkg', '${EXO_MODULE_DIR}.tmp')"
    mv "${EXO_MODULE_DIR}.tmp" "${EXO_MODULE_DIR}"
    rm -f /tmp/exo-module.nupkg
    echo "[startup] ExchangeOnlineManagement module installed."
fi
# Let the PowerShell processes started by the app find the module.
export PSModulePath="${PS_MODULE_DIR}${PSModulePath:+:${PSModulePath}}"

# ---------------------------------------------------------------------------
# 3. Ensure the session directory exists
# ---------------------------------------------------------------------------
SESSION_DIR="${SESSION_FILE_DIR:-/home/flask_session}"
mkdir -p "${SESSION_DIR}"
chmod 700 "${SESSION_DIR}"
echo "[startup] SESSION_FILE_DIR=${SESSION_DIR}"

# ---------------------------------------------------------------------------
# 4. Export PWSH_PATH so the Node.js app can find it
# ---------------------------------------------------------------------------
export PWSH_PATH="${PWSH_BIN}"
echo "[startup] PWSH_PATH=${PWSH_PATH}"

# ---------------------------------------------------------------------------
# 5. Start the Node.js application
# ---------------------------------------------------------------------------
cd "${SITE_ROOT}"
echo "[startup] Starting Node.js on port ${PORT:-8000}..."
exec node app.js
