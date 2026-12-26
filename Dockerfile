# ============================================================
# EXO Tools – Dockerfile
# Builds a container with Node.js 24, PowerShell 7.6, and
# the ExchangeOnlineManagement module pre-installed.
# ============================================================

FROM node:24-slim

ARG GIT_COMMIT=unknown
ARG BUILD_TIME=unknown
ARG POWERSHELL_DEB_SHA256=dba28fb5352c8f4a305ef5bdcbfac321419adb11183197e8a33b5aaf0b75c6e2
ARG EXO_MODULE_SHA256=0b412656b758d8ea57978af3ea6cd28db8443318c86cf52375545d4341e97591

ENV NODE_ENV=production \
    GIT_COMMIT=${GIT_COMMIT} \
    BUILD_TIME=${BUILD_TIME}

# ---------------------------------------------------------------------------
# System dependencies + PowerShell Core
# ---------------------------------------------------------------------------
RUN apt-get update && apt-get install -y --no-install-recommends \
        curl \
        ca-certificates \
        unzip \
    && apt-get clean \
    && rm -rf /var/lib/apt/lists/*

ADD https://github.com/PowerShell/PowerShell/releases/download/v7.6.11/powershell_7.6.11-1.deb_amd64.deb /tmp/powershell.deb

# ---------------------------------------------------------------------------
# Pre-install ExchangeOnlineManagement PowerShell module
# (3.10.0 and later need PowerShell 7.6; startup.sh pins the same versions)
# ---------------------------------------------------------------------------
ADD https://www.powershellgallery.com/api/v2/package/ExchangeOnlineManagement/3.11.1 /tmp/ExchangeOnlineManagement.3.11.1.nupkg

RUN echo "${POWERSHELL_DEB_SHA256}  /tmp/powershell.deb" | sha256sum -c - \
    && echo "${EXO_MODULE_SHA256}  /tmp/ExchangeOnlineManagement.3.11.1.nupkg" | sha256sum -c - \
    && dpkg-deb --info /tmp/powershell.deb >/dev/null \
    && unzip -tq /tmp/ExchangeOnlineManagement.3.11.1.nupkg >/dev/null \
    && apt-get update \
    && apt-get install -y --no-install-recommends /tmp/powershell.deb \
    && mkdir -p /tmp/exo-module \
    && mkdir -p /usr/local/share/powershell/Modules/ExchangeOnlineManagement/3.11.1 \
    && unzip -q /tmp/ExchangeOnlineManagement.3.11.1.nupkg -d /tmp/exo-module \
    && cp -R /tmp/exo-module/. /usr/local/share/powershell/Modules/ExchangeOnlineManagement/3.11.1/ \
    && pwsh -NonInteractive -NoProfile -Command "Import-Module ExchangeOnlineManagement -ErrorAction Stop" \
    && apt-get clean \
    && rm -rf /var/lib/apt/lists/* /tmp/powershell.deb /tmp/ExchangeOnlineManagement.3.11.1.nupkg /tmp/exo-module

# ---------------------------------------------------------------------------
# Node.js application
# ---------------------------------------------------------------------------
WORKDIR /app

COPY package.json package-lock.json ./
# The app runs without a package manager. Removing them also removes their vulnerabilities,
# which cannot be fixed here and would fail the scan in release.yml.
RUN npm ci --omit=dev \
    && npm cache clean --force \
    && rm -rf /usr/local/lib/node_modules /opt/yarn-* \
        /usr/local/bin/npm /usr/local/bin/npx /usr/local/bin/corepack \
        /usr/local/bin/yarn /usr/local/bin/yarnpkg

COPY . .

# Directory for the EXO certificate (mount at runtime)
RUN mkdir -p /app/certs

# Non-root user for security
RUN useradd -m -r appuser && chown -R appuser /app
USER appuser

EXPOSE 5000

CMD ["node", "app.js"]
