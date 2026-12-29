#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"

command -v node >/dev/null || { echo "Install Node.js 20 or later first."; exit 1; }
[ "$(node -p 'process.versions.node.split(".")[0]')" -ge 20 ] || { echo "Node.js 20 or later is required."; exit 1; }

npm install --omit=dev

if [ ! -f .env ]; then
  cp .env.example .env
  read -rp "TENANT_ID: " t; read -rp "CLIENT_ID: " c
  sed -i "s|^TENANT_ID=.*|TENANT_ID=$t|; s|^CLIENT_ID=.*|CLIENT_ID=$c|" .env
fi

MODELS="$HOME/.omp/agent/models.yml"
mkdir -p "$(dirname "$MODELS")"
if [ -f "$MODELS" ] && grep -q "m365-local" "$MODELS"; then
  echo "models.yml already contains m365-local."
elif [ -f "$MODELS" ]; then
  echo "models.yml already exists. Manually merge models.yml.snippet into $MODELS"
else
  cp models.yml.snippet "$MODELS"; echo "Created $MODELS"
fi

echo "Ready. Start with: cd $(pwd) && npm start"
