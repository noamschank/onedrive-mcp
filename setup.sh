#!/usr/bin/env bash
# Guided setup for your own OneDrive connector on Fly.io. Run it from the repository folder:
#   ./setup.sh
# Run it twice: the first run reserves your server address (Azure needs it), the second run, after the
# Azure step in the README, deploys. Safe to run again; it reuses what already exists.
set -euo pipefail
cd "$(dirname "$0")"

FLY="${FLY:-$HOME/.fly/bin/flyctl}"
if ! [ -x "$FLY" ]; then
  if command -v flyctl >/dev/null; then FLY="$(command -v flyctl)"; else
    echo "flyctl is missing. Install it with:  curl -L https://fly.io/install.sh | sh"; exit 1; fi
fi
if ! "$FLY" auth whoami >/dev/null 2>&1; then
  echo "Log in to Fly.io first:  $FLY auth login"; exit 1
fi

# ---- step 1: the Fly.io app (its address is the redirect URI for Azure)
if [ -f fly.toml ]; then
  APP=$(sed -n "s/^app = '\(.*\)'/\1/p" fly.toml)
else
  APP="onedrive-mcp-$(( RANDOM * 32768 + RANDOM ))"
  APP="${APP:0:30}"
  "$FLY" apps create "$APP" >/dev/null
  sed "s/CHANGE-ME\.fly\.dev/$APP.fly.dev/; s/^app = 'CHANGE-ME'/app = '$APP'/" fly.toml.example > fly.toml
  echo "Created the Fly.io app $APP."
fi
REDIRECT="https://$APP.fly.dev/ms/callback"

if grep -q "MS_CLIENT_ID = 'CHANGE-ME'" fly.toml; then
  echo
  echo "Your redirect URI for Azure is:"
  echo "  $REDIRECT"
  echo
  read -r -p "Have you finished the Azure app registration (README, step 2)? [y/N] " done
  if [ "${done:-n}" != "y" ]; then
    echo "Do the Azure step now, then run ./setup.sh again."; exit 0
  fi
  read -r -p "Application (client) ID from Azure: " CID
  [[ "$CID" =~ ^[0-9a-fA-F-]{36}$ ]] || { echo "That does not look like a client ID."; exit 1; }
  read -r -p "Name of the Azure app (its folder becomes Apps/<name>): " AZNAME
  read -r -p "Your name, for Word comments and tracked changes: " AUTHOR
  AUTHOR=${AUTHOR//\'/’}; AZNAME=${AZNAME//\'/’}  # a plain ' would end the value in fly.toml
  INITIALS=$(echo "$AUTHOR" | awk '{for(i=1;i<=NF;i++) printf toupper(substr($i,1,1))}')
  esc() { printf '%s' "$1" | sed "s/[\\/&']/\\\\&/g"; }
  sed -i.bak "s/MS_CLIENT_ID = 'CHANGE-ME'/MS_CLIENT_ID = '$CID'/; \
s/COMMENT_AUTHOR = 'Your Name'/COMMENT_AUTHOR = '$(esc "$AUTHOR")'/; \
s/COMMENT_INITIALS = 'YN'/COMMENT_INITIALS = '$INITIALS'/; \
s/APP_FOLDER = 'Apps\/CHANGE-ME'/APP_FOLDER = 'Apps\/$(esc "$AZNAME")'/" fly.toml && rm fly.toml.bak
fi

# ---- step 2: storage, secrets, deploy
if ! "$FLY" volumes list --app "$APP" 2>/dev/null | grep -q onedrive_data; then
  "$FLY" volumes create onedrive_data --app "$APP" --region fra --size 1 --yes >/dev/null
  echo "Created the encrypted storage volume."
fi

SECRETS=$("$FLY" secrets list --app "$APP" 2>/dev/null || true)
if ! grep -q MS_CLIENT_SECRET <<<"$SECRETS"; then
  read -r -s -p "Azure client secret (the VALUE, not the Secret ID; input is hidden): " SECRET; echo
  "$FLY" secrets set --app "$APP" --stage MS_CLIENT_SECRET="$SECRET" >/dev/null
  unset SECRET
fi
if ! grep -q CONNECTOR_PASSPHRASE <<<"$SECRETS"; then
  P=$(openssl rand -hex 16)
  if command -v security >/dev/null; then
    security add-generic-password -a "$USER" -s onedrive-mcp -w "$P" -U
    echo "Created your connector passphrase and saved it in the macOS Keychain as 'onedrive-mcp'."
    echo "Copy it any time with:  security find-generic-password -s onedrive-mcp -w | pbcopy"
  else
    echo "Your connector passphrase (write it down now, it is not shown again):  $P"
  fi
  "$FLY" secrets set --app "$APP" --stage CONNECTOR_PASSPHRASE="$P" >/dev/null
  unset P
fi

echo "Deploying (takes a few minutes the first time)..."
"$FLY" deploy --remote-only --ha=false

cat <<EOF

Done. Two steps are left (README, steps 4 and 5):
  1. Microsoft sign-in, once:  https://$APP.fly.dev/ms/login
  2. In Claude: Settings > Connectors > Add custom connector, URL  https://$APP.fly.dev/mcp
EOF
