#!/usr/bin/env bash
set -euo pipefail
if [ -z "${1:-}" ]; then
  echo "Usage: ./new-client.sh <client-slug>"
  exit 1
fi

CLIENT="$1"
DASHBOARD_DIR="$(cd "$(dirname "$0")" && pwd)"
if [ -n "${HUBSPOT_WORKSPACE:-}" ]; then
  BASE_DIR="$HUBSPOT_WORKSPACE"
elif [ -s "$DASHBOARD_DIR/.workspace-path" ]; then
  BASE_DIR="$(cat "$DASHBOARD_DIR/.workspace-path")"
else
  BASE_DIR="$DASHBOARD_DIR"
fi
CLIENT_DIR="$BASE_DIR/clients/$CLIENT"
AGENT_DIR="$BASE_DIR/.opencode/agents"
AGENT_FILE="$AGENT_DIR/$CLIENT.md"
TODAY=$(date +%Y-%m-%d)
mkdir -p "$AGENT_DIR"

if [ -d "$CLIENT_DIR" ]; then
  echo "Error: Client '$CLIENT' already exists."
  exit 1
fi

cp -R "$BASE_DIR/_templates/client-starter" "$CLIENT_DIR"
[ -f "$CLIENT_DIR/hubspot.config.yml" ] && chmod 600 "$CLIENT_DIR/hubspot.config.yml"

# Stamp placeholders
sed -i "s/\[Replace with Client Name\]/$CLIENT/g; s/\[Client Name\]/$CLIENT/g; s/\[slug\]/$CLIENT/g; s/\[YYYY-MM-DD\]/$TODAY/g" \
  "$CLIENT_DIR/AGENTS.md" "$CLIENT_DIR/CLIENT_STATUS.md"

# Git setup
if [ ! -d "$CLIENT_DIR/.git" ]; then
  git -C "$CLIENT_DIR" init -q
  git -C "$CLIENT_DIR" add -A
  git -C "$CLIENT_DIR" -c user.name="hs-architect" -c user.email="hs-architect@localhost" \
    commit -q -m "chore: initial $CLIENT snapshot"
fi

cat << EOF > "$AGENT_FILE"
---
description: Dedicated HubSpot sub-agent strictly locked to clients/$CLIENT
mode: subagent
permissions:
  - action: read
    resource: clients/$CLIENT/**/*
    effect: allow
  - action: edit
    resource: clients/$CLIENT/**/*
    effect: allow
---
You are the dedicated HubSpot developer and project sub-agent for **$CLIENT**.
- **Strict Directory Boundary:** You may ONLY read, edit, or run commands inside \`clients/$CLIENT/\`. Never access \`clients/<other-client>/\` or workspace root files.
- **Status & Context:** When asked for status, report ONLY on \`clients/$CLIENT/\`, and keep \`clients/$CLIENT/CLIENT_STATUS.md\` updated in plain English.
- **HubSpot CLI:** Always run \`hs\` commands inside \`clients/$CLIENT/\` (e.g., \`cd clients/$CLIENT && hs project upload\`). Never read or print \`hubspot.config.yml\`.
- **No Unapproved Publishing:** Never upload or deploy without explicit approval.
EOF

# Auto-update WORKSPACE_TRACKER.md if python/hubcore is available
if [ -f "$BASE_DIR/bin/hubcore.py" ]; then
  python3 "$BASE_DIR/bin/hubcore.py" sync-tracker >/dev/null 2>&1 || true
fi

echo "Created client '$CLIENT' at $CLIENT_DIR"
