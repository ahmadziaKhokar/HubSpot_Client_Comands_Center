#!/usr/bin/env bash
set -euo pipefail

DASHBOARD_DIR="$(cd "$(dirname "$0")" && pwd)"
if [ -n "${HUBSPOT_WORKSPACE:-}" ]; then
  BASE_DIR="$HUBSPOT_WORKSPACE"
elif [ -s "$DASHBOARD_DIR/.workspace-path" ]; then
  BASE_DIR="$(cat "$DASHBOARD_DIR/.workspace-path")"
else
  BASE_DIR="$DASHBOARD_DIR"
fi
cd "$BASE_DIR"

ask_input() {
  if command -v zenity >/dev/null 2>&1; then
    zenity --entry \
      --title="New HubSpot Client Workspace" \
      --text="Enter new client slug (lowercase letters & hyphens only, e.g. acme-corp):" \
      --width=420
  elif command -v kdialog >/dev/null 2>&1; then
    kdialog --title "New HubSpot Client Workspace" \
      --inputbox "Enter new client slug (lowercase letters & hyphens only, e.g. acme-corp):"
  else
    read -rp "Enter new client slug (e.g. acme-corp): " RAW_NAME
    echo "$RAW_NAME"
  fi
}

show_msg() {
  local TYPE="$1" TITLE="$2" BODY="$3"
  if command -v zenity >/dev/null 2>&1; then
    zenity "--$TYPE" --title="$TITLE" --text="$BODY" --width=440
  elif command -v kdialog >/dev/null 2>&1; then
    [ "$TYPE" = "error" ] && kdialog --error "$BODY" --title "$TITLE" || kdialog --msgbox "$BODY" --title "$TITLE"
  else
    echo "[$TITLE] $BODY"
  fi
}

RAW_CLIENT=$(ask_input || true)
[ -z "${RAW_CLIENT:-}" ] && exit 0

# Sanitize to lowercase slug (spaces/underscores -> hyphens)
CLIENT=$(echo "$RAW_CLIENT" | tr '[:upper:]' '[:lower:]' | sed -E 's/[^a-z0-9-]+/-/g; s/^-+|-+$//g')

if [ -z "$CLIENT" ]; then
  show_msg "error" "Invalid Client Name" "Please enter at least one letter or number."
  exit 1
fi

if ! OUTPUT=$("$BASE_DIR/new-client.sh" "$CLIENT" 2>&1); then
  show_msg "error" "Failed to Create Client" "$OUTPUT"
  exit 1
fi

show_msg "info" "Client Ready: $CLIENT" "✅ Created isolated client folder:\nclients/$CLIENT/\n\n✅ Registered sub-agent: @$CLIENT\n✅ Local Git timeline initialized\n\nNext: Run 'hs account auth' inside clients/$CLIENT/ to connect its HubSpot portal."
