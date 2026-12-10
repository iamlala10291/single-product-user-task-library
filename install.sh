#!/usr/bin/env bash
set -euo pipefail

SKILL_NAME="single-product-user-task-library"
SRC_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"

TARGETS=(
  "$HOME/.agents/skills/$SKILL_NAME"
  "$HOME/.codex/skills/$SKILL_NAME"
)

for DEST in "${TARGETS[@]}"; do
  mkdir -p "$(dirname "$DEST")"
  if [ "$SRC_DIR" = "$DEST" ]; then
    echo "Already in place: $DEST"
    continue
  fi
  rm -rf "$DEST"
  cp -R "$SRC_DIR" "$DEST"
  rm -rf "$DEST/.git"
  echo "Installed $SKILL_NAME -> $DEST"
done

echo "Done! Restart your AI assistant or start a new chat to trigger '$SKILL_NAME'."
