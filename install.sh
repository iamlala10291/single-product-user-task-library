#!/usr/bin/env bash
set -euo pipefail
name="single-product-user-task-library"
src="$(cd "$(dirname "$0")" && pwd -P)"
install_skill() {
  local root="$1" dest="$1/$name"
  mkdir -p "$root"
  if [[ -e "$dest" || -L "$dest" ]]; then
    if [[ -d "$dest" && "$(cd "$dest" && pwd -P)" == "$src" ]]; then
      echo "Already in place: $dest"
      return
    fi
    echo "Unchanged: $dest exists. Review and back it up before upgrading." >&2
    return 1
  fi
  mkdir "$dest"
  for item in SKILL.md README.md README_团队上手指南.md references scripts; do
    if [[ "$item" == scripts ]]; then
      mkdir "$dest/scripts"
      cp "$src"/scripts/*.py "$dest/scripts/"
      if [[ -f "$src/scripts/input.example.json" ]]; then cp "$src/scripts/input.example.json" "$dest/scripts/"; fi
    else
      cp -R "$src/$item" "$dest/"
    fi
  done
  echo "Installed: $dest"
}
if [[ $# -gt 0 ]]; then
  for root in "$@"; do install_skill "$root"; done
else
  install_skill "$HOME/.agents/skills"
  install_skill "$HOME/.codex/skills"
fi
