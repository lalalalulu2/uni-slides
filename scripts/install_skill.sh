#!/usr/bin/env bash
set -euo pipefail

# Install uni-slides skill into Antigravity, Claude Code, Codex, or Cursor.
# Usage:
#   ./scripts/install_skill.sh [antigravity|claude|codex|all] [--copy]

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
REPO_ROOT="$(cd "${SCRIPT_DIR}/.." && pwd)"
SKILL_SRC="${REPO_ROOT}/skills/uni-slides"

TARGET="${1:-antigravity}"
MODE="${2:---symlink}"

install_to() {
  local dest_parent="$1"
  local dest="${dest_parent}/uni-slides"
  mkdir -p "${dest_parent}"

  if [ -e "${dest}" ] || [ -L "${dest}" ]; then
    rm -rf "${dest}"
  fi

  if [ "${MODE}" = "--copy" ]; then
    cp -R "${SKILL_SRC}" "${dest}"
    echo "[copied]  ${SKILL_SRC} -> ${dest}"
  else
    ln -s "${SKILL_SRC}" "${dest}"
    echo "[linked]  ${SKILL_SRC} -> ${dest}"
  fi
}

case "${TARGET}" in
  antigravity)
    install_to "${HOME}/.gemini/config/skills"
    ;;
  claude)
    install_to "${HOME}/.claude/skills"
    ;;
  codex)
    install_to "${HOME}/.agents/skills"
    ;;
  all)
    install_to "${HOME}/.gemini/config/skills"
    install_to "${HOME}/.claude/skills"
    install_to "${HOME}/.agents/skills"
    ;;
  *)
    echo "Usage: $0 [antigravity|claude|codex|all] [--copy|--symlink]" >&2
    exit 1
    ;;
esac

echo "Done! Scripts embed PEP 723 dependencies and run from any directory via: uv run <skill_dir>/scripts/build_deck.py (Node.js/npx needed only for HTML)."
