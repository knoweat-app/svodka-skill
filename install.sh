#!/bin/bash
# Устанавливает skill в Claude Code (локально или на сервере)
set -e

SKILLS_DIR="$HOME/.claude/skills"
SKILL_FILE="$(cd "$(dirname "$0")" && pwd)/skill.md"
TARGET="$SKILLS_DIR/svodka-setup.md"

mkdir -p "$SKILLS_DIR"
cp "$SKILL_FILE" "$TARGET"

echo "✅ Skill установлен: $TARGET"
echo ""
echo "Теперь в Claude Code выполни:"
echo "  /svodka-setup"
echo ""
echo "Или запусти Claude Code в этой директории:"
echo "  cd $(dirname "$SKILL_FILE")"
echo "  claude"
