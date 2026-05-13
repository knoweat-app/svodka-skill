#!/bin/bash
# Устанавливает skill в Claude Code (локально или на сервере)
set -e

SKILLS_DIR="$HOME/.claude/skills"
SKILL_FILE="$(cd "$(dirname "$0")" && pwd)/skill.md"
TARGET="$SKILLS_DIR/svodka-setup.md"

mkdir -p "$SKILLS_DIR"
cp "$SKILL_FILE" "$TARGET"

echo "✅ Claude Code skill установлен: $TARGET"
echo ""
echo "  Запусти Claude Code в этой директории и выполни:"
echo "    /svodka-setup"
echo ""
echo "──────────────────────────────────────────────────"
echo ""
echo "  Используешь Codex CLI? Установка не нужна."
echo "  Codex читает AGENTS.md автоматически. Просто:"
echo "    codex"
echo "  или:"
echo "    codex \"помоги настроить систему отчётов\""
