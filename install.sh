#!/usr/bin/env bash
# Course Objective Attainment Report Skill - macOS / Linux 一键安装脚本
set -euo pipefail

SKILL_NAME="course-attainment-report"
SCOPE="${1:-global}" # global | workbuddy | workspace | claude
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"

case "$SCOPE" in
  global)    TARGET_DIR="$HOME/.agents/skills/$SKILL_NAME" ;;
  workbuddy) TARGET_DIR="$HOME/.workbuddy/skills/$SKILL_NAME" ;;
  claude)    TARGET_DIR="$HOME/.claude/skills/$SKILL_NAME" ;;
  workspace) TARGET_DIR="$(pwd)/.agents/skills/$SKILL_NAME" ;;
  *) echo "用法: ./install.sh [global|workbuddy|workspace|claude]"; exit 1 ;;
esac

echo "==> 正在安装 [$SKILL_NAME] 到: $TARGET_DIR"
mkdir -p "$TARGET_DIR"

if [ "$SCRIPT_DIR" != "$TARGET_DIR" ]; then
  rsync -a --exclude='.git' "$SCRIPT_DIR/" "$TARGET_DIR/" 2>/dev/null || cp -R "$SCRIPT_DIR"/* "$TARGET_DIR/"
fi

PY_BIN="python3"
command -v python3 >/dev/null 2>&1 || PY_BIN="python"

if command -v "$PY_BIN" >/dev/null 2>&1; then
  echo "==> 正在检查并安装 Python 依赖..."
  "$PY_BIN" -m pip install -r "$TARGET_DIR/requirements.txt" -q
  echo "==> Python 依赖安装完成！"
else
  echo "⚠️ 未检测到 Python 3，请先安装 Python 3.8+ 后运行: pip install -r \"$TARGET_DIR/requirements.txt\""
fi

echo ""
echo "✅ 安装成功！技能路径: $TARGET_DIR"
echo "现在您可以在 AI Agent 中直接发送成绩登记表 (.xls/.xlsx) 生成课程目标达成度持续改进报告了！"
