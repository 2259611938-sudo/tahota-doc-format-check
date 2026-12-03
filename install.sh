#!/usr/bin/env bash
# ============================================
#  泰和泰文书检查 Skill 一键安装（macOS / Linux）
#  安装到：DeepSeek(DSH) / Claude Code 的技能目录
# ============================================
set -e
HERE="$(cd "$(dirname "$0")" && pwd)"
SRC="$HERE/skill"

if [ ! -f "$SRC/SKILL.md" ]; then
    echo "[错误] 找不到 skill 目录，请保持解压后的文件夹结构完整后重试。"
    exit 1
fi

# 1) DeepSeek（DSH）
DST="$HOME/.dsh/skills/tahota-doc-format-check"
mkdir -p "$DST"
cp -R "$SRC/." "$DST/"
echo "[1/3] 已安装到 $DST"

# 2) Claude Code
CLAUDE="$HOME/.claude/skills/tahota-doc-format-check"
mkdir -p "$CLAUDE"
cp -R "$SRC/." "$CLAUDE/"
echo "[2/3] 已安装到 $CLAUDE"

# 3) Python 依赖（可选；DeepSeek 用户自带可跳过）
if command -v python3 >/dev/null 2>&1; then
    python3 -m pip install --quiet python-docx 2>/dev/null \
        && echo "[3/3] python-docx 已就绪（MCP 方式可用）" \
        || echo "[3/3] python3 存在但 pip 安装失败，MCP 方式暂不可用（不影响 DSH / 提示词版）"
else
    echo "[3/3] 未检测到 python3，跳过（DSH 用户自带运行环境，可忽略）"
fi

echo
echo "安装完成。打开（或重启）你的 AI 客户端，把 .docx 文书拖进去说："
echo "    用泰和泰文书检查 skill 检查这份文书"
echo
