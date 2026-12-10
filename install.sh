#!/usr/bin/env bash
# 律师文书工具包安装脚本（macOS / Linux）
# 用法：bash install.sh
# 可用 CLAUDE_HOME 指定安装目录（默认 ~/.claude）

set -euo pipefail

KIT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
CLAUDE_HOME="${CLAUDE_HOME:-$HOME/.claude}"
STAMP="$(date +%Y%m%d-%H%M%S)"
LEGAL="$CLAUDE_HOME/法律文书"

say() { printf '%s\n' "$*"; }

if ! command -v python3 >/dev/null 2>&1; then
  say "缺少 python3。请先安装 Python 3.9 或更高版本。"
  exit 2
fi

if ! python3 -c "import docx, lxml" >/dev/null 2>&1; then
  say "缺少 Python 依赖 python-docx 或 lxml。先运行："
  say "  python3 -m pip install --user python-docx lxml"
  say "如系统禁止 pip 写入，可先建虚拟环境，再用该环境里的 python3 运行本安装脚本和后续脚本。"
  exit 3
fi

mkdir -p "$CLAUDE_HOME/skills" "$CLAUDE_HOME/rules"

# ---- 1. 文书模板与脚本 ----
if [ -L "$LEGAL" ] && [ "$(readlink "$LEGAL")" = "$KIT_DIR/legal-docs" ]; then
  say "文书目录已是本工具包链接，跳过。"
else
  if [ -e "$LEGAL" ]; then
    if [ -e "$LEGAL/工作区" ]; then
      say "检测到 $LEGAL 里有 工作区（真实案件材料）。为避免误动，安装停止。"
      say "请先自行备份并移走该目录，或用 CLAUDE_HOME 指定别的安装位置。"
      exit 4
    fi
    mv "$LEGAL" "$LEGAL.backup.$STAMP"
    say "原 $LEGAL 已备份到 $LEGAL.backup.$STAMP"
  fi
  ln -s "$KIT_DIR/legal-docs" "$LEGAL"
  say "已链接：$LEGAL -> $KIT_DIR/legal-docs"
fi

# ---- 2. 技能 ----
for skill in wuy-contract-drafting contract-revision; do
  src="$KIT_DIR/skills/$skill"
  dest="$CLAUDE_HOME/skills/$skill"
  if [ -L "$dest" ] && [ "$(readlink "$dest")" = "$src" ]; then
    say "技能 $skill 已链接，跳过。"
    continue
  fi
  if [ -e "$dest" ]; then
    mv "$dest" "$dest.backup.$STAMP"
    say "原技能 $dest 已备份到 $dest.backup.$STAMP"
  fi
  ln -s "$src" "$dest"
  say "已链接技能：$dest -> $src"
done

# ---- 3. 规则 ----
for f in "$KIT_DIR"/rules/*.md; do
  base="$(basename "$f")"
  dest="$CLAUDE_HOME/rules/$base"
  if [ -e "$dest" ] && ! cmp -s "$f" "$dest"; then
    cp "$dest" "$dest.backup.$STAMP"
    say "原规则 $base 已备份到 $dest.backup.$STAMP"
  fi
  cp "$f" "$dest"
  say "已安装规则：$base"
done

say ""
say "安装完成。"
say "  - 文书目录：$LEGAL"
say "  - 技能：$CLAUDE_HOME/skills/wuy-contract-drafting、contract-revision"
say "  - 规则：$CLAUDE_HOME/rules/"
say ""
say "下一步自检："
say "  python3 \"$LEGAL/smoke_fill.py\""
say ""
say "如果 Claude Code 没有自动读取 rules/，在 $CLAUDE_HOME/CLAUDE.md 里加："
say "  @rules/contract-revision-scope.md"
say "  @rules/chinese-typography-and-legal-templates.md"
say "  @rules/litigation-doc-generation-single-path.md"
say "  @rules/complaint-no-strategy-disclosure.md"
