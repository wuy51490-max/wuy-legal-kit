# 安装说明

## 前提

- macOS 或 Linux（Windows 见文末手工安装）
- Python 3.9 或更高版本
- Python 包：`python-docx`、`lxml`
- Claude Code 已安装并登录

## 一条口令（推荐）

把下面整段发给 Claude Code：

```text
帮我安装律师文书工具包，按顺序做：
1. git clone https://github.com/wuy51490-max/wuy-legal-kit.git ~/wuy-legal-kit
2. cd ~/wuy-legal-kit && bash install.sh
3. 如果提示缺 python-docx 或 lxml，先装好依赖再重试
4. 装完运行 python3 ~/.claude/法律文书/smoke_fill.py
5. 有模板失败就修到全过，最后告诉我装了什么、自检结果
```

## 手工安装

```bash
git clone https://github.com/wuy51490-max/wuy-legal-kit.git ~/wuy-legal-kit

# 依赖（二选一）
python3 -m pip install --user python-docx lxml

cd ~/wuy-legal-kit
bash install.sh
```

安装脚本做四件事：

1. 检查 Python 依赖
2. 把 `legal-docs/` 链接为 `~/.claude/法律文书`（原有同名目录会先备份，带 `.backup.时间戳`）
3. 把两个技能链接到 `~/.claude/skills/`
4. 把四条规则复制到 `~/.claude/rules/`（同名文件先备份）

如果 `~/.claude/法律文书` 里已有 `工作区`（真实案件材料），脚本会停下，不覆盖。先自行备份并移走，或用 `CLAUDE_HOME` 指定别的安装位置。

## 自检

```bash
python3 ~/.claude/法律文书/smoke_fill.py
```

全部模板应显示“通过”。有失败时把输出发给我。

## 常见问题

### pip 报 externally-managed-environment

系统 Python 不允许直接安装包。建一个虚拟环境：

```bash
python3 -m venv ~/.claude/法律文书/.venv
~/.claude/法律文书/.venv/bin/pip install python-docx lxml
```

之后运行脚本时用这个环境里的 Python：

```bash
~/.claude/法律文书/.venv/bin/python3 ~/.claude/法律文书/smoke_fill.py
```

### 规则没有生效

在 `~/.claude/CLAUDE.md` 末尾加：

```text
@rules/contract-revision-scope.md
@rules/chinese-typography-and-legal-templates.md
@rules/litigation-doc-generation-single-path.md
@rules/complaint-no-strategy-disclosure.md
```

### 提示找不到模板或脚本

确认 `~/.claude/法律文书` 是符号链接：

```bash
ls -l ~/.claude/法律文书
```

应指向 `~/wuy-legal-kit/legal-docs`。不要把克隆下来的目录移走。

### Windows

安装脚本只支持 macOS / Linux。Windows 手工做：

1. 克隆仓库到 `%USERPROFILE%\wuy-legal-kit`
2. 安装 Python 依赖
3. 把 `legal-docs` 复制成 `%USERPROFILE%\.claude\法律文书`
4. 把 `skills\wuy-contract-drafting`、`skills\contract-revision` 复制到 `%USERPROFILE%\.claude\skills\`
5. 把 `rules\*.md` 复制到 `%USERPROFILE%\.claude\rules\`

## 卸载

删除以下链接或目录即可（不会自动删除备份）：

- `~/.claude/法律文书`
- `~/.claude/skills/wuy-contract-drafting`
- `~/.claude/skills/contract-revision`
- `~/.claude/rules/` 下对应的四个文件

需要恢复原文件时，用 `.backup.时间戳` 改回原名。
