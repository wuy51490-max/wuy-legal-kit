# 律师文书工具包（wuy-legal-kit）

给律师用的 Claude Code 文书工具包：法律文书模板、模板填充引擎、合同起草流程、带 Word 修订痕迹的合同修改流程。

## 一条口令安装

把下面整段发给同事的 Claude Code：

```text
帮我安装律师文书工具包，按顺序做：
1. git clone https://github.com/wuy51490-max/wuy-legal-kit.git ~/wuy-legal-kit
2. cd ~/wuy-legal-kit && bash install.sh
3. 如果提示缺 python-docx 或 lxml，先装好依赖再重试
4. 装完运行 python3 ~/.claude/法律文书/smoke_fill.py
5. 有模板失败就修到全过，最后告诉我装了什么、自检结果
```

同事不需要 GitHub 账号，公开仓库可直接克隆。手工安装见 [INSTALL.md](INSTALL.md)。

## 包含什么

- **18 项文书模板**：起诉状、答辩状、上诉状、代理词、质证意见、证据目录、执行、保全、管辖异议、再审、撤诉、开庭提纲、授权委托书、合同起草模板等
- **模板填充引擎** `fill.py`：只改文字节点，保留模板字体、行距、缩进、页眉
- **md 转 docx** `md2docx.py`：长文先写 Markdown，再按模板出 Word；会拦下代码块、表格、列表符号
- **合同修改** `redline_docx.py`：生成 Word 原生修订痕迹（`w:ins` / `w:del`）和批注，对方可逐条接受或拒绝
- **合同修改流程** `contract-revision` skill：先问商务条款是否谈定，只改法律问题和逻辑漏洞，商务风险只提示
- **合同起草流程** `wuy-contract-drafting` skill：拷问需求 → 行业调研 → 按模板落地
- **格式核验** `check_format.py`、模板体检 `smoke_fill.py`

## 不包含什么

- **第三方诉讼工具箱**（litigation-hub、要件分析等）：版权不属于本项目，未随包分发；需要时请自行取得原作者授权
- **律所抬头函件模板**（律师函、所函、介绍信）：涉及律所标识，公开仓库不提供，避免被冒用
- **客户资料、案件台账、工作区**：一律不在仓库里
- **律师工作台**：另一个项目，本包不含

## 安装后怎么用

### 出诉讼文书

```bash
python3 ~/.claude/法律文书/fill.py \
  ~/.claude/法律文书/templates/民事起诉状.docx \
  content.json 民事起诉状.docx
```

`content.json` 的字段示例见 [examples/fill-content.example.json](examples/fill-content.example.json)。也可以直接对 Claude 说：“按民事起诉状模板出一份文书，内容是……”，它会读模板占位符再填。

### 改合同

对 Claude 说：“改这份合同，出带修订痕迹的稿子”，会触发 `contract-revision` 流程：

1. 先问商务条款是否谈定、我方立场、有无不能动的条款
2. 读原文，列出法律问题和逻辑漏洞
3. 生成 `edits.json`，运行 `redline_docx.py`
4. 输出修订稿和修改清单；商务条款风险单独提示

示例：[examples/edits.example.json](examples/edits.example.json)

### 起草合同

对 Claude 说：“起草一份 XX 合同”，会触发 `wuy-contract-drafting`：先拷问需求，再调研行业，最后复制合同起草模板落地。

## 规则

安装脚本会把四条规则放进 `~/.claude/rules/`：

- `contract-revision-scope.md`：商务条款谈定的不改，只改法律问题
- `chinese-typography-and-legal-templates.md`：中文标点体例、文书模板入口
- `litigation-doc-generation-single-path.md`：诉讼文书只走模板 + `fill.py`
- `complaint-no-strategy-disclosure.md`：一审起诉状不列条文号、不摊底牌

如果 Claude Code 没有自动读取 `rules/`，在 `~/.claude/CLAUDE.md` 里加 `@rules/...` 引用，具体见 [INSTALL.md](INSTALL.md)。

## 依赖

- Python 3.9+
- `python-docx`、`lxml`
- Claude Code（或任何能运行本地脚本的 Agent 运行时）
- 法条核验源（北大法宝／本地知识库／公开权威检索）不随包提供；核不到条文时用一般性表述，不编条文号

## 使用边界

本包供律师个人执业使用。不得转售、不得作为商业产品分发、不得去掉署名后对外发布。模板和脚本按现状提供，不构成法律意见；正式文书交付前仍须律师本人核对。

第三方商标、法条、模板格式归各自权利人所有。详见 [LICENSE](LICENSE)。

## 更新

```bash
cd ~/wuy-legal-kit && git pull
```

安装用的是符号链接，更新仓库即更新 `~/.claude/法律文书` 和技能。不要移动或删除 `~/wuy-legal-kit`。
