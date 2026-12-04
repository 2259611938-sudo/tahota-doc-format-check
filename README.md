# 泰和泰文书检查 Skill（tahota-doc-format-check）

> 🤖 **把这句话发给你的 AI，让它自己安装：**
>
> 请打开 https://github.com/2259611938-sudo/tahota-doc-format-check 的 README.md，按「安装」一节把这套文书检查技能装好，之后用它检查我上传的 .docx 法律文书。

只查**格式与低级文字错误**：错别字、错标点、错序号、重复字、日期非法、字体、字号、行距、首行缩进、对齐、页边距、标题层级。
不做法律意见内容审查、不重写正文，**永不修改原始文件**（修改建议由 fix.py 另存「_修正版.docx」执行）。

---

## 律师三句话上手

1. 把 .docx 文书拖给 AI；
2. 说：「用泰和泰文书检查 skill 检查这份文书」；
3. 收到检查报告（✅已自动修 N 处 / ✋需你拍板 M 处）后，回复「全部修改」或「改 ①②③」。

## 安装（按你的 AI 客户端选一种）

### 方式 A：DeepSeek（DSH）——全功能

- 下载本仓库 ZIP（Code → Download ZIP），解压；
- 把 `skill` 文件夹复制到 `C:\Users\你的用户名\.dsh\skills\`；
  （Win + R，粘贴 `%USERPROFILE%\.dsh\skills`，回车即直达）
- 新开一个对话即可用。Windows 也可直接双击 `install.bat` 一键完成。

### 方式 B：Claude Code / 支持 skill 目录的客户端——全功能

双击 `install.bat`（Windows），或命令行执行 `install.sh`（macOS / Linux）。

### 方式 C：WorkBody / 豆包 / 任何只聊天的 AI——文字层检查

打开 `prompt/WorkBody任务指令.txt`，把**全文内容**粘贴给你的 AI（WorkBody 粘贴进任务描述，豆包粘贴进对话或智能体人设），附上文书文件即可。
提示词版只查文字（错别字/标点/序号/重复字/日期），**读不到字体字号等格式**；要格式全查请用方式 A/B/D。

### 方式 D：任何支持 MCP 的客户端——全功能

在客户端的 MCP 配置里加：

```json
{
  "mcpServers": {
    "tahota-doc-check": {
      "command": "python",
      "args": ["mcp/server.py"],
      "cwd": "<本仓库解压后的根目录>"
    }
  }
}
```

前提：本机 Python 3.9+，且 `pip install python-docx` 已装。（DeepSeek 用户无需另装，用其自带 python 即可。）

## 仓库结构

| 路径 | 内容 |
|---|---|
| `skill/` | 完整 skill：SKILL.md + 规则库（rules/）+ 检查器（scripts/）+ 演示用例（cases/） |
| `prompt/` | 通用提示词版：`检查说明.md`（完整规则）、`WorkBody任务指令.txt`（单次粘贴即用） |
| `mcp/server.py` | MCP 工具封装（零依赖 stdio JSON-RPC） |
| `install.bat` / `install.sh` | Windows / macOS·Linux 一键安装 |
| `release_tools/` | 发布辅助：提示词生成、GitHub 上传 |

## 更新

重新下载 ZIP、覆盖同名文件夹即可；检查报告抬头印有规则库版本号，更新后以新版本为准。

## 需要所里的模板库吗？

**不需要。** 检查规则已经提炼进 `skill/rules/*.json`（字体、字号、行距、缩进、页边距、标题层级、编号体例、标点、错别字、红线词、白名单），检查器不读取任何原始模板，也不联网。

- 律师端：装好就能查，不需要《文书基础要求》或那 89 份模板。
- 自测脚本 `selftest.py` 是维护者用的，它需要模板库（`--base` 指定）；律师端无需运行。
- 规则是**快照**：所里规范或模板更新后，需要维护者重建规则库并发布新版本，GitHub 上的副本不会自动跟着变。

## 使用声明

本工具依据泰和泰律师事务所内部《文书基础要求》及模板提炼，仅供本所内部使用；规则以所内最新通知为准。检查结果供人工复核，不替代律师最终审阅。
