#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""泰和泰文书检查 MCP 工具（零依赖 stdio JSON-RPC 2.0）。

在任意支持 MCP 的客户端里配置:
{ "mcpServers": { "tahota-doc-check": {
    "command": "python", "args": ["mcp/server.py"],
    "cwd": "<本仓库根目录>" } } }

前提: python 3.9+ 且已安装 python-docx (pip install python-docx)。
DeepSeek 用户可把 command 换成其自带 python.exe（自带 python-docx）。
"""
import json
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
CHECK_PY = os.path.normpath(os.path.join(HERE, "..", "skill", "scripts", "check.py"))

TOOLS = [
    {
        "name": "check_docx",
        "description": (
            "检查泰和泰律师事务所法律文书（.docx 文件或目录）的排版格式与低级文字错误："
            "错别字、错标点、错序号、重复字、日期非法、字体、字号、行距、首行缩进、对齐、"
            "页边距、标题层级。返回中文 Markdown 检查报告（确定问题/疑似问题/待确认项/规则依据索引）。"
            "只做检查，不修改文件，不做法律意见内容审查。"
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "path": {
                    "type": "string",
                    "description": "待检 .docx 文件的绝对路径，或包含多个 .docx 的目录路径",
                }
            },
            "required": ["path"],
        },
    }
]


def _run_check(path):
    env = dict(os.environ)
    env.setdefault("PYTHONIOENCODING", "utf-8")
    try:
        r = subprocess.run(
            [sys.executable, CHECK_PY, os.path.abspath(path)],
            capture_output=True, text=True, encoding="utf-8",
            errors="replace", env=env, timeout=900,
        )
    except Exception as e:  # noqa: BLE001
        return ("[错误] 检查器执行失败：%s\n"
                "请确认 python 已安装 python-docx（pip install python-docx）。" % e)
    out = r.stdout or ""
    if r.returncode != 0:
        out += "\n\n[检查器退出码 %d]\n%s" % (r.returncode, (r.stderr or "")[-800:])
    return out


def main():
    if sys.platform == "win32":
        try:
            sys.stdin.reconfigure(encoding="utf-8", errors="replace")
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        except Exception:  # noqa: BLE001
            pass
    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        try:
            msg = json.loads(line)
        except Exception:  # noqa: BLE001
            continue
        mid = msg.get("id")
        method = msg.get("method")
        if method == "initialize":
            reply = {
                "jsonrpc": "2.0", "id": mid,
                "result": {
                    "protocolVersion": (msg.get("params") or {}).get(
                        "protocolVersion", "2024-11-05"),
                    "capabilities": {"tools": {}},
                    "serverInfo": {"name": "tahota-doc-check", "version": "0.1.0"},
                },
            }
        elif method == "tools/list":
            reply = {"jsonrpc": "2.0", "id": mid, "result": {"tools": TOOLS}}
        elif method == "tools/call":
            args = (msg.get("params") or {}).get("arguments") or {}
            path = args.get("path", "")
            text = _run_check(path) if path else "[错误] 缺少参数 path"
            reply = {
                "jsonrpc": "2.0", "id": mid,
                "result": {"content": [{"type": "text", "text": text}],
                           "isError": False},
            }
        elif method == "ping":
            reply = {"jsonrpc": "2.0", "id": mid, "result": {}}
        elif mid is None:
            continue  # 通知（initialized 等）不回复
        else:
            reply = {
                "jsonrpc": "2.0", "id": mid,
                "error": {"code": -32601, "message": "方法未支持: %s" % method},
            }
        sys.stdout.write(json.dumps(reply, ensure_ascii=False) + "\n")
        sys.stdout.flush()


if __name__ == "__main__":
    main()
