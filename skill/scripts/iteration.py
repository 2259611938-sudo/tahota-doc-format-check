#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
泰和泰文书检查 skill —— 迭代层（反馈采集与汇总）

只读写 skill 目录下的 feedback/entries.jsonl，不碰检查/修复逻辑。

用法：
  python iteration.py record --json '{"type":"未改出","verbatim":"...","doc":"...","chapter":"...","rule":"..."}'
  python iteration.py record --file entry.json
  python iteration.py list
  python iteration.py fix --id fb-0003          # 标记为"已改出"
  python iteration.py summary [--source "对话名"] [--out 报告.md]

律师在对话里发送含「迭代意见汇总」的消息时，agent 运行 summary 并把报告发回给团队负责人。
"""
import argparse
import hashlib
import io
import json
import os
import re
import sys
from datetime import datetime

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
FEEDBACK_DIR = os.path.join(SKILL, "feedback")
STORE = os.path.join(FEEDBACK_DIR, "entries.jsonl")

TYPES = ("未改出", "需改进")
STATUS = ("已改出", "未改出", "需改进")


def now_iso():
    return datetime.now().astimezone().isoformat(timespec="seconds")


def norm_key(text):
    """同一问题的归并键：去空白与常见标点，避免措辞细微差别导致重复。"""
    t = re.sub(r"[\s\u3000]", "", text or "")
    t = re.sub(r"[，。、；：！？“”‘’（）()【】《》,.;:!?\"'-]", "", t)
    return t


def sig(text):
    return hashlib.sha1(norm_key(text).encode("utf-8")).hexdigest()[:12]


def ensure_dir():
    os.makedirs(FEEDBACK_DIR, exist_ok=True)


def load_all():
    if not os.path.exists(STORE):
        return []
    out = []
    with io.open(STORE, encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            try:
                out.append(json.loads(line))
            except Exception:
                continue
    return out


def save_all(items):
    ensure_dir()
    tmp = STORE + ".tmp"
    with io.open(tmp, "w", encoding="utf-8", newline="\n") as f:
        for it in items:
            f.write(json.dumps(it, ensure_ascii=False) + "\n")
    os.replace(tmp, STORE)


def next_id(items):
    n = 0
    for it in items:
        m = re.match(r"fb-(\d+)$", it.get("id", ""))
        if m:
            n = max(n, int(m.group(1)))
    return "fb-%04d" % (n + 1)


def priority_of(it):
    if it.get("status") == "已改出":
        return "已闭环"
    if it.get("type") == "未改出":
        return "高"
    if it.get("occurrence", 1) >= 2:
        return "高"
    return "中"


def record(entry):
    """新增或合并一条反馈。entry 至少要有 type 与 verbatim。"""
    entry = dict(entry or {})
    verbatim = (entry.get("verbatim") or "").strip()
    if not verbatim:
        raise SystemExit("缺少 verbatim（律师原始意见原文）")
    etype = entry.get("type") or "需改进"
    if etype not in TYPES:
        raise SystemExit("type 只能是 未改出 / 需改进")

    items = load_all()
    key = entry.get("key") or sig(verbatim)
    entry.setdefault("time", now_iso())
    entry.setdefault("source", "")
    entry.setdefault("doc", "")
    entry.setdefault("chapter", "")
    entry.setdefault("rule", "")
    entry.setdefault("suggestion", "")
    entry.setdefault("status", etype)
    entry["type"] = etype
    entry["key"] = key

    for it in items:
        if it.get("key") == key:
            # 同一问题再次出现：保留最早原文与首次时间，出现次数 +1
            it["occurrence"] = int(it.get("occurrence", 1)) + 1
            it["last_time"] = entry["time"]
            it["history"] = it.get("history", []) + [{
                "time": entry["time"], "doc": entry.get("doc", ""),
                "verbatim": verbatim,
            }]
            if entry.get("source"):
                it["source"] = entry["source"]
            if entry.get("rule") and not it.get("rule"):
                it["rule"] = entry["rule"]
            if entry.get("suggestion") and not it.get("suggestion"):
                it["suggestion"] = entry["suggestion"]
            it["priority"] = priority_of(it)
            save_all(items)
            print("已合并：%s（第 %d 次出现）" % (it["id"], it["occurrence"]))
            return it

    entry["id"] = next_id(items)
    entry["first_time"] = entry["time"]
    entry["last_time"] = entry["time"]
    entry["occurrence"] = 1
    entry["history"] = [{"time": entry["time"], "doc": entry.get("doc", ""), "verbatim": verbatim}]
    entry["priority"] = priority_of(entry)
    items.append(entry)
    save_all(items)
    print("已记录：%s [%s] %s" % (entry["id"], entry["type"], verbatim[:40]))
    return entry


def cmd_fix(args):
    items = load_all()
    hit = [it for it in items if it.get("id") == args.id]
    if not hit:
        raise SystemExit("找不到 %s" % args.id)
    it = hit[0]
    it["status"] = "已改出"
    it["fixed_time"] = now_iso()
    it["priority"] = priority_of(it)
    save_all(items)
    print("已标记已改出：%s" % args.id)


def cmd_list(args):
    items = load_all()
    if not items:
        print("（暂无反馈记录）")
        return
    for it in sorted(items, key=lambda x: x.get("last_time", ""), reverse=True):
        print("%s %-4s x%d %s %s | %s" % (
            it.get("id"), it.get("type"), int(it.get("occurrence", 1)),
            it.get("priority", ""), it.get("status", ""),
            (it.get("verbatim") or "")[:56]))


def render_report(items, source, out_path):
    total = len(items)
    fixed = [i for i in items if i.get("status") == "已改出"]
    miss = [i for i in items if i.get("type") == "未改出"]
    impr = [i for i in items if i.get("type") == "需改进"]
    dup = [i for i in items if int(i.get("occurrence", 1)) >= 2]
    high = [i for i in items if i.get("priority") == "高"]

    L = []
    L.append("# 文书检查 Skill · 迭代意见汇总报告")
    L.append("")
    L.append("| 项 | 内容 |")
    L.append("|---|---|")
    L.append("| 来源对话 | %s |" % (source or "（未指定，含全部记录）"))
    L.append("| 汇总时间 | %s |" % now_iso())
    L.append("| 意见总数 | %d 条（未改出 %d · 需改进 %d · 已改出 %d） |"
             % (total, len(miss), len(impr), len(fixed)))
    L.append("| 重复出现 | %d 条（已合并，保留首次原文并标注次数） |" % len(dup))
    L.append("| 高优先级 | %d 条 |" % len(high))
    L.append("")
    L.append("> 排序说明：按最近一次反馈时间倒序；“未改出”与出现 ≥2 次的“需改进”标为高优先级。")
    L.append("")

    L.append("## 一、高优先级问题")
    L.append("")
    if high:
        L.append("| # | 时间 | 类型 | 次数 | 律师原话 |")
        L.append("|---|---|---|---|---|")
        for k, it in enumerate(sorted(high, key=lambda x: x.get("last_time", ""), reverse=True), 1):
            L.append("| %d | %s | %s | %d | %s |" % (
                k, (it.get("last_time") or "")[:16], it.get("type"),
                int(it.get("occurrence", 1)),
                (it.get("verbatim") or "").replace("|", "\\|").replace("\n", " ")))
    else:
        L.append("（无）")
    L.append("")

    L.append("## 二、逐条明细（时间倒序）")
    L.append("")
    for k, it in enumerate(sorted(items, key=lambda x: x.get("last_time", ""), reverse=True), 1):
        L.append("### %d. %s · %s（%s）" % (k, it.get("id"), it.get("type"), it.get("priority")))
        L.append("")
        L.append("> 律师原话（一字未改）：")
        L.append("> ")
        for line in (it.get("verbatim") or "").split("\n"):
            L.append("> %s" % line)
        L.append("")
        L.append("- 反馈时间：%s（首次 %s，共 %d 次）"
                 % (it.get("last_time", ""), it.get("first_time", ""), int(it.get("occurrence", 1))))
        L.append("- 涉及文书：%s" % (it.get("doc") or "—"))
        L.append("- 涉及章节：%s" % (it.get("chapter") or "—"))
        L.append("- 关联规则/版本：%s" % (it.get("rule") or "—"))
        L.append("- 当前状态：%s" % (it.get("status") or "—"))
        L.append("- 改进建议：%s" % (it.get("suggestion") or "—"))
        if int(it.get("occurrence", 1)) >= 2:
            L.append("- 再次出现：是（%d 次）" % int(it.get("occurrence", 1)))
        L.append("")

    L.append("## 三、下一版变更清单摘要")
    L.append("")
    L.append("按优先级排列，可直接作为下一版 skill 的迭代输入：")
    L.append("")
    todo = [i for i in items if i.get("status") != "已改出"]
    todo.sort(key=lambda x: (0 if x.get("priority") == "高" else 1, x.get("last_time", "")), reverse=False)
    for k, it in enumerate(todo, 1):
        rule = it.get("rule") or "（未标规则）"
        L.append("%d. [%s] %s —— 规则/模块：%s；意见：%s"
                 % (k, it.get("priority"), it.get("suggestion") or "见原话", rule,
                    (it.get("verbatim") or "").replace("\n", " ")[:60]))
    if not todo:
        L.append("（无待办）")
    L.append("")
    L.append("---")
    L.append("")
    L.append("报告由 `iteration.py summary` 生成，数据源 `feedback/entries.jsonl`。"
             "请把本报告原样回灌给 skill 维护者，作为下一版迭代依据。")

    text = "\n".join(L)
    if out_path:
        ensure_dir()
        with io.open(out_path, "w", encoding="utf-8", newline="\n") as f:
            f.write(text)
        print("报告已生成：%s" % out_path)
        print("来源对话：%s | 汇总时间：%s | 意见总数：%d"
              % (source or "全部", now_iso(), total))
    print(text)
    return text


def cmd_summary(args):
    items = load_all()
    if args.source:
        items = [i for i in items if args.source in (i.get("source") or "")]
    if not items:
        print("没有可汇总的反馈记录。")
        return
    render_report(items, args.source, args.out)


def main():
    ap = argparse.ArgumentParser(description="泰和泰文书检查 skill 迭代层")
    sub = ap.add_subparsers(dest="cmd", required=True)

    r = sub.add_parser("record")
    r.add_argument("--json", help="JSON 字符串")
    r.add_argument("--file", help="JSON 文件路径")
    r.set_defaults(func=lambda a: record(json.loads(a.json) if a.json else json.load(io.open(a.file, encoding="utf-8"))))

    l = sub.add_parser("list")
    l.set_defaults(func=cmd_list)

    f = sub.add_parser("fix")
    f.add_argument("--id", required=True)
    f.set_defaults(func=cmd_fix)

    s = sub.add_parser("summary")
    s.add_argument("--source", default="")
    s.add_argument("--out", default="")
    s.set_defaults(func=cmd_summary)

    a = ap.parse_args()
    a.func(a)


if __name__ == "__main__":
    main()
