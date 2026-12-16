#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""从 rules/*.json 生成 规则清单.md（改规则后重跑本脚本刷新）。"""
import json
import os

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)


def load(name):
    with open(os.path.join(ROOT, 'rules', name), encoding='utf-8') as f:
        return json.load(f)


def main():
    f = load('format.json')
    t = load('text.json')
    o = load('observed.json')
    rl = load('redline.json')
    L = []
    w = L.append
    w('# 第一轮已覆盖规则清单（自动生成）\n')
    w('> 由 rules/format.json、rules/text.json、rules/redline.json 汇总；改规则后重跑 `scripts/gen_rules_doc.py` 可刷新本文件。\n')
    w('## 一、格式规则（%d 条）\n' % len(f['attr_rules']))
    w('| 规则 ID | 检查项 | 级别 | 依据 |')
    w('|---|---|---|---|')
    for r in f['attr_rules']:
        w('| %s | %s | %s | %s |' % (r['id'], r.get('title', ''), r.get('severity', ''), r.get('source', '')))
    w('\n## 二、家族体例表（判定基准）\n')
    w('| 家族 | 名称 | 正文字体 | 正文字号 | 标题字号 | 行距 | 首行缩进 | 页边距(上/下/左/右 cm) |')
    w('|---|---|---|---|---|---|---|---|')
    for k, v in f['families'].items():
        ls = v.get('line_spacing', {})
        ls_s = ('%s 磅' % ls['pt']) if ls.get('type') == 'exact' else (
            '%s 倍' % ls['value'] if ls.get('type') == 'multiple' else '任意')
        m = v.get('margin', {})
        w('| %s | %s | %s | %s | %s | %s | %s 字符 | %s |' % (
            k, v.get('label', ''), '、'.join(v.get('font_body') or ['—']),
            '、'.join(str(x) for x in (v.get('size_body') or ['—'])),
            '、'.join(str(x) for x in (v.get('size_title') or ['—'])),
            ls_s, v.get('indent_chars', '—'),
            '%s/%s/%s/%s' % (m.get('top', '—'), m.get('bottom', '—'), m.get('left', '—'), m.get('right', '—'))))
    w('\n## 三、标点规则（%d 条）\n' % len(t['punctuation']))
    w('| 规则 ID | 检查项 | 级别 | 说明 |')
    w('|---|---|---|---|')
    for r in t['punctuation']:
        w('| %s | %s | %s | %s |' % (r['id'], r.get('title', ''), r.get('severity', ''), r.get('desc', '')))
    w('\n## 四、编号规则（%d 条）\n' % (len(t['numbering']['checks']) + len(t['numbering']['banned'])))
    w('| 规则 ID | 检查项 | 级别 | 说明 |')
    w('|---|---|---|---|')
    for k, r in t['numbering']['checks'].items():
        w('| %s | %s | %s | %s |' % (r['id'], r.get('title', ''), r.get('severity', ''), r.get('desc', '')))
    for r in t['numbering']['banned']:
        w('| %s | %s | %s | %s |' % (r['id'], r.get('title', ''), r.get('severity', ''), r.get('desc', '')))
    w('\n标题层级：一级 `一、` / 二级 `（一）` / 三级 `1.` / 四级 `1.1`；列举 `（1）` → `1）`。\n')
    w('## 五、错别字词表（%d 组）\n' % len(t['typos']))
    w('| 错 | 对 | 级别 | 说明 |')
    w('|---|---|---|---|')
    for r in t['typos']:
        lvl = 'B级·只报' if r.get('level') == 'b' else 'A级·可自动改'
        w('| %s | %s | %s | %s |' % (r.get('wrong', ''), r.get('right', ''), lvl, r.get('note', '')))
    w('\n## 六、法律含义易混词对（%d 组，全文两种写法并存时提示，只报不改）\n' % len(t.get('legal_pairs', [])))
    w('| 词对 | 说明 |')
    w('|---|---|')
    for r in t.get('legal_pairs', []):
        w('| %s ↔ %s | %s |' % (r.get('a', ''), r.get('b', ''), r.get('note', '')))
    w('\n## 七、硬红线词表（%d 短语 + %d 提示词，只报不改）\n'
      % (len(rl.get('flat', [])), len(rl.get('attention', []))))
    w('- 永不自动改（flat）：' + '、'.join(rl.get('flat', [])))
    w('- 仅提示复核（attention）：' + '、'.join(rl.get('attention', [])))
    w('\n## 八、其他文字规则\n')
    w('- 重复字/重复词检测：的字和是和与及或对为从向把被于并而就都也还又只；公司/合同/律师/人民/法院/原告/被告/证据/文件/当事')
    w('- 日期合法性：2026年13月45日、2月30日等不存在的日期')
    w('- 段末缺句末标点（提示级）')
    w('\n## 九、待确认项（%d 条，检查器只列不判）\n' % len(t['conflicts']))
    w('| 编号 | 事项 | 候选处理 |')
    w('|---|---|---|')
    for c in t['conflicts']:
        w('| %s | %s | %s |' % (c['id'], c.get('title', ''), '；'.join(c.get('candidates', []))))
    w('\n## 十、代码内置规则（不在 JSON 规则表里，按家族体例动态判定）\n')
    w('| 规则 | 检查什么 | 级别 | 可自动修 |')
    w('|---|---|---|---|')
    for rid, title, sev, fix in [
        ('HEADING-FONT', '各级标题字体应与正文一致', '提示', '是'),
        ('HEADING-SIZE', '各级标题字号应与正文一致', '提示', '是'),
        ('TEXT-LEAD-SPACE', '用空格代替首行缩进', '提示', '是'),
        ('INDENT-LEFT', '正文左缩进残留（字数≥40的整段正文）', '提示', '是'),
        ('NUM-MIXED', '同一段同时挂 Word 自动编号和手打「数字、」', '提示', '是'),
        ('PUNC-SPACE-AFTER', '全角标点后多一个空格', '提示', '是'),
        ('FOOTER-PAGE', '页码只有当前页、没有「/总页数」', '提示', '是'),
        ('DATE-INVALID', '不存在的日期（13月45日等）', '确定', '否（标黄待填）'),
    ]:
        w('| %s | %s | %s | %s |' % (rid, title, sev, fix))
    w('')
    w('\n另：由官方模板统计生成的 `rules/observed.json` 白名单会在命中时自动降级并附注（%d 个家族/规则组合）。\n'
      % sum(len(v) for v in o.values() if isinstance(v, dict)))
    out = os.path.join(ROOT, '规则清单.md')
    with open(out, 'w', encoding='utf-8') as fp:
        fp.write('\n'.join(L))
    print('已生成：%s' % out)


if __name__ == '__main__':
    main()
