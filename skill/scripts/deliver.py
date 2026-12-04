# -*- coding: utf-8 -*-
"""deliver.py —— 一条龙：检查 → 生成待选清单 → 按选择修改 → 复检 → 只留最终 Word。

用法：
    # 第一步：扫描，生成待选项清单（不改文件）
    python scripts/deliver.py 待检.docx --workspace 输出目录

    # 第二步：律师点选后，带 --pick 重跑
    python scripts/deliver.py 待检.docx --workspace 输出目录 --pick "A,C,E"
    python scripts/deliver.py 待检文件或目录 --workspace 输出目录 --all

    # 输出结构
    输出目录/最终版/<原文件名>.docx   ← 只有最终 Word（文件名不改）
    输出目录/最终版/改动清单.md       ← 一页纸改动说明
"""
from __future__ import print_function

import argparse
import io
import json
import os
import shutil
import sys
import tempfile
import time

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import check  # noqa: E402
import fix  # noqa: E402
from docx import Document  # noqa: E402

TEXT_KINDS = {'replace', 'fullwidth_punct', 'collapse_punct', 'ellipsis'}

DESC = [
    ('FONT-BODY', '正文改楷体'),
    ('SIZE-BODY', '正文字号改{pt}磅'),
    ('LINE-BODY', '行距改为规范值'),
    ('INDENT-BODY', '首行缩进改2字符'),
    ('ALIGN-BODY', '正文两端对齐'),
    ('FONT-TITLE', '标题改楷体'),
    ('SIZE-TITLE', '标题字号改{pt}磅'),
    ('BOLD-TITLE', '标题加粗'),
    ('ALIGN-TITLE', '标题居中'),
    ('PAGE-MARGIN-LR', '左右页边距改3.18厘米'),
    ('PAGE-MARGIN-TB', '上下页边距改2.54厘米'),
    ('PAGE-SIZE', '纸张改A4'),
    ('HEADER-PAGE', '补页脚页码'),
    ('PUNC-CN-EN', '半角标点改全角'),
    ('PUNC-EN-CN', '全角标点改半角'),
    ('PUNC-REPEAT', '重复标点合并'),
    ('PUNC-ELLIPSIS', '省略号规范'),
    ('TYPO-REPEAT', '删除重复字'),
]


def _pt(v):
    try:
        return ('%g' % float(v))
    except Exception:
        return str(v)


def describe(item):
    rid = item.get('rule_id') or ''
    op = item.get('op') or {}
    if rid == 'SIZE-BODY':
        return u'正文字号改%s磅' % _pt(op.get('pt'))
    if rid == 'SIZE-TITLE':
        return u'标题字号改%s磅' % _pt(op.get('pt'))
    if rid == 'LINE-BODY':
        if op.get('type') == 'exact':
            return u'行距改固定%s磅' % _pt(op.get('pt'))
        if op.get('type') == 'multiple':
            return u'行距改%s倍' % _pt(op.get('multiple'))
        return u'行距改规范值'
    for key, tpl in DESC:
        if rid == key:
            return tpl
    if rid.startswith('TYPO-'):
        op = item.get('op') or {}
        if op.get('old'):
            return u'「%s」→「%s」' % (op['old'], op.get('new', ''))
        return u'错别字：%s' % item.get('actual', '')
    if rid.startswith('NUM-'):
        return u'序号修正'
    return item.get('title') or rid


def collect(paths, fam_override):
    fmt, txt, redline = check.load_rules()
    out = []
    for path in paths:
        res = check.run_one(path, fmt, txt, redline, fam_override)
        plan = check.build_fix_plan(res, fmt, txt)
        auto = [i for i in plan['auto'] if i.get('severity') == 'error']
        out.append({'file': path, 'res': res, 'plan': plan, 'auto': auto,
                    'manual': plan['manual']})
    return out


def write_options(batch, ws, only_errors):
    lines = [u'# 待选清单', u'',
             u'> 每一项点一下就能选；不能点的环境直接回复字母（如「A C E」或「全选」）。',
             u'']
    mapping = {}
    letter = ord('A')
    for b in batch:
        name = os.path.basename(b['file'])
        lines.append(u'## %s' % name)
        lines.append(u'')
        if b['manual']:
            lines.append(u'| 序号 | 位置 | 问题 | 现在 | 建议改成 |')
            lines.append(u'|---|---|---|---|---|')
            for m in b['manual']:
                ch = chr(letter)
                if letter > ord('Z'):
                    ch = '#%d' % (letter - ord('A') + 1)
                mapping[ch] = {'file': b['file'], 'rule_id': m.get('rule_id'),
                               'para': m.get('para')}
                loc = (u'第%d段' % m['para']) if m.get('para') else u'整篇'
                lines.append(u'| %s | %s | %s | %s | %s |'
                             % (ch, loc, m.get('title', ''),
                                (m.get('actual') or '')[:24], (m.get('suggestion') or '')[:40]))
                letter += 1
        else:
            lines.append(u'（没有需要您拍板的项）')
        lines.append(u'')
    auto_cnt = sum(len(b['auto']) for b in batch)
    if auto_cnt:
        lines.append(u'> 另有 %d 处确定级问题会自动修改，无需选择。' % auto_cnt)
    lines.append(u'')
    with io.open(os.path.join(ws, '待选项.md'), 'w', encoding='utf-8') as f:
        f.write(u'\n'.join(lines))
    with io.open(os.path.join(ws, '待选项.json'), 'w', encoding='utf-8') as f:
        f.write(json.dumps(mapping, ensure_ascii=False, indent=1))


def apply_one(b, picks, out_path, tmpdir):
    plan = b['plan']
    items = list(b['auto'])
    for n in picks:
        if 1 <= n <= len(plan['manual']):
            items.append(plan['manual'][n - 1])
    items = [x for x in items if x.get('op')]
    items.sort(key=lambda i: (0 if i.get('op', {}).get('kind') == 'fix_dup' else
                              1 if i.get('op', {}).get('kind') in TEXT_KINDS else 0))
    doc = Document(b['file'])
    log = []
    for it in items:
        fix.apply_op(doc, it, log)
    doc.save(out_path)
    return items, len(log)


def main():
    ap = argparse.ArgumentParser(description=u'泰和泰文书校对一条龙（检查→点选→修正→复检→交付）')
    ap.add_argument('input', help=u'待检 .docx 文件或目录')
    ap.add_argument('--workspace', help=u'输出目录（默认 ./校对输出_YYYYMMDD）')
    ap.add_argument('--pick', help=u'选中的序号，逗号分隔（A,C,E）；all 表示全选')
    ap.add_argument('--all', action='store_true', help=u'等于 --pick all')
    ap.add_argument('--family', help=u'强制指定家族：civil criminal letter overseas other')
    args = ap.parse_args()

    ws = args.workspace or ('校对输出_%s' % time.strftime('%Y%m%d'))
    if not os.path.isdir(ws):
        os.makedirs(ws)

    if os.path.isdir(args.input):
        paths = [os.path.join(args.input, f) for f in sorted(os.listdir(args.input))
                 if f.lower().endswith('.docx') and not f.startswith('~$')]
    else:
        paths = [args.input]
    if not paths:
        sys.stderr.write(u'没有找到 .docx 文件\n')
        return 2

    batch = collect(paths, args.family)
    write_options(batch, ws, False)

    if not args.pick and not args.all:
        total = sum(len(b['manual']) for b in batch)
        print(u'已扫描 %d 份文书：自动可改 %d 处，待选 %d 处。'
              % (len(batch), sum(len(b['auto']) for b in batch), total))
        print(u'待选清单：%s' % os.path.join(ws, u'待选项.md'))
        print(u'选择后重跑：--pick "A,C,E" 或 --all')
        return 0

    # 解析选择
    picks_map = {}
    if args.all or (args.pick or '').strip().lower() == 'all':
        for b in batch:
            picks_map[b['file']] = list(range(1, len(b['manual']) + 1))
    else:
        mapping = json.load(io.open(os.path.join(ws, '待选项.json'), encoding='utf-8'))
        for ch in [x.strip().upper() for x in args.pick.split(',') if x.strip()]:
            if ch not in mapping:
                sys.stderr.write(u'没有这个序号：%s\n' % ch)
                return 2
            item = mapping[ch]
            b = [x for x in batch if x['file'] == item['file']][0]
            # 找到该条在 manual 里的下标（按 rule_id + para 匹配）
            for n, m in enumerate(b['manual'], 1):
                if m.get('rule_id') == item['rule_id'] and m.get('para') == item['para']:
                    picks_map.setdefault(b['file'], []).append(n)
                    break

    final_dir = os.path.join(ws, u'最终版')
    if os.path.isdir(final_dir):
        shutil.rmtree(final_dir)
    os.makedirs(final_dir)

    tmpdir = tempfile.mkdtemp(prefix='tahota_')
    rows = []
    total_applied = 0
    page_note = False
    try:
        for b in batch:
            picks = picks_map.get(b['file'], [])
            stem = os.path.splitext(os.path.basename(b['file']))[0]
            fin = os.path.join(final_dir, os.path.basename(b['file']))
            items, nlog = apply_one(b, picks, fin, tmpdir)
            total_applied += len(items)
            if any((i.get('op') or {}).get('kind') == 'add_page_number' for i in items):
                page_note = True
            # 复检
            fmt, txt, redline = check.load_rules()
            res2 = check.run_one(fin, fmt, txt, redline, args.family)
            descs = []
            for it in items:
                d = describe(it)
                if d not in descs:
                    descs.append(d)
            rows.append({'name': os.path.basename(b['file']),
                         'count': len(items), 'desc': u'；'.join(descs),
                         'err': res2['counts']['error'], 'warn': res2['counts']['warn'],
                         'tbd': res2['counts']['tbd']})
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)

    lines = [u'# 改动清单', u'',
             u'日期：%s' % time.strftime('%Y-%m-%d'),
             u'共 %d 份文书，修改 %d 处。' % (len(batch), total_applied), u'',
             u'| 文件 | 改动 | 内容 |', u'|---|---|---|']
    for r in rows:
        lines.append(u'| %s | %d 处 | %s |' % (r['name'], r['count'], r['desc']))
    lines.append(u'')
    lines.append(u'复检结果：' + u'；'.join(
        u'%s 确定%d/疑似%d' % (r['name'], r['err'], r['warn']) for r in rows))
    lines.append(u'')
    if page_note:
        lines.append(u'> 页码为 Word 域：打开如显示「1 / 1」，按 Ctrl+A 再 F9 更新。')
        lines.append(u'')
    lines.append(u'> 原始文件未被修改。')
    with io.open(os.path.join(final_dir, u'改动清单.md'), 'w', encoding='utf-8') as f:
        f.write(u'\n'.join(lines))

    print(u'完成：%d 份，修改 %d 处' % (len(batch), total_applied))
    print(u'最终版：%s' % final_dir)
    for r in rows:
        print(u'  %-40s %d 处 | 复检 确定%d 疑似%d' % (r['name'][:38], r['count'], r['err'], r['warn']))
    return 0


if __name__ == '__main__':
    sys.exit(main())
