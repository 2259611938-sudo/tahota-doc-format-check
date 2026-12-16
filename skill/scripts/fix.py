#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""泰和泰文书检查的 AI 自动修正器（第一轮）。

用法：
  python scripts/fix.py plan.json                 # 只应用 error 级自动项
  python scripts/fix.py plan.json --also-warn     # error + warn 级一起应用
  python scripts/fix.py plan.json --dry-run       # 只演示不落盘
  python scripts/fix.py plan.json --out 路径.docx  # 指定输出位置
  python scripts/fix.py plan.json --src 修正版.docx --only-pick --pick 1,3,5
  python scripts/fix.py plan.json --src 修正版.docx --only-pick --pick all
  # --pick：律师选定的 ✋ 项序号（按报告编号）；all=全部修改

输出：默认 <原名>_修正版.docx（与原文件同目录），绝不覆盖原文件。
plan.json 由 check.py 的 --fix-json 生成。

安全设计：
- 每个段落修改前核对"检查时记录的前 8 个字符"与当前内容一致，不一致就跳过；
- 文本替换若目标词不存在就跳过并记录；
- 只动 plan 里点名的段落，其余一字不改。
"""
import argparse
import json
import os
import re
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
RULES_DIR = os.path.join(os.path.dirname(HERE), 'rules')
try:
    with open(os.path.join(RULES_DIR, 'redline.json'), encoding='utf-8') as _f:
        REDLINE = json.load(_f).get('flat', [])
except Exception:
    REDLINE = []

# 文字语义类操作：命中红线段落时跳过，防止自动修改改变法律含义
TEXT_SEMANTIC = {'replace', 'fullwidth_punct', 'collapse_punct', 'ellipsis',
                 'fix_dun', 'fix_dup', 'fix_alpha', 'fix_pair',
                 'strip_punct_space', 'drop_numpr'}

# 纯格式类操作：只按段落下标定位，不做"前 8 字核对"（聚合类规则一个 issue 对应多段，
# 只有第一段的 snippet，逐段核对会把其余段落误跳过）。
FORMAT_KINDS = {'set_font', 'set_size', 'set_line', 'set_indent', 'set_align', 'set_bold', 'set_left'}


def _hit_redline(text):
    return any(w in (text or '') for w in REDLINE)


HALF2FULL = {'!': '！', ',': '，', ':': '：', ';': '；', '?': '？'}
# 汉字后面跟半角标点，或半角标点后面跟汉字（且前一个不是汉字，避免重复替换）
RX_PUNCT = re.compile(u'([\u4e00-\u9fa5])([!,\\:;?])|([!,\\:;?])(?=[\u4e00-\u9fa5])')


def norm(s):
    return re.sub(r'\s+', '', s or '')


def para_ok(p, item):
    """段落内容与检查时是否一致（前 8 字防误改）。"""
    sn = norm(item.get('snippet') or '')[:8]
    if sn and norm(p.text)[:8] != sn:
        return False
    return True


def set_rfonts(run, ea):
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn('w:rFonts'))
    if rf is None:
        rf = OxmlElement('w:rFonts')
        rpr.insert(0, rf)
    rf.set(qn('w:eastAsia'), ea)


def runs_of(p):
    """段落内所有 run，含超链接/内容控件里嵌套的 run（python-docx 的 runs_of(p) 会漏掉）。"""
    from docx.text.run import Run as _Run
    out = []
    for el in p._p.iter(qn('w:r')):
        anc = el.getparent()
        while anc is not None and anc.tag != qn('w:p'):
            anc = anc.getparent()
        if anc is p._p:
            out.append(_Run(el, p))
    return out


def set_font(p, font):
    for r in runs_of(p):
        if r.text.strip():
            set_rfonts(r, font)


def set_size(p, pt):
    for r in runs_of(p):
        if r.text.strip():
            r.font.size = Pt(pt)


def set_line(p, typ, pt, multiple):
    if typ == 'exact':
        p.paragraph_format.line_spacing = Pt(pt)
    elif typ == 'multiple':
        p.paragraph_format.line_spacing = multiple


def para_size(p, fallback):
    for r in runs_of(p):
        if r.text.strip() and r.font.size:
            return r.font.size.pt
    return fallback


def set_indent(p, chars, fallback):
    sz = para_size(p, fallback)
    p.paragraph_format.first_line_indent = Pt(chars * sz)


def set_align(p, align):
    p.alignment = (WD_ALIGN_PARAGRAPH.CENTER if align == 'center'
                   else WD_ALIGN_PARAGRAPH.JUSTIFY)


def set_bold(p):
    for r in runs_of(p):
        if r.text.strip():
            r.bold = True


def rewrite_para(p, new_text):
    """把段落文字整体换掉，保留第一个非空 run 的格式。"""
    runs = [r for r in runs_of(p) if r.text.strip()] or runs_of(p)
    if not runs:
        return False
    runs[0].text = new_text
    for r in runs[1:]:
        r.text = ''
    return True


def para_replace(p, old, new):
    """段落内替换。优先在单个 run 内完成；跨 run 时退化为整段重写（保留首 run 格式）。"""
    if old not in p.text:
        return False
    for r in runs_of(p):
        if old in r.text:
            r.text = r.text.replace(old, new)
            return True
    return rewrite_para(p, p.text.replace(old, new))


def apply_fullwidth(p):
    nt = RX_PUNCT.sub(lambda m: (m.group(1) or '') + HALF2FULL[m.group(2) or m.group(3)], p.text)
    if nt == p.text:
        return False
    return rewrite_para(p, nt)


def apply_fix_dun(p):
    """一级标题缺顿号：`二 主体资格` -> `二、主体资格`。"""
    nt = re.sub(u'^([一二三四五六七八九十百]+)(\\s+)(?=\\S)', u'\\1、', p.text, count=1)
    if nt == p.text:
        return False
    return rewrite_para(p, nt)


CN_SEQ = [u'一、', u'二、', u'三、', u'四、', u'五、', u'六、', u'七、', u'八、', u'九、', u'十、']


def apply_fix_dup(doc, log):
    """序号重复：把本层级 `一、二、三…` 式标题整体顺延重排（含补顿号）。"""
    rx = re.compile(u'^([一二三四五六七八九十百]+)[、\\s]')
    heads = []
    for idx, p in enumerate(doc.paragraphs, 1):
        if rx.match(norm(p.text)):
            heads.append((idx, p))
    n = 0
    for idx, p in heads:
        newv = CN_SEQ[n] if n < len(CN_SEQ) else u'%d、' % (n + 1)
        n += 1
        m = rx.match(norm(p.text))
        old = m.group(1) + (u'、' if u'、' in p.text[:len(m.group(1)) + 1] else ' ')
        if old == newv:
            continue
        if para_replace(p, old, newv):
            log.append(u'重排序号：第%d段「%s」→「%s」' % (idx, old, newv))
    return len(heads), 0


def apply_fix_alpha(doc, paras, log):
    """英文序号 a. b. -> 中文列举 （1）（2）…。"""
    ok = skipped = 0
    n = 1
    for idx in paras:
        try:
            p = doc.paragraphs[idx - 1]
        except IndexError:
            skipped += 1
            continue
        m = re.match(u'^[A-Za-z]\\.\\s*', p.text)
        if not m:
            log.append(u'第 %d 段未找到英文序号，跳过' % idx)
            skipped += 1
            continue
        nt = re.sub(u'^[A-Za-z]\\.\\s*', u'（%d）' % n, p.text, count=1)
        rewrite_para(p, nt)
        log.append(u'英文序号：第%d段「a.」→「（%d）」' % (idx, n))
        n += 1
        ok += 1
    return ok, skipped


PAIRS = [(u'（', u'）'), (u'“', u'”'), (u'‘', u'’'), (u'【', u'】'), (u'《', u'》')]


def apply_fix_pair(p):
    """括号不配对：在段落末尾补缺失的闭合标点。"""
    missing = ''
    for opn, cls in PAIRS:
        d = p.text.count(opn) - p.text.count(cls)
        if d > 0:
            missing += cls * d
    if not missing:
        return False
    return rewrite_para(p, p.text + missing)


def apply_mark_date(p, pattern, log):
    """日期不合法：原样标黄，等律师给出正确值后再替换。"""
    hit = False
    for r in runs_of(p):
        if pattern in r.text:
            r.font.highlight_color = WD_COLOR_INDEX.YELLOW
            hit = True
    if not hit:
        for r in runs_of(p):
            if r.text.strip():
                r.font.highlight_color = WD_COLOR_INDEX.YELLOW
        log.append(u'日期跨多个 run，整段标黄：%s' % pattern)
    return True


def add_page_number(doc):
    """在页脚插入居中「当前页 / 总页数」；已有页码则返回 False。"""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt
    sec = doc.sections[0]
    try:
        if 'PAGE' in sec.footer._element.xml:
            return False
    except Exception:
        pass
    footer = sec.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    def fld(instr):
        e = OxmlElement('w:fldSimple')
        e.set(qn('w:instr'), instr)
        r = OxmlElement('w:r')
        t = OxmlElement('w:t')
        t.text = '1'
        r.append(t)
        e.append(r)
        p._p.append(e)

    fld(' PAGE ')
    run = p.add_run(' / ')
    fld(' NUMPAGES ')
    for r in runs_of(p):
        r.font.name = '宋体'
        r.font.size = Pt(9)
        r._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    return True


def set_left(p, pt=0.0):
    p.paragraph_format.left_indent = Pt(pt)


def strip_punct_space(p):
    """删掉全角标点后的多余空格。"""
    n = 0
    for r in runs_of(p):
        t = r.text
        t2 = re.sub(u'([，。；：！？、])\\u0020+', u'\\1', t)
        if t2 != t:
            r.text = t2
            n += 1
    return n > 0


def drop_numpr(p):
    """去掉段落自动编号，保留手打序号。"""
    ppr = p._p.find(qn('w:pPr'))
    if ppr is None:
        return False
    npr = ppr.find(qn('w:numPr'))
    if npr is None:
        return False
    ppr.remove(npr)
    return True


def add_page_total(doc):
    """页脚已有 PAGE 域但没有总页数：补「 / NUMPAGES」。"""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    try:
        footer = doc.sections[0].footer
        xml = footer._element.xml
    except Exception:
        return False
    if 'PAGE' not in xml or 'NUMPAGES' in xml:
        return False
    for p in footer.paragraphs:
        if 'PAGE' not in p._p.xml or 'NUMPAGES' in p._p.xml:
            continue
        p.add_run(' / ')
        e = OxmlElement('w:fldSimple')
        e.set(qn('w:instr'), ' NUMPAGES ')
        r = OxmlElement('w:r')
        t = OxmlElement('w:t')
        t.text = '1'
        r.append(t)
        e.append(r)
        p._p.append(e)
        for r2 in runs_of(p):
            r2.font.name = '宋体'
            r2.font.size = Pt(9)
            set_rfonts(r2, '宋体')
        return True
    return False


def apply_op(doc, item, log):
    """执行一条修正操作，返回 (成功数, 跳过数)。"""
    op = item['op']
    kind = op['kind']
    if kind == 'set_margins_lr':
        for s in doc.sections:
            s.left_margin = Cm(op['left'])
            s.right_margin = Cm(op['right'])
        return 1, 0

    if kind == 'set_margins_tb':
        for s in doc.sections:
            s.top_margin = Cm(op['top'])
            s.bottom_margin = Cm(op['bottom'])
        return 1, 0

    if kind == 'set_page_size':
        for s in doc.sections:
            s.page_width = Cm(op['w'])
            s.page_height = Cm(op['h'])
        return 1, 0

    if kind == 'add_page_total':
        if add_page_total(doc):
            log.append('页脚已补「总页数」，页码变为 x / 总页数')
            return 1, 0
        log.append('页脚未找到可补的 PAGE 域，跳过 add_page_total')
        return 0, 1

    if kind == 'add_page_number':
        if add_page_number(doc):
            log.append('已在页脚插入居中页码「当前页 / 总页数」（宋体 9 磅）')
            return 1, 0
        log.append('页脚已有页码域，跳过 add_page_number')
        return 0, 1

    if kind == 'strip_lead':
        n = 0
        for idx in op.get('paras') or []:
            try:
                p = doc.paragraphs[idx - 1]
            except IndexError:
                continue
            for r in p.runs:
                if r.text and r.text.strip():
                    if r.text != r.text.lstrip(' '):
                        r.text = r.text.lstrip(' ')
                        n += 1
                    break
        log.append('删除段首空格 %d 段' % n)
        return n, 0

    if kind == 'fix_dup':
        if REDLINE and any(_hit_redline(p.text) for p in doc.paragraphs):
            log.append('红线兜底：文档含判决/责任结论表述，跳过序号重排（fix_dup）')
            return 0, 1
        n, _ = apply_fix_dup(doc, log)
        if n < 2:
            log.append('fix_dup：仅找到 %d 处中文序号，无需重排' % n)
            return 0, 1
        return n, 0

    paras = op.get('paras') or []
    ok = skipped = 0
    for idx in paras:
        try:
            p = doc.paragraphs[idx - 1]
        except IndexError:
            log.append('段落 %d 不存在，跳过：%s %s' % (idx, item['rule_id'], item.get('snippet', '')))
            skipped += 1
            continue
        if kind not in FORMAT_KINDS and not para_ok(p, item):
            log.append('第 %d 段内容与检查时不一致，跳过：%s' % (idx, item['rule_id']))
            skipped += 1
            continue
        if kind in TEXT_SEMANTIC and _hit_redline(p.text):
            log.append('红线兜底：第 %d 段含判决/责任结论表述，跳过 %s' % (idx, kind))
            skipped += 1
            continue
        if kind == 'set_left':
            set_left(p, op.get('pt', 0.0))
        elif kind == 'strip_punct_space':
            if strip_punct_space(p):
                ok += 1
            else:
                log.append('第 %d 段标点后无多余空格，跳过' % idx)
                skipped += 1
            continue
        elif kind == 'drop_numpr':
            if drop_numpr(p):
                ok += 1
            else:
                log.append('第 %d 段已无自动编号，跳过' % idx)
                skipped += 1
            continue
        elif kind == 'set_font':
            set_font(p, op['font'])
        elif kind == 'set_size':
            set_size(p, op['pt'])
        elif kind == 'set_line':
            set_line(p, op['type'], op.get('pt'), op.get('multiple'))
        elif kind == 'set_indent':
            set_indent(p, op['chars'], op['size_fallback'])
        elif kind == 'set_align':
            set_align(p, op['align'])
        elif kind == 'set_bold':
            set_bold(p)
        elif kind == 'fix_dun':
            if apply_fix_dun(p):
                ok += 1
            else:
                log.append('第 %d 段未找到「数字 空格」模式（可能已被序号重排一并解决）：%s' % (idx, item.get('snippet', '')))
                skipped += 1
            continue
        elif kind == 'fix_pair':
            if apply_fix_pair(p):
                log.append('补闭合标点：第 %d 段末尾补上缺失的括号/引号' % idx)
                ok += 1
            else:
                log.append('第 %d 段括号已闭合或已变化，跳过' % idx)
                skipped += 1
            continue
        elif kind == 'mark_date':
            apply_mark_date(p, op.get('pattern', ''), log)
            log.append('第 %d 段日期已标黄，需律师给出正确值后替换' % idx)
            ok += 1
            continue
        elif kind == 'fix_alpha':
            a, sk = apply_fix_alpha(doc, [idx], log)
            ok += a
            skipped += sk
            continue
        elif kind == 'replace':
            if para_replace(p, op['old'], op['new']):
                ok += 1
            else:
                log.append('第 %d 段未找到「%s」，跳过：%s' % (idx, op['old'], item.get('snippet', '')))
                skipped += 1
            continue
        elif kind == 'fullwidth_punct':
            if apply_fullwidth(p):
                ok += 1
            else:
                log.append('第 %d 段未找到半角标点，跳过：%s' % (idx, item.get('snippet', '')))
                skipped += 1
            continue
        elif kind == 'collapse_punct':
            rx = re.compile(u'([，。；：！？、])\\1+')
            if rx.search(p.text):
                rewrite_para(p, rx.sub(r'\1', p.text))
                ok += 1
            else:
                log.append('第 %d 段未找到重复标点，跳过：%s' % (idx, item.get('snippet', '')))
                skipped += 1
            continue
        elif kind == 'ellipsis':
            rx = re.compile(u'(。{2,}|·{3,}|\\.{3,})')
            if rx.search(p.text):
                rewrite_para(p, rx.sub('……', p.text))
                ok += 1
            else:
                log.append('第 %d 段未找到省略号问题，跳过：%s' % (idx, item.get('snippet', '')))
                skipped += 1
            continue
        else:
            log.append('未知操作 %s，跳过：%s' % (kind, item['rule_id']))
            skipped += 1
            continue
        ok += 1
    return ok, skipped


def main():
    ap = argparse.ArgumentParser(description='泰和泰文书 AI 自动修正器（第一轮）')
    ap.add_argument('plan', help='check.py --fix-json 生成的修正计划')
    ap.add_argument('--also-warn', action='store_true', help='连疑似级（warn）自动项也一起应用')
    ap.add_argument('--dry-run', action='store_true', help='只演示应用清单，不写文件')
    ap.add_argument('--out', help='输出路径（默认 <原名>_修正版.docx）')
    ap.add_argument('--src', help='改这份文件而不是计划里的原文件（用在已自动修过的修正版上）')
    ap.add_argument('--pick', help='律师选定的 ✋ 项：逗号分隔序号（按报告编号 1..N）或 all')
    ap.add_argument('--only-pick', action='store_true', help='只应用选定的 ✋ 项，不重复应用自动项')
    args = ap.parse_args()

    with open(args.plan, encoding='utf-8') as f:
        plan = json.load(f)
    src = args.src or plan.get('file') or ''
    if not os.path.exists(src):
        sys.stderr.write('原文件不存在：%s\n' % src)
        return 2

    manual = plan.get('manual') or []
    picked_idx = []
    if args.pick:
        if args.pick.strip().lower() == 'all':
            picked_idx = list(range(1, len(manual) + 1))
        else:
            try:
                picked_idx = [int(x) for x in args.pick.split(',') if x.strip()]
            except ValueError:
                sys.stderr.write('--pick 格式：逗号分隔数字（如 1,3,5）或 all\n')
                return 2
        bad = [n for n in picked_idx if n < 1 or n > len(manual)]
        if bad:
            sys.stderr.write('序号超出范围（报告共 %d 项 ✋）：%s\n' % (len(manual), bad))
            return 2

    doc = Document(src)
    items = []
    if not args.only_pick:
        items.extend([i for i in plan['auto'] if args.also_warn or i['severity'] == 'error'])
    picked_items = [manual[n - 1] for n in picked_idx]
    picked_with_op = [m for m in picked_items if m.get('op')]
    items.extend(picked_with_op)
    # 先格式后文字：文字类操作会改动段落文本，影响格式类操作的安全核对
    TEXT_KINDS = {'replace', 'fullwidth_punct', 'collapse_punct', 'ellipsis', 'strip_punct_space'}
    items.sort(key=lambda i: (0 if i.get('op', {}).get('kind') == 'fix_dup' else
                              1 if i.get('op', {}).get('kind') in TEXT_KINDS else 0))
    log = []
    applied = skipped = 0
    for item in items:
        ok, sk = apply_op(doc, item, log)
        applied += ok
        skipped += sk

    if args.dry_run:
        print('试运行：将应用 %d 项、跳过 %d 项；未写文件。' % (applied, skipped))
    else:
        stem, ext = os.path.splitext(src)
        out = args.out or (stem + '_修正版.docx')
        doc.save(out)
        print('已生成修正版：%s' % out)

    if picked_idx:
        print('律师选定的 ✋ 项 %s：应用 %d 项。' % (args.pick, len(picked_with_op)))
        no_op = [m for m in picked_items if not m.get('op')]
        if no_op:
            print('⚠ 其中 %d 项没有机械改法，需律师在对话里给出修改值：' % len(no_op))
            for m in no_op:
                loc = ('第%d段' % m['para']) if m.get('para') else '整篇'
                print('  ✋ [%s] %s %s（%s）→ %s：%s'
                      % (m['severity'], m['rule_id'], m['title'], m['actual'],
                         loc, m['suggestion']))
        marked = [m for m in picked_items if m.get('op', {}).get('kind') == 'mark_date']
        if marked:
            print('⚠ 日期类已按原样标黄（%d 处），等律师给出正确值后替换。' % len(marked))
    else:
        print('自动修改 %d 项；跳过 %d 项。' % (applied, skipped))
    left = [m for n, m in enumerate(manual, 1) if n not in picked_idx]
    if left:
        print('仍需人工/AI 判断 %d 项：' % len(left))

        for n, m in enumerate(manual, 1):
            if n in picked_idx:
                continue
            loc = ('第%d段' % m['para']) if m.get('para') else '整篇'
            print('  ✋ %d [%s] %s %s（%s）→ %s：%s'
                  % (n, m['severity'], m['rule_id'], m['title'], m['actual'],
                     loc, m['suggestion']))
    hints = plan.get('hint') or []
    if hints:
        print('提示 %d 项（不阻断交付）：' % len(hints))
        for m in hints:
            loc = ('第%d段' % m['para']) if m.get('para') else '整篇'
            print('  💡 [%s] %s %s（%s）→ %s' % (m['severity'], m['rule_id'], m['title'], m['actual'], loc))
    for line in log:
        print('  ! %s' % line)
    print('建议：对修正版重新运行 check.py 复核。')
    return 0


if __name__ == '__main__':
    sys.exit(main())
