#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
泰和泰法律文书 · 格式与低级文字错误检查器（第一轮）

用法：
    python check.py 待检文书.docx
    python check.py 待检文书.docx --family criminal
    python check.py 目录/ --batch
    python check.py 待检文书.docx --json out.json

只依赖 python-docx + lxml，零第三方数据文件。
规则全部来自 rules/format.json 与 rules/text.json，改规则不必改代码。
"""
import argparse
import json
import os
import re
import sys
import time
from collections import Counter, OrderedDict

from docx import Document
from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
RULES_DIR = os.path.join(os.path.dirname(HERE), 'rules')

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

SEV_ORDER = {'error': 0, 'warn': 1, 'info': 2, 'tbd': 3}
SEV_LABEL = {'error': '确定问题', 'warn': '疑似问题', 'info': '提示', 'tbd': '待确认'}

CN_DIGIT = {'零': 0, '一': 1, '二': 2, '两': 2, '三': 3, '四': 4,
            '五': 5, '六': 6, '七': 7, '八': 8, '九': 9}


def cn2int(s):
    """中文数字转整数，覆盖 一 ~ 九十九。"""
    if not s:
        return None
    if '十' not in s:
        return CN_DIGIT.get(s) if len(s) == 1 else None
    if s.startswith('十'):
        return 10 + (CN_DIGIT.get(s[1], 0) if len(s) > 1 else 0)
    head, _, tail = s.partition('十')
    h = CN_DIGIT.get(head, 0) if head else 1
    t = CN_DIGIT.get(tail, 0) if tail else 0
    return h * 10 + t


# ---------------------------------------------------------------- 样式解析

def _rpr_get(rpr, key):
    if rpr is None:
        return None
    if key == 'sz':
        e = rpr.find(qn('w:sz'))
        return int(e.get(qn('w:val'))) if e is not None else None
    if key in ('eastAsia', 'ascii', 'hAnsi'):
        e = rpr.find(qn('w:rFonts'))
        return e.get(qn('w:' + key)) if e is not None else None
    if key in ('b', 'i'):
        e = rpr.find(qn('w:' + key))
        if e is None:
            return None
        v = e.get(qn('w:val'))
        return False if v in ('0', 'false', 'none') else True
    if key == 'u':
        e = rpr.find(qn('w:u'))
        if e is None:
            return None
        return e.get(qn('w:val')) not in (None, 'none')
    return None


def _ppr_get(ppr, key):
    if ppr is None:
        return None
    if key == 'jc':
        e = ppr.find(qn('w:jc'))
        return e.get(qn('w:val')) if e is not None else None
    if key in ('line', 'lineRule', 'before', 'after'):
        e = ppr.find(qn('w:spacing'))
        return e.get(qn('w:' + key)) if e is not None else None
    if key in ('firstLine', 'left', 'leftChars', 'firstLineChars'):
        e = ppr.find(qn('w:ind'))
        return e.get(qn('w:' + key)) if e is not None else None
    return None


class Styles(object):
    """解析 styles.xml，提供 段落样式链 → docDefaults 的继承查找。"""

    def __init__(self, doc):
        self.by_id = {}
        self.default_para = None
        self.doc_rpr = None
        self.doc_ppr = None
        try:
            root = doc.styles.element
        except Exception:
            return
        dd = root.find(qn('w:docDefaults'))
        if dd is not None:
            rd = dd.find(qn('w:rPrDefault'))
            if rd is not None:
                self.doc_rpr = rd.find(qn('w:rPr'))
            pd = dd.find(qn('w:pPrDefault'))
            if pd is not None:
                self.doc_ppr = pd.find(qn('w:pPr'))
        for st in root.findall(qn('w:style')):
            sid = st.get(qn('w:styleId'))
            if not sid:
                continue
            typ = st.get(qn('w:type'))
            based = None
            be = st.find(qn('w:basedOn'))
            if be is not None:
                based = be.get(qn('w:val'))
            self.by_id[sid] = {
                'type': typ,
                'based': based,
                'rpr': st.find(qn('w:rPr')),
                'ppr': st.find(qn('w:pPr')),
                'default': st.get(qn('w:default')) == '1',
            }
            if typ == 'paragraph' and st.get(qn('w:default')) == '1':
                self.default_para = sid

    def _chain(self, sid):
        seen = set()
        cur = sid
        while cur and cur in self.by_id and cur not in seen:
            seen.add(cur)
            yield self.by_id[cur]
            cur = self.by_id[cur]['based']

    def run_prop(self, sid, key):
        for st in self._chain(sid):
            v = _rpr_get(st['rpr'], key)
            if v is not None:
                return v
        return _rpr_get(self.doc_rpr, key)

    def para_prop(self, sid, key):
        for st in self._chain(sid):
            v = _ppr_get(st['ppr'], key)
            if v is not None:
                return v
        return _ppr_get(self.doc_ppr, key)


class Run(object):
    __slots__ = ('text', 'sz', 'ea', 'ascii', 'b', 'i')

    def __init__(self, text, sz, ea, ascii_, b, i):
        self.text = text
        self.sz = sz
        self.ea = ea
        self.ascii = ascii_
        self.b = b
        self.i = i


class Para(object):
    def __init__(self):
        self.idx = 0
        self.text = ''
        self.runs = []
        self.jc = None
        self.line = None          # 磅
        self.line_rule = None     # exact / auto / atLeast
        self.before = None
        self.after = None
        self.first_line_pt = None
        self.left_pt = None
        self.has_image = False
        self.in_table = False
        self.style_id = None
        self.bold = False
        self.has_num = False

    @property
    def snippet(self):
        t = re.sub(r'\s+', ' ', self.text.strip())
        return t[:24] + ('…' if len(t) > 24 else '')


def _twip2pt(v):
    try:
        return round(int(v) / 20.0, 2)
    except Exception:
        return None


def printfreq(vals, v):
    return list(vals).count(v)


def parse_paragraph(p_el, styles, idx):
    par = Para()
    par.idx = idx
    ppr = p_el.find(qn('w:pPr'))
    style_id = None
    if ppr is not None:
        e = ppr.find(qn('w:pStyle'))
        if e is not None:
            style_id = e.get(qn('w:val'))
    par.style_id = style_id or styles.default_para

    # 段落级属性：直接格式优先，其次样式链
    par.jc = _ppr_get(ppr, 'jc') or styles.para_prop(par.style_id, 'jc')
    line = _ppr_get(ppr, 'line') or styles.para_prop(par.style_id, 'line')
    rule = _ppr_get(ppr, 'lineRule') or styles.para_prop(par.style_id, 'lineRule')
    if line:
        rule = rule or 'auto'
        if rule == 'auto':
            par.line = round(int(line) / 240.0, 2)   # 倍数
        else:
            par.line = _twip2pt(line)
        par.line_rule = rule
    par.before = _ppr_get(ppr, 'before') or styles.para_prop(par.style_id, 'before')
    par.after = _ppr_get(ppr, 'after') or styles.para_prop(par.style_id, 'after')
    fl = _ppr_get(ppr, 'firstLine') or styles.para_prop(par.style_id, 'firstLine')
    if not fl:
        flc = _ppr_get(ppr, 'firstLineChars')
        if flc:
            fl = int(float(flc) / 100.0 * 12 * 20)
    if fl:
        try:
            par.first_line_pt = _twip2pt(fl)
        except Exception:
            par.first_line_pt = None
    left = _ppr_get(ppr, 'left') or styles.para_prop(par.style_id, 'left')
    if left:
        par.left_pt = _twip2pt(left)
    par.has_num = ppr is not None and ppr.find(qn('w:numPr')) is not None

    pmark = ppr.find(qn('w:rPr')) if ppr is not None else None

    texts = []
    for r_el in p_el.iter(qn('w:r')):
        rpr = r_el.find(qn('w:rPr'))
        buf = []
        for node in r_el:
            tag = node.tag
            if tag == qn('w:t'):
                buf.append(node.text or '')
            elif tag == qn('w:tab'):
                buf.append('\t')
            elif tag in (qn('w:br'), qn('w:cr')):
                buf.append('\n')
        txt = ''.join(buf)
        sz = _rpr_get(rpr, 'sz')
        if sz is None:
            sz = styles.run_prop(par.style_id, 'sz')
        if sz is None:
            sz = _rpr_get(pmark, 'sz')
        ea = _rpr_get(rpr, 'eastAsia') or styles.run_prop(par.style_id, 'eastAsia')
        asc = _rpr_get(rpr, 'ascii') or styles.run_prop(par.style_id, 'ascii')
        b = _rpr_get(rpr, 'b')
        if b is None:
            b = styles.run_prop(par.style_id, 'b')
        i = _rpr_get(rpr, 'i')
        if i is None:
            i = styles.run_prop(par.style_id, 'i')
        r = Run(txt, sz / 2.0 if sz else None, ea, asc, bool(b), bool(i))
        par.runs.append(r)
        texts.append(txt)

    par.text = ''.join(texts)
    par.bold = any(r.b for r in par.runs if r.text.strip())
    par.has_image = (p_el.find('.//' + qn('w:drawing')) is not None
                     or p_el.find('.//' + qn('w:pict')) is not None)
    return par


# ---------------------------------------------------------------- 文档模型

class DocModel(object):
    def __init__(self, path):
        self.path = path
        self.name = os.path.basename(path)
        self.doc = Document(path)
        self.styles = Styles(self.doc)
        self.paras = []
        idx = 0
        for p in self.doc.paragraphs:
            idx += 1
            try:
                self.paras.append(parse_paragraph(p._p, self.styles, idx))
            except Exception:
                pass
        self.table_paras = []
        for ti, tb in enumerate(self.doc.tables):
            for row in tb.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        try:
                            par = parse_paragraph(p._p, self.styles, 0)
                            par.in_table = True
                            self.table_paras.append(par)
                        except Exception:
                            pass
        self.sections = list(self.doc.sections)

    # 正文段落（不含表格），供格式与文字规则使用
    @property
    def all_text_paras(self):
        return [p for p in self.paras if p.text.strip()]

    def header_footer_xml(self):
        parts = []
        for s in self.sections:
            for hf in (s.header, s.first_page_header, s.footer, s.first_page_footer):
                try:
                    if hf is None:
                        continue
                    parts.append(hf._element.xml)
                except Exception:
                    pass
        return '\n'.join(parts)

    def has_logo(self):
        for p in self.paras[:4]:
            if p.has_image:
                return True
        return '<w:drawing' in self.header_footer_xml() or '<w:pict' in self.header_footer_xml()


# ---------------------------------------------------------------- 家族判定

def dominant_style(model):
    """正文主导字体与字号，用于家族判定。"""
    from collections import Counter as _C
    fc, sc = _C(), _C()
    for p in model.paras:
        if len(p.text.strip()) < 15 or is_placeholder(p.text):
            continue
        for r in p.runs:
            if r.text.strip() and r.sz:
                sc[r.sz] += len(r.text)
                if r.ea:
                    fc[r.ea] += len(r.text)
    font = fc.most_common(1)[0][0] if fc else None
    size = sc.most_common(1)[0][0] if sc else None
    return font, size


NON_DOC = re.compile(r'基础规范|服务方案|简介|收费标准|报价单|意向书')


def classify(model, rules_fmt, override=None):
    if override and override in rules_fmt['families']:
        return override, '人工指定 --family'
    name = model.name
    path = (model.path or '').replace('\\', '/')
    text = ''.join((p.text or '') for p in model.paras[:80])
    fam = rules_fmt['families']

    if NON_DOC.search(name):
        return 'other', '非标准文书'

    latin = len(re.findall(r'[A-Za-z]', text))
    cjk = len(re.findall(r'[\u4e00-\u9fa5]', text))
    if ('英' in name or 'EN' in name.upper()) or (latin > 200 and latin > cjk * 3):
        return 'overseas', '英文或中英混排'

    score = {'criminal': 0, 'civil': 0}
    why = []
    kws = fam['criminal'].get('detect') or []
    k = sum(1 for w in kws if w in text) + 2 * sum(1 for w in kws if w in name)
    if k >= 8:
        score['criminal'] += 6
        why.append('关键词%d' % k)
    elif k >= 4:
        score['criminal'] += 3
        why.append('关键词%d' % k)
    if '所函' in name and '刑事' not in path and '申诉' not in name:
        return 'letter', 'keyword'
    if '刑事' in path:
        score['criminal'] += 5
        why.append('目录')

    font, size = dominant_style(model)
    if font:
        if '仿宋' in font or 'FangSong' in font:
            score['criminal'] += 5
            why.append('仿宋')
        if '楷体' in font or 'Kai' in font:
            score['civil'] += 5
            why.append('楷体')
        if '宋体' in font or 'SimSun' in font:
            score['civil'] += 1
    if size:
        if abs(size - 16) < 0.1 or abs(size - 15) < 0.1:
            score['criminal'] += 2
            why.append('%g号' % size)
        if abs(size - 12) < 0.1:
            score['civil'] += 2
    if '所函' in name or '律师函' in name:
        score['civil'] += 1

    reason = []
    if font:
        reason.append('主导字体 %s' % font.split(',')[0].strip())
    if size:
        reason.append('正文 %g 磅' % size)
    if why:
        reason.append('、'.join(dict.fromkeys(why)))
    rs = '；'.join(reason) or '默认判定'
    if size and size <= 13.0:
        return 'civil', rs
    if score['criminal'] >= 5 and score['criminal'] > score['civil']:
        return 'criminal', rs
    return 'civil', rs


# ---------------------------------------------------------------- 工具

PH_EMPTY = re.compile(r'^[\s…\.．·\-—_＿]*$')
PH_TOKEN = re.compile(r'X{2,}|×{2,}|＿{2,}|_{3,}|\[[\s\u3000]{1,10}\]|\[[^\]\n]{0,16}(?:填写|此处|待填|待定|略|某|名称|日期|金额|编号|年度|适用|选填)[^\]\n]{0,16}\]|［[^］\n]{0,16}(?:填写|此处|待填|待定|略|某|名称|日期|金额|编号|年度|适用|选填)[^］\n]{0,16}］')
DOC_NO = re.compile(r'〔\s*\d{4}\s*〕|\[\s*\d{4}\s*\]|\d{1,4}\s*号')


def norm_font(name):
    if not name:
        return ''
    n = name.strip().lower()
    return {'kaiti sc': '楷体', 'kai ti': '楷体', 'simsun': '宋体', 'simhei': '黑体',
            'microsoft yahei': '微软雅黑', 'fangsong': '仿宋', 'fangsong_gb2312': '仿宋_GB2312'}.get(n, name.strip())


def is_placeholder(t):
    if not t:
        return True
    if PH_EMPTY.match(t):
        return True
    return bool(PH_TOKEN.search(t))


def is_doc_number(t):
    """文号行（川律协〔2022〕73号 之类）：文号须出现在行首 12 字内，且不是完整句。"""
    t = (t or '').strip()
    if len(t) >= 40 or t.endswith(('。', '；')):
        return False
    m = DOC_NO.search(t)
    return bool(m) and m.start() <= 12


def is_date_placeholder(t):
    """落款/签署区的日期填空：“年  月  日”“二〇二六年 月 日”“    年   月   日”。"""
    core = t.replace(' ', '').replace('\u3000', '')
    if not core:
        return True
    if re.fullmatch(r'[〇○零一二三四五六七八九十百千0-9]{0,6}年?[一二三四五六七八九十0-9]{0,2}月[一二三四五六七八九十0-9]{0,2}日', core):
        return True
    return re.fullmatch(r'[年月日\s\u3000]*', t) is not None


PARTY_PREFIX = (
    '原告', '被告', '申请人', '被申请人', '上诉人', '被上诉人', '第三人',
    '原审原告', '原审被告', '再审申请人', '再审被申请人', '委托人', '受托人',
    '甲方', '乙方', '丙方', '住所地', '地址', '法定代表人', '负责人',
    '委托代理人', '联系人', '联系电话', '电话', '邮编', '案由', '案号',
)
PARTY_RX = re.compile(r'^(?:' + '|'.join(PARTY_PREFIX) + r')(?:[0-9０-９]{1,2})?(?:（[^）]{0,40}）)?[：:]')
LABEL_RX = re.compile(r'^[\u4e00-\u9fa5]{2,8}[0-9０-９]{0,2}[：:]')
FIELD_TAIL = set('元年月日名称号行址话箱额率份期金者人')


def is_info_line(t):
    """当事人栏、信息行、落款行：本来就不以句号结尾，不参与段末标点检查。"""
    t = t.strip()
    if not t:
        return True
    if t.endswith('：') or t.endswith(':'):
        return True
    if PARTY_RX.match(t):
        return True
    if LABEL_RX.match(t):
        return True
    if re.match(r'^[（(]?[一二三四五六七八九十]+[）)]?\s*$', t):
        return True
    if re.fullmatch(r'[（(]?本页无正文[）)]?', t):
        return True
    return False


def is_field_blank(t):
    """合同/诉状里的填空位（“息  元”“年   月”“户    名”），不算多余空格。"""
    for m in re.finditer(r'[\u3000 ]{2,}', t):
        n = m.end() - m.start()
        if n >= 4:
            return True
        a = t[m.start() - 1] if m.start() > 0 else ''
        b = t[m.end()] if m.end() < len(t) else ''
        if a in FIELD_TAIL or b in FIELD_TAIL:
            return True
    return False


def looks_heading(t):
    t = t.strip()
    if not t or len(t) > 40:
        return False
    if t.endswith('。') or t.endswith('；'):
        return False
    return True


class Checker(object):
    def __init__(self, model, rules_fmt, rules_txt, family, reason):
        self.m = model
        self.fmt = rules_fmt
        self.txt = rules_txt
        self.family = family
        self.family_reason = reason
        self.fam = rules_fmt['families'][family]
        self.tol = rules_fmt['tolerance']
        self.issues = []
        self.tbds = []
        self.title_ids = set()
        self.toc_ids = set()
        self.toc_ids = self.find_toc()
        self.title_paras = []
        self.body_paras = []
        self.has_logo = model.has_logo()

    # -- 记录
    def add(self, rule_id, severity, title, actual, expect, suggestion,
            para=None, source='', basis='', category='格式', count=1, paras=None):
        self.issues.append({
            'rule_id': rule_id,
            'severity': severity,
            'title': title,
            'category': category,
            'actual': actual,
            'expect': expect,
            'suggestion': suggestion,
            'source': source,
            'basis': basis,
            'para': para.idx if para is not None else None,
            'snippet': para.snippet if para is not None else '',
            'count': count,
            'paras': paras,
        })

    def tbd(self, cid, why=''):
        for c in self.txt.get('conflicts', []):
            if c['id'] == cid:
                c = dict(c)
                c['why'] = why
                self.tbds.append(c)
                return

    def find_toc(self):
        if getattr(self, 'toc_ids', None) and self.toc_ids:
            return self.toc_ids
        st = None
        for p in self.m.paras[:40]:
            if re.sub(r'\s', '', p.text) in ('目录', '目次'):
                st = p.idx
                break
        toc_field = set()
        for p in self.m.paras[:80]:
            t = p.text or ''
            if re.search(r'\t\s*\d+\s*$', t) or re.search(r'\.{3,}\s*\d+\s*$', t):
                toc_field.add(p.idx)
        if st is None:
            return toc_field
        ids = set()
        for p in self.m.paras[st + 1:st + 60]:
            t = p.text.strip()
            if not t:
                continue
            if re.match(r'^[一二三四五六七八九十]+、', t) and p.idx > st + 2:
                break
            ids.add(p.idx)
        return ids | toc_field

    # -- 标题
    def find_title(self):
        body_size = self._guess_body_size()
        start = None
        for p in self.m.paras[:15]:
            t = p.text.strip()
            if not t:
                continue
            if p.jc == 'center' and (p.bold or (p.runs and (p.runs[0].sz or 0) > body_size)):
                start = p
                break
        if start is None:
            return
        size0 = max([r.sz for r in start.runs if r.sz] or [0])
        block = [start]
        for p in self.m.paras[start.idx:start.idx + 3]:
            t = p.text.strip()
            if not t:
                continue
            if p.jc != 'center' or is_doc_number(t):
                break
            s_p = max([r.sz for r in p.runs if r.sz] or [0])
            if abs(s_p - size0) > 1.0:
                break
            block.append(p)
        self.title_paras = block
        self.title_ids = {p.idx for p in block}

    def _guess_body_size(self):
        c = Counter()
        for p in self.m.paras:
            t = p.text.strip()
            if len(t) >= 12 and not is_placeholder(t):
                for r in p.runs:
                    if r.text.strip() and r.sz:
                        c[r.sz] += 1
        return c.most_common(1)[0][0] if c else 12.0

    def select_body(self):
        out = []
        for p in self.m.paras:
            t = p.text.strip()
            if len(t) < 12 or is_placeholder(t):
                continue
            if p.idx in self.title_ids or p.idx in self.toc_ids:
                continue
            if p.jc == 'right':
                continue
            if is_info_line(t):
                continue
            if is_doc_number(t):
                continue
            if self._match_level(t) and looks_heading(t):
                continue
            out.append(p)
        self.body_paras = out

    def _match_level(self, t):
        for lv in self.txt['numbering']['levels']:
            if re.match(lv['regex'], t):
                return lv
        return None

    # -- 页面
    def add_hits(self, rid, sev, title, expect, suggestion, hits,
                 source='', basis='', category='', limit=8):
        """同一规则多命中时逐处列出（最多 limit 条），方便人工对照原件逐条核。"""
        for p, detail in hits[:limit]:
            self.add(rid, sev, title, detail, expect, suggestion, p,
                     source=source, basis=basis, category=category)

    def check_page(self):
        if not self.m.sections:
            return
        s = self.m.sections[0]
        cm = lambda v: round(v.cm, 2) if v is not None else None
        exp = self.fam['margin']
        tol = self.tol['margin_cm']
        left, right = cm(s.left_margin), cm(s.right_margin)
        top, bottom = cm(s.top_margin), cm(s.bottom_margin)

        bad_lr = []
        _pw, _ph = cm(s.page_width), cm(s.page_height)
        _land = str(getattr(s, 'orientation', '')).upper()
        _is_land = 'LANDSCAPE' in _land or (_pw and _ph and _pw > _ph)
        for nm, val, want in ((('左', left, exp['left']), ('右', right, exp['right'])) if not _is_land else ()):
            if val is not None and abs(val - want) > tol:
                bad_lr.append('%s %.2f' % (nm, val))
        if bad_lr:
            self.add('PAGE-MARGIN-LR', 'error', '左右页边距',
                     '、'.join(bad_lr) + ' 厘米',
                     '左 %.2f、右 %.2f 厘米' % (exp['left'], exp['right']),
                     '页面布局→页边距→自定义页边距，左右均设为 3.18 厘米',
                     source='规范§03 页面布局', basis='常规布局：左 3.18、右 3.18 厘米。')

        bad_tb = []
        for nm, val, want in (('上', top, exp['top']), ('下', bottom, exp['bottom'])):
            if val is not None and abs(val - want) > tol:
                bad_tb.append('%s %.2f' % (nm, val))
        if bad_tb:
            if self.has_logo:
                self.add('PAGE-MARGIN-TB', 'info', '上下页边距',
                         '、'.join(bad_tb) + ' 厘米（首页含 LOGO）',
                         '上 %.2f、下 %.2f 厘米' % (exp['top'], exp['bottom']),
                         '若可调整则统一为 2.54 厘米；含 LOGO 首页可保留现设置',
                         source='规范§03 页面布局', basis='规范要求上下 2.54 厘米，但首页 LOGO 会抬高上边距。')
                self.tbd('TBD-TOP-MARGIN', '本文书首页含 LOGO，上边距实测偏离规范')
            else:
                self.add('PAGE-MARGIN-TB', 'error', '上下页边距',
                         '、'.join(bad_tb) + ' 厘米',
                         '上 %.2f、下 %.2f 厘米' % (exp['top'], exp['bottom']),
                         '页面布局→页边距→自定义页边距，上下均设为 2.54 厘米',
                         source='规范§03 页面布局', basis='常规布局：上 2.54、下 2.54 厘米。')

        pw, ph = cm(s.page_width), cm(s.page_height)
        orient = str(getattr(s, 'orientation', '')).upper()
        landscape = 'LANDSCAPE' in orient or (pw and ph and pw > ph)
        if landscape:
            self.add('PAGE-SIZE', 'warn', '纸张方向',
                     '横版 %.1f×%.1f 厘米' % (pw, ph), 'A4 纵向 21×29.7 厘米',
                     '确认是否为排版需要；如非必要改回纵向',
                     source='规范§03 页面布局', basis='规范要求常规布局。')
            self.tbd('TBD-LANDSCAPE')
        else:
            tol = self.tol['paper_cm']
            if pw and abs(pw - 21.0) > tol or ph and abs(ph - 29.7) > tol:
                self.add('PAGE-SIZE', 'warn', '纸张规格',
                         '%.1f×%.1f 厘米' % (pw, ph), 'A4 21×29.7 厘米',
                         '页面布局→纸张大小→A4', source='规范§03 页面布局',
                         basis='常规布局 A4。')

        hf = self.m.header_footer_xml()
        if 'PAGE' not in hf.upper() and '页码' not in hf:
            self.add('HEADER-PAGE', 'warn', '页脚页码', '未检测到页码域', '页脚居中插入 x/n 页码',
                     '插入→页码→页面底端→居中', source='规范§06 页眉页脚',
                     basis='页脚插入页码，居中，格式 x/n。')

    # -- 标题
    def check_punct_space(self):
        """全角标点后多余空格。"""
        rx_sp = re.compile(u'([，。；：！？、])\\u0020+')
        bad = []
        for p in self.m.all_text_paras:
            if p.idx in self.toc_ids or is_info_line(p.text):
                continue
            if re.search(u'[ ]{2,}', p.text):
                continue
            m = rx_sp.search(p.text)
            if m:
                bad.append((p, m.group(0)))
        if bad:
            shown = bad[0][1].replace(u' ', u'␣')
            self.add('PUNC-SPACE-AFTER', 'warn', '标点后多余空格',
                     '「%s」（%d 段）' % (shown, len(bad)),
                     '标点后不留空格',
                     '删掉全角标点后的空格',
                     bad[0][0], count=len(bad), paras=[p.idx for p, _ in bad],
                     source='规范§02 文字', basis='中文标点后不留空格；多出的空格会造成字距不匀、行末换行错位。')

    def check_num_mixed(self):
        """自动编号与手打编号混用。"""
        rx_txt = re.compile(u'^\\d{1,2}[、.．]\\s*\\S')
        mixed = [p for p in self.body_paras
                 if p.has_num and rx_txt.match(p.text.lstrip())]
        if mixed:
            self.add('NUM-MIXED', 'warn', '自动编号与手打编号混用',
                     '%d 段同时挂 Word 自动编号和「数字、」文本' % len(mixed),
                     '同一段落只保留一种编号',
                     '选中这些段落→段落→取消自动编号，或删掉手打的序号',
                     mixed[0], count=len(mixed), paras=[p.idx for p in mixed],
                     source='规范§06 标题编号', basis='同段同时挂自动编号与手打「数字、」，会渲染成「1. 17、」并导致重号。')

    def check_footer(self):
        try:
            f = self.m.doc.sections[0].footer
            xml = f._element.xml if f is not None else ''
        except Exception:
            xml = ''
        if 'PAGE' not in xml:
            return
        if 'NUMPAGES' in xml or 'SECTIONPAGES' in xml:
            return
        self.add('FOOTER-PAGE', 'info', '页码格式',
                 '只有当前页码', '「x / 总页数」',
                 '双击页脚→在页码后加「/」并插入 NUMPAGES 域',
                 source='规范§09 页脚', basis='规范要求页码居中、采用 x/n 格式；所内 61 份有页码的模板中 33 份只写当前页，属既有做法，故只提示。')

    def check_title(self):
        if not self.title_paras:
            self.add('TITLE-EXIST', 'warn', '标题识别', '未识别到居中加粗的标题',
                     '应有居中加粗标题', '确认文书标题格式；若标题未居中或未加粗请先修正',
                     source='规范§04 标题', basis='文书标题应居中、加粗。')
            self.tbds.append({
                'id': 'TBD-TITLE-UNKNOWN', 'title': '标题未能自动识别',
                'detail': '前 15 段中未找到“居中且加粗（或字号大于正文）”的段落。',
                'candidates': ['A. 人工确认标题位置后指定', 'B. 放宽识别条件'],
                'basis': '识别规则要求标题居中加粗，模板中标题一般满足该特征。',
                'action': '本次未做标题格式判定，请人工核对。', 'why': ''})
            return
        exp_sizes = self.fam['size_title']
        exp_fonts = [f.lower() for f in self.fam['font_body']]
        for p in self.title_paras:
            if p.jc != 'center':
                self.add('ALIGN-TITLE', 'error', '标题对齐', str(p.jc), '居中',
                         '选中标题→段落→对齐方式→居中', p,
                         source='规范§04 标题', basis='标题位于页面中央，即居中对齐。')
            if not p.bold:
                self.add('BOLD-TITLE', 'error', '标题加粗', '未加粗', '加粗',
                         '选中标题按 Ctrl+B 加粗', p,
                         source='规范§04 标题', basis='标题文字应加粗。')
            sizes = sorted({r.sz for r in p.runs if r.text.strip() and r.sz})
            if sizes and exp_sizes and not any(abs(s - e) <= self.tol['size_pt'] for s in sizes for e in exp_sizes):
                self.add('SIZE-TITLE', 'error', '标题字号',
                         '、'.join('%g' % s for s in sizes) + ' 磅',
                         '、'.join('%g' % e for e in exp_sizes) + ' 磅',
                         '选中标题，字号改为 %g 磅' % exp_sizes[0], p,
                         source='规范§04 标题',
                         basis='有 LOGO 标题四号 14 号；无 LOGO 小二 18 号；所函标题 20 号。')
            fonts = {r.ea for r in p.runs if r.text.strip() and r.ea}
            exp_title_fonts = [f.lower() for f in (self.fam.get('font_title') or self.fam['font_body'])]
            if fonts and exp_title_fonts and not any(f.lower() in exp_title_fonts for f in fonts):
                self.add('FONT-TITLE', 'warn', '标题字体',
                         '、'.join(sorted(fonts)), '、'.join(self.fam['font_body']),
                         '选中标题，中文字体建议与正文一致（%s）' % (self.fam['font_body'] or ['-'])[0], p,
                         source='规范§04 标题', basis='标题字体一般与正文相同。')

    def sev_ratio(self, sev, hits):
        if sev != 'error':
            return sev
        n = len(self.body_paras) or 1
        return 'error' if float(len(hits)) / n >= 0.6 else 'warn'

    # -- 正文
    def check_headings(self):
        """一、/（一）级标题应与正文同字体同字号（89 份模板 82 处全同，0 例外）。"""
        if not self.fam.get('format_checks', True):
            return
        exp_fonts = [norm_font(f) for f in (self.fam.get('font_body') or [])]
        exp_sizes = [float(x) for x in (self.fam.get('size_body') or [])]
        if not exp_fonts and not exp_sizes:
            return
        bad_f, bad_s = {}, {}
        for p in self.m.all_text_paras:
            if p.idx in self.title_ids or p.idx in self.toc_ids:
                continue
            t = p.text.strip()
            lv = self._match_level(t)
            if not lv or lv['id'] not in ('L1', 'L2') or not looks_heading(t):
                continue
            fonts = {norm_font(r.ea) for r in p.runs if r.text.strip() and r.ea}
            wrong = [f for f in fonts if exp_fonts and f not in exp_fonts]
            if wrong:
                bad_f.setdefault('、'.join(sorted(wrong)), []).append(p)
            sizes = {r.sz for r in p.runs if r.text.strip() and r.sz}
            wrong_s = [x for x in sizes if exp_sizes and not any(abs(x - e) <= self.tol['size_pt'] for e in exp_sizes)]
            if wrong_s:
                bad_s.setdefault('、'.join('%g' % x for x in sorted(wrong_s)), []).append(p)
        for k, ps in bad_f.items():
            self.add('HEADING-FONT', 'warn', '标题字体与正文不一致', k,
                     '、'.join(self.fam['font_body']),
                     '一级/二级标题应与正文同字体（%s），靠加粗区分' % self.fam['font_body'][0],
                     ps[0], count=len(ps), paras=[p.idx for p in ps],
                     source='规范§03/§05', basis='所内 89 份模板的一级标题与正文字体一致（Kaiti SC 与楷体视为同款）。')
        for k, ps in bad_s.items():
            self.add('HEADING-SIZE', 'warn', '标题字号与正文不一致', k + ' 磅',
                     '、'.join('%g' % x for x in exp_sizes) + ' 磅',
                     '一级/二级标题应与正文同字号（%g 磅），靠加粗区分' % exp_sizes[0],
                     ps[0], count=len(ps), paras=[p.idx for p in ps],
                     source='规范§03/§05', basis='所内 89 份模板共 82 处一级标题，全部与正文同字号，0 例外。')

    def check_body(self):
        if not self.body_paras:
            return
        exp_fonts = [f.lower() for f in self.fam['font_body']]
        exp_sizes = self.fam['size_body']
        tol_s = self.tol['size_pt']
        if not exp_fonts and not exp_sizes:
            return

        # 字体
        bad = {}
        for p in (self.body_paras if exp_fonts else []):
            fonts = {r.ea for r in p.runs if r.text.strip() and len(r.text.strip()) >= 2 and r.ea}
            wrong = [f for f in fonts if f.lower() not in exp_fonts]
            if wrong:
                bad.setdefault('、'.join(sorted(wrong)), []).append(p)
        for k, ps in bad.items():
            self.add('FONT-BODY', self.sev_ratio('error', ps), '正文字体', k, '、'.join(self.fam['font_body']),
                     '全选正文，中文字体改为 %s' % self.fam['font_body'][0], ps[0], count=len(ps),
                     paras=[p.idx for p in ps],
                     source='规范§02 文字', basis='中文文书以楷体作为规范字体。')

        # 字号
        bad = {}
        for p in (self.body_paras if exp_sizes else []):
            sizes = {r.sz for r in p.runs if r.text.strip() and r.sz}
            wrong = [s for s in sizes if not any(abs(s - e) <= tol_s for e in exp_sizes)]
            if wrong:
                bad.setdefault('、'.join('%g' % s for s in sorted(wrong)), []).append(p)
        for k, ps in bad.items():
            self.add('SIZE-BODY', self.sev_ratio('error', ps), '正文字号', k + ' 磅',
                     '、'.join('%g' % s for s in exp_sizes) + ' 磅',
                     '全选正文，字号改为 %g 磅' % exp_sizes[0], ps[0], count=len(ps),
                     paras=[p.idx for p in ps],
                     source='规范§02 文字', basis='正文小四 12 号（所函例外 14 号）。')

        # 行距
        cfg = self.fam['line_spacing']
        if cfg.get('type') != 'any':
            bad = {}
            for p in self.body_paras:
                if p.line is None:
                    continue
                if cfg['type'] == 'exact':
                    ok = (p.line_rule in ('exact', None) and abs(p.line - cfg['pt']) <= self.tol['spacing_pt'])
                else:
                    ok = (p.line_rule == 'auto' and abs(p.line - cfg['value']) <= 0.05)
                if not ok:
                    key = ('%g 倍' % p.line) if p.line_rule == 'auto' else ('%g 磅' % p.line)
                    bad.setdefault(key, []).append(p)
            for k, ps in bad.items():
                sev = 'error' if self.family != 'criminal' else 'warn'
                self.add('LINE-BODY', self.sev_ratio(sev, ps), '正文行距', k,
                         ('固定值 %g 磅' % cfg['pt']) if cfg['type'] == 'exact' else ('%g 倍行距' % cfg['value']),
                         '全选正文→段落→行距→固定值 18 磅' if cfg['type'] == 'exact' else '统一行距',
                         ps[0], count=len(ps), paras=[p.idx for p in ps],
                         source='规范§05 正文', basis='行距设置为固定值 18 磅。')

        # 首行缩进
        want_chars = self.fam.get('indent_chars', 2)
        if want_chars:
            bad = []
            for p in self.body_paras:
                if len(p.text.strip()) < 40:
                    continue
                sz = max([r.sz for r in p.runs if r.text.strip() and r.sz] or [12.0])
                want = want_chars * sz
                got = p.first_line_pt or 0.0
                if abs(got - want) > self.tol['indent_chars'] * sz:
                    bad.append((p, got, want))
            if bad:
                self.add('INDENT-BODY', 'warn', '正文首行缩进',
                         '%.2f 磅（应为 %.2f 磅）' % (bad[0][1], bad[0][2]),
                         '首行缩进 %d 字符' % want_chars,
                         '全选正文→段落→特殊格式→首行缩进 2 字符',
                         bad[0][0], count=len(bad), paras=[p.idx for p, _, _ in bad],
                         source='规范§05 正文', basis='段落首行缩进 2 字符。')

        # 对齐
        want_align = self.fam.get('align', 'both')
        allow = ('both', 'justify') if want_align == 'both' else (want_align, 'both', 'justify')
        odd = [p for p in self.body_paras
               if p.jc is not None and p.jc not in allow]
        if odd:
            self.add('ALIGN-BODY', self.sev_ratio('warn', odd), '正文对齐',
                     '%s（%d 段）' % (odd[0].jc, len(odd)), '两端对齐',
                     '全选正文→段落→对齐方式→两端对齐', odd[0], count=len(odd),
                     paras=[p.idx for p in odd],
                     source='规范§05 正文', basis='除标题、表格标题与图片外，正文两端对齐。')

        # 用空格代替首行缩进
        lead = [p for p in self.body_paras if len(p.text) - len(p.text.lstrip(' ')) >= 2]
        if lead:
            self.add('TEXT-LEAD-SPACE', 'warn', '用空格代替首行缩进',
                     '段首空格 %d 个' % (len(lead[0].text) - len(lead[0].text.lstrip(' '))),
                     '删掉段首空格，改用段落首行缩进 2 字符',
                     '选中该段→删掉段首空格→段落→特殊格式→首行缩进 2 字符',
                     lead[0], count=len(lead), paras=[p.idx for p in lead],
                     source='规范§05 正文', basis='首行缩进应由段落格式控制；手打空格宽度随字体变化，与其他段落对不齐。')

        # 左缩进残留
        residue = [p for p in self.body_paras
                   if (p.left_pt or 0.0) > 1.0 and len(p.text.strip()) >= 40
                   and not is_info_line(p.text)]
        if residue:
            self.add('INDENT-LEFT', 'warn', '正文左缩进残留',
                     '左缩进 %.1f 磅（%d 段）' % (residue[0].left_pt or 0.0, len(residue)),
                     '左缩进 0',
                     '选中这些段落→段落→缩进→左侧 0 字符',
                     residue[0], count=len(residue), paras=[p.idx for p in residue],
                     source='规范§05 正文', basis='正文左缩进应为 0；残留左缩进会让部分段落整体右移，与上下文对不齐。')

    # -- 标点
    def check_punct(self):
        paras = self.m.all_text_paras
        for rule in self.txt['punctuation']:
            rid = rule['id']
            sev = rule.get('severity', 'warn')
            if rule.get('type') == 'pair' and self.family == 'other':
                continue
            if rule.get('type') == 'pair':
                hits = []
                for p in paras:
                    t = p.text
                    for op, cl in rule['pairs']:
                        if t.count(op) != t.count(cl):
                            hits.append((p, '%s%d 个 / %s%d 个' % (op, t.count(op), cl, t.count(cl))))
                            break
                if hits:
                    self.add_hits(rid, sev, rule['title'], rule['expect'],
                                  '检查该段成对标点是否闭合', hits,
                                  source=rule['source'], basis=rule['basis'], category='标点')
                continue
            if rule.get('type') == 'end':
                hits = []
                for p in paras:
                    t = p.text.strip()
                    if len(t) < 12 or is_placeholder(t):
                        continue
                    if is_info_line(t):
                        continue
                    if p.idx in self.title_ids:
                        continue
                    if looks_heading(t) and len(t) <= 20:
                        continue
                    if re.search(r'[\u4e00-\u9fa5]$', t) and not self._match_level(t):
                        hits.append(p)
                if hits:
                    self.add_hits(rid, sev, rule['title'], rule['expect'], '补“。”等句末标点',
                                  [(p, '段末为汉字，无句末标点') for p in hits],
                                  source=rule['source'], basis=rule['basis'], category='标点')
                continue
            rx = re.compile(rule['regex'])
            hits = []
            for p in paras:
                # 落款日期占位“二〇二六年  月  日”属填空位，不算多余空格
                if rid == 'PUNC-WS-CN' and is_date_placeholder(p.text):
                    continue
                if rid == 'PUNC-WS-CN' and is_field_blank(p.text):
                    continue
                m = rx.search(p.text)
                if m:
                    hits.append((p, m.group(0)))
            if hits:
                self.add_hits(rid, sev, rule['title'], rule['expect'],
                              '修改该处标点为中文标点' if sev == 'error' else '核对并统一标点',
                              [(p, '“%s”' % frag.replace('\n', ' ')) for p, frag in hits],
                              source=rule['source'], basis=rule['basis'], category='标点')

    # -- 序号
    def num_paras(self):
        out = []
        for p in self.m.all_text_paras:
            if p.idx in self.toc_ids:
                continue
            t = p.text.strip()
            if len(re.findall(r'[A-Za-z]', t)) > len(t) * 0.5:
                continue
            out.append(p)
        return out

    def _num_blocks(self):
        """按「未编号的一级标题行（其后紧跟（一）/1.）」切块。"""
        paras = self.num_paras()
        blocks, cur = [], []
        for i, p in enumerate(paras):
            t = p.text.strip()
            numbered = bool(self._match_level(t))
            nxt = paras[i + 1].text.strip() if i + 1 < len(paras) else ''
            nxt_lv = self._match_level(nxt) if nxt else None
            starts_group = (not numbered and looks_heading(t) and len(t) <= 40
                            and '，' not in t and nxt_lv
                            and int(nxt_lv['id'][1]) > 1 and looks_heading(nxt))
            if starts_group and cur:
                blocks.append(cur)
                cur = [p]
                continue
            cur.append(p)
        if cur:
            blocks.append(cur)
        return blocks

    def _block_head_is_unnumbered(self, block):
        if not block:
            return False
        t = block[0].text.strip()
        return (not self._match_level(t)) and looks_heading(t) and len(t) <= 40 and '，' not in t

    def check_numbering(self):
        num = self.txt['numbering']
        # 禁用编号
        for rule in num['banned']:
            if self.family == 'overseas' and rule['id'] == 'NUM-BAN-ALPHA':
                continue
            rx = re.compile(rule['regex'])
            hits = []
            for p in self.num_paras():
                t = p.text.strip()
                if not rx.match(t):
                    continue
                hits.append(p)
            if hits:
                self.add(rule['id'], rule['severity'], rule['title'],
                         hits[0].text.strip()[:12], rule['expect'], '改用规范编号层级',
                         hits[0], count=len(hits), source=rule['source'],
                         basis=rule['basis'], category='序号')
        # 层级跳跃 + 重复（按一级标题分块判定，避免两组（一）被误判）
        blocks = self._num_blocks()
        jumps = []
        for block in blocks:
            seen = set([1]) if self._block_head_is_unnumbered(block) else set()
            for p in block:
                t = p.text.strip()
                lv = self._match_level(t)
                if not lv or not looks_heading(t):
                    continue
                lv_i = int(lv['id'][1])
                if lv_i > 1 and (lv_i - 1) not in seen:
                    jumps.append((p, lv))
                seen.add(lv_i)
                for k in range(lv_i + 1, 5):
                    seen.discard(k)
        if jumps:
            p, lv = jumps[0]
            cfg = num['checks']['level_jump']
            sev = 'warn' if self.family == 'other' else cfg['severity']
            self.add(cfg['id'], sev, cfg['title'],
                     '出现「%s」但上级标题此前未出现' % p.text.strip()[:12],
                     '先出现上级编号（%s）' % num['levels'][int(lv['id'][1]) - 2]['fmt'],
                     cfg['suggestion'], p, count=len(jumps), category='序号',
                     source='规范§04 编号格式', basis='标题按 一、/（一）/1./1.1 逐级递进。')

        # 重复与断档（分级别、分块）
        for lv in num['levels']:
            rx = re.compile(lv['regex'])
            for block in blocks:
                items = []
                for p in block:
                    t = p.text.strip()
                    m = rx.match(t)
                    if m and looks_heading(t):
                        val = m.group(1)
                        n = cn2int(val) if lv['id'] in ('L1', 'L2') else None
                        if lv['id'] in ('L3', 'L4'):
                            n = int(val.split('.')[0]) if '.' not in val else None
                        items.append((p, val, n))
                if not items:
                    continue
                seen_val = {}
                dup = None
                for p, val, n in items:
                    if val in seen_val:
                        dup = (p, val)
                        break
                    seen_val[val] = p
                if dup:
                    p, val = dup
                    cfg = num['checks']['duplicate']
                    sev = 'warn' if self.family == 'other' else cfg['severity']
                    self.add(cfg['id'], sev, cfg['title'],
                             '「%s」重复出现' % (lv['fmt'].replace('一', val) if lv['id'] in ('L1', 'L2') else val),
                             '同一层级序号唯一',
                             cfg['suggestion'], p, category='序号',
                             source='规范§04 编号格式', basis='同级序号不得重复。')
                    continue
                nums = [n for _, _, n in items if n]
                if len(nums) >= 3:
                    cfg = num['checks']['gap']
                    gaps = []
                    for a, b in zip(nums, nums[1:]):
                        if b != a + 1 and b > a:
                            gaps.append('%d→%d' % (a, b))
                    if gaps:
                        self.add(cfg['id'], cfg['severity'], cfg['title'],
                                 '、'.join(gaps[:3]), '连续编号',
                                 cfg['suggestion'], items[0][0], category='序号',
                                 source='规范§04 编号格式', basis='同级序号应连续。')

        # 一级标题缺顿号
        cfg = num['checks']['l1_missing_dun']
        rx = re.compile(cfg['regex'])
        hits = [p for p in self.m.all_text_paras if p.bold and rx.match(p.text.strip())]
        if hits:
            self.add_hits(cfg['id'], cfg['severity'], cfg['title'], cfg['expect'],
                          '在数字后补顿号“、”',
                          [(p, p.text.strip()[:12]) for p in hits],
                          source=cfg['source'], basis=cfg['basis'], category='序号')

    # -- 错别字
    def check_typos(self):
        paras = self.m.all_text_paras
        for item in self.txt['typos']:
            sev = item.get('severity', 'warn' if item.get('level') == 'b' else 'error')
            sug = '改为“%s”（%s）' % (item['right'], item['kind'])
            if item.get('level') == 'b':
                sug += '。法律含义敏感，只报不改'
            hits = [(p, item['wrong']) for p in paras if item['wrong'] in p.text]
            if hits:
                self.add_hits('TYPO-' + item['wrong'], sev, '错别字/易混字',
                              '“%s”' % item['right'],
                              sug,
                              [(p, '“%s”' % w) for p, w in hits],
                              source=item.get('source') or '规范§02 文字',
                              basis=item.get('basis') or '文书不得出现错别字、别字。',
                              category='文字')
        rep = self.txt['repeats']
        chars = rep['chars']
        rx = re.compile('([' + chars + '])\\1')
        hits = []
        for p in paras:
            m = rx.search(p.text)
            if m:
                hits.append((p, m.group(0)))
        for comp in rep['compounds']:
            for p in paras:
                if comp * 2 in p.text:
                    hits.append((p, comp * 2))
        if hits:
            self.add_hits(rep['id'], rep['severity'], rep['title'], '不应重复',
                          rep['suggestion'],
                          [(p, '“%s”' % frag) for p, frag in hits],
                          source='规范§02 文字', basis='重复字词多为输入错误。',
                          category='文字')

    # -- 同音/近义法律词混用（B 级，只报不改）
    def check_label_consistency(self):
        """同类标签行互相比较：冒号形式/冒号后空格/行尾空格不一致 → 报疑似。"""
        cfg = self.txt.get('label_lines')
        if not cfg:
            return
        prefixes = cfg['prefixes']

        def parse(line):
            t = line.strip()
            for pre in prefixes:
                if t.startswith(pre):
                    i = t.find('：')
                    if i < 0:
                        i = t.find(':')
                    if 0 <= i <= len(pre) + 12:
                        return t, i
            return None

        groups, cur = [], []
        for p in self.m.all_text_paras:
            if p.idx in self.toc_ids:
                continue
            for line in p.text.split('\n'):
                if not line.strip():
                    continue
                got = parse(line)
                if got:
                    cur.append((p, got[0], got[1]))
                else:
                    if len(cur) >= 2:
                        groups.append(cur)
                    cur = []
        if len(cur) >= 2:
            groups.append(cur)

        for grp in groups:
            attrs = []
            for p, t, i in grp:
                after = t[i + 1:]
                attrs.append({
                    'p': p, 'line': t[:26], 'colon': t[i],
                    'space': len(after) - len(after.lstrip(' ')),
                    'tail': len(after) - len(after.rstrip(' ')),
                })
            bad = []
            for key, name in (('colon', '冒号全/半角'), ('space', '冒号后空格数'), ('tail', '行尾空格')):
                vals = set(a[key] for a in attrs)
                if len(vals) > 1:
                    major = max(vals, key=lambda v: printfreq(vals, v))
                    for a in attrs:
                        if a[key] != major:
                            bad.append((a, name, major, a[key]))
            for a, name, major, now in bad:
                self.add_hits(cfg['id'], cfg['severity'], cfg['title'], cfg['expect'],
                              cfg['suggestion'],
                              [(a['p'], '%s（%s：本文书多数为 %s，本行是 %s）' % (a['line'], name, major, now))],
                              source=cfg['source'], basis=cfg['basis'], category='排版')

    def check_label_pad(self):
        """标签用连续空格凑位（如「户    名：」），换字体必错位。"""
        cfg = self.txt.get('label_pad')
        if not cfg:
            return
        rx = re.compile(cfg['regex'], re.M)
        hits = []
        for p in self.m.all_text_paras:
            if p.idx in self.toc_ids:
                continue
            for m in rx.finditer(p.text):
                hits.append((p, m.group(0).strip()))
        if hits:
            self.add_hits(cfg['id'], cfg['severity'], cfg['title'], cfg['expect'],
                          cfg['suggestion'], hits,
                          source=cfg['source'], basis=cfg['basis'], category='排版')

    def check_legal_mix(self):
        pairs = self.txt.get('legal_pairs') or []
        if not pairs:
            return
        text_all = '\n'.join(p.text for p in self.m.all_text_paras)
        for pr in pairs:
            na = text_all.count(pr['a'])
            nb = text_all.count(pr['b'])
            if na and nb:
                self.add(pr['id'], pr.get('severity', 'warn'), pr['title'],
                         '“%s”×%d 与 “%s”×%d 并存' % (pr['a'], na, pr['b'], nb),
                         '统一为同一概念的正确写法',
                         pr.get('note', '请逐处确认是否为同一概念'),
                         source=pr.get('source', '规范§02 文字'),
                         basis=pr.get('basis', '同音近义法律术语不得混用。'),
                         category='文字')

    # -- 日期
    def check_date(self):
        rx = re.compile(r'(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日')
        for p in self.m.all_text_paras:
            for m in rx.finditer(p.text):
                y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
                if mo < 1 or mo > 12 or d < 1 or d > 31:
                    self.add('DATE-INVALID', 'error', '日期不合法', m.group(0), '有效日期',
                             '核对并修正日期', p, category='文字',
                             source='规范§02 数字与日期', basis='日期须为有效日期。')
                    break

    # -- 红线标记（命中硬红线的段落，其文字类改动降为只报不改）
    def mark_redline(self, redline_flat):
        self.redline_paras = 0
        if not redline_flat:
            return 0
        tb = typos_b_set(self.txt)
        hit_ids = set()
        for p in self.m.all_text_paras:
            t = p.text or ''
            if any(w in t for w in redline_flat):
                hit_ids.add(p.idx)
        self.redline_paras = len(hit_ids)
        for i in self.issues:
            if i['severity'] != 'error':
                continue
            rid = i['rule_id']
            if not rid.startswith(TEXT_RULE_PREFIXES):
                continue
            if not is_autofix(rid, tb):
                continue
            ids = i.get('paras') or ([i['para']] if i.get('para') else [])
            if ids and set(ids) & hit_ids:
                i['redline'] = True
        return self.redline_paras

    # -- 汇总
    def run(self):
        if self.fam.get('format_checks', True):
            self.find_title()
            self.select_body()
            self.check_page()
            self.check_title()
            self.check_footer()
            self.check_headings()
            self.check_body()
        self.check_punct()
        self.check_punct_space()
        self.check_numbering()
        self.check_num_mixed()
        self.check_typos()
        self.check_legal_mix()
        self.check_label_pad()
        self.check_label_consistency()
        self.check_date()
        if self.family == 'criminal':
            self.tbd('TBD-FAMILY', '本文书按刑事体例检查')
        if '所函' in self.m.name:
            self.tbd('TBD-LETTER-14')
        order = {'error': 0, 'warn': 1, 'info': 2}
        self.issues.sort(key=lambda i: (order.get(i['severity'], 9), i['rule_id'], i['para'] or 0))
        return self.issues


# ---------------------------------------------------------------- 报告

SEV_ICON = {'error': '❌', 'warn': '⚠️', 'info': 'ℹ️'}

UNCOVERED = [
    '标题是否控制在一行内（需实际排版渲染才能判断）',
    '页眉 LOGO 是否为正式版、尺寸是否正确',
    '表格底色是否为 15% 灰、表头是否加粗居中',
    '脚注字体字号（需读取 footnotes.xml 的独立结构）',
    '下划线/粗体/斜体的使用是否符合“突出文字”规范',
    '货币金额是否保留两位小数并附中文大写',
    '文书内容是否与客户名称、案号一致',
    '法律术语与法律意见的准确性（第一轮明确不做）',
]


FIX_OPS = frozenset([
    'FONT-BODY', 'SIZE-BODY', 'LINE-BODY', 'INDENT-BODY', 'ALIGN-BODY',
    'HEADING-FONT', 'HEADING-SIZE', 'TEXT-LEAD-SPACE',
    'INDENT-LEFT', 'PUNC-SPACE-AFTER', 'NUM-MIXED', 'FOOTER-PAGE',
    'BOLD-TITLE', 'ALIGN-TITLE', 'SIZE-TITLE', 'FONT-TITLE', 'PAGE-MARGIN-LR',
    'PAGE-MARGIN-TB',
    'PUNC-CN-EN', 'PUNC-EN-CN', 'PUNC-REPEAT', 'PUNC-ELLIPSIS', 'TYPO-REPEAT',
])

# 文字类规则前缀：命中红线段落时，这些规则降为只报不改；格式类（FONT/SIZE/LINE 等）不动词义，仍可自动改
TEXT_RULE_PREFIXES = ('PUNC-', 'TYPO-', 'NUM-')


def typos_b_set(txt):
    """只报不改的词表（法律含义敏感，level=b）。"""
    return {t['wrong'] for t in txt.get('typos', []) if t.get('level') == 'b'}


def is_autofix(rid, typos_b=None):
    """该规则是否可由 scripts/fix.py 自动修改。typos_b＝只报不改的词表。"""
    if rid in FIX_OPS:
        return True
    if rid.startswith('TYPO-') and rid != 'TYPO-REPEAT':
        return typos_b is None or rid[5:] not in typos_b
    return False

def render_report(res, typos_b=None):
    L = []
    L.append('# 文书检查报告\n')
    L.append('| 项目 | 内容 |')
    L.append('|---|---|')
    L.append('| 待检文件 | %s |' % res['file'])
    L.append('| 识别家族 | %s（%s） |' % (res['family_label'], res['family_reason']))
    L.append('| 检查时间 | %s |' % res['time'])
    L.append('| 规则库版本 | %s |' % res['rules_version'])
    c = res['counts']
    autos = [i for i in res['issues'] if is_autofix(i['rule_id'], typos_b) and i['severity'] == 'error' and not i.get('redline')]
    manuals = [i for i in res['issues'] if i['severity'] == 'error' and (not is_autofix(i['rule_id'], typos_b) or i.get('redline'))]
    L.append('| 问题统计 | 确定 %d 处（🔧可自动修 %d · ✋需人工 %d）· 疑似 %d · 提示 %d · 待确认 %d |'
             % (c['error'], len(autos), len(manuals), c['warn'], c['info'], c['tbd']))
    L.append('| 规模 | 正文约 %s 字 · %d 段 · 检查耗时 %s 秒 |'
             % (res.get('word_count', '—'), res.get('para_count', 0), res.get('elapsed_sec', '—')))
    if res.get('redline_paras'):
        L.append('| 红线 | 含 **%d 段硬红线表述**（判决主文/责任认定结论），这些段落内的文字改动已自动转为 ✋人工核对，永不自动改 |' % res['redline_paras'])
    if res.get('attention_paras'):
        L.append('| 注意 | 全文约 %d 处含“应当/可以/必须/建议/有权/无权”等权利义务表述，涉及实质判断，交付前请人工复核 |' % res['attention_paras'])
    L.append('')
    L.append('> 读法：先看“确定问题”。🔧＝AI 可用 `fix.py` 直接代改；✋＝需律师判断后改；✋红线＝该段含判决/责任结论，只报不改。'
             '规则出处统一放文末索引，正文不再逐条重复。\n')

    if not res['issues'] and not res['tbds']:
        L.append('## 结论\n\n未发现本规则库覆盖范围内的问题。注意：本结论不代表文书内容、法律意见与未覆盖项无问题。\n')
        return '\n'.join(L)

    sections = [('error', '确定问题（必须修改）'),
                ('warn', '疑似问题（建议核对）'),
                ('info', '提示（可选调整）')]
    zi = iter('一二三四五六七八九')
    n = 0
    for sev, title in sections:
        rows = [i for i in res['issues'] if i['severity'] == sev]
        if not rows:
            continue
        L.append('## %s、%s\n' % (next(zi), title))
        L.append('| # | 位置 | 问题 | 实测 | 应为 | 处理 | 建议 |')
        L.append('|---|---|---|---|---|---|---|')
        used = {}
        for i in rows:
            key = (i['rule_id'], i['actual'])
            used.setdefault(key, 0)
            used[key] += 1
            if used[key] > 5:
                continue
            n += 1
            loc = ''
            if i['para']:
                loc = '第%d段' % i['para']
            if i['snippet']:
                loc += ('<br>`%s`' % i['snippet'].replace('|', '｜'))
            other = ''
            if i['count'] > 1 and used[key] == 1:
                other = '<br>（另有 %d 处同类）' % (i['count'] - 1)
            if i.get('redline'):
                how = '✋红线（只报不改）'
            elif is_autofix(i['rule_id'], typos_b):
                how = '🔧自动可修'
            else:
                how = '✋人工核对'
            L.append('| %d | %s | %s %s | %s | %s | %s | %s |'
                     % (n, loc, i['rule_id'], i['title'] + other, i['actual'],
                        i['expect'], how, i['suggestion']))
        L.append('')

    if res['tbds']:
        L.append('## %s、待确认项（规则冲突，本次不判定）\n' % next(zi))
        for t in res['tbds']:
            L.append('### %s\n' % t['title'])
            L.append('- **情况**：%s' % t['detail'])
            if t.get('why'):
                L.append('- **本文书触发原因**：%s' % t['why'])
            L.append('- **候选处理**：')
            for cand in t['candidates']:
                L.append('  - %s' % cand)
            L.append('- **判断依据**：%s' % t['basis'])
            L.append('- **本轮处理**：%s\n' % t['action'])

    L.append('## %s、未覆盖项（本轮明确不检查）\n' % next(zi))
    for u in UNCOVERED:
        L.append('- %s' % u)
    L.append('')
    L.append('## %s、规则依据索引\n' % next(zi))
    L.append('| 规则 | 出处 |')
    L.append('|---|---|')
    seen = {}
    for i in res['issues']:
        seen.setdefault(i['rule_id'], i['source'])
    for rid in sorted(seen):
        L.append('| %s | %s |' % (rid, seen[rid]))
    L.append('')
    L.append('> 本报告只覆盖格式与低级文字错误，不构成对文书法律意见内容的审查。')
    return '\n'.join(L)


def render_csv(res, typos_b=None):
    """改动清单 CSV：序号/位置/规则/问题/原文/应为/等级/处理/建议/依据。"""
    head = ['序号', '位置', '规则', '问题', '原文', '应为', '等级', '处理', '建议', '依据']
    rows = [head]
    sev_name = {'error': '确定', 'warn': '疑似', 'info': '提示'}
    n = 0
    for i in res['issues']:
        n += 1
        loc = ('第%d段' % i['para']) if i.get('para') else ''
        if i.get('redline'):
            how = '红线只报不改'
        elif is_autofix(i['rule_id'], typos_b):
            how = '自动可修'
        else:
            how = '人工核对'
        rows.append([n, loc, i['rule_id'], i['title'], i['actual'], i['expect'],
                     sev_name.get(i['severity'], i['severity']), how,
                     i['suggestion'], i['source']])
    return '\n'.join(','.join('"%s"' % (str(c).replace('"', '""')) for c in r) for r in rows) + '\n'


def build_fix_plan(res, rules_fmt, rules_txt):
    """把检查结果转成 scripts/fix.py 能执行的修正计划。"""
    fam = rules_fmt['families'][res['family']]
    typos = {t['wrong']: t['right'] for t in rules_txt['typos']}
    tb = typos_b_set(rules_txt)
    auto, manual, hint = [], [], []
    for i in res['issues']:
        rid = i['rule_id']
        op = None
        paras = i.get('paras') or ([i['para']] if i.get('para') else [])
        if rid == 'FONT-BODY':
            op = {'kind': 'set_font', 'paras': paras, 'font': (fam['font_body'] or [i['expect'].split('、')[0]])[0]}
        elif rid == 'SIZE-BODY':
            op = {'kind': 'set_size', 'paras': paras, 'pt': float((fam['size_body'] or [12.0])[0])}
        elif rid == 'HEADING-FONT':
            op = {'kind': 'set_font', 'paras': paras, 'font': (fam['font_body'] or ['楷体'])[0]}
        elif rid == 'HEADING-SIZE':
            op = {'kind': 'set_size', 'paras': paras, 'pt': float((fam['size_body'] or [12.0])[0])}
        elif rid == 'TEXT-LEAD-SPACE':
            op = {'kind': 'strip_lead', 'paras': paras}
        elif rid == 'LINE-BODY':
            cfg = fam['line_spacing']
            op = {'kind': 'set_line', 'paras': paras, 'type': cfg.get('type'),
                  'pt': cfg.get('pt'), 'multiple': cfg.get('value')}
        elif rid == 'INDENT-BODY':
            op = {'kind': 'set_indent', 'paras': paras, 'chars': fam.get('indent_chars', 2),
                  'size_fallback': float((fam['size_body'] or [12.0])[0])}
        elif rid == 'INDENT-LEFT':
            op = {'kind': 'set_left', 'paras': paras, 'pt': 0.0}
        elif rid == 'PUNC-SPACE-AFTER':
            op = {'kind': 'strip_punct_space', 'paras': paras}
        elif rid == 'NUM-MIXED':
            op = {'kind': 'drop_numpr', 'paras': paras}
        elif rid == 'FOOTER-PAGE':
            op = {'kind': 'add_page_total'}
        elif rid == 'ALIGN-BODY':
            op = {'kind': 'set_align', 'paras': paras, 'align': 'justify'}
        elif rid == 'ALIGN-TITLE':
            op = {'kind': 'set_align', 'paras': paras, 'align': 'center'}
        elif rid == 'BOLD-TITLE':
            op = {'kind': 'set_bold', 'paras': paras}
        elif rid == 'SIZE-TITLE' and fam.get('size_title'):
            st = fam['size_title']
            # 有 LOGO 用四号 14 磅，无 LOGO 用小二 18 磅
            pt = float(st[-1]) if (len(st) > 1 and not res.get('has_logo')) else float(st[0])
            op = {'kind': 'set_size', 'paras': paras, 'pt': pt}
        elif rid == 'FONT-TITLE':
            op = {'kind': 'set_font', 'paras': paras,
                  'font': (fam.get('font_title') or fam['font_body'] or [''])[0]}
        elif rid == 'PAGE-MARGIN-LR':
            op = {'kind': 'set_margins_lr', 'left': fam['margin']['left'], 'right': fam['margin']['right']}
        elif rid == 'PAGE-MARGIN-TB':
            op = {'kind': 'set_margins_tb',
                  'top': fam['margin']['top'], 'bottom': fam['margin']['bottom']}
        elif rid == 'PAGE-SIZE':
            op = {'kind': 'set_page_size', 'w': 21.0, 'h': 29.7}
        elif rid == 'HEADER-PAGE':
            op = {'kind': 'add_page_number'}
        elif rid in ('PUNC-CN-EN', 'PUNC-EN-CN'):
            op = {'kind': 'fullwidth_punct', 'paras': paras}
        elif rid == 'PUNC-REPEAT':
            op = {'kind': 'collapse_punct', 'paras': paras}
        elif rid == 'PUNC-ELLIPSIS':
            op = {'kind': 'ellipsis', 'paras': paras}
        elif rid == 'TYPO-REPEAT':
            frag = i['actual'].strip('“”「」""')
            half = len(frag) // 2
            if half and frag[:half] == frag[half:]:
                op = {'kind': 'replace', 'paras': paras, 'old': frag, 'new': frag[:half]}
            elif frag:
                op = {'kind': 'replace', 'paras': paras, 'old': frag, 'new': frag[0]}
        elif rid.startswith('TYPO-') and rid[5:] in typos:
            op = {'kind': 'replace', 'paras': paras, 'old': rid[5:], 'new': typos[rid[5:]]}
        elif rid == 'NUM-DUN':
            op = {'kind': 'fix_dun', 'paras': paras}
        elif rid == 'NUM-BAN-ALPHA':
            op = {'kind': 'fix_alpha', 'paras': paras}
        elif rid == 'NUM-DUP':
            op = {'kind': 'fix_dup', 'paras': paras}
        elif rid == 'PUNC-PAIR':
            op = {'kind': 'fix_pair', 'paras': paras}
        elif rid == 'DATE-INVALID':
            op = {'kind': 'mark_date', 'paras': paras, 'pattern': i['actual']}
        item = {'rule_id': rid, 'severity': i['severity'], 'title': i['title'],
                'actual': i['actual'], 'expect': i['expect'], 'suggestion': i['suggestion'],
                'para': i.get('para'), 'snippet': i.get('snippet'), 'count': i.get('count', 1)}
        if i.get('redline'):
            item['redline'] = True
        if op:
            item['op'] = op
        # 自动改只收"确定级 + 机械可改 + 不碰红线"；疑似项一律进可点选清单
        if op and is_autofix(rid, tb) and not i.get('redline') and i['severity'] == 'error':
            auto.append(item)
        elif op and not i.get('redline'):
            manual.append(item)
        elif i['severity'] == 'error':
            manual.append(item)
        else:
            hint.append(item)
    return {'file': res['path'], 'name': res['file'], 'family': res['family'],
            'family_label': res['family_label'], 'family_reason': res['family_reason'],
            'time': res['time'], 'rules_version': res['rules_version'],
            'counts': res['counts'], 'auto': auto, 'manual': manual, 'hint': hint,
            'note': 'fix.py 默认只应用 error 级自动项；--also-warn 连 warn 级一起应用。manual＝✋ 拍板项（error 级，含 redline 红线只报不改项，律师可按序号选择 --pick 1,3,5 或 all）；hint＝提示项（warn 级无机械改法）。'}


def load_observed():
    p = os.path.join(RULES_DIR, 'observed.json')
    if not os.path.exists(p):
        return {}
    with open(p, encoding='utf-8') as f:
        return json.load(f)


def apply_observed(issues, family, obs, tbds):
    sub = obs.get(family) or {}
    if not sub:
        return
    for i in issues:
        vals = sub.get(i['rule_id']) or {}
        n = vals.get(i['actual'])
        if not n:
            continue
        if i['severity'] == 'error':
            i['severity'] = 'warn'
        i['note'] = '所内另有 %d 份模板同此设置' % n
    hit = [k for k in sub if any(i['rule_id'] == k for i in issues)]
    if hit:
        tbds.append({'id': 'TBD-OBSERVED', 'title': '律所既有做法与规范不一致',
                     'detail': '本文件命中 %s，但所内多份模板同此设置，已按疑似处理。' % '、'.join(sorted(hit)),
                     'candidates': ['沿用律所既有做法，更新规则库', '按规范统一修改'],
                     'basis': '模板实况统计（rules/observed.json）',
                     'action': '请确认该体例是否为所内认可的例外'})
        for t in tbds:
            if t.get('id') == 'TBD-OBSERVED':
                break


def run_one(path, rules_fmt, rules_txt, redline, family_override=None):
    t0 = time.time()
    model = DocModel(path)
    family, reason = classify(model, rules_fmt, family_override)
    ck = Checker(model, rules_fmt, rules_txt, family, reason)
    issues = ck.run()
    apply_observed(issues, family, load_observed(), ck.tbds)
    redline_paras = ck.mark_redline(redline.get('flat', []))
    attention_paras = sum(
        1 for p in model.all_text_paras
        if any(w in (p.text or '') for w in redline.get('attention', [])))
    counts = Counter(i['severity'] for i in issues)
    word_count = sum(len(re.sub(r'\s', '', p.text or '')) for p in model.paras)
    return {
        'file': os.path.basename(path),
        'path': os.path.abspath(path),
        'family': family,
        'family_label': rules_fmt['families'][family]['label'],
        'family_reason': reason,
        'time': time.strftime('%Y-%m-%d %H:%M'),
        'rules_version': rules_fmt['meta']['version'],
        'para_count': len(model.paras),
        'word_count': word_count,
        'elapsed_sec': round(time.time() - t0, 2),
        'redline_paras': redline_paras,
        'attention_paras': attention_paras,
        'counts': {'error': counts['error'], 'warn': counts['warn'],
                   'info': counts['info'], 'tbd': len(ck.tbds)},
        'issues': issues,
        'tbds': ck.tbds,
        'has_logo': ck.has_logo,
        'title_found': bool(ck.title_paras),
        'title_text': ' / '.join(p.text.strip() for p in ck.title_paras)[:80],
    }


def load_rules():
    with open(os.path.join(RULES_DIR, 'format.json'), encoding='utf-8') as f:
        fmt = json.load(f)
    with open(os.path.join(RULES_DIR, 'text.json'), encoding='utf-8') as f:
        txt = json.load(f)
    rp = os.path.join(RULES_DIR, 'redline.json')
    redline = {'flat': [], 'attention': []}
    if os.path.exists(rp):
        with open(rp, encoding='utf-8') as f:
            d = json.load(f)
            redline = {'flat': d.get('flat', []), 'attention': d.get('attention', [])}
    return fmt, txt, redline


def main():
    ap = argparse.ArgumentParser(description='泰和泰法律文书格式与低级文字错误检查（第一轮）')
    ap.add_argument('target', help='待检 .docx 文件或目录')
    ap.add_argument('--family', choices=['civil', 'criminal', 'overseas', 'other'], help='强制指定文书家族')
    ap.add_argument('--out', help='报告输出路径（默认与文书同目录）')
    ap.add_argument('--json', dest='json_out', help='同时输出 JSON 结果')
    ap.add_argument('--batch', action='store_true', help='目录批量模式，只打印汇总')
    ap.add_argument('--fail-on-error', action='store_true', help='存在确定问题时返回退出码 1')
    ap.add_argument('--fix-json', help='同时输出 AI 修正计划（交给 scripts/fix.py 自动修改）')
    ap.add_argument('--csv', help='同时输出改动清单 CSV（列：序号/位置/规则/问题/原文/应为/等级/处理/建议/依据）')
    args = ap.parse_args()

    rules_fmt, rules_txt, redline = load_rules()
    target = args.target

    if target.lower().endswith('.doc'):
        sys.stderr.write('第一轮只支持 .docx。请先用 Word 另存为 .docx 后再检查。\n')
        return 2
    if not os.path.exists(target):
        sys.stderr.write('文件不存在：%s\n' % target)
        return 2

    files = []
    if os.path.isdir(target):
        for dp, _, fns in os.walk(target):
            for fn in sorted(fns):
                if fn.lower().endswith('.docx') and not fn.startswith('~$'):
                    files.append(os.path.join(dp, fn))
        if not files:
            sys.stderr.write('目录下没有 .docx 文件\n')
            return 2
    else:
        files = [target]

    results = []
    for f in files:
        try:
            results.append(run_one(f, rules_fmt, rules_txt, redline, args.family))
        except Exception as e:
            sys.stderr.write('解析失败 %s：%s\n' % (os.path.basename(f), e))

    if args.batch or os.path.isdir(target):
        print('%-52s %-10s %5s %5s %5s' % ('文件', '家族', '确定', '疑似', '提示'))
        tot = Counter()
        for r in results:
            c = r['counts']
            tot['error'] += c['error']; tot['warn'] += c['warn']; tot['info'] += c['info']
            print('%-52s %-10s %5d %5d %5d' % (r['file'][:50], r['family'], c['error'], c['warn'], c['info']))
        print('-' * 80)
        print('共 %d 份，确定问题 %d 项，疑似 %d 项，提示 %d 项'
              % (len(results), tot['error'], tot['warn'], tot['info']))
        if args.json_out:
            with open(args.json_out, 'w', encoding='utf-8') as f:
                json.dump(results, f, ensure_ascii=False, indent=2)
        return 0

    res = results[0]
    report = render_report(res, typos_b_set(rules_txt))
    out = args.out
    if out:
        with open(out, 'w', encoding='utf-8') as f:
            f.write(report)
        print('已生成报告：%s' % out)
    else:
        print(report)
    if args.csv:
        with open(args.csv, 'w', encoding='utf-8-sig') as f:
            f.write(render_csv(res, typos_b_set(rules_txt)))
        print('已生成改动清单：%s' % args.csv)
    c = res['counts']
    print('家族：%s（%s）  确定 %d · 疑似 %d · 提示 %d · 待确认 %d'
          % (res['family'], res['family_reason'], c['error'], c['warn'], c['info'], c['tbd']))
    if args.fix_json:
        plan = build_fix_plan(res, rules_fmt, rules_txt)
        with open(args.fix_json, 'w', encoding='utf-8') as f:
            json.dump(plan, f, ensure_ascii=False, indent=2)
        print('已生成修正计划：%s（🔧可自动修 %d 项 / ✋需人工 %d 项）'
              % (args.fix_json, len(plan['auto']), len(plan['manual'])))
    if args.json_out:
        with open(args.json_out, 'w', encoding='utf-8') as f:
            json.dump(res, f, ensure_ascii=False, indent=2)
    if args.fail_on_error and c['error']:
        return 1
    return 0


if __name__ == '__main__':
    sys.exit(main())
