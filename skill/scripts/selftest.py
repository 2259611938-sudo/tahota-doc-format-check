# -*- coding: utf-8 -*-
"""
第一轮验收自测：从官方模板复制一份，故意注入错别字 / 错标点 / 错序号 / 格式偏差，
再用 check.py 检查，断言"检出集合 ⊇ 注入集合"，召回率必须 100%。

用法：
    python selftest.py                 # 用默认的官方模板目录
    python selftest.py --base "D:\\...\\文书基础要求+各类文书模版（泰和泰）"
"""
import argparse
import io
import os
import tempfile
import re
import shutil
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)
import check as C  # noqa: E402

RULES = C.load_rules()
# 临时产物写到系统临时目录，避免污染只读的技能目录
_WORK_ENV = os.environ.get('TAHOTA_SELFTEST_WORK')
WORK = _WORK_ENV or os.path.join(tempfile.gettempdir(), 'tahota_selftest')


# ---------------------------------------------------------------- 工具
def set_ea(run, name):
    rPr = run._element.get_or_add_rPr()
    rf = rPr.find(qn('w:rFonts'))
    if rf is None:
        rf = OxmlElement('w:rFonts')
        rPr.append(rf)
    rf.set(qn('w:eastAsia'), name)
    rf.set(qn('w:ascii'), name)
    rf.set(qn('w:hAnsi'), name)


def rewrite(p, text):
    """整段改写：保留第一个 run 的格式，其余清空。"""
    if not p.runs:
        p.add_run(text)
        return
    p.runs[0].text = text
    for r in p.runs[1:]:
        r.text = ''


def body_paras(doc, min_len=40):
    return [p for p in doc.paragraphs if len(p.text.strip()) >= min_len]


def title_index(path, fam, fmt, txt):
    """返回标题段的索引（与 python-docx doc.paragraphs 对齐），按标题文本匹配。"""
    m = C.DocModel(path)
    ck = C.Checker(m, fmt, txt, fam, 'selftest')
    ck.find_title()
    if not ck.title_paras:
        return None
    want = ck.title_paras[0].text.strip()
    doc = Document(path)
    for i, p in enumerate(doc.paragraphs):
        if p.text.strip() == want:
            return i
    return None


def title_para(doc):
    for p in doc.paragraphs[:15]:
        t = p.text.strip()
        if t and (p.alignment == WD_ALIGN_PARAGRAPH.CENTER
                  or any(r.bold for r in p.runs if r.text.strip())):
            return p
    return None


def find_para(paras, cond):
    for p in paras:
        if cond(p.text):
            return p
    return None


# ---------------------------------------------------------------- 注入
def inject_civil(src, dst):
    """民事体例（1.1 法律意见书）注入 19 类错误。"""
    shutil.copyfile(src, dst)
    doc = Document(dst)
    tidx = title_index(dst, 'civil', RULES[0], RULES[1])
    tpara = doc.paragraphs[tidx] if tidx is not None else title_para(doc)
    ps = [p for p in body_paras(doc, 20) if p._p is not tpara._p]
    assert len(ps) >= 6, '样板正文段落不足 6 段，选另一份模板'

    samples = [
        ('PUNC-EN-CN', '详见附件1,清单所列内容。'),
        ('PUNC-CN-EN', '本法律意见书仅供委托方于约定目的使用:'),
        ('PUNC-CN-PERIOD', '本所律师依据相关法律法规出具本法律意见.'),
        ('PUNC-PAIR', '本所律师核查了相关资料（包括合同、发票等证据。'),
        ('PUNC-REPEAT', '本所律师已经对委托人提供的全部资料进行了审慎核查与必要验证，现就相关问题发表如下法律意见。。'),
        ('PUNC-ELLIPSIS', '本所律师将持续关注本项目的后续进展情况，并根据实际需要及时向委托人出具补充意见...'),
        ('TYPO-帐户', '请委托人核对上述帐户信息是否准确无误，并在确认后及时回函本所。'),
        ('TYPO-REPEAT', '本所律师的的意见仅供委托方参考。'),
        ('DATE-INVALID', '本次交易于2026年13月45日完成交割。'),
    ]
    for i, (rid, text) in enumerate(samples):
        if i < len(ps):
            rewrite(ps[i], text)
        else:
            doc.add_paragraph(text)

    # 序号：重复 / 跳跃 / 禁用
    for txt in ('一、测试段落甲', '一、测试段落乙', '三、测试段落丙', 'a. 测试英文编号'):
        doc.add_paragraph(txt)

    # 格式：正文
    for p in ps:
        for r in p.runs:
            if r.text.strip():
                set_ea(r, '宋体')
                r.font.size = Pt(14)
        p.paragraph_format.line_spacing = 1.5
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    for p in doc.paragraphs:
        if p._p is not tpara._p:
            p.paragraph_format.first_line_indent = Cm(0)

    # 格式：标题
    for r in tpara.runs:
        r.bold = False
        r.font.size = Pt(16)

    # 格式：页边距
    sec = doc.sections[0]
    sec.left_margin = Cm(2.54)
    sec.right_margin = Cm(2.54)
    doc.save(dst)

    return [
        ('半角逗号混入中文', 'PUNC-EN-CN'),
        ('半角冒号混入中文', 'PUNC-CN-EN'),
        ('中文句子半角句号结尾', 'PUNC-CN-PERIOD'),
        ('括号不配对', 'PUNC-PAIR'),
        ('重复标点 。。', 'PUNC-REPEAT'),
        ('省略号写成 ...', 'PUNC-ELLIPSIS'),
        ('错别字 帐户', 'TYPO-帐户'),
        ('重复字 的的', 'TYPO-REPEAT'),
        ('日期不合法', 'DATE-INVALID'),
        ('序号重复 一、', 'NUM-DUP'),
        ('禁用编号 a.', 'NUM-BAN-ALPHA'),
        ('正文字体变宋体', 'FONT-BODY'),
        ('正文字号变 14 磅', 'SIZE-BODY'),
        ('正文行距变 1.5 倍', 'LINE-BODY'),
        ('首行缩进丢失', 'INDENT-BODY'),
        ('正文左对齐', 'ALIGN-BODY'),
        ('标题未加粗', 'BOLD-TITLE'),
        ('标题字号变 16 磅', 'SIZE-TITLE'),
        ('左右页边距变 2.54', 'PAGE-MARGIN-LR'),
    ]


def inject_criminal(src, dst):
    """刑事体例（3.3.3 律师事务所函）注入 7 类错误。"""
    shutil.copyfile(src, dst)
    doc = Document(dst)
    tidx = title_index(dst, 'criminal', RULES[0], RULES[1])
    tpara = doc.paragraphs[tidx] if tidx is not None else title_para(doc)
    ps = [p for p in body_paras(doc, 10) if p._p is not tpara._p]
    assert len(ps) >= 2, '刑事样板正文段落不足'

    rewrite(ps[0], '详见附件1,清单所列证据材料；辩护人有权会见。')
    rewrite(ps[1], '为为维护当事人合法权益，特此函告。')

    for p in ps:
        p.paragraph_format.line_spacing = 2.0
        for r in p.runs:
            if r.text.strip():
                set_ea(r, '楷体')

    for r in tpara.runs:
        r.bold = False

    sec = doc.sections[0]
    sec.left_margin = Cm(1.5)
    doc.add_paragraph('一、测试重复甲')
    doc.add_paragraph('一、测试重复乙')
    doc.save(dst)

    return [
        ('半角逗号混入中文', 'PUNC-EN-CN'),
        ('重复字 为为', 'TYPO-REPEAT'),
        ('正文字体变楷体', 'FONT-BODY'),
        ('正文行距变 2 倍', 'LINE-BODY'),
        ('标题未加粗', 'BOLD-TITLE'),
        ('左页边距变 1.5', 'PAGE-MARGIN-LR'),
        ('序号重复 一、', 'NUM-DUP'),
    ]


# ---------------------------------------------------------------- 比对
def first_hit(res, rid):
    for i in res['issues']:
        if i['rule_id'] == rid:
            return i
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--base', default=os.path.join(
        os.path.dirname(ROOT), '..', '.tmp', 'tahota-docs',
        '文书基础要求+各类文书模版（泰和泰）'))
    args = ap.parse_args()
    base = os.path.abspath(args.base)
    if not os.path.isdir(base):
        print('未找到所内模板库：%s' % base)
        print('说明：律师端不需要跑自测——检查规则已打包在 rules/ 里，直接 check.py 即可。')
        print('自测仅供维护者使用，需用 --base 指定《文书基础要求+各类文书模版》所在目录。')
        return 2
    os.makedirs(WORK, exist_ok=True)

    def pick(name):
        for root, _, files in os.walk(base):
            for f in files:
                if f == name:
                    return os.path.join(root, f)
        raise SystemExit('找不到样板：%s' % name)

    cases = [
        ('民事体例', '1.1 法律意见书.docx', 'civil', inject_civil),
        ('刑事体例', '3.3.3 律师事务所函-刑事辩护（侦查机关）.docx', 'criminal', inject_criminal),
    ]
    total = miss = 0
    print('=' * 78)
    for label, fname, fam, fn in cases:
        src = pick(fname)
        dst = os.path.join(WORK, 'case_%s.docx' % fam)
        expect = fn(src, dst)
        res = C.run_one(dst, RULES[0], RULES[1], RULES[2], fam)
        print('\n【%s】%s  →  %s' % (label, fname[:34], os.path.basename(dst)))
        print('  家族判定：%s   确定 %d / 疑似 %d / 待确认 %d' % (
            res['family_label'], res['counts']['error'],
            res['counts']['warn'], res['counts']['tbd']))
        print('  %-26s %-18s %-6s %s' % ('注入项', '规则', '结果', '证据'))
        print('  ' + '-' * 72)
        for desc, rid in expect:
            total += 1
            hit = first_hit(res, rid)
            if hit:
                print('  %-26s %-18s %-6s %s ← %s' % (
                    desc, rid, '✓', hit['actual'][:22], hit['snippet'][:22]))
            else:
                miss += 1
                print('  %-26s %-18s %-6s %s' % (desc, rid, '✗ 漏检', ''))
    print('\n' + '=' * 78)
    print('注入 %d 项，检出 %d 项，漏检 %d 项，召回率 %.0f%%' % (
        total, total - miss, miss, 100.0 * (total - miss) / total))
    if miss:
        print('未通过：漏检项必须补进 rules/ 后才可交付。')
        return 1
    print('通过：注入项全部识别。')
    return 0


if __name__ == '__main__':
    sys.exit(main())
