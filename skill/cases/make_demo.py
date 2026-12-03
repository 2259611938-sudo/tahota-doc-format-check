#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""生成一份"人工对照"用的测试文书 cases/demo_法律意见书.docx。

正文按泰和泰 civil 体例排（楷体 12 磅、固定行距 18 磅、首行缩进 2 字符、
页边距 2.54/2.54/3.18/3.18），然后按 ANSWER KEY 注入 17 处错误。
答案清单见 ANSWER_KEY（聊天里不直说，供人工核对）。
"""
import os
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, 'demo_法律意见书.docx')

FONT = '楷体'
SIZE = 12


def set_font(run, name=FONT, size=SIZE, bold=None):
    run.font.name = name
    run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    rpr = run._element.get_or_add_rPr()
    rf = rpr.get_or_add_rFonts()
    rf.set(qn('w:eastAsia'), name)
    rf.set(qn('w:ascii'), name)
    rf.set(qn('w:hAnsi'), name)


def add(doc, text, *, title=False, align=None, first_line=True,
        line_exact=18, font=FONT, size=SIZE, bold=False):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    if line_exact:
        pf.line_spacing = Pt(line_exact)
    else:
        pf.line_spacing = 1.5
    if first_line:
        pf.first_line_indent = Cm(0.85)
    p.alignment = align if align is not None else (
        WD_ALIGN_PARAGRAPH.CENTER if title else WD_ALIGN_PARAGRAPH.JUSTIFY)
    r = p.add_run(text)
    set_font(r, font, size, bold)
    return p


def main():
    doc = Document()

    sec = doc.sections[0]
    sec.top_margin = Cm(2.54)
    sec.bottom_margin = Cm(2.54)
    sec.left_margin = Cm(3.18)
    sec.right_margin = Cm(3.18)
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)

    # 标题（注入①：未加粗）
    add(doc, '关于四川恒远建设工程有限公司与成都锦泰置业有限公司'
             '建设工程施工合同纠纷之法律意见书',
        title=True, first_line=False, size=18, bold=False)

    # 抬头（注入②：半角冒号）
    add(doc, '致:成都锦泰置业有限公司', first_line=False)

    add(doc, '本所接受贵司委托，就贵司与四川恒远建设工程有限公司建设工程施工合同纠纷事宜，'
             '根据已提供的资料及现行法律规定，出具本法律意见书。')

    add(doc, '一、事实依据', first_line=True, bold=True)

    # 注入③：非法日期 + 注入④：签定
    add(doc, '2026年13月45日，双方签定的《建设工程施工合同》约定，由四川恒远建设工程有限公司'
             '承建贵司位于成都市高新区的锦泰广场项目。')

    # 注入⑤：半角逗号；注入⑥：宋体 + 1.5 倍行距
    add(doc, '根据合同约定,承包人应当在开工后三百日内完成主体结构施工，'
             '逾期竣工的按日千分之一支付违约金。',
        font='宋体', line_exact=None)

    # 注入⑦：重复字"的的"
    add(doc, '本所的的意见如下。')

    # 注入⑧：第二个"一、"（序号重复）
    add(doc, '一、审查意见', first_line=True, bold=True)

    # 注入⑨：缺顿号"二 主体资格"
    add(doc, '二 主体资格', first_line=True, bold=True)

    # 注入⑩：禁用编号 a.
    add(doc, 'a. 承包人系依法设立并有效存续的有限责任公司，具备相应施工资质。')

    # 注入⑪：括号不配对；注入⑫：首行缩进丢失
    add(doc, '本所律师核查了相关资料（包括工程量清单、施工签证单、监理月报，'
             '并对工程款支付情况进行了核对。', first_line=False)

    # 注入⑬：错别字"帐户"；注入⑭：左对齐
    add(doc, '请贵司核对上述帐户信息是否准确，并在确认后及时回函本所。',
        align=WD_ALIGN_PARAGRAPH.LEFT)

    # 注入⑮：重复词"根据根据"
    add(doc, '根据根据《中华人民共和国民法典》第五百七十七条的规定，'
             '当事人一方不履行合同义务的，应当承担继续履行、采取补救措施或者赔偿损失等违约责任。')

    # 注入⑯：重复标点"。。"
    add(doc, '综上，本所律师认为，贵司可依据合同约定主张逾期竣工违约金，并可要求承包人继续履行。。')

    add(doc, '泰和泰律师事务所', first_line=False,
        align=WD_ALIGN_PARAGRAPH.RIGHT)
    # 注入⑰：落款日期写成阿拉伯数字且带多余空格（检测点：日期占位不计空格）
    add(doc, '二〇二六年  七月  一日', first_line=False,
        align=WD_ALIGN_PARAGRAPH.RIGHT)

    doc.save(OUT)
    print('已生成：%s' % OUT)


ANSWER_KEY = [
    ('标题未加粗', 'BOLD-TITLE'),
    ('抬头“致:”半角冒号', 'PUNC-CN-EN'),
    ('非法日期 2026年13月45日', 'DATE-INVALID'),
    ('错别字 签定→签订', 'TYPO-签定'),
    ('半角逗号混入中文', 'PUNC-EN-CN'),
    ('两段正文改宋体 + 1.5 倍行距', 'FONT-BODY / LINE-BODY'),
    ('重复字 的的', 'TYPO-REPEAT'),
    ('第二个“一、”序号重复', 'NUM-DUP'),
    ('“二 主体资格”缺顿号', 'NUM-DUN'),
    ('禁用编号“a.”', 'NUM-BAN-ALPHA'),
    ('括号不配对', 'PUNC-PAIR'),
    ('首行缩进丢失', 'INDENT-BODY'),
    ('错别字 帐户→账户', 'TYPO-帐户'),
    ('正文左对齐', 'ALIGN-BODY'),
    ('重复词 根据根据', 'TYPO-REPEAT'),
    ('重复标点 。。', 'PUNC-REPEAT'),
    ('落款日期阿拉伯数字', '（规范：结尾用中文；本轮不作为硬规则）'),
]

if __name__ == '__main__':
    main()
