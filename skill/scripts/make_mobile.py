# -*- coding: utf-8 -*-
"""把待检 .docx 转成手机端能读的"检查包"：

  <名>_手机版.txt   纯文字（豆包手机端可直接读，用于文字层检查）
  <名>_手机版.html  带版式的中间文件
  <名>_手机版.png   整页图片（豆包"看图"，能看出版式问题）
  <名>_手机版.pdf   整页 PDF（能读 PDF 的客户端用）

用法:
  python scripts/make_mobile.py <文书.docx> [--outdir 目录]
"""
import argparse
import io
import os
import subprocess
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt

EDGE_CANDIDATES = [
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
]


def find_edge():
    for p in EDGE_CANDIDATES:
        if os.path.exists(p):
            return p
    return None


def para_style(p):
    """取段落主导的字体/字号/加粗/行距/缩进/对齐。"""
    font = "楷体"
    size = 12.0
    bold = False
    for r in p.runs:
        if not r.text.strip():
            continue
        rpr = r._element.find(qn("w:rPr"))
        if rpr is not None:
            rf = rpr.find(qn("w:rFonts"))
            if rf is not None:
                ea = rf.get(qn("w:eastAsia"))
                if ea:
                    font = ea
        if r.font.size:
            size = r.font.size.pt
        bold = bool(r.font.bold)
        break
    pf = p.paragraph_format
    line = pf.line_spacing
    if line is None:
        line_css = "18pt"
    elif isinstance(line, float):
        line_css = "%.2fpt" % (line * size * 1.2)
    else:
        line_css = "%.2fpt" % line.pt
    indent = pf.first_line_indent
    indent_css = "%.2fpt" % indent.pt if indent else "0"
    align = p.alignment
    align_css = {
        WD_ALIGN_PARAGRAPH.CENTER: "center",
        WD_ALIGN_PARAGRAPH.RIGHT: "right",
        WD_ALIGN_PARAGRAPH.JUSTIFY: "justify",
        WD_ALIGN_PARAGRAPH.LEFT: "left",
    }.get(align, "justify")
    return font, size, bold, line_css, indent_css, align_css


def build_html(doc):
    sec = doc.sections[0]
    top = sec.top_margin.pt / 72 * 25.4
    bottom = sec.bottom_margin.pt / 72 * 25.4
    left = sec.left_margin.pt / 72 * 25.4
    right = sec.right_margin.pt / 72 * 25.4
    body = []
    for p in doc.paragraphs:
        text = p.text
        if not text.strip():
            body.append('<p style="height:12pt"></p>')
            continue
        font, size, bold, line_css, indent_css, align_css = para_style(p)
        style = (
            'font-family:"%s","KaiTi",serif;font-size:%.2fpt;line-height:%s;'
            'text-indent:%s;text-align:%s;font-weight:%s;'
            % (font, size, line_css, indent_css, align_css,
               "bold" if bold else "normal")
        )
        body.append('<p style="%s">%s</p>' % (style, esc(text)))
    return """<!doctype html>
<html><head><meta charset="utf-8"><style>
@page { size: A4; margin: 0; }
html, body { margin:0; padding:0; background:#fff; }
.page { width:210mm; min-height:297mm; box-sizing:border-box;
        padding:%.1fmm %.1fmm %.1fmm %.1fmm; background:#fff; }
p { margin:0; padding:0; }
</style></head><body><div class="page">
%s
</div></body></html>""" % (top, right, bottom, left, "\n".join(body))


def esc(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("--outdir", default="")
    args = ap.parse_args()
    src = os.path.abspath(args.docx)
    base = os.path.splitext(os.path.basename(src))[0]
    outdir = args.outdir or os.path.join(os.path.dirname(src), "mobile")
    os.makedirs(outdir, exist_ok=True)

    doc = Document(src)

    # 1) 纯文字版
    txt_path = os.path.join(outdir, base + "_手机版.txt")
    with io.open(txt_path, "w", encoding="utf-8") as f:
        for i, p in enumerate(doc.paragraphs, 1):
            f.write(p.text + "\n")
    print("[OK] %s" % txt_path)

    # 2) HTML
    html_path = os.path.join(outdir, base + "_手机版.html")
    with io.open(html_path, "w", encoding="utf-8") as f:
        f.write(build_html(doc))
    print("[OK] %s" % html_path)

    edge = find_edge()
    if not edge:
        print("[跳过] 未找到 Edge，PNG/PDF 未生成")
        return
    from urllib.parse import quote

    uri = "file:///" + quote(html_path.replace("\\", "/"), safe=":/")
    udd = os.path.join(os.environ.get("TEMP", "."), "edge_mobile_render")
    png_path = os.path.join(outdir, base + "_手机版.png")
    pdf_path = os.path.join(outdir, base + "_手机版.pdf")
    common = [edge, "--headless=new", "--disable-gpu", "--hide-scrollbars",
              "--user-data-dir=" + udd]

    r = subprocess.run(common + ["--window-size=794,1123",
                                 "--force-device-scale-factor=2",
                                 "--screenshot=" + png_path, uri],
                       capture_output=True, text=True, timeout=120)
    print("[%s] %s %s" % ("OK" if os.path.exists(png_path) else "FAIL",
                          png_path, (r.stderr or "")[-200:]))

    r = subprocess.run(common + ["--no-pdf-header-footer",
                                 "--print-to-pdf=" + pdf_path, uri],
                       capture_output=True, text=True, timeout=120)
    print("[%s] %s %s" % ("OK" if os.path.exists(pdf_path) else "FAIL",
                          pdf_path, (r.stderr or "")[-200:]))


if __name__ == "__main__":
    sys.exit(main())
