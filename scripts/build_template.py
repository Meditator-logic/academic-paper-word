# -*- coding: utf-8 -*-
"""生成《学术课程论文》Word 样式模板（哈尔滨工业大学论文规范口径）。

用法：
    python build_template.py [输出路径]

默认输出 ../assets/paper-template.docx。
模板只提供"样式 + 页面设置 + 页眉页脚"，不含正文内容，
供 md2docx.py 打开后往里灌内容，因此版式改动只需改本文件并重新生成。
"""
import os
import sys

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

# ---- 规范常量（来源：研究生学位论文写作指南 2021 版 · 理工类 3.1/3.2/3.8）----
SONG = '宋体'
HEI = '黑体'
TNR = 'Times New Roman'
KAI = '楷体'

PAGE_W, PAGE_H = 21.0, 29.7          # A4
MARGIN = dict(top=3.8, bottom=3.0, left=3.0, right=3.0, header=3.0, footer=2.3)
TEXT_WIDTH_CM = PAGE_W - MARGIN['left'] - MARGIN['right']   # 15.0 cm 版心宽

SIZE = dict(h1=18, h2=15, h3=14, h4=12, body=12, caption=10.5, table=10.5, header=9)
LINE = 1.25                          # 正文 1.25 倍行距（约 20 磅，每页 33 行左右）


def set_font(style_or_run, ascii_font, ea_font, size=None, bold=None, color=RGBColor(0, 0, 0)):
    f = style_or_run.font
    f.name = ascii_font
    if size is not None:
        f.size = Pt(size)
    if bold is not None:
        f.bold = bold
    if color is not None:
        try:
            f.color.rgb = color
        except Exception:
            pass
    rPr = style_or_run.element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.append(rFonts)
    rFonts.set(qn('w:ascii'), ascii_font)
    rFonts.set(qn('w:hAnsi'), ascii_font)
    rFonts.set(qn('w:eastAsia'), ea_font)
    rFonts.set(qn('w:cs'), ascii_font)


def add_pstyle(doc, name, base='Normal'):
    st = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    st.base_style = doc.styles[base]
    st.quick_style = True
    return st


def fmt_par(st, align=None, before=0, after=0, line=LINE, first_indent=None,
            left=None, hanging=None, keep_next=None, keep_lines=None, page_break_before=None):
    pf = st.paragraph_format
    if align is not None:
        pf.alignment = align
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if line is None:
        pf.line_spacing = None
    else:
        pf.line_spacing = line
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    if first_indent is not None:
        pf.first_line_indent = Pt(first_indent)
    if left is not None:
        pf.left_indent = Pt(left)
    if hanging is not None:
        pf.first_line_indent = Pt(-hanging)
    if keep_next is not None:
        pf.keep_with_next = keep_next
    if keep_lines is not None:
        pf.keep_together = keep_lines
    if page_break_before is not None:
        pf.page_break_before = page_break_before


def _field_run(par, instr, placeholder='1'):
    r1 = par.add_run()
    fc = OxmlElement('w:fldChar')
    fc.set(qn('w:fldCharType'), 'begin')
    r1._r.append(fc)
    r2 = par.add_run()
    it = OxmlElement('w:instrText')
    it.set(qn('xml:space'), 'preserve')
    it.text = ' %s ' % instr
    r2._r.append(it)
    r3 = par.add_run()
    fc = OxmlElement('w:fldChar')
    fc.set(qn('w:fldCharType'), 'separate')
    r3._r.append(fc)
    r4 = par.add_run(placeholder)
    r5 = par.add_run()
    fc = OxmlElement('w:fldChar')
    fc.set(qn('w:fldCharType'), 'end')
    r5._r.append(fc)
    return [r1, r2, r3, r4, r5]


def _bottom_border(par, val='double', sz=6, space=1):
    pPr = par._p.get_or_add_pPr()
    pBdr = pPr.find(qn('w:pBdr'))
    if pBdr is None:
        pBdr = OxmlElement('w:pBdr')
        pPr.append(pBdr)
    b = OxmlElement('w:bottom')
    b.set(qn('w:val'), val)
    b.set(qn('w:sz'), str(sz))
    b.set(qn('w:space'), str(space))
    b.set(qn('w:color'), 'auto')
    pBdr.append(b)


def build(path):
    doc = Document()

    # ---------- 页面 ----------
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(PAGE_W), Cm(PAGE_H)
    s.top_margin, s.bottom_margin = Cm(MARGIN['top']), Cm(MARGIN['bottom'])
    s.left_margin, s.right_margin = Cm(MARGIN['left']), Cm(MARGIN['right'])
    s.header_distance, s.footer_distance = Cm(MARGIN['header']), Cm(MARGIN['footer'])
    s.different_first_page_header_footer = False

    # ---------- 基础样式 ----------
    normal = doc.styles['Normal']
    set_font(normal, TNR, SONG, SIZE['body'])
    fmt_par(normal, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=0, line=LINE)
    # 中文两端对齐 + 允许标点溢出
    pPr = normal.element.get_or_add_pPr()
    for tag in ('w:kinsoku', 'w:overflowPunct', 'w:autoSpaceDE', 'w:autoSpaceDN'):
        el = OxmlElement(tag)
        el.set(qn('w:val'), '1')
        pPr.append(el)

    h1 = doc.styles['Heading 1']
    set_font(h1, TNR, HEI, SIZE['h1'])
    fmt_par(h1, align=WD_ALIGN_PARAGRAPH.CENTER, before=SIZE['h1'] * 1.0,
            after=SIZE['h1'] * 0.8, line=LINE, keep_next=True, page_break_before=True)
    h1.element.get_or_add_pPr().append(_outline(0))

    h2 = doc.styles['Heading 2']
    set_font(h2, TNR, HEI, SIZE['h2'])
    fmt_par(h2, align=WD_ALIGN_PARAGRAPH.LEFT, before=SIZE['h2'] * 0.5,
            after=SIZE['h2'] * 0.5, line=LINE, keep_next=True)
    h2.element.get_or_add_pPr().append(_outline(1))

    h3 = doc.styles['Heading 3']
    set_font(h3, TNR, HEI, SIZE['h3'])
    fmt_par(h3, align=WD_ALIGN_PARAGRAPH.LEFT, before=SIZE['h3'] * 0.5,
            after=SIZE['h3'] * 0.5, line=LINE, keep_next=True)
    h3.element.get_or_add_pPr().append(_outline(2))

    h4 = doc.styles['Heading 4']
    set_font(h4, TNR, HEI, SIZE['h4'])
    fmt_par(h4, align=WD_ALIGN_PARAGRAPH.LEFT, before=0, after=0, line=LINE, keep_next=True)
    h4.element.get_or_add_pPr().append(_outline(3))

    # ---------- 自定义样式 ----------
    body = add_pstyle(doc, '论文正文')
    set_font(body, TNR, SONG, SIZE['body'])
    fmt_par(body, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=0, line=LINE,
            first_indent=SIZE['body'] * 2)      # 首行缩进 2 字符

    item = add_pstyle(doc, '论文列举')
    set_font(item, TNR, SONG, SIZE['body'])
    fmt_par(item, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=0, line=LINE,
            first_indent=SIZE['body'] * 2)

    cap = add_pstyle(doc, '图表题注')
    set_font(cap, TNR, SONG, SIZE['caption'])
    fmt_par(cap, align=WD_ALIGN_PARAGRAPH.CENTER, before=3.8, after=2.0, line=1.0)

    tcell = add_pstyle(doc, '表内文字')
    set_font(tcell, TNR, SONG, SIZE['table'])
    fmt_par(tcell, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=0, line=1.0)

    ref = add_pstyle(doc, '参考文献条目')
    set_font(ref, TNR, SONG, SIZE['body'])
    fmt_par(ref, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=0, line=LINE,
            left=24, hanging=24)                # 悬挂缩进 2 字符

    kw = add_pstyle(doc, '摘要关键词')
    set_font(kw, TNR, SONG, SIZE['body'])
    fmt_par(kw, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=12, after=0, line=LINE,
            left=0, hanging=0)

    math_st = add_pstyle(doc, '论文公式')
    set_font(math_st, TNR, SONG, SIZE['body'])
    fmt_par(math_st, align=WD_ALIGN_PARAGRAPH.LEFT, before=6, after=6, line=LINE)
    for pos, align in ((Cm(TEXT_WIDTH_CM / 2), WD_TAB_ALIGNMENT.CENTER),
                       (Cm(TEXT_WIDTH_CM), WD_TAB_ALIGNMENT.RIGHT)):
        math_st.paragraph_format.tab_stops.add_tab_stop(pos, align)

    code = add_pstyle(doc, '论文代码')
    set_font(code, 'Consolas', SONG, 9)
    fmt_par(code, align=WD_ALIGN_PARAGRAPH.LEFT, before=0, after=0, line=1.0, left=0)

    toc_title = add_pstyle(doc, '目录标题')
    set_font(toc_title, TNR, HEI, SIZE['h1'])
    fmt_par(toc_title, align=WD_ALIGN_PARAGRAPH.CENTER, before=12, after=SIZE['h1'] * 0.8,
            line=LINE, keep_next=True)

    for name, size in (('toc 1', SIZE['body']), ('toc 2', SIZE['body']), ('toc 3', SIZE['body'])):
        try:
            st = doc.styles[name]
        except KeyError:
            st = add_pstyle(doc, name)
        set_font(st, TNR, SONG, size)
        fmt_par(st, align=WD_ALIGN_PARAGRAPH.LEFT, before=0, after=0, line=LINE)

    # 封面
    cov_title = add_pstyle(doc, '封面标题')
    set_font(cov_title, TNR, HEI, 22)
    fmt_par(cov_title, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=12, line=1.5)

    cov_sub = add_pstyle(doc, '封面副标题')
    set_font(cov_sub, TNR, HEI, 16)
    fmt_par(cov_sub, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=12, line=1.5)

    cov_info = add_pstyle(doc, '封面信息')
    set_font(cov_info, TNR, SONG, 14)
    fmt_par(cov_info, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=6, line=1.5)

    # ---------- 页眉页脚 ----------
    header = s.header
    hp = header.paragraphs[0]
    hp.style = doc.styles['Normal']
    hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    hp.paragraph_format.space_after = Pt(0)
    hp.paragraph_format.line_spacing = 1.0
    run = hp.add_run('')
    run.font.size = Pt(SIZE['header'])
    run.font.name = TNR
    run._element.get_or_add_rPr()
    _bottom_border(hp, 'double', 4, 1)

    footer = s.footer
    fp = footer.paragraphs[0]
    fp.style = doc.styles['Normal']
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.paragraph_format.space_before = Pt(0)
    fp.paragraph_format.line_spacing = 1.0
    for r in _field_run(fp, 'PAGE'):
        r.font.size = Pt(SIZE['header'])
        r.font.name = TNR

    doc.save(path)
    return path


def _outline(level):
    el = OxmlElement('w:outlineLvl')
    el.set(qn('w:val'), str(level))
    return el


if __name__ == '__main__':
    here = os.path.dirname(os.path.abspath(__file__))
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(here, '..', 'assets', 'paper-template.docx')
    out = os.path.abspath(out)
    os.makedirs(os.path.dirname(out), exist_ok=True)
    print(build(out))
