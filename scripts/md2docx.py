# -*- coding: utf-8 -*-
"""Markdown → 课程论文 Word（哈工大论文规范口径，GB/T 7714 参考文献）

用法：
    python md2docx.py 论文.md                  # 生成同名 docx
    python md2docx.py 论文.md -o 输出.docx
    python md2docx.py 论文.md --check           # 只做规范体检，不出文件
    python md2docx.py 论文.md --final           # 生成后调 Word 更新目录域、重排页码
    python md2docx.py 论文.md --no-cover --no-toc

支持的 Markdown 子集见 references/md-spec.md；不支持的语法按普通文字输出，不会报错。
"""
import argparse
import glob
import os
import re
import sys
from xml.sax.saxutils import escape

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_TEMPLATE = os.path.join(HERE, '..', 'assets', 'paper-template.docx')
TEXT_WIDTH_CM = 15.0

STYLE = {
    'body': '论文正文', 'item': '论文列举', 'caption': '图表题注', 'table': '表内文字',
    'ref': '参考文献条目', 'kw': '摘要关键词', 'math': '论文公式', 'code': '论文代码',
    'toc_title': '目录标题', 'h': ['Heading 1', 'Heading 2', 'Heading 3', 'Heading 4'],
    'cover_title': '封面标题', 'cover_sub': '封面副标题', 'cover_info': '封面信息',
}

CJK = r'\u3000-\u303f\u4e00-\u9fff\uff00-\uffef'


# --------------------------------------------------------------------------- #
# 公式：LaTeX → MathML → OMML（依赖 latex2mathml + Office 自带 MML2OMML.XSL）
# --------------------------------------------------------------------------- #
class MathConverter:
    def __init__(self):
        self._xslt = None
        self._l2m = None
        self.error = None
        try:
            import latex2mathml.converter as conv
            self._l2m = conv
        except Exception as e:
            self.error = 'latex2mathml 未安装：pip install latex2mathml'
            return
        xslt_paths = [r'C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL',
                      r'C:\Program Files (x86)\Microsoft Office\root\Office16\MML2OMML.XSL']
        xslt_paths += glob.glob(r'C:\Program Files\Microsoft Office\**\MML2OMML.XSL', recursive=True)
        path = next((p for p in xslt_paths if os.path.exists(p)), None)
        if not path:
            self.error = '未找到 MML2OMML.XSL（需安装 Microsoft Office）'
            return
        try:
            from lxml import etree
            self._etree = etree
            self._xslt = etree.XSLT(etree.parse(path))
        except Exception as e:
            self.error = '公式转换器初始化失败：%s' % e

    @property
    def ok(self):
        return self._xslt is not None

    def to_omml(self, tex):
        if not self.ok:
            return None
        try:
            mathml = self._l2m.convert(tex)
            root = self._etree.fromstring(mathml)
            omml = self._xslt(root).getroot()
            self._fix_nary(omml)
            return omml
        except Exception:
            return None

    def _fix_nary(self, root):
        """latex2mathml 把 \\sum_{}^{} 的求和体留空，Word 会显示虚线占位框。
        这里把紧随其后的一个兄弟节点移入 m:e。"""
        M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'
        movable = {M + t for t in ('r', 'f', 'sSub', 'sSup', 'sSubSup', 'rad', 'd', 'm',
                                   'func', 'acc', 'bar', 'groupChr', 'eqArr', 'nary',
                                   'box', 'borderBox', 'limLow', 'limUpp', 'phant')}
        for nary in list(root.iter(M + 'nary')):
            e = nary.find(M + 'e')
            if e is not None and len(e) > 0:
                continue
            nxt = nary.getnext()
            if nxt is None or nxt.tag not in movable:
                continue
            if e is None:
                e = self._etree.SubElement(nary, M + 'e')
            e.append(nxt)


# --------------------------------------------------------------------------- #
# 行内解析
# --------------------------------------------------------------------------- #
INLINE_RE = re.compile(
    r'(?P<math>\$[^$\n]+\$)'
    r'|(?P<ref>\[\s*\d+(?:\s*[-–—,，、]\s*\d+)*\s*\])'
    r'|(?P<bold>\*\*[^*]+\*\*)'
    r'|(?P<italic>\*[^*\n]+\*)'
    r'|(?P<code>`[^`\n]+`)'
    r'|(?P<sup>\^[^^\n]+\^)'
    r'|(?P<sub>~[^~\n]+~)'
)


def american_punct_chinese(par_text):
    """中文段落里混入半角标点的粗检。"""
    hits = []
    for m in re.finditer(r'[\u4e00-\u9fff]\s*([,;:?!])', par_text):
        hits.append(m.group(1))
    return hits


def split_inline(text):
    """切成 [(kind, value)]，kind ∈ text/bold/italic/code/math/ref"""
    out, pos = [], 0
    for m in INLINE_RE.finditer(text):
        if m.start() > pos:
            out.append(('text', text[pos:m.start()]))
        kind = m.lastgroup
        val = m.group()
        if kind == 'math':
            out.append(('math', val[1:-1]))
        elif kind == 'ref':
            out.append(('ref', val))
        elif kind == 'sup':
            out.append(('sup', val[1:-1]))
        elif kind == 'sub':
            out.append(('sub', val[1:-1]))
        elif kind == 'bold':
            out.append(('bold', val[2:-2]))
        elif kind == 'italic':
            out.append(('italic', val[1:-1]))
        else:
            out.append(('code', val[1:-1]))
        pos = m.end()
    if pos < len(text):
        out.append(('text', text[pos:]))
    return out


# --------------------------------------------------------------------------- #
# 块解析
# --------------------------------------------------------------------------- #
def parse_front_matter(lines):
    meta = {}
    if not lines or lines[0].strip() != '---':
        return meta, lines
    for i in range(1, len(lines)):
        if lines[i].strip() in ('---', '...'):
            for ln in lines[1:i]:
                if ':' in ln:
                    k, v = ln.split(':', 1)
                    meta[k.strip().lower()] = v.strip().strip('"').strip("'")
            return meta, lines[i + 1:]
    return meta, lines


CAPTION_RE = re.compile(r'^\s*(图|表|Fig\.?|Table)\s*\d+(?:\s*[-‑–—.．]\s*\d+)*\s+\S')
IMG_RE = re.compile(r'^\s*!\[(?P<alt>[^\]]*)\]\((?P<path>[^)\s]+)(?:\s+"[^"]*")?\)\s*(?:\{width=(?P<w>[\d.]+)cm\})?\s*$')
LIST_RE = re.compile(r'^\s*(?:(?P<num>\d+)[.、)]|(?P<bullet>[-*+])|(?P<cn>（\d+）|\(\d+\)))\s+(?P<text>.+)$')
HEAD_RE = re.compile(r'^(#{1,6})\s+(.+?)\s*#*\s*$')


def join_wrapped(a, b):
    """续行拼接：中文之间不加空格，西文之间加空格。"""
    if not a:
        return b
    if re.search(r'[%s]$' % CJK, a) or re.match(r'[%s]' % CJK, b):
        return a + b
    if a.endswith(('-', '/')) or b.startswith(('.', ',', ';', ':', ')', '）')):
        return a + b
    return a + ' ' + b


def parse_blocks(lines):
    blocks = []
    i, n = 0, len(lines)
    while i < n:
        raw = lines[i]
        line = raw.rstrip()
        stripped = line.strip()

        if not stripped:
            i += 1
            continue

        # 代码块
        if stripped.startswith('```'):
            i += 1
            buf = []
            while i < n and not lines[i].strip().startswith('```'):
                buf.append(lines[i].rstrip())
                i += 1
            i += 1
            blocks.append(('code', buf))
            continue

        # 独立公式 $$ ... $$（可跨行，末尾可跟 {1-1}）
        if stripped.startswith('$$'):
            body = stripped[2:]
            buf = []
            if '$$' in body:
                buf.append(body.split('$$')[0])
                tail = body.split('$$', 1)[1]
            else:
                if body.strip():
                    buf.append(body)
                i += 1
                while i < n and '$$' not in lines[i]:
                    buf.append(lines[i].rstrip())
                    i += 1
                tail = lines[i].split('$$', 1)[1] if i < n else ''
            i += 1
            num = None
            m = re.search(r'[\{\(（]\s*([\dA-Za-z]+[-‑–—.．][\dA-Za-z]+)\s*[\}\)）]', tail)
            if m:
                num = m.group(1).replace('．', '.').replace('—', '-').replace('–', '-')
            blocks.append(('math', '\n'.join(buf).strip(), num))
            continue

        # 分隔线 → 分页
        if re.fullmatch(r'-{3,}|\*{3,}|_{3,}', stripped):
            blocks.append(('pagebreak',))
            i += 1
            continue

        # 标题
        m = HEAD_RE.match(stripped)
        if m:
            blocks.append(('h', len(m.group(1)), m.group(2).strip()))
            i += 1
            continue

        # 表格
        if stripped.startswith('|') or (i + 1 < n and re.match(r'^\s*\|?[\s:|-]+\|', lines[i + 1]) and '|' in stripped):
            rows = []
            while i < n and lines[i].strip().startswith('|'):
                cells = [c.strip() for c in lines[i].strip().strip('|').split('|')]
                if not all(re.fullmatch(r':?-{2,}:?', c or '---') for c in cells):
                    rows.append(cells)
                i += 1
            if rows:
                blocks.append(('table', rows))
            continue

        # 图片
        m = IMG_RE.match(stripped)
        if m:
            blocks.append(('image', m.group('path'), m.group('alt') or '', m.group('w')))
            i += 1
            continue

        # 题注
        if CAPTION_RE.match(stripped) and len(stripped) < 80:
            blocks.append(('caption', stripped))
            i += 1
            continue

        # 列表
        m = LIST_RE.match(line)
        if m:
            blocks.append(('list', m.group('text').strip()))
            i += 1
            continue

        # 普通段落（多行拼成一段）
        buf = [stripped]
        i += 1
        while i < n:
            nxt = lines[i].strip()
            if (not nxt or nxt.startswith(('#', '|', '```', '$$')) or IMG_RE.match(nxt)
                    or CAPTION_RE.match(nxt) or LIST_RE.match(lines[i])
                    or re.fullmatch(r'-{3,}|\*{3,}|_{3,}', nxt)):
                break
            buf.append(nxt)
            i += 1
        text = buf[0]
        for b in buf[1:]:
            text = join_wrapped(text, b)
        blocks.append(('para', text))
    return blocks


# --------------------------------------------------------------------------- #
# 写 docx
# --------------------------------------------------------------------------- #
def set_run(run, ascii_font='Times New Roman', ea_font='宋体', size=None,
            bold=None, italic=None, superscript=None):
    run.font.name = ascii_font
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:ascii'), ascii_font)
    rFonts.set(qn('w:hAnsi'), ascii_font)
    rFonts.set(qn('w:eastAsia'), ea_font)
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic
    if superscript:
        run.font.superscript = True


class Writer:
    def __init__(self, template, mathc, meta):
        self.doc = Document(template)
        # 清空模板正文（模板本身不含内容，保险起见）
        body = self.doc.element.body
        for child in list(body.iterchildren()):
            if child.tag == qn('w:sectPr'):
                continue
            body.remove(child)
        self.mathc = mathc
        self.meta = meta
        self.table_no = 0
        self.para_count = 0
        self._suppress_break = False
        self._has_cover = False
        self._first = True

    # -- 分节 / 页码 ------------------------------------------------------- #
    def new_section(self, fmt=None, start=None):
        from docx.enum.section import WD_SECTION
        sec = self.doc.add_section(WD_SECTION.NEW_PAGE)
        sec.header.is_linked_to_previous = False
        sec.footer.is_linked_to_previous = False
        if fmt:
            self._set_pgnum(sec, fmt, start)
        fp = sec.footer.paragraphs[0]
        for r in list(fp.runs):
            r._r.getparent().remove(r._r)
        if fmt:
            self._page_field(fp)
        self._suppress_break = True
        return sec

    def apply_headers(self, text=''):
        """统一设置各节页眉（首页=封面则空白）与封面页脚。"""
        cover = self._has_cover
        for i, sec in enumerate(self.doc.sections):
            sec.header.is_linked_to_previous = False
            hp = sec.header.paragraphs[0]
            for r in list(hp.runs):
                r._r.getparent().remove(r._r)
            hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            hp.paragraph_format.space_after = Pt(0)
            hp.paragraph_format.line_spacing = 1.0
            pPr = hp._p.find(qn('w:pPr'))
            bdr = pPr.find(qn('w:pBdr')) if pPr is not None else None
            if i == 0 and cover:
                if bdr is not None:
                    pPr.remove(bdr)
                fp = sec.footer.paragraphs[0]
                sec.footer.is_linked_to_previous = False
                for r in list(fp.runs):
                    r._r.getparent().remove(r._r)
                continue
            if bdr is None:
                self._bottom_border(hp)
            if text:
                run = hp.add_run(text)
                set_run(run, size=9, ea_font='宋体')

    def _bottom_border(self, par):
        pPr = par._p.get_or_add_pPr()
        pBdr = OxmlElement('w:pBdr')
        b = OxmlElement('w:bottom')
        b.set(qn('w:val'), 'double')
        b.set(qn('w:sz'), '6')
        b.set(qn('w:space'), '1')
        b.set(qn('w:color'), 'auto')
        pBdr.append(b)
        pPr.append(pBdr)

    def _set_pgnum(self, sec, fmt, start=None):
        sectPr = sec._sectPr
        el = OxmlElement('w:pgNumType')
        el.set(qn('w:fmt'), fmt)
        if start is not None:
            el.set(qn('w:start'), str(start))
        anchor = None
        for tag in ('w:cols', 'w:formProt', 'w:vAlign', 'w:noEndnote', 'w:titlePg',
                    'w:textDirection', 'w:bidi', 'w:rtlGutter', 'w:docGrid'):
            anchor = sectPr.find(qn(tag))
            if anchor is not None:
                break
        if anchor is not None:
            anchor.addprevious(el)
        else:
            sectPr.append(el)

    def _page_field(self, p):
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        r = p.add_run()
        fc = OxmlElement('w:fldChar')
        fc.set(qn('w:fldCharType'), 'begin')
        r._r.append(fc)
        r = p.add_run()
        it = OxmlElement('w:instrText')
        it.set(qn('xml:space'), 'preserve')
        it.text = ' PAGE '
        r._r.append(it)
        r = p.add_run()
        fc = OxmlElement('w:fldChar')
        fc.set(qn('w:fldCharType'), 'separate')
        r._r.append(fc)
        r = p.add_run('1')
        r = p.add_run()
        fc = OxmlElement('w:fldChar')
        fc.set(qn('w:fldCharType'), 'end')
        r._r.append(fc)
        for run in p.runs:
            set_run(run, size=9, ea_font='宋体')

    # -- 基础 ------------------------------------------------------------- #
    def par(self, style=None, align=None, before=None, after=None, keep_next=None):
        self._first = False
        p = self.doc.add_paragraph(style=style or STYLE['body'])
        if align is not None:
            p.paragraph_format.alignment = align
        if before is not None:
            p.paragraph_format.space_before = Pt(before)
        if after is not None:
            p.paragraph_format.space_after = Pt(after)
        if keep_next is not None:
            p.paragraph_format.keep_with_next = keep_next
        return p

    def fill(self, p, text, sup_refs=True):
        for kind, val in split_inline(text):
            if kind == 'text':
                set_run(p.add_run(val))
            elif kind == 'bold':
                r = p.add_run(val)
                set_run(r, bold=True, ea_font='黑体', ascii_font='Times New Roman')
            elif kind == 'italic':
                r = p.add_run(val)
                set_run(r, italic=True)
            elif kind == 'code':
                r = p.add_run(val)
                set_run(r, ascii_font='Consolas', size=10.5)
            elif kind == 'math':
                self.add_math(p, val)
            elif kind == 'sup':
                r = p.add_run(val)
                set_run(r)
                r.font.superscript = True
            elif kind == 'sub':
                r = p.add_run(val)
                set_run(r)
                r.font.subscript = True
            elif kind == 'ref':
                if sup_refs:
                    r = p.add_run(val)
                    set_run(r, superscript=True)
                else:
                    p.add_run(val)
        return p

    def add_math(self, p, tex, num=None):
        omml = self.mathc.to_omml(tex)
        if omml is None:
            r = p.add_run(tex)
            set_run(r, italic=True)
            if num:
                p.add_run('    (%s)' % num)
            return
        p._p.append(omml)
        if num:
            p.add_run('\t(%s)' % num)

    def math_block(self, tex, num):
        """独立公式：三列无框表（空 | 居中公式 | 右对齐编号），保证公式真正居中。"""
        omml = self.mathc.to_omml(tex)
        t = self.doc.add_table(rows=1, cols=3)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.autofit = False
        tblPr = t._tbl.tblPr
        layout = OxmlElement('w:tblLayout')
        layout.set(qn('w:type'), 'fixed')
        tblPr.append(layout)
        tblPr.append(self._tbl_borders(none=True))
        widths = (1.0, 12.9, 1.1)
        for ci, w in enumerate(widths):
            t.columns[ci].width = Cm(w)
        row = t.rows[0]
        trPr = row._tr.get_or_add_trPr()
        cs = OxmlElement('w:cantSplit')
        trPr.append(cs)
        for ci, cell in enumerate(row.cells):
            cell.width = Cm(widths[ci])
            self._cell_margins(cell)
            p = cell.paragraphs[0]
            p.style = self.doc.styles[STYLE['math']]
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.tab_stops.clear_all()
            if ci == 1:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                if omml is None:
                    r = p.add_run(tex)
                    set_run(r, italic=True)
                else:
                    p._p.append(omml)
            elif ci == 2:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                if num:
                    set_run(p.add_run('(%s)' % num))
        return t

    def _cell_margins(self, cell, left=0, right=0):
        tcPr = cell._tc.get_or_add_tcPr()
        mar = OxmlElement('w:tcMar')
        for tag, val in (('left', left), ('right', right), ('top', 0), ('bottom', 0)):
            el = OxmlElement('w:%s' % tag)
            el.set(qn('w:w'), str(int(val * 567)))
            el.set(qn('w:type'), 'dxa')
            mar.append(el)
        tcPr.append(mar)

    # -- 各块 ------------------------------------------------------------- #
    def page_break(self):
        p = self.doc.add_paragraph()
        p.paragraph_format.space_after = Pt(0)
        p.add_run().add_break(WD_BREAK.PAGE)

    def heading(self, level, text):
        style = STYLE['h'][min(level, 4) - 1]
        p = self.doc.add_paragraph(style=style)
        p.paragraph_format.alignment = (
            WD_ALIGN_PARAGRAPH.CENTER if level == 1 else WD_ALIGN_PARAGRAPH.LEFT)
        if self._first:
            p.paragraph_format.page_break_before = False
            self._first = False
        elif self._suppress_break:
            p.paragraph_format.page_break_before = False
            self._suppress_break = False
        # 章标题（第X章）中“第X章”与标题间空 2 个半角字符
        m = re.match(r'^(第\s*\d+\s*章)\s+(\S.*)$', text)
        if m:
            set_run(p.add_run(m.group(1)), ea_font='黑体', ascii_font='Times New Roman')
            set_run(p.add_run('  ' + m.group(2)), ea_font='黑体', ascii_font='Times New Roman')
        else:
            m = re.match(r'^(\d+(?:\.\d+)+)\s+(\S.*)$', text)
            if m:
                set_run(p.add_run(m.group(1)), ea_font='黑体', ascii_font='Times New Roman')
                set_run(p.add_run('  ' + m.group(2)), ea_font='黑体', ascii_font='Times New Roman')
            else:
                set_run(p.add_run(text), ea_font='黑体', ascii_font='Times New Roman')
        return p

    def para(self, text):
        if re.match(r'^(关键词|关键字|Keywords?)\s*[:：]', text, re.I):
            p = self.par(STYLE['kw'])
            m = re.match(r'^([^:：]+)([:：])(.*)$', text)
            set_run(p.add_run(m.group(1) + m.group(2)), ea_font='黑体', bold=True)
            set_run(p.add_run(m.group(3).strip()))
            return p
        p = self.par()
        self.fill(p, text)
        return p

    def list_item(self, idx, text):
        p = self.par(STYLE['item'])
        p.paragraph_format.first_line_indent = Pt(24)
        set_run(p.add_run('（%d）' % idx))
        self.fill(p, text)
        return p

    def caption(self, text):
        p = self.par(STYLE['caption'])
        is_table = text.strip().startswith('表') or text.lower().startswith('table')
        if is_table:
            p.paragraph_format.keep_with_next = True
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(2)
        else:
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(6)
        self.fill(p, text, sup_refs=False)
        return p

    def image(self, path, alt, width_cm):
        if not os.path.isabs(path):
            path = os.path.join(self.cwd, path)
        if not os.path.exists(path):
            p = self.par()
            set_run(p.add_run('[缺图：%s]' % path))
            print('  ! 图片不存在：%s' % path, file=sys.stderr)
            return
        p = self.par(align=WD_ALIGN_PARAGRAPH.CENTER, before=6, after=3, keep_next=True)
        p.paragraph_format.first_line_indent = Pt(0)
        w = float(width_cm) if width_cm else TEXT_WIDTH_CM * 0.72
        p.add_run().add_picture(path, width=Cm(min(w, TEXT_WIDTH_CM - 1)))
        if alt and CAPTION_RE.match(alt):
            self.caption(alt)

    def table(self, rows):
        if not rows:
            return
        ncol = max(len(r) for r in rows)
        rows = [r + [''] * (ncol - len(r)) for r in rows]
        t = self.doc.add_table(rows=len(rows), cols=ncol)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.autofit = True
        t._tbl.tblPr.append(self._tbl_borders())
        for ri, row in enumerate(rows):
            tr = t.rows[ri]
            if ri == 0:
                trPr = tr._tr.get_or_add_trPr()
                th = OxmlElement('w:tblHeader')
                th.set(qn('w:val'), 'true')
                trPr.append(th)
            for ci, val in enumerate(row):
                cell = tr.cells[ci]
                cell.paragraphs[0].style = self.doc.styles[STYLE['table']]
                p = cell.paragraphs[0]
                p.paragraph_format.space_before = Pt(2)
                p.paragraph_format.space_after = Pt(2)
                long_text = len(val) > 14
                if long_text and ri > 0:
                    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                else:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for kind, v in split_inline(val):
                    if kind == 'math':
                        self.add_math(p, v)
                    elif kind == 'ref':
                        p.add_run(v)
                    else:
                        r = p.add_run(v)
                        set_run(r, size=10.5, bold=(kind == 'bold'))
                        if kind == 'bold':
                            r.font.bold = True
                        elif kind == 'sup':
                            r.font.superscript = True
                        elif kind == 'sub':
                            r.font.subscript = True
                if ri == 0:
                    self._cell_bottom_border(cell)
        # 表后留白
        gap = self.doc.add_paragraph()
        gap.paragraph_format.space_before = Pt(0)
        gap.paragraph_format.space_after = Pt(0)
        gap.paragraph_format.line_spacing = 0.6

    def _tbl_borders(self, none=False):
        borders = OxmlElement('w:tblBorders')
        spec = (('top', 'none', 0), ('bottom', 'none', 0), ('left', 'none', 0),
                ('right', 'none', 0), ('insideH', 'none', 0), ('insideV', 'none', 0))
        if not none:
            spec = (('top', 'single', 12), ('bottom', 'single', 12), ('left', 'none', 0),
                    ('right', 'none', 0), ('insideH', 'none', 0), ('insideV', 'none', 0))
        for edge, val, sz in spec:
            el = OxmlElement('w:%s' % edge)
            el.set(qn('w:val'), val)
            el.set(qn('w:sz'), str(sz))
            el.set(qn('w:space'), '0')
            el.set(qn('w:color'), 'auto')
            borders.append(el)
        return borders

    def _cell_bottom_border(self, cell):
        tcPr = cell._tc.get_or_add_tcPr()
        b = OxmlElement('w:tcBorders')
        el = OxmlElement('w:bottom')
        el.set(qn('w:val'), 'single')
        el.set(qn('w:sz'), '6')
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), 'auto')
        b.append(el)
        tcPr.append(b)

    def code_block(self, lines):
        for ln in lines:
            p = self.par(STYLE['code'])
            p.paragraph_format.first_line_indent = Pt(0)
            p.add_run(ln.replace('\t', '    '))

    # -- 封面 / 目录 ------------------------------------------------------- #
    def cover(self):
        m = self.meta
        for _ in range(3):
            self.par(after=0).add_run('')
        p = self.par(STYLE['cover_title'])
        p.paragraph_format.space_before = Pt(24)
        set_run(p.add_run(m.get('title', '')), ea_font='黑体', size=22, bold=False)
        if m.get('subtitle'):
            p = self.par(STYLE['cover_sub'])
            set_run(p.add_run(m['subtitle']), ea_font='黑体', size=16)
        for _ in range(4):
            self.par(after=0).add_run('')
        rows = [('课程名称', m.get('course', '')), ('专    业', m.get('major', '')),
                ('姓    名', m.get('author', '')), ('学    号', m.get('student_id', '')),
                ('指导教师', m.get('advisor', ''))]
        for label, val in rows:
            if not val:
                continue
            p = self.par(STYLE['cover_info'])
            p.paragraph_format.tab_stops.add_tab_stop(Cm(4.0))
            set_run(p.add_run('%s：' % label), ea_font='宋体', size=14)
            set_run(p.add_run(val), ea_font='宋体', size=14)
        for _ in range(4):
            self.par(after=0).add_run('')
        p = self.par(STYLE['cover_info'])
        set_run(p.add_run(m.get('date', '')), ea_font='宋体', size=14)

    def toc(self):
        p = self.par(STYLE['toc_title'])
        set_run(p.add_run('目    录'), ea_font='黑体', size=18)
        p = self.doc.add_paragraph()
        p.paragraph_format.first_line_indent = Pt(0)
        r = p.add_run()
        fld = OxmlElement('w:fldChar')
        fld.set(qn('w:fldCharType'), 'begin')
        fld.set(qn('w:dirty'), 'true')
        r._r.append(fld)
        r = p.add_run()
        it = OxmlElement('w:instrText')
        it.set(qn('xml:space'), 'preserve')
        it.text = r' TOC \o "1-3" \h \z \u '
        r._r.append(it)
        r = p.add_run()
        fld = OxmlElement('w:fldChar')
        fld.set(qn('w:fldCharType'), 'separate')
        r._r.append(fld)
        r = p.add_run('（在 Word 中按 F9 或右键“更新域”生成目录）')
        set_run(r, ea_font='宋体', size=10.5)
        r = p.add_run()
        fld = OxmlElement('w:fldChar')
        fld.set(qn('w:fldCharType'), 'end')
        r._r.append(fld)

    def header_text(self, text):
        sec = self.doc.sections[0]
        p = sec.header.paragraphs[0]
        for r in list(p.runs):
            r._r.getparent().remove(r._r)
        set_run(p.add_run(text), size=9, ea_font='宋体')


# --------------------------------------------------------------------------- #
# 体检
# --------------------------------------------------------------------------- #
def lint(blocks, meta):
    issues = []

    def add(level, msg):
        issues.append((level, msg))

    h1 = h2 = None
    last_level = 0
    fig_no, tab_no = {}, {}
    fig_in_text, tab_in_text = set(), set()
    refs_listed, refs_cited = [], []
    abstract_len = 0
    kw_count = None
    in_abstract = False
    in_refs = False

    for idx, b in enumerate(blocks):
        kind = b[0]
        next_kind = blocks[idx + 1][0] if idx + 1 < len(blocks) else None
        if kind == 'h':
            level, text = b[1], b[2]
            if level > last_level + 1:
                add('WARN', '标题层级跳跃：%s（上一级是 H%d）' % (text, last_level))
            last_level = level
            if level == 1:
                h1, h2 = text, None
                in_abstract = '摘' in text and '要' in text
                in_refs = text.strip().lower() in ('参考文献', 'references', '参考书目')
            elif level == 2:
                h2 = text
            if re.search(r'[。；，]$', text):
                add('WARN', '标题末尾不应有标点：%s' % text)
            if len(text) > 20:
                add('WARN', '标题偏长（%d 字），建议 15 字以内：%s' % (len(text), text))
        elif kind == 'para':
            text = b[1]
            if in_abstract:
                abstract_len += len(re.sub(r'[\s]', '', text))
            if re.match(r'^(关键词|关键字)', text):
                kw_count = len([x for x in re.split(r'[；;]', text.split('：' if '：' in text else ':')[-1]) if x.strip()])
            for m in re.finditer(r'\[(\d+(?:\s*[-–—,，、]\s*\d+)*)\]', text):
                refs_cited.append(m.group(1))
            for m in re.finditer(r'(图|表)\s*(\d+)\s*[-‑–—.．]\s*(\d+)', text):
                (fig_in_text if m.group(1) == '图' else tab_in_text).add(
                    '%s-%s' % (m.group(2), m.group(3)))
            if american_punct_chinese(text) and not in_refs:
                add('WARN', '中文里混用半角标点「%s」：%s…' % (
                    ''.join(sorted(set(american_punct_chinese(text)))), text[:24]))
            is_lead_in = re.search(r'[为：如下]\s*$', text) or next_kind in ('math', 'table', 'image')
            if (not in_refs and not is_lead_in and len(text) > 40
                    and not re.search(r'[。？！：；”』）\.\)]$', text)):
                add('INFO', '段落结尾可能缺句号：%s…' % text[:24])
        elif kind == 'caption':
            text = b[1]
            if re.search(r'[。，；]$', text):
                add('WARN', '题注末尾不加标点：%s' % text)
            m = re.match(r'^(图|表)\s*(\d+)\s*[-‑–—.．]\s*(\d+)', text)
            if m:
                chap, no = int(m.group(2)), int(m.group(3))
                d = fig_no if m.group(1) == '图' else tab_no
                prev = d.get(chap, 0)
                if no != prev + 1:
                    add('WARN', '%s编号不连续：%s（上一序号 %d-%d）' % (
                        m.group(1), text[:10], chap, prev))
                d[chap] = no
            if len(re.sub(r'^[图表][\d\-–—.．]+\s*', '', text)) > 24:
                add('INFO', '题注名偏长，建议简短：%s' % text[:20])
        elif kind == 'table':
            tab_no.setdefault('_n', tab_no.get('_n', 0) + 1)
        elif kind == 'list':
            pass

    if abstract_len and not (150 <= abstract_len <= 600):
        add('INFO', '摘要约 %d 字，课程论文建议 200~400 字' % abstract_len)
    if kw_count is not None and not (3 <= kw_count <= 6):
        add('WARN', '关键词 %d 个，规范要求 3~6 个' % kw_count)
    if kw_count is None:
        add('INFO', '未发现「关键词：」段落')

    for no in sorted(set(fig_no) | set(tab_no) - {'_n'}):
        pass
    for chap, no in fig_no.items():
        for k in range(1, no + 1):
            key = '%d-%d' % (chap, k)
            if key not in fig_in_text:
                add('WARN', '图%s 未在正文中被提及（应写“见图%s”）' % (key, key))
    for chap, no in tab_no.items():
        if chap == '_n':
            continue
        for k in range(1, no + 1):
            key = '%d-%d' % (chap, k)
            if key not in tab_in_text:
                add('WARN', '表%s 未在正文中被提及（应写“见表%s”）' % (key, key))

    cited = []
    for grp in refs_cited:
        grp = grp.replace('，', ',').replace('、', ',').replace('–', '-').replace('—', '-')
        for part in grp.split(','):
            part = part.strip()
            if not part:
                continue
            if '-' in part:
                a, _, b_ = part.partition('-')
                try:
                    cited += list(range(int(a), int(b_) + 1))
                except ValueError:
                    pass
            else:
                try:
                    cited.append(int(part))
                except ValueError:
                    pass
    if cited:
        gap = [i for i in range(1, max(cited) + 1) if i not in cited]
        if gap:
            add('WARN', '参考文献编号跳号：正文未引用 [%s]' % ','.join(map(str, gap)))
    return issues


# --------------------------------------------------------------------------- #
def convert(md_path, out_path, template, toc=True, cover=True, doc_final=False):
    with open(md_path, encoding='utf-8-sig') as f:
        lines = f.read().replace('\r\n', '\n').split('\n')
    meta, body_lines = parse_front_matter(lines)
    blocks = parse_blocks(body_lines)

    cover = cover and str(meta.get('cover', 'true')).lower() not in ('false', '0', 'no')
    toc = toc and str(meta.get('toc', 'true')).lower() not in ('false', '0', 'no')

    mathc = MathConverter()
    if not mathc.ok:
        print('  ! 公式降级为纯文本：%s' % mathc.error, file=sys.stderr)

    w = Writer(template, mathc, meta)
    w.cwd = os.path.dirname(os.path.abspath(md_path))
    w._has_cover = cover

    # 摘要（若存在）排在目录之前，正文另起一节、页码重新从 1 开始
    front, rest = [], blocks
    first_h1 = next((i for i, b in enumerate(blocks) if b[0] == 'h' and b[1] == 1), None)
    if first_h1 is not None and '摘' in blocks[first_h1][2]:
        nxt = next((i for i in range(first_h1 + 1, len(blocks))
                    if blocks[i][0] == 'h' and blocks[i][1] == 1), len(blocks))
        front = blocks[first_h1:nxt]
        rest = blocks[:first_h1] + blocks[nxt:]

    def write_blocks(bs):
        list_idx = 0
        in_refs = False
        for b in bs:
            kind = b[0]
            if kind != 'list':
                list_idx = 0
            if kind == 'h':
                if b[1] == 1:
                    in_refs = b[2].strip().lower() in ('参考文献', 'references', '参考书目')
                w.heading(b[1], b[2])
            elif kind == 'para':
                if in_refs and re.match(r'^\s*[\[［]\s*\d+\s*[\]］]', b[1]):
                    p = w.par(STYLE['ref'])
                    w.fill(p, b[1], sup_refs=False)
                else:
                    w.para(b[1])
            elif kind == 'list':
                list_idx += 1
                w.list_item(list_idx, b[1])
            elif kind == 'caption':
                w.caption(b[1])
            elif kind == 'table':
                w.table(b[1])
            elif kind == 'image':
                w.image(b[1], b[2], b[3])
            elif kind == 'math':
                w.math_block(b[1], b[2])
            elif kind == 'code':
                w.code_block(b[1])
            elif kind == 'pagebreak':
                w.page_break()

    if cover:
        w.cover()
        if front or toc:
            w.new_section('upperRoman', 1)
    elif front or toc:
        w._set_pgnum(w.doc.sections[0], 'upperRoman', 1)

    if front:
        write_blocks(front)
    if toc:
        if front:
            w.page_break()
        w.toc()
    if cover or front or toc:
        w.new_section('decimal', 1)
    write_blocks(rest)

    w.apply_headers(meta.get('header', ''))
    w.doc.save(out_path)

    if doc_final:
        try:
            from postprocess import update_fields
            update_fields(out_path)
        except Exception as e:
            print('  ! 目录/页码自动更新失败（可在 Word 里 Ctrl+A 后 F9）：%s' % e, file=sys.stderr)
    return out_path, blocks


def main():
    ap = argparse.ArgumentParser(description='Markdown → 课程论文 Word')
    ap.add_argument('md')
    ap.add_argument('-o', '--out')
    ap.add_argument('--template', default=DEFAULT_TEMPLATE)
    ap.add_argument('--check', action='store_true', help='只体检，不生成 docx')
    ap.add_argument('--check-only-report', action='store_true', help=argparse.SUPPRESS)
    ap.add_argument('--no-toc', action='store_true')
    ap.add_argument('--no-cover', action='store_true')
    ap.add_argument('--final', action='store_true', help='调 Word 更新目录域与页码')
    a = ap.parse_args()

    out = a.out or os.path.splitext(a.md)[0] + '.docx'
    if a.check:
        with open(a.md, encoding='utf-8-sig') as f:
            meta, body = parse_front_matter(f.read().replace('\r\n', '\n').split('\n'))
        issues = lint(parse_blocks(body), meta)
        if not issues:
            print('未发现规范问题。')
        for lvl, msg in issues:
            print('[%s] %s' % (lvl, msg))
        print('\n共 %d 条。' % len(issues))
        return 0

    path, blocks = convert(a.md, out, a.template,
                           toc=not a.no_toc, cover=not a.no_cover, doc_final=a.final)
    print('已生成：%s' % path)
    issues = lint(blocks, {})
    for lvl, msg in issues:
        print('  [%s] %s' % (lvl, msg))
    return 0


if __name__ == '__main__':
    sys.exit(main())
