# -*- coding: utf-8 -*-
"""从用户改过的 docx 中**原样提取文本**，再按公文格式重新生成。
只处理呈现层（字体/字号/行距/分隔线/超链接字段还原），不改动任何文字。
"""
import sys, re, zipfile, html as _h
from lxml import etree
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

SRC = sys.argv[1]
OUT = sys.argv[2]
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

# ---------------- 1. 从源文件提取块序列 ----------------
root = etree.fromstring(zipfile.ZipFile(SRC).read('word/document.xml'))
body = root.find(W + 'body')
paras = [e for e in body if etree.QName(e).localname == 'p']

BLOCKS = []


def font_of(p):
    """取段落首个有文字 run 的 eastAsia 字体与字号(半磅)"""
    for r in p.iter(W + 'r'):
        t = r.find(W + 't')
        if t is None or not (t.text or '').strip():
            continue
        rPr = r.find(W + 'rPr')
        if rPr is None:
            return (None, None, False)
        rf = rPr.find(W + 'rFonts')
        sz = rPr.find(W + 'sz')
        return (rf.get(W + 'eastAsia') if rf is not None else None,
                sz.get(W + 'val') if sz is not None else None,
                rPr.find(W + 'b') is not None)
    return (None, None, False)


def border_color(p):
    pPr = p.find(W + 'pPr')
    if pPr is None:
        return None
    pBdr = pPr.find(W + 'pBdr')
    if pBdr is None:
        return None
    b = pBdr.find(W + 'bottom')
    return b.get(W + 'color') if b is not None else None


def link_parts(p):
    """从 HYPERLINK 字段码或真超链接中取 (描述文字, URL)"""
    desc, url = '', ''
    for r in p.iter(W + 'r'):
        t = r.find(W + 't')
        it = r.find(W + 'instrText')
        if it is not None and it.text and 'HYPERLINK' in it.text:
            m = re.search(r'HYPERLINK\s+"([^"]+)"', it.text)
            if m:
                url = m.group(1)
        if t is not None and t.text:
            txt = t.text
            if txt.startswith('http'):
                url = url or txt.strip()
            else:
                desc += txt
    return desc.rstrip('\u3000 ').rstrip(), url


for p in paras:
    txt = ''.join(p.itertext())
    plain = re.sub(r'\s+', '', txt)
    bc = border_color(p)                           # 分隔线先判，其段落本身无文字
    if bc == 'C8102E':
        BLOCKS.append(('rule_red',))
        continue
    if bc == '000000':
        BLOCKS.append(('rule_black',))
        continue
    if not plain:
        continue                                   # 丢弃空段（版式留白，非内容）
    f, sz, bold = font_of(p)
    if 'http' in txt or 'HYPERLINK' in etree.tostring(p, encoding='unicode'):
        d, u = link_parts(p)
        if u:
            BLOCKS.append(('link', d, u))
            continue
    if f == '方正小标宋简体':
        BLOCKS.append(('title', txt.strip()))
    elif f == '楷体':
        BLOCKS.append(('subtitle', txt.strip()))
    elif f == '黑体':
        BLOCKS.append(('h2' if plain.startswith('（') else 'h1', txt.strip()))
    elif f == '仿宋_GB2312' and sz == '18':
        BLOCKS.append(('note', txt.strip()))
    else:
        # 正文：首个 run 加粗且以全角空格结尾 → 拆出条文编号作加粗引导词
        lead, rest = '', txt
        for r in p.iter(W + 'r'):
            t = r.find(W + 't')
            rPr = r.find(W + 'rPr')
            if t is not None and t.text and rPr is not None and rPr.find(W + 'b') is not None:
                if t.text.endswith('\u3000'):
                    lead = t.text[:-1]
                    rest = txt[len(t.text):]
            break
        BLOCKS.append(('body', lead, rest.strip() if lead else txt.strip()))

print('提取块数:', len(BLOCKS))
from collections import Counter
print('块类型:', dict(Counter(b[0] for b in BLOCKS)))
for i, b in enumerate(BLOCKS):
    tag = b[0]
    s = b[1] if len(b) > 1 else ''
    print(f'  [{i:2d}] {tag:11s} {str(s)[:46]}')

# ---------------- 2. 按公文格式重新生成 ----------------
RPR_ORDER = ['w:rStyle', 'w:rFonts', 'w:b', 'w:bCs', 'w:i', 'w:iCs', 'w:caps',
             'w:smallCaps', 'w:strike', 'w:dstrike', 'w:outline', 'w:shadow',
             'w:emboss', 'w:imprint', 'w:noProof', 'w:snapToGrid', 'w:vanish',
             'w:webHidden', 'w:color', 'w:spacing', 'w:w', 'w:kern', 'w:position',
             'w:sz', 'w:szCs', 'w:highlight', 'w:u', 'w:effect', 'w:bdr', 'w:shd',
             'w:fitText', 'w:vertAlign', 'w:rtl', 'w:cs', 'w:em', 'w:lang',
             'w:eastAsianLayout', 'w:specVanish', 'w:oMath']
PPR_ORDER = ['w:pStyle', 'w:keepNext', 'w:keepLines', 'w:pageBreakBefore', 'w:framePr',
             'w:widowControl', 'w:numPr', 'w:suppressLineNumbers', 'w:pBdr', 'w:shd',
             'w:tabs', 'w:suppressAutoHyphens', 'w:kinsoku', 'w:wordWrap',
             'w:overflowPunct', 'w:topLinePunct', 'w:autoSpaceDE', 'w:autoSpaceDN',
             'w:bidi', 'w:adjustRightInd', 'w:snapToGrid', 'w:spacing', 'w:ind',
             'w:contextualSpacing', 'w:mirrorIndents', 'w:suppressOverlap', 'w:jc',
             'w:textDirection', 'w:textAlignment', 'w:textboxTightWrap', 'w:outlineLvl',
             'w:divId', 'w:cnfStyle', 'w:rPr', 'w:sectPr', 'w:pPrChange']


def ordered_insert(parent, tag, elem, order):
    idx = order.index(tag)
    for succ in order[idx + 1:]:
        found = parent.find(qn(succ))
        if found is not None:
            found.addprevious(elem)
            return elem
    parent.append(elem)
    return elem


def make_rPr(east, size_pt, bold=False, color='000000', ascii_font=None, spacing_pt=None):
    asc = ascii_font or east
    rPr = OxmlElement('w:rPr')
    rf = OxmlElement('w:rFonts')
    for a in ('w:ascii', 'w:hAnsi', 'w:eastAsia', 'w:cs'):
        rf.set(qn(a), east if a == 'w:eastAsia' else asc)
    ordered_insert(rPr, 'w:rFonts', rf, RPR_ORDER)
    if bold:
        b = OxmlElement('w:b'); b.set(qn('w:val'), '1'); ordered_insert(rPr, 'w:b', b, RPR_ORDER)
        bcs = OxmlElement('w:bCs'); bcs.set(qn('w:val'), '1'); ordered_insert(rPr, 'w:bCs', bcs, RPR_ORDER)
    c = OxmlElement('w:color'); c.set(qn('w:val'), color); ordered_insert(rPr, 'w:color', c, RPR_ORDER)
    if spacing_pt is not None:
        sp = OxmlElement('w:spacing'); sp.set(qn('w:val'), str(int(round(spacing_pt * 20))))
        ordered_insert(rPr, 'w:spacing', sp, RPR_ORDER)
    for tag in ('w:sz', 'w:szCs'):
        e = OxmlElement(tag); e.set(qn('w:val'), str(int(round(size_pt * 2))))
        ordered_insert(rPr, tag, e, RPR_ORDER)
    return rPr


def add_text_run(p, text, east, size, bold=False, color='000000', ascii_font=None, spacing_pt=None):
    r = p.add_run(text)
    r._element.insert(0, make_rPr(east, size, bold, color, ascii_font, spacing_pt))
    return r


def add_hyperlink(p, url, text, size, east='仿宋_GB2312'):
    r_id = p.part.relate_to(
        url,
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
        is_external=True)
    hl = OxmlElement('w:hyperlink'); hl.set(qn('r:id'), r_id)
    r = OxmlElement('w:r')
    r.append(make_rPr(east, size, False, '000000', 'Times New Roman'))
    t = OxmlElement('w:t'); t.set(qn('xml:space'), 'preserve'); t.text = text
    r.append(t)
    hl.append(r)
    p._p.append(hl)


def style_para(p, line_pt, before=0, after=0, align='both', hanging=None, border=None):
    pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(line_pt)
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.alignment = {'center': WD_ALIGN_PARAGRAPH.CENTER,
                    'left': WD_ALIGN_PARAGRAPH.LEFT}.get(align, WD_ALIGN_PARAGRAPH.JUSTIFY)
    if hanging is not None:
        pf.left_indent = Pt(hanging)
        pf.first_line_indent = Pt(-hanging)
    pPr = p._element.get_or_add_pPr()
    for tag in ('w:autoSpaceDE', 'w:autoSpaceDN'):
        e = OxmlElement(tag); e.set(qn('w:val'), '0')
        ordered_insert(pPr, tag, e, PPR_ORDER)
    if border:
        color, sz8, space = border
        pBdr = OxmlElement('w:pBdr')
        b = OxmlElement('w:bottom')
        b.set(qn('w:val'), 'single'); b.set(qn('w:sz'), str(sz8))
        b.set(qn('w:space'), str(space)); b.set(qn('w:color'), color)
        pBdr.append(b)
        ordered_insert(pPr, 'w:pBdr', pBdr, PPR_ORDER)


F_TITLE, F_HEI, F_BODY, F_KAI, F_NUM = '方正小标宋简体', '黑体', '仿宋_GB2312', '楷体', 'Times New Roman'
RED, BLACK = 'C8102E', '000000'
SZ_TITLE, SZ_SUB, SZ_H1, SZ_H2, SZ_BODY, SZ_NOTE, SZ_LINK = 17, 10.5, 10.5, 10.5, 10, 9, 7.5
LS_TITLE, LS_BODY, LS_NOTE, LS_LINK = 22, 11, 10, 9

doc = Document()
st = doc.styles['Normal']
st.font.name = F_BODY
st.font.size = Pt(SZ_BODY)
st.font.color.rgb = RGBColor(0, 0, 0)
_rpr = st.element.get_or_add_rPr()
_rf = _rpr.find(qn('w:rFonts'))
if _rf is None:
    _rf = OxmlElement('w:rFonts'); ordered_insert(_rpr, 'w:rFonts', _rf, RPR_ORDER)
for a in ('w:ascii', 'w:hAnsi', 'w:eastAsia', 'w:cs'):
    _rf.set(qn(a), F_BODY if a == 'w:eastAsia' else F_NUM)
st.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
st.paragraph_format.line_spacing = Pt(LS_BODY)
st.paragraph_format.space_before = Pt(0)
st.paragraph_format.space_after = Pt(0)

sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
sec.top_margin, sec.bottom_margin = Cm(2.0), Cm(1.5)
sec.left_margin, sec.right_margin = Cm(1.8), Cm(1.8)
sec.header_distance, sec.footer_distance = Cm(1.2), Cm(1.0)

for item in BLOCKS:
    k = item[0]
    if k == 'title':
        p = doc.add_paragraph(); style_para(p, LS_TITLE, 0, 2, 'center')
        add_text_run(p, item[1], F_TITLE, SZ_TITLE, False, RED, F_TITLE, 1.2)
    elif k == 'rule_red':
        p = doc.add_paragraph(); style_para(p, 6, 0, 2, 'center', border=('C8102E', 12, 1))
        add_text_run(p, ' ', F_BODY, 4)
    elif k == 'subtitle':
        p = doc.add_paragraph(); style_para(p, LS_BODY, 0, 0, 'center')
        add_text_run(p, item[1], F_KAI, SZ_SUB, False, BLACK, F_KAI)
    elif k == 'h1':                      # 一级标题：黑体，不加粗
        p = doc.add_paragraph(); style_para(p, LS_BODY, 2, 0, 'left')
        add_text_run(p, item[1], F_HEI, SZ_H1, False, BLACK, F_HEI)
    elif k == 'h2':                      # 二级标题：楷体
        p = doc.add_paragraph(); style_para(p, LS_BODY, 2, 0, 'left')
        add_text_run(p, item[1], F_KAI, SZ_H2, False, BLACK, F_KAI)
    elif k == 'body':
        p = doc.add_paragraph(); style_para(p, LS_BODY, 0, 0, 'both')
        if item[1]:
            add_text_run(p, item[1] + '\u3000', F_BODY, SZ_BODY, True, BLACK, F_NUM)
        add_text_run(p, item[2], F_BODY, SZ_BODY, False, BLACK, F_NUM)
    elif k == 'note':
        p = doc.add_paragraph(); style_para(p, LS_NOTE, 2, 0, 'both')
        add_text_run(p, item[1], F_BODY, SZ_NOTE, False, BLACK, F_NUM)
    elif k == 'rule_black':
        p = doc.add_paragraph(); style_para(p, 5, 2, 1, 'center', border=('000000', 6, 1))
        add_text_run(p, ' ', F_BODY, 4)
    elif k == 'link':
        p = doc.add_paragraph(); style_para(p, LS_LINK, 0, 0, 'both', hanging=10)
        add_text_run(p, item[1] + '\u3000', F_BODY, SZ_LINK, False, BLACK, F_NUM)
        add_hyperlink(p, item[2], item[2], SZ_LINK)

doc.save(OUT)
print('saved:', OUT)

# ---------------- 3. 镜像 HTML（无 Office 时校验真实页数） ----------------
css = """
@page { size: A4; margin: 20mm 18mm 15mm 18mm; }
* { box-sizing: border-box; }
body { margin: 0; font-family: "仿宋_GB2312", serif; font-size: 10pt; line-height: 11pt; color: #000; }
p { margin: 0; text-align: justify; }
.ttl { font-family: "方正小标宋简体", serif; font-size: 17pt; line-height: 22pt; color: #c8102e; text-align: center; letter-spacing: 1.2pt; }
.ruleR { border-bottom: 1.5pt solid #c8102e; line-height: 6pt; font-size: 4pt; margin: 0 0 2pt 0; }
.ruleB { border-bottom: 0.75pt solid #000; line-height: 5pt; font-size: 4pt; margin: 2pt 0 1pt 0; }
.sub { font-family: "楷体", serif; font-size: 10.5pt; line-height: 11pt; text-align: center; }
h1 { font-family: "黑体", sans-serif; font-size: 10.5pt; font-weight: normal; line-height: 11pt; margin: 2pt 0 0 0; text-align: left; }
h2 { font-family: "楷体", serif; font-size: 10.5pt; font-weight: normal; line-height: 11pt; margin: 2pt 0 0 0; text-align: left; }
.note { font-size: 9pt; line-height: 10pt; margin-top: 2pt; }
.lnk { font-size: 7.5pt; line-height: 9pt; padding-left: 10pt; text-indent: -10pt; word-break: break-all; }
.lnk .u { font-family: "Times New Roman", serif; }
b { font-weight: bold; }
"""
out = ['<!DOCTYPE html><html><head><meta charset="utf-8"><style>' + css + '</style></head><body>']
for item in BLOCKS:
    k = item[0]
    if k == 'title':
        out.append('<p class="ttl">%s</p>' % _h.escape(item[1]))
    elif k == 'rule_red':
        out.append('<p class="ruleR">&nbsp;</p>')
    elif k == 'subtitle':
        out.append('<p class="sub">%s</p>' % _h.escape(item[1]))
    elif k == 'h1':
        out.append('<h1>%s</h1>' % _h.escape(item[1]))
    elif k == 'h2':
        out.append('<h2>%s</h2>' % _h.escape(item[1]))
    elif k == 'body':
        lead = ('<b>' + _h.escape(item[1]) + '\u3000</b>') if item[1] else ''
        out.append('<p>%s%s</p>' % (lead, _h.escape(item[2])))
    elif k == 'note':
        out.append('<p class="note">%s</p>' % _h.escape(item[1]))
    elif k == 'rule_black':
        out.append('<p class="ruleB">&nbsp;</p>')
    elif k == 'link':
        out.append('<p class="lnk">%s\u3000<span class="u">%s</span></p>'
                   % (_h.escape(item[1]), _h.escape(item[2])))
out.append('</body></html>')
open('/tmp/mirror_src.html', 'w', encoding='utf-8').write('\n'.join(out))
print('mirror html ok')
