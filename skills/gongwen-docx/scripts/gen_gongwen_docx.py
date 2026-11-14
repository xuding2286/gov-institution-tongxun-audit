# -*- coding: utf-8 -*-
"""生成公文格式、压缩至单页 A4 的 .docx（法条摘录）
   —— 全部 rPr/pPr 手工按 OOXML 规范元素顺序构造，避免 WPS 报“内容有问题”
"""
import sys, html as _h
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

OUT = sys.argv[1] if len(sys.argv) > 1 else '/tmp/out_gongwen.docx'

# ---------- OOXML 元素规范顺序 ----------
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


def make_rPr(east, size_pt, bold=False, color='000000', ascii_font=None,
             char_spacing_pt=None):
    asc = ascii_font or east
    rPr = OxmlElement('w:rPr')
    rf = OxmlElement('w:rFonts')
    for a in ('w:ascii', 'w:hAnsi', 'w:eastAsia', 'w:cs'):
        rf.set(qn(a), east if a == 'w:eastAsia' else asc)
    ordered_insert(rPr, 'w:rFonts', rf, RPR_ORDER)
    if bold:
        b = OxmlElement('w:b'); b.set(qn('w:val'), '1')
        ordered_insert(rPr, 'w:b', b, RPR_ORDER)
        bcs = OxmlElement('w:bCs'); bcs.set(qn('w:val'), '1')
        ordered_insert(rPr, 'w:bCs', bcs, RPR_ORDER)
    c = OxmlElement('w:color'); c.set(qn('w:val'), color)
    ordered_insert(rPr, 'w:color', c, RPR_ORDER)
    if char_spacing_pt is not None:
        sp = OxmlElement('w:spacing')
        sp.set(qn('w:val'), str(int(round(char_spacing_pt * 20))))
        ordered_insert(rPr, 'w:spacing', sp, RPR_ORDER)
    for tag in ('w:sz', 'w:szCs'):
        e = OxmlElement(tag); e.set(qn('w:val'), str(int(round(size_pt * 2))))
        ordered_insert(rPr, tag, e, RPR_ORDER)
    return rPr


def add_text_run(p, text, east, size, bold=False, color='000000',
                 ascii_font=None, char_spacing_pt=None):
    r = p.add_run(text)
    r._element.insert(0, make_rPr(east, size, bold, color, ascii_font, char_spacing_pt))
    return r


def add_hyperlink(p, url, text, size, east='仿宋_GB2312'):
    part = p.part
    r_id = part.relate_to(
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
SZ_TITLE, SZ_SUB, SZ_H1, SZ_BODY, SZ_NOTE, SZ_LINK = 17, 10.5, 10.5, 10, 9, 7.5
LS_TITLE, LS_BODY, LS_NOTE, LS_LINK = 22, 12, 10.5, 10

DOC = []
DOC.append(('title', '相关法律条款摘录'))
DOC.append(('rule_red',))
DOC.append(('subtitle', '——医院宣传片使用已故建院先贤活化影像的合规依据'))
# 日期行：用户 2026-09-21 自行删除，保持一致不再生成

DOC.append(('h1', '一、《中华人民共和国民法典》（2020年5月28日第十三届全国人民代表大会第三次会议通过，2021年1月1日起施行）'))
DOC.append(('body', '第九百九十四条', '死者的姓名、肖像、名誉、荣誉、隐私、遗体等受到侵害的，其配偶、子女、父母有权依法请求行为人承担民事责任；死者没有配偶、子女且父母已经死亡的，其他近亲属有权依法请求行为人承担民事责任。'))
DOC.append(('body', '第一千零一十九条', '任何组织或者个人不得以丑化、污损，或者利用信息技术手段伪造等方式侵害他人的肖像权。未经肖像权人同意，不得制作、使用、公开肖像权人的肖像，但是法律另有规定的除外。'))
DOC.append(('body', '', '未经肖像权人同意，肖像作品权利人不得以发表、复制、发行、出租、展览等方式使用或者公开肖像权人的肖像。'))

DOC.append(('h1', '二、《最高人民法院关于依法审理涉人工智能纠纷案件的意见》（法发〔2026〕10号，2026年9月7日发布）'))
DOC.append(('body', '第（四）条（节录）', '依法规制“AI换脸拟声”“AI复活逝者”等利用生成式人工智能侵害人格权益的行为。利用生成式人工智能处理特定自然人或者死者的姓名、肖像等，不得违反法律、法规，不得违背公序良俗。'))
DOC.append(('body', '', '……利用人工智能技术擅自制作、使用死者的虚拟数字形象致使死者的姓名、肖像、名誉等受到侵害，死者近亲属依据民法典第九百九十四条的规定请求行为人承担民事责任的，人民法院依法予以支持。'))
DOC.append(('note', '注：《意见》正文采用“（一）（二）（三）……”中文括号序号，涉死者虚拟数字形象的为第（四）条，媒体及多数解读通称“第四条”，二者指向同一内容。'))

DOC.append(('h1', '三、《中华人民共和国广告法》（2021年4月29日修正）'))
DOC.append(('body', '第十六条第一款', '医疗、药品、医疗器械广告不得含有下列内容：'))
for s in ['（一）表示功效、安全性的断言或者保证；',
          '（二）说明治愈率或者有效率；',
          '（三）与其他药品、医疗器械的功效和安全性或者其他医疗机构比较；',
          '（四）利用广告代言人作推荐、证明；',
          '（五）法律、行政法规规定禁止的其他内容。']:
    DOC.append(('flat', s))

DOC.append(('h1', '四、《医疗广告管理办法》（2006年11月10日国家工商行政管理总局、卫生部第26号令公布，2007年1月1日起施行）'))
DOC.append(('body', '第二条', '本办法所称医疗广告，是指利用各种媒介或者形式直接或间接介绍医疗机构或医疗服务的广告。'))
DOC.append(('body', '第三条', '医疗机构发布医疗广告，应当在发布前申请医疗广告审查。未取得《医疗广告审查证明》，不得发布医疗广告。'))
DOC.append(('body', '第七条', '医疗广告的表现形式不得含有以下情形：……（六）利用患者、卫生技术人员、医学教育科研机构及人员以及其他社会社团、组织的名义、形象作证明的；……'))

DOC.append(('h1', '五、《人工智能生成合成内容标识办法》（国信办通字〔2025〕2号，2025年9月1日起施行）'))
DOC.append(('body', '第三条第二款', '人工智能生成合成内容标识包括显式标识和隐式标识。'))
DOC.append(('body', '第三条第三款', '显式标识是指在生成合成内容或者交互场景界面中添加的，以文字、声音、图形等方式呈现并可以被用户明显感知到的标识。'))
DOC.append(('body', '第十条第一款', '用户使用网络信息内容传播服务发布生成合成内容的，应当主动声明并使用服务提供者提供的标识功能进行标识。'))
DOC.append(('body', '第十条第二款', '任何组织和个人不得恶意删除、篡改、伪造、隐匿本办法规定的生成合成内容标识，不得为他人实施上述恶意行为提供工具或者服务，不得通过不正当标识手段损害他人合法权益。'))

DOC.append(('rule_black',))
DOC.append(('h1', '条款出处（可逐条核验）'))
LINKS = [
    ('1．民法典第四编“人格权”全文（含第九百九十四条、第一千零一十九条）：中国共产党新闻网转载《人民日报》',
     'https://cpc.people.com.cn/n1/2020/0602/c419242-31731828-4.html'),
    ('2．民法典权威底本（公报原版PDF，首页检索“民法典”下载）：国家法律法规数据库（全国人大常委会办公厅主办）',
     'https://flk.npc.gov.cn/'),
    ('3．《最高人民法院关于依法审理涉人工智能纠纷案件的意见》全文：最高人民法院官网',
     'https://www.court.gov.cn/zixun/xiangqing/511101.html'),
    ('4．《中华人民共和国广告法》（2021年修正）：中国政府网',
     'https://www.gov.cn/guoqing/2021-10/29/content_5647620.htm'),
    ('5．《医疗广告管理办法》：国家市场监督管理总局',
     'https://www.samr.gov.cn/zw/zfxxgk/fdzdgknr/ggjgs/art/2023/art_6584dc1c94c2408db7c73f0b5e3d225a.html'),
    ('6．《人工智能生成合成内容标识办法》：中国政府网',
     'https://www.gov.cn/zhengce/zhengceku/202503/content_7014286.htm'),
]
for d, u in LINKS:
    DOC.append(('link', d, u))

# ---------------- 使用风险（用户 2026-09-21 要求追加在文末） ----------------
DOC.append(('rule_black',))
DOC.append(('h1', '使用风险提示'))
DOC.append(('body', '', '本片使用已故建院先贤真实照片并经人工智能技术作活化处理。照片真实、用途正面、添加标识，均不能替代近亲属同意；发布前须逐项落实以下事项。'))
DOC.append(('h1', '（一）权利来源风险（首要）'))
DOC.append(('body', '', '死者肖像的使用须经肖像权人同意；先贤已故，同意的权利归于其配偶、子女、父母。未取得在世第一顺位近亲属书面同意的，近亲属可依《民法典》第九百九十四条主张民事责任，最高法《意见》第（四）条已将该规则明确适用于死者的虚拟数字形象。此为本次使用唯一的硬缺口，不因用途正面、已加标识而消灭。'))
DOC.append(('h1', '（二）用途定性风险'))
DOC.append(('body', '', '《医疗广告管理办法》第二条以“直接或间接介绍医疗机构或医疗服务”为界。仅述院史与孟河医派传承，属文化叙事；一旦台词、字幕、配音指向“我院擅长诊治某病”“疗效见证”，即转化为医疗广告，落入《广告法》第十六条与《医疗广告管理办法》第三条、第七条第（六）项（利用卫生技术人员名义、形象作证明）的禁止范围。'))
DOC.append(('h1', '（三）动效尺度风险'))
DOC.append(('body', '', '对真实照片作轻微动态处理，仍属“使用肖像”；一旦拟声、开口说话、编配虚构言行或作夸张变形，即转为“制作、使用死者的虚拟数字形象”，性质升格，合规要求与家属接受门槛同步提高。'))
DOC.append(('h1', '（四）标识义务风险'))
DOC.append(('body', '', '《人工智能生成合成内容标识办法》第十条要求发布者主动声明并添加显式标识，并禁止任何组织和个人删除、篡改、伪造、隐匿该标识。标识须置于可被明显感知的位置，不得在二次剪辑、转码或转载中丢失。'))
DOC.append(('h1', '（五）延伸使用风险'))
DOC.append(('body', '', '许可应写明渠道（院内播放、公众号、视频号、对外赛事与合作）、期限及能否二次剪辑。超出许可范围的使用视为重新使用，须另行取得同意。'))
DOC.append(('h1', '（六）关联与衍生风险'))
DOC.append(('body', '', '不得将该形象与其亲属（先贤之女在常州开设的诊所）作任何关联、背书或引流，不得使公众误认为其为医院诊疗作推荐。'))
DOC.append(('h1', '落实事项'))
for s in ['1．取得在世第一顺位近亲属签署的《已故者肖像使用许可协议》，载明用途、渠道、期限、人工智能活化方式与边界、撤回权。',
          '2．成片添加显式标识（如“本片含人工智能生成内容”），并列入审片单逐版核查。',
          '3．留存原始照片、活化工程文件及版本记录，建立使用台账。',
          '4．对外投放前复核全片文字与配音，确认无诊疗推介、疗效承诺、机构比较及诱导就诊内容。',
          '5．与家属就动效边界留存书面沟通记录。']:
    DOC.append(('flat', s))

# ---------------- 生成 docx ----------------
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

for item in DOC:
    k = item[0]
    if k == 'title':
        p = doc.add_paragraph(); style_para(p, LS_TITLE, 0, 2, 'center')
        add_text_run(p, item[1], F_TITLE, SZ_TITLE, False, RED, F_TITLE, 1.2)
    elif k == 'rule_red':
        p = doc.add_paragraph(); style_para(p, 7, 0, 3, 'center', border=('C8102E', 12, 1))
        add_text_run(p, ' ', F_BODY, 4)
    elif k == 'subtitle':
        p = doc.add_paragraph(); style_para(p, LS_BODY, 0, 0, 'center')
        add_text_run(p, item[1], F_KAI, SZ_SUB, False, BLACK, F_KAI)
    elif k == 'date':
        p = doc.add_paragraph(); style_para(p, LS_BODY, 0, 1, 'center')
        add_text_run(p, item[1], F_BODY, SZ_SUB, False, BLACK, F_NUM)
    elif k == 'h1':
        p = doc.add_paragraph(); style_para(p, LS_BODY, 5, 0, 'left')
        add_text_run(p, item[1], F_HEI, SZ_H1, True, BLACK, F_HEI)
        if item[1] == '使用风险提示':      # 风险章节另起一页，第一页保持原样
            pPr = p._element.get_or_add_pPr()
            pb = OxmlElement('w:pageBreakBefore')
            ordered_insert(pPr, 'w:pageBreakBefore', pb, PPR_ORDER)
    elif k == 'body':
        p = doc.add_paragraph(); style_para(p, LS_BODY, 0, 0, 'both')
        if item[1]:
            add_text_run(p, item[1] + '\u3000', F_BODY, SZ_BODY, True, BLACK, F_NUM)
        add_text_run(p, item[2], F_BODY, SZ_BODY, False, BLACK, F_NUM)
    elif k == 'flat':
        p = doc.add_paragraph(); style_para(p, LS_BODY, 0, 0, 'both')
        add_text_run(p, item[1], F_BODY, SZ_BODY, False, BLACK, F_NUM)
    elif k == 'note':
        p = doc.add_paragraph(); style_para(p, LS_NOTE, 2, 0, 'both')
        add_text_run(p, item[1], F_BODY, SZ_NOTE, False, BLACK, F_NUM)
    elif k == 'rule_black':
        p = doc.add_paragraph(); style_para(p, 6, 4, 2, 'center', border=('000000', 6, 1))
        add_text_run(p, ' ', F_BODY, 4)
    elif k == 'link':
        p = doc.add_paragraph(); style_para(p, LS_LINK, 0, 0, 'both', hanging=10)
        add_text_run(p, item[1] + '\u3000', F_BODY, SZ_LINK, False, BLACK, F_NUM)
        add_hyperlink(p, item[2], item[2], SZ_LINK)

doc.save(OUT)
print('saved:', OUT)

# ---------------- 镜像 HTML（Chrome 校验页数用） ----------------
css = """
@page { size: A4; margin: 20mm 18mm 15mm 18mm; }
* { box-sizing: border-box; }
body { margin: 0; font-family: "仿宋_GB2312", serif; font-size: 10pt; line-height: 12pt; color: #000; }
p { margin: 0; text-align: justify; }
.ttl { font-family: "方正小标宋简体", serif; font-size: 17pt; line-height: 22pt; color: #c8102e; text-align: center; letter-spacing: 1.2pt; }
.ruleR { border-bottom: 1.5pt solid #c8102e; line-height: 7pt; font-size: 4pt; margin: 0 0 3pt 0; }
.ruleB { border-bottom: 0.75pt solid #000; line-height: 6pt; font-size: 4pt; margin: 4pt 0 2pt 0; }
.sub { font-family: "楷体", serif; font-size: 10.5pt; line-height: 12pt; text-align: center; }
.date { font-size: 10.5pt; line-height: 12pt; text-align: center; margin-bottom: 1pt; }
h1 { font-family: "黑体", sans-serif; font-size: 10.5pt; font-weight: bold; line-height: 12pt; margin: 5pt 0 0 0; text-align: left; }
.note { font-size: 9pt; line-height: 10.5pt; margin-top: 2pt; }
.lnk { font-size: 7.5pt; line-height: 10pt; padding-left: 10pt; text-indent: -10pt; word-break: break-all; }
.lnk .u { font-family: "Times New Roman", serif; }
b { font-weight: bold; }
h1.pb { page-break-before: always; }
h1.pb { page-break-before: always; }
"""
out = ['<!DOCTYPE html><html><head><meta charset="utf-8"><style>' + css + '</style></head><body>']
for item in DOC:
    k = item[0]
    if k == 'title':
        out.append('<p class="ttl">%s</p>' % _h.escape(item[1]))
    elif k == 'rule_red':
        out.append('<p class="ruleR">&nbsp;</p>')
    elif k == 'subtitle':
        out.append('<p class="sub">%s</p>' % _h.escape(item[1]))
    elif k == 'date':
        out.append('<p class="date">%s</p>' % _h.escape(item[1]))
    elif k == 'h1':
        cls = ' class="pb"' if item[1] == '使用风险提示' else ''
        out.append('<h1%s>%s</h1>' % (cls, _h.escape(item[1])))
    elif k == 'body':
        lead = ('<b>' + _h.escape(item[1]) + '\u3000</b>') if item[1] else ''
        out.append('<p>%s%s</p>' % (lead, _h.escape(item[2])))
    elif k == 'flat':
        out.append('<p>%s</p>' % _h.escape(item[1]))
    elif k == 'note':
        out.append('<p class="note">%s</p>' % _h.escape(item[1]))
    elif k == 'rule_black':
        out.append('<p class="ruleB">&nbsp;</p>')
    elif k == 'link':
        out.append('<p class="lnk">%s\u3000<span class="u">%s</span></p>'
                   % (_h.escape(item[1]), _h.escape(item[2])))
out.append('</body></html>')
open('/tmp/mirror_gongwen.html', 'w', encoding='utf-8').write('\n'.join(out))
print('mirror html ok')
