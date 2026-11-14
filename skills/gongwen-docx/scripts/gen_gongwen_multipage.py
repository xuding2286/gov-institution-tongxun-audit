# -*- coding: utf-8 -*-
"""生成「三楼连廊中医药健康文化知识角改造项目·采购项目及技术要求」docx（公文格式）
   版式：A4 竖版，页边距 上3/下2.5/左2.5/右2.5cm；标题方正小标宋二号（公文红）+红分隔线；
        一级标题黑体三号、二级标题楷体三号、三级标题仿宋加粗；正文仿宋_GB2312三号、固定行距28磅、首行缩进2字符；
        数字英文 Times New Roman；页脚四号宋体页码。
"""
import sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

OUT = sys.argv[1] if len(sys.argv) > 1 else '/tmp/out_tender.docx'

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


def make_rPr(east, size_pt, bold=False, color='000000', ascii_font=None):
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
    for tag in ('w:sz', 'w:szCs'):
        e = OxmlElement(tag); e.set(qn('w:val'), str(int(round(size_pt * 2))))
        ordered_insert(rPr, tag, e, RPR_ORDER)
    return rPr


def add_text_run(p, text, east, size, bold=False, color='000000', ascii_font=None):
    r = p.add_run(text)
    r._element.insert(0, make_rPr(east, size, bold, color, ascii_font))
    return r


def style_para(p, line_pt, before=0, after=0, align='both', indent_chars=0,
               size_for_indent=16, border=None, keep_next=False):
    pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(line_pt)
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.alignment = {'center': WD_ALIGN_PARAGRAPH.CENTER,
                    'left': WD_ALIGN_PARAGRAPH.LEFT,
                    'right': WD_ALIGN_PARAGRAPH.RIGHT}.get(align, WD_ALIGN_PARAGRAPH.JUSTIFY)
    if indent_chars:
        pf.first_line_indent = Pt(indent_chars * size_for_indent)
    pPr = p._element.get_or_add_pPr()
    if keep_next:
        e = OxmlElement('w:keepNext'); ordered_insert(pPr, 'w:keepNext', e, PPR_ORDER)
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


F_TITLE, F_HEI, F_BODY, F_KAI, F_NUM, F_SONG = \
    '方正小标宋简体', '黑体', '仿宋_GB2312', '楷体', 'Times New Roman', '宋体'
RED, BLACK = 'C8102E', '000000'
SZ_T1, SZ_T2, SZ_H1, SZ_H2, SZ_H3, SZ_BODY, SZ_TAB = 22, 18, 16, 16, 16, 16, 10.5
LS = 28.0          # 公文正文固定行距 28 磅
LS_TITLE = 34.0

# ============================ 内容 ============================
DOC = []
DOC.append(('title1', '常州市中医医院三楼连廊“中医药健康文化知识角”改造项目'))
DOC.append(('rule',))
DOC.append(('title2', '采购项目及技术要求'))
DOC.append(('blank',))

DOC.append(('h1', '一、项目概况'))
DOC.append(('body', '1.本项目为常州市中医医院三楼连廊“中医药健康文化知识角”改造项目，服务内容包括但不仅限于：三楼连廊（面向老年人与儿童青少年两类人群）文化空间的总体策划，文案方案及内容设计，展示方案及施工图设计，连廊配套电气、灯光、音响、互动多媒体等设施设备的采购与安装，以及既有扶手、墙面、顶面、灯光等的风格化改造。'))
DOC.append(('body', '2.项目位置：常州市中医医院三楼连廊（具体改造范围、长度及尺寸由采购人现场交底确认）。'))
DOC.append(('body', '3.项目定位：按照《中医药健康文化知识角建设指南》（国中医药办新函〔2018〕156号）有关要求，围绕“一老一小”两类人群设置功能区块；同时兼顾连廊作为患者、家属及职工日常通行与患者转运通道的功能属性，做到“文化可看、功能可用、通行不受影响”。'))

DOC.append(('h1', '二、项目内容及要求'))
DOC.append(('h2', '（一）项目范围'))
DOC.append(('body', '本项目在三楼连廊既有条件下就地改造，分为老年人功能区、儿童青少年功能区、通行界面风格化改造及可替换科普内容系统四部分：'))
DOC.append(('body', '1.老年人功能区：面积约19.6平方米（半径约5米的四分之一圆形区域），设置适老休息座椅5—10个座位，配套扶手、置物、照明及适老辅助设施。'))
DOC.append(('body', '2.儿童青少年功能区：面积约19.6平方米，设置互动多媒体装置及配套安全防护，面向儿童开展中医药文化互动体验。'))
DOC.append(('body', '3.通行界面风格化改造：对连廊扶手、墙面、顶面及照明进行风格化改造，地面视现状确定，形成与医院整体形象协调、具有中医药文化辨识度的通行界面。'))
DOC.append(('body', '4.可替换科普内容系统：在墙面设置可替换的科普内容内页，供采购人自行更换、增补内容。'))
DOC.append(('body', '要求各供应商按照以上范围进行内容采集、编排串联及空间效果设计，最终形成一个简洁、大方，具有中医文化、中医情怀的连廊空间方案。'))
DOC.append(('h2', '（二）项目内容'))
DOC.append(('body', '服务内容包括但不仅限于：三楼连廊文化空间的总体策划，文案方案及内容设计，展示方案及施工图设计，配套电气、灯光、音响、互动等设施设备采购与安装，以及施工完成后的系统调试、人员培训与质保服务。'))

DOC.append(('h2', '（三）功能区块及技术要求'))
DOC.append(('h3', '1.老年人功能区（适老休憩）'))
DOC.append(('body', '（1）座椅：设置5—10个座位，可成组或拼组布置。须皮实耐造、易清洁、无异味、无缝隙藏污；椅架采用钢制或铝合金整体焊接（或高强度螺栓）连接，单座承重不低于150千克；坐垫、靠背采用抗菌耐磨材质（ABS板、塑木、PU发泡或同等等级），须耐消毒剂反复擦拭（含500毫克/升含氯消毒剂及75%乙醇），不得出现脱色、起皮、开裂、变形。'))
DOC.append(('body', '（2）适老尺度与安全：座高420—450毫米，座深420—480毫米，靠背高度不低于350毫米，须配置扶手以便起坐；相邻座位之间设分隔扶手，座位中心间距不小于550毫米；座椅前沿与通行区域之间须留出不小于900毫米的通行净宽；所有可触碰边缘圆角半径不小于5毫米，不得有尖锐外露物。'))
DOC.append(('body', '（3）辅助设施：设置助力扶手、置物板或挂物钩（不少于2处）；预留不少于1处紧急呼叫或求助按钮点位（是否与医院既有呼叫系统对接及对接方式，由采购人在方案审定阶段确认）。'))
DOC.append(('body', '（4）照明：该区域照度不低于300勒克斯，显色指数Ra不低于90，色温3000—4000开尔文，采用防眩光灯具（统一眩光值UGR不大于19），不得直射人眼；宜设置低位感应夜灯。'))
DOC.append(('body', '（5）声环境：选用吸声、降噪材料，降低连廊通行噪音对该区域的影响。'))
DOC.append(('body', '（6）大字展示：老年人可视范围内设置大字版科普展板或展面，正文字高不小于20毫米，便于视力不佳人群阅读。'))

DOC.append(('h3', '2.儿童青少年功能区（互动多媒体）'))
DOC.append(('body', '（1）互动多媒体装置：不少于1套，形式可为触控一体机、互动投影、体感互动或其组合。'))
DOC.append(('body', '①硬件耐造性：显示面须采用防暴钢化玻璃或同等等级防护，具备防砸、防刮、防泼溅能力；整机及安装结构须能承受儿童跑动、拍打、倚靠等日常冲击，安装固定方式须防倾倒、防攀爬，外露边角圆角半径不小于5毫米。'))
DOC.append(('body', '②交互适配：交互方式须适配儿童身高，主要操作界面有效高度在600—1300毫米之间。'))
DOC.append(('body', '③内容方向：须包含中医药文化主题的互动体验内容（如中药辨识、穴位认知、节气养生等方向），由供应商策划编排，内容上线前须经采购人审核同意。'))
DOC.append(('body', '④声光控制：设备须具备音量上限限制与静音（定时）模式，避免长时间高分贝播放影响诊疗环境。'))
DOC.append(('body', '（2）预留端口与后期扩展（关键要求）：'))
DOC.append(('body', '①主机须预留不少于2路HDMI输入/输出接口、不少于4个USB接口、不少于1路RJ45网络接口，并具备无线投屏能力；'))
DOC.append(('body', '②预留不少于2处备用电源点位、2路网络点位及不少于2根直径25毫米空管（内含穿线钢丝），供后期增加设备使用；'))
DOC.append(('body', '③系统须支持采购人自行增减、替换多媒体内容，供应商须交付内容更新软件及管理账号，不得设置内容锁定、加密或另行收费的更新方式；'))
DOC.append(('body', '④预留音频输入输出接口，支持后期外接功放、音响等扩展设备；'))
DOC.append(('body', '⑤系统须具备使用数据统计功能，可导出互动人次、内容点击等记录，便于采购人留档备查。'))
DOC.append(('body', '（3）安全防护：设备柜体及线路须隐蔽并加装防护，不得外露可攀爬构件；用电回路独立设置并配漏电保护装置；地面走线须全部暗埋或采用防绊倒线槽。'))
DOC.append(('body', '（4）内容更新支持：供应商须提供后期内容更新的技术方案及操作培训，明确可增减内容的类型与范围。'))

DOC.append(('h3', '3.通行界面风格化改造'))
DOC.append(('body', '（1）扶手：拆除或改造既有扶手，统一为医用防撞扶手。要求连续、无断口，转角处圆滑过渡；单点垂直静载不低于100千克；表面耐消毒剂擦拭、耐磨抗刮；端头须内收或封头处理，不得留有可勾挂衣物的凸出物；颜色与整体风格协调，并与墙面形成一定明度对比，便于视力不佳人群识别。扶手安装后连廊通行净宽不得小于原设计值，且不得小于1.5米。'))
DOC.append(('body', '（2）墙面：采用耐擦洗、抗撞击、抗菌易清洁材料。距地0—1000毫米范围设置防撞墙板，上部为展示界面；阴阳角须做圆弧处理或加装护角；材料须能承受推床、轮椅、转运车日常碰撞；墙面平整、拼缝均匀。'))
DOC.append(('body', '（3）顶面：结合现有吊顶情况作造型或格栅处理，兼顾管线遮蔽、检修便利与灯具安装；所有吊顶构件须固定牢固，不得存在坠落风险。'))
DOC.append(('body', '（4）地面：如涉及地面改造，须采用医院适用的防滑、耐磨、易清洁材料（防滑等级不低于R10），并与既有地面平顺衔接，不得出现高差（高差大于5毫米处须做斜坡处理）；如不改动地面，须做好成品保护并在报价中单独说明。'))
DOC.append(('body', '（5）灯光：整体改造连廊照明，主照明照度不低于200勒克斯，照度均匀度不低于0.7；采用LED低蓝光、无频闪（频闪深度不大于5%）、无眩光灯具；分回路控制，支持定时或感应控制，并兼顾夜间低照度模式；灯具及线路须隐蔽、便于检修。'))
DOC.append(('body', '（6）色系与风格：以新中式暖木色为基调，与医院整体形象及中医药文化气质协调；不得使用大面积深蓝、深灰等冷暗色调；同一界面内材质与色彩种类不宜超过4种，做到简洁耐看、便于长期维护。'))
DOC.append(('body', '（7）轻量化、可逆化：不改变连廊原有结构与受力体系，采用轻量化、可逆化方式改造；新增构件须便于后期拆除或调整，不得对既有结构、饰面造成不可恢复的破坏。'))

DOC.append(('h3', '4.可替换科普内容内页系统'))
DOC.append(('body', '（1）更换方式：采用磁吸、卡槽、翻页框或同等等级方式，更换单个版面不得破坏墙面、不得使用明火或明装螺钉，1人可在10分钟内完成更换。'))
DOC.append(('body', '（2）版面规格：单块版面尺寸不小于A2（420毫米×594毫米），数量不少于8块（老年人功能区不少于3块、儿童青少年功能区不少于3块、通行界面不少于2块）；各版面厚度、平整度须一致。'))
DOC.append(('body', '（3）打印材料：内页打印材料须防水、防污、耐擦洗、不易褪色，可反复更换；供应商须免费提供不少于2套备用空白版面及1批辅助耗材。'))
DOC.append(('body', '（4）长期可用性：供应商须提供统一的内容版式规范（含字体、字号、留白、图文比例），供采购人后期自行制作内容使用；后期内容制作不得设置排他性限制。'))
DOC.append(('body', '（5）内容合规：科普内容须符合中医药文化宣传与健康科普相关要求，涉及健康信息的表述须有依据；所有上线内容须经采购人审核同意。'))

DOC.append(('h3', '5.耐造性及医院环境适用性要求'))
DOC.append(('body', '（1）所有面向通行人员、患者及家属的材料，须满足耐撞击、耐推床碰撞、耐消毒剂反复擦拭、耐污易清洁、抗菌等要求，并提供相应检测报告。'))
DOC.append(('body', '（2）装修装饰材料须节能、环保、低挥发，甲醛释放量、TVOC等指标符合国家现行标准，不得产生有毒有害气体；主要材料须送采购人检测或提供有效期内的检测报告，合格后方可进场使用。'))
DOC.append(('body', '（3）阻燃等级：顶面、墙面及固定装饰材料燃烧性能等级不低于B1级；电线电缆及相关配件须符合相应阻燃要求。'))
DOC.append(('body', '（4）所有构配件不得侵占、遮挡消防设施及疏散通道，不得影响既有消防指示标识、疏散指示及应急照明的可见性与使用功能。'))

DOC.append(('h2', '（四）设计及施工成果要求'))
DOC.append(('body', '1.响应方案阶段需按照成果要求完成响应方案初步设计，待成交后完善细化连廊文案策划方案、工程设计方案及施工图；'))
DOC.append(('body', '2.成交供应商在合同签订后7个日历天内完成方案优化报采购人审定，方案确定后方可进行施工；'))
DOC.append(('body', '3.设计方案达到采购人要求，必须通过采购人的审查；'))
DOC.append(('body', '4.设计必须达到《中华人民共和国工程建设强制性条文（房屋建筑部分）》《建筑工程设计文件编制深度规定》《建筑设计防火规范》（GB 50016）《建筑内部装修设计防火规范》（GB 50222）《无障碍设计规范》（GB 50763）《建筑装饰装修工程质量验收标准》（GB 50210）《医院消毒卫生标准》（GB 15982）等国家及地方现行有关设计标准与规范的要求；'))
DOC.append(('body', '5.施工图设计必须达到国家及地方现行有关设计标准与规范的要求，通过施工图审查；'))
DOC.append(('body', '6.施工质量必须达到国家现行质量验收规范合格标准；'))
DOC.append(('body', '7.提交成果应包括：平面布置图，效果图不少于4张（覆盖两个功能区及通行界面），施工图（含节点大样、电气系统图、多媒体点位图），内容编排文本，主要材料实物样板，运维手册（含内容更换操作说明）。'))

DOC.append(('h2', '（五）施工部分要求'))
DOC.append(('body', '供应商应在磋商响应文件中阐述项目实施时的施工工艺、施工重点及工期控制、新工艺新材料的创新应用、进度计划方案、质量控制、安全文明方案、人员配备方案、后续服务方案等相关问题。'))
DOC.append(('body', '（1）施工需按采购人施工要求严格执行；'))
DOC.append(('body', '（2）施工须避开门诊高峰与患者转运高峰，涉及动火、噪音、粉尘的工序须安排在采购人指定的非诊疗时段（原则上夜间或非工作时段），并提前报采购人批准；'))
DOC.append(('body', '（3）施工期间须设置连续硬质围挡及警示标识，必须保证连廊患者转运通道与消防疏散通道畅通，不得中断转运功能；确需临时封闭的，须提前报批并另行安排替代通道；'))
DOC.append(('body', '（4）施工区域须做好防尘、防噪、防滑、防坠落措施，每日收工前清理场地，不得遗留材料、工具及散落电线；'))
DOC.append(('body', '（5）施工人员在现场施工期间必须全程佩戴工作证，并服从采购人现场管理；'))
DOC.append(('body', '（6）施工期间确保施工及所派出工作人员安全，所派出人员须服从采购人指挥；'))
DOC.append(('body', '（7）确保装修材料节能、环保、无病虫害，不产生有毒有害气体，所有装修装饰材料需送采购人检测，并在检测合格后，方可使用；'))
DOC.append(('body', '（8）施工人员须遵守医院感染管理与安全生产管理规定，不得大声喧哗，不得拍摄患者及诊疗场景；涉及影像资料使用须经采购人书面同意；'))
DOC.append(('body', '（9）施工期间不得擅自改动既有消防、空调、给排水、医用气体、强弱电等管线；确需改动的，须经采购人书面同意。'))

DOC.append(('h2', '（六）质量及验收要求'))
DOC.append(('body', '1.本项目的设计、实施和验收均按照深化设计方案图纸、合同要求及现行国家和行业相关标准规范执行。成交供应商应严格按设计图纸和已确认的实施技术方案组织实施，并无条件地接受采购人对项目质量的监督和管理。如有现场变更事项，成交供应商提交书面申请及工作量清单，必须由采购人签字。成交供应商应对安装实施质量、安全全面负责，如因成交供应商原因造成质量、安全事故，成交供应商承担一切经济法律责任。'))
DOC.append(('body', '2.如规范与设计图纸上的说明有矛盾和分歧或另有说明，实施单位须以两者中采购方确认的较优者为准进行实施。'))
DOC.append(('body', '3.硬件设备到达采购方指定地点，经甲、乙方共同验收合格后方能开封实施。'))
DOC.append(('body', '4.供应商在磋商响应文件中承诺的项目负责人、项目组主要成员、项目经理及相应资质的专业技术、管理人员未经采购人书面同意，不作调换和撤离，完全按项目进度及时到位。采购人有权要求成交供应商撤换工作不负责任、管理不力、贻误工期和造成严重的安全事故和项目质量事故、违法乱纪的专业技术、管理人员及项目经理，直至采购人满意止。如项目经理及相应资质的专业技术人员未按要求到位，视作违约，采购人有权单方面终止合同。'))
DOC.append(('body', '5.必须保证项目负责人全程在项目现场。如果遇到特殊情况需要更换项目负责人，必须得到采购人同意。需在项目完工后派专业的售后维护人员对项目进行现场维护管理并对采购人的技术人员进行培训和指导。'))
DOC.append(('body', '6.由于项目场地的特性，要求在开工前和实施期间做好安全文明标化管理，要求在磋商响应文件中阐述有关实施方案和管理措施，并作出相应承诺，确保场内外道路清洁畅通，确保来往车辆、人员、实施安全。在项目实施过程中以及一切由于成交供应商实施的工作问题导致的安全责任均由成交供应商承担。'))
DOC.append(('body', '7.验收除实体工程外，还须包括以下内容：互动多媒体系统联调及不少于7日的连续试运行；预留端口（电源、网络、音视频、空管）通断测试；多媒体内容增减操作演示；可替换科普内页更换演示；照度、色温、频闪实测；材料检测报告核验。'))
DOC.append(('body', '8.质保期内出现材料开裂、脱色、脱层、变形及设备故障等问题的，成交供应商须免费维修或更换。'))

DOC.append(('h2', '（七）主要材料'))
TABLE = [
    ('序号', '材料', '规格'),
    ('1', '医用防撞扶手', '铝合金基材+PVC/ABS抗菌面层；壁厚不小于1.5毫米；单点垂直静载不小于100千克；阻燃B1级'),
    ('2', '防撞墙板', '抗菌、耐擦洗、抗冲击；距地0—1000毫米；耐含氯消毒剂及乙醇擦拭；B1级'),
    ('3', '抗菌墙面材料', '耐擦洗次数不低于10000次；抗菌率不低于90%；环保等级E1级及以上；B1级'),
    ('4', '适老座椅', '钢制或铝合金椅架；单座承重不低于150千克；抗菌耐磨坐垫、靠背；圆角半径不小于5毫米'),
    ('5', '阻燃板', '国标及相关标准；9毫米厚、12毫米厚、18毫米厚；防火等级B1级，环保等级E1级'),
    ('6', '石膏板', '国标及相关标准；9.5毫米厚'),
    ('7', '轻钢龙骨', '75系列、100系列；国标及相关标准'),
    ('8', '乳胶漆', '国标及相关标准；环保等级VOC＜200克/升；抗菌防霉型'),
    ('9', '地胶（如涉及）', '同质透芯、耐磨、耐腐蚀；厚度不小于2毫米；防滑等级不低于R10'),
    ('10', '电线电缆', '国标及相关标准；低烟无卤阻燃'),
    ('11', '开关及插座', '国标及相关标准；儿童功能区防护等级不低于IP44'),
    ('12', '普通灯具', '国标及相关标准；LED、无频闪、无眩光'),
    ('13', '专业照明灯具', '国标及相关标准；Ra不低于90；UGR不大于19'),
    ('14', '互动多媒体设备', '触控一体机（55—75英寸）或互动投影；防暴钢化玻璃；预留HDMI/USB/RJ45接口；整机质保不少于3年'),
    ('15', '可替换科普内页版面', '磁吸、卡槽或翻页框式；单块不小于A2；防水、防污、耐擦洗'),
    ('16', '辅材及安装配件', '国标及相关标准；与主体材料匹配'),
]

DOC.append(('h2', '（八）其他要求'))
DOC.append(('body', '1.所有参加本次磋商的设计成果（版权及知识产权等）属采购人，采购人有权借鉴、采纳所有磋商方案的优点，用于成交方案的优化和深化设计。'))
DOC.append(('body', '2.设计方案必须紧扣主题，寓意深刻，具有知识性、艺术性和欣赏性。设计方案不得抄袭。设计方案自留底稿，恕不退稿。'))
DOC.append(('body', '3.采购人有权与成交供应商对成交方案进行协商调整，以便更好地符合项目需要。'))
DOC.append(('body', '4.参加本次磋商的供应商均被视为承认本竞争性磋商文件的所有条款。'))
DOC.append(('body', '5.提供专人7×24小时响应服务，出现任何故障，成交供应商应在接到采购人通知后24小时内上门进行维修；影响互动多媒体系统正常使用的故障，须在48小时内恢复。'))
DOC.append(('body', '6.供应商报价时须承诺免费质保期不少于二年（自验收报告签字确认日起，开始进入质保期），保修期内免费维修，包括配件。磋商响应文件中提供承诺书原件加盖供应商公章，否则视为无效响应；互动多媒体设备整机质保不少于三年。'))
DOC.append(('body', '7.成交供应商须在项目验收前对采购人指定人员提供不少于2次、每次不少于2小时的操作培训，内容包括多媒体内容更新、可替换内页更换、日常维护及简单故障处置，并提供图文版操作手册。'))
DOC.append(('body', '8.成交供应商须保证所提供内容及素材（含图片、字体、音视频等）权利来源合法，如因内容侵权产生纠纷，由成交供应商承担全部责任。'))
DOC.append(('body', '9.成交供应商及其人员在项目实施过程中知悉的采购人非公开信息负有保密义务，不得对外泄露或用于其他用途。'))

DOC.append(('h1', '三、报价方式'))
DOC.append(('body', '本项目报价为固定总价，磋商总价应包括竞争性磋商文件所确定的采购范围相应服务的提供、人员（包括工资和补贴）、材料、设备、办公场所及设施、保险、劳保、管理、各种税费、利润、税金、政策性文件规定及合同包含的所有风险、责任等各项应有费用，以及为完成该项服务项目所涉及到的一切相关费用，采购人不再支付其他任何费用。'))
DOC.append(('body', '供应商须按分区（老年人功能区、儿童青少年功能区、通行界面风格化改造、可替换科普内容内页系统）及分项（设计费、材料费、施工费、设备费、调试培训费）编制明细报价表，作为磋商响应文件的组成部分；未提供明细报价的，视为无效响应。'))
DOC.append(('body', '报价货币为人民币，评审时以人民币为准。'))

DOC.append(('h1', '四、服务期限'))
DOC.append(('body', '合同签订后45个日历天内完成（含设计深化、施工、设备安装调试及验收）。其中：合同签订后7个日历天内完成方案优化；互动多媒体系统联调后须有不少于7日的连续试运行。因医院诊疗秩序需要分段、分时段施工的，工期相应顺延，供应商须在响应文件中明确分段施工安排。'))

DOC.append(('h1', '五、付款方式'))
DOC.append(('body', '合同签订后预付合同价款的30%，项目竣工验收合格并经采购人确认后支付合同总价款的45%，审计结束后支付至审定金额的97%，余3%为质保金，质保期满后无息退还。'))

DOC.append(('h1', '六、其他'))
DOC.append(('body', '1.采购标的对应的中小企业所属行业：建筑业（其他未列明行业）。'))
DOC.append(('body', '2.本项目在正常使用的医院医疗区域内实施，供应商须自行踏勘现场，充分了解连廊现状、通行与转运需求、既有管线及消防设施情况，因未踏勘或踏勘不充分导致的报价风险由供应商自行承担。'))

# ============================ 生成 ============================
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
st.paragraph_format.line_spacing = Pt(LS)
st.paragraph_format.space_before = Pt(0)
st.paragraph_format.space_after = Pt(0)

sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
sec.top_margin, sec.bottom_margin = Cm(3.0), Cm(2.5)
sec.left_margin, sec.right_margin = Cm(2.5), Cm(2.5)
sec.header_distance, sec.footer_distance = Cm(1.5), Cm(1.75)

# 页脚页码（四号宋体，居中）
footer_p = sec.footer.paragraphs[0]
footer_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
style_para(footer_p, 20, 0, 0, 'center')
fr = footer_p.add_run()
fr._element.insert(0, make_rPr(F_SONG, 14, False, BLACK, F_NUM))
fld1 = OxmlElement('w:fldChar'); fld1.set(qn('w:fldCharType'), 'begin')
instr = OxmlElement('w:instrText'); instr.set(qn('xml:space'), 'preserve'); instr.text = ' PAGE '
fld2 = OxmlElement('w:fldChar'); fld2.set(qn('w:fldCharType'), 'end')
fr._element.append(fld1); fr._element.append(instr); fr._element.append(fld2)

tab_i = 0
for item in DOC:
    k = item[0]
    if k == 'title1':
        p = doc.add_paragraph(); style_para(p, LS_TITLE, 0, 6, 'center')
        add_text_run(p, item[1], F_TITLE, SZ_T1, False, RED, F_TITLE)
    elif k == 'rule':
        p = doc.add_paragraph(); style_para(p, 8, 0, 6, 'center', border=('C8102E', 12, 1))
        add_text_run(p, ' ', F_BODY, 6)
    elif k == 'title2':
        p = doc.add_paragraph(); style_para(p, 30, 0, 10, 'center')
        add_text_run(p, item[1], F_TITLE, SZ_T2, False, BLACK, F_TITLE)
    elif k == 'blank':
        p = doc.add_paragraph(); style_para(p, 14, 0, 0, 'left')
        add_text_run(p, ' ', F_BODY, 8)
    elif k == 'h1':
        p = doc.add_paragraph(); style_para(p, LS, 6, 0, 'left', indent_chars=2, size_for_indent=SZ_H1, keep_next=True)
        add_text_run(p, item[1], F_HEI, SZ_H1, False, BLACK, F_HEI)
    elif k == 'h2':
        p = doc.add_paragraph(); style_para(p, LS, 4, 0, 'left', indent_chars=2, size_for_indent=SZ_H2, keep_next=True)
        add_text_run(p, item[1], F_KAI, SZ_H2, False, BLACK, F_KAI)
    elif k == 'h3':
        p = doc.add_paragraph(); style_para(p, LS, 3, 0, 'left', indent_chars=2, size_for_indent=SZ_H3, keep_next=True)
        add_text_run(p, item[1], F_BODY, SZ_H3, True, BLACK, F_NUM)
    elif k == 'body':
        p = doc.add_paragraph(); style_para(p, LS, 0, 0, 'both', indent_chars=2, size_for_indent=SZ_BODY)
        add_text_run(p, item[1], F_BODY, SZ_BODY, False, BLACK, F_NUM)
    elif k == 'table':
        pass

# 插入表格（（七）主要材料 之后）——按块顺序重新走一遍，在 h2「（七）主要材料」处插表
# 简化：单独在「（八）其他要求」段之前插入表格
target = None
for p in doc.paragraphs:
    if p.text.strip() == '（八）其他要求':
        target = p
        break
assert target is not None, '未找到（八）其他要求'
rows, cols = len(TABLE), 3
tb = doc.add_table(rows=rows, cols=cols)
tb.style = 'Table Grid'
tb.alignment = WD_TABLE_ALIGNMENT.CENTER
widths = [Cm(1.6), Cm(4.2), Cm(10.2)]
w_tw = [int(round(w.twips)) for w in widths]
tb.autofit = False
layout = OxmlElement('w:tblLayout'); layout.set(qn('w:type'), 'fixed')
tb._tbl.tblPr.append(layout)
grid = tb._tbl.find(qn('w:tblGrid'))
for gc, wv in zip(grid.findall(qn('w:gridCol')), w_tw):
    gc.set(qn('w:w'), str(wv))
for ri, row in enumerate(TABLE):
    for ci, val in enumerate(row):
        cell = tb.cell(ri, ci)
        cell.width = widths[ci]
        tcPr = cell._tc.get_or_add_tcPr()
        tcW = tcPr.find(qn('w:tcW'))
        if tcW is None:
            tcW = OxmlElement('w:tcW'); tcPr.insert(0, tcW)
        tcW.set(qn('w:w'), str(w_tw[ci])); tcW.set(qn('w:type'), 'dxa')
        cp = cell.paragraphs[0]
        style_para(cp, 16, 1, 1, 'center' if (ri == 0 or ci == 0) else 'left')
        add_text_run(cp, val, F_BODY, SZ_TAB, ri == 0, BLACK, F_NUM)
        if ri == 0:
            shd = OxmlElement('w:shd')
            shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), 'D9D9D9')
            tcPr.append(shd)
            cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
# 表格整体搬到目标段之前
target._p.addprevious(tb._tbl)

doc.save(OUT)
print('saved:', OUT)
