#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
通讯稿 / 通稿 机检脚本（提示级，不判定对错）

用法:
    python3 check_tongxun.py 稿件.docx
    python3 check_tongxun.py 稿件.txt

输出八类提示:
    排版残留 / 绝对化与年代高危词 / 数字写法不一致 / 留白项 /
    标点疑似误用 / 人物排序线索 / 主办协办核对 / 引文题目
    另加：称谓不统一（单位全称简称混用）

每条提示都需人工复核。脚本不做取舍判断。
"""
import re
import sys
import os

CN_NUM = {
    "零": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5,
    "六": 6, "七": 7, "八": 8, "九": 9, "十": 10,
}


def cn2int(s):
    """中文数字转整数，支持 五十 / 十四 / 一百二十 等常见写法。"""
    s = s.strip()
    if not s:
        return None
    total, num = 0, 0
    for ch in s:
        if ch == "十":
            total += (num or 1) * 10
            num = 0
        elif ch == "百":
            total += (num or 1) * 100
            num = 0
        elif ch in CN_NUM:
            num = CN_NUM[ch]
        else:
            return None
    total += num
    return total or None


RULES = [
    # ---------- 排版残留 ----------
    ("排版残留", re.compile(r"(?<![一-龥、，,和及或与])(?:图片|END|图\s*\d+)(?![一-龥、，,和及或与])"),
     "正文混入图片占位符/模板标记（独立成词时判定；并列列举中的“图片”不算）"),
    ("排版残留", re.compile(r"\.(png|jpe?g|psd|mp4|wav|JPG|PNG|JPEG)\b"),
     "正文混入图片或素材文件名（含扩展名）"),
    ("排版残留", re.compile(r"\b[0-9a-f]{24,}\b"),
     "正文混入哈希串文件名（图片未命名时的常见残留）"),
    ("排版残留", re.compile(r"(?<=[一-龥]) {2,}(?=[一-龥])"),
     "中文之间连续空格：确认是排版残留（如“主 会 场”）还是刻意留白（如合同“行　　号”）"),
    ("排版残留", re.compile(r"[A-Za-z0-9_\-]{4,}\.(jpg|png)\b"),
     "疑似图片文件名未替换为正式图注"),

    # ---------- 绝对化与年代高危词 ----------
    ("绝对化与年代高危词", re.compile(
        r"最好|最快|最强|最大|最优|最佳|最低|最先进|最权威|第一|首个|首家|首次|唯一|顶级|顶尖|领先|世界一流|无与伦比|彻底|根治|治愈|包治|零风险|无副作用|100%|百分之百"),
     "绝对化用语：有违广告法与宣传口径，优先核实或删除"),
    ("绝对化与年代高危词", re.compile(r"千年|千古|万古|源远流长|历史悠久"),
     "年代夸张表述，须查权威年表；机构/流派史最易出错"),
    ("绝对化与年代高危词", re.compile(r"填补.{0,4}空白|国内首|国际领先|权威机构认定|国家级认可"),
     "权威背书类断言，须有文件号或批复支撑"),

    # ---------- 留白项 ----------
    ("留白项", re.compile(r"＿+|_{3,}|××|X{2,}|待定|待补|暂定"),
     "疑似待定项，发稿前必须清零"),
    ("留白项", re.compile(r"【\s*】|（\s*）|\(\s*\)"),
     "空括号残留"),
    ("留白项", re.compile(r"\d+\s{2,}(个工作日|天|人|名|分钟|元|万元)"),
     "数字与单位之间留空，疑为待填数值"),

    # ---------- 标点疑似误用 ----------
    ("标点疑似误用", re.compile(r"主办、[^，。；]{0,20}承办|承办、[^，。；]{0,20}主办"),
     "顿号只连并列成分；“主办/承办”是不同角色，应改逗号"),
    ("标点疑似误用", re.compile(r"不止有[^。]{0,20}更有"),
     "议论句式（“不止…更有…”），通讯稿宜改为并列表述"),
    ("标点疑似误用", re.compile(r"(?<![一-龥])([一-龥](?: [一-龥]){2,})(?![一-龥])"),
     "疑似字间距排版（小标题字距，如“主 会 场”），需还原"),

    # ---------- 人物排序线索 ----------
    ("人物排序线索", re.compile(r"(致欢迎辞|致辞|讲话|主持)"),
     "确认人物排序：应按行政职务由高到低，不按上台顺序；上级领导用“讲话”"),
    ("人物排序线索", re.compile(r"出席|到场|莅临|到会"),
     "确认本单位党政主官是否出席且已写明（漏写与硬加都不允许，须核实）"),

    # ---------- 主办协办核对 ----------
    ("主办协办核对", re.compile(r"主办[、，]?[^。；]{0,30}?(?:承办|协办)|承办[、，]?[^。；]{0,30}?主办"),
     "主办/协办/承办并列处：逐字核对会议通知原文，协办方不得升格为主办，顿号应改逗号"),
    ("主办协办核对", re.compile(r"(?:研究所|研究院|专业委员会|专委会|质控中心|联盟|学组)[^。；]{0,30}?主[办]"),
     "主办方写成下属机构或团体：核对会议通知——举办单位办的事，主办应写举办单位本身"),
    ("主办协办核对", re.compile(r"由[^。；]{2,60}?主办的"),
     "核对主办单位全称与会议通知逐字一致：协办方（学会/专委会/质控中心）不得升格为主办"),
    ("主办协办核对", re.compile(r"(?:协办|承办)[：:]?\s*[^。；]{0,20}?(?:学会|专业委员会|质控中心)"),
     "学会/专委会/质控中心多为协办或承办方，核对是否被误写为主办"),

    # ---------- 引文题目 ----------
    ("引文题目", re.compile(r"《[^》]{4,60}》"),
     "引文题目（学术报告/讲座）：大小写、冠词、漏字一律以讲者确认为准，不得擅改"),
]


# 称谓不统一：同一主体的全称与简称混用
#
# 通用算法（不含任何机构名单）：
#   1. 通名同族：把结尾通名归入"族"（委员会/委 同族，管理局/局 同族……），
#      族内不同写法视为同一种机构类型。
#   2. 切词块：中文无词边界，故只在标点/空白分隔的片段内，以"通名结尾"
#      向左取限定语（2–8 字），并排除含虚词的切法。
#   3. 判定：两词块通名同族，且短者的限定语是长者限定语的"丢字子序列"
#      （简称常丢中间字），长度差 1–3 → 同一主体两种写法。
#
# 提示级：宁可多报，不可漏报，逐条人工判断。

ORG_SUFFIXES = [
    "委员会", "人民政府", "监督管理局", "保障局", "资源局", "政局", "服务局",
    "办公室", "教育局", "事务局", "管理局", "协会", "学会", "联合会", "中心",
    "部", "厅", "局", "委", "院", "校", "室", "科", "所", "站", "处", "署",
    "队", "社", "团", "会", "行", "组", "办",
]
_SUFFIX_RE = re.compile("|".join(re.escape(s) for s in ORG_SUFFIXES))

# 通名同族：同一族内的不同通名写法视为同一种机构类型
SUFFIX_FAMILY = {
    "委员会": "委员会族", "委": "委员会族",
    "管理局": "局族", "局": "局族",
    "人民政府": "政府族", "政府": "政府族",
    "办公室": "办室族", "办": "办室族",
    "中心": "中心族",
    "厅": "厅族", "部": "部族", "署": "署族",
    "院": "院族", "校": "校族", "室": "室族", "科": "科族",
    "所": "所族", "站": "站族", "处": "处族", "队": "队族",
    "社": "社团族", "团": "社团族", "会": "社团族",
    "协会": "社团族", "学会": "社团族", "联合会": "社团族",
    "行": "行族", "组": "组族",
}

# 限定语中不允许出现的虚词/连接词（切词时据此排除）
_STOP_CHARS = set("的了和与及或在为是把被将向从到对等则其之内外上下中并且若如因据依由主办承举召开参加加减")


def _split_suffix(token):
    """拆出词块结尾的机构通名与其限定语。

    通名必须匹配在词块**末尾**，不能取中间出现的同字（如"××委宣传科"
    的通名是"科"不是"委"）。
    """
    for s in ORG_SUFFIXES:
        if token.endswith(s):
            return s, token[:len(token) - len(s)]
    return None, ""


def _is_subsequence(short, long):
    """short 是否为 long 的子序列（可跳过字符）。"""
    it = iter(long)
    return all(ch in it for ch in short)


def _extract_org_tokens(text):
    """切出全文中的机构型词块。

    保守策略：限定语只取"片段起点到通名之间"的部分（中文机构名多在
    小句开头出现），长度 2–8，且不含虚词。宁可漏报不可乱报。
    """
    tokens = set()
    for frag in re.split(r"[^一-龥]+", text):
        if not frag:
            continue
        for m in _SUFFIX_RE.finditer(frag):
            suffix = m.group(0)
            head = frag[:m.start()]
            # head 可能是"由本次会议××市场监督"这类带前文的长串，
            # 取最长且不含虚词的尾段作限定语
            picked = None
            for length in range(min(8, len(head)), 1, -1):
                modifier = head[len(head) - length:]
                if any(ch in _STOP_CHARS for ch in modifier):
                    continue
                if modifier[0] in _STOP_CHARS:
                    continue
                picked = modifier
                break
            if picked:
                tokens.add(picked + suffix)
    return tokens


def check_variants(lines):
    """同一稿件中机构全称与简称混用检查（通用算法，无机构名单）。"""
    text = "\n".join(lines)
    tokens = sorted(_extract_org_tokens(text))
    found = []
    for i, a in enumerate(tokens):
        for b in tokens[i + 1:]:
            short, long = (a, b) if len(a) <= len(b) else (b, a)
            if short == long:
                continue
            diff = len(long) - len(short)
            if not (1 <= diff <= 3):
                continue
            s_suf, s_mod = _split_suffix(short)
            l_suf, l_mod = _split_suffix(long)
            if not s_suf or not l_suf:
                continue
            if SUFFIX_FAMILY.get(s_suf) != SUFFIX_FAMILY.get(l_suf):
                continue
            if len(s_mod) < 2 or len(l_mod) < 2:
                continue
            # 限定语互不包含、互不为前缀（排除上下级与总分关系，
            # 如"××委" / "××委宣传科" / "××××委员会"）
            if s_mod in l_mod or l_mod in s_mod:
                continue
            if l_mod.startswith(s_mod) or s_mod.startswith(l_mod):
                continue
            if not _is_subsequence(s_mod, l_mod):
                continue
            found.append((short, long))
    seen, out = set(), []
    for s, l in found:
        key = (s, l)
        if key in seen:
            continue
        seen.add(key)
        out.append((s, l))
    return out


# 数字写法一致性单独处理
RE_ARABIC_YEAR = re.compile(r"(\d+)\s*(?:周[年紀]|载)")
RE_CN_YEAR = re.compile(r"([一二两三四五六七八九十百]+)\s*(?:周年|載|载)")


def load_lines(path):
    lines = []
    if path.lower().endswith(".docx"):
        try:
            from docx import Document
        except ImportError:
            print("需要 python-docx：/usr/bin/python3 -m pip install python-docx")
            sys.exit(2)
        doc = Document(path)
        for p in doc.paragraphs:
            lines.append(p.text)
        for t in doc.tables:
            for row in t.rows:
                lines.append(" | ".join(c.text for c in row.cells))
    else:
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            lines = f.read().splitlines()
    return lines


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    path = sys.argv[1]
    if not os.path.exists(path):
        print("文件不存在：%s" % path)
        sys.exit(1)

    lines = load_lines(path)
    hits = {}

    for idx, line in enumerate(lines, 1):
        if not line.strip():
            continue
        for cat, pat, note in RULES:
            for m in pat.finditer(line):
                frag = line[max(0, m.start() - 12): m.end() + 12].strip()
                hits.setdefault(cat, []).append((idx, m.group(0)[:30], frag, note))

    # 数字写法一致性
    ar, cn = set(), set()
    for line in lines:
        for m in RE_ARABIC_YEAR.finditer(line):
            ar.add(int(m.group(1)))
        for m in RE_CN_YEAR.finditer(line):
            v = cn2int(m.group(1))
            if v:
                cn.add(v)
    both = sorted(ar & cn)
    if both:
        hits.setdefault("数字写法不一致", []).append(
            (0, "、".join(str(x) for x in both),
             "同一数字出现阿拉伯与中文两种写法，请统一",
             "同一数字在文中混用“%s 周年”与中文写法，需择一统一" % "、".join(str(x) for x in both)))

    order = ["排版残留", "绝对化与年代高危词", "留白项", "数字写法不一致",
             "标点疑似误用", "人物排序线索", "主办协办核对", "引文题目"]
    total = 0
    for cat in order:
        items = hits.get(cat, [])
        if not items:
            continue
        total += len(items)
        print("\n【%s】 %d 处" % (cat, len(items)))
        for ln, g, frag, note in items[:40]:
            loc = ("第%d行" % ln) if ln else "全文"
            print("  %-6s | %-18s | %s" % (loc, g, note))
        if len(items) > 40:
            print("  …… 另有 %d 处未显示" % (len(items) - 40))

    # 称谓不统一
    var = check_variants(lines)
    if var:
        total += len(var)
        print("\n【称谓不统一】 %d 处" % len(var))
        for short, long in var:
            print("  %-6s | %-18s | 同一主体两种写法：「%s」与「%s」，请全篇统一"
                  % ("全文", short, short, long))

    print("\n合计提示 %d 处。" % total)
    print("提示≠错误。每条须人工复核后再决定改法；机检查不出人物排序是否正确、事实是否属实、留白是否已填实。")
    print("特别提醒：引文题目、机构固定模板（版权声明/署名链）不得擅自改动，须回原件核对。")


if __name__ == "__main__":
    main()
