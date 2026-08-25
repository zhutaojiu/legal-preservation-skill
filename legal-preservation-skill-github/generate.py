#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
由《民事起诉状》(.docx) 自动生成四类文书（Word .docx）：
  - check    网络查控申请书
  - bao      财产保全申请书
  - withdraw 撤诉申请书
  - unseal   解除保全申请书

用法:
  python generate.py --input <民事起诉状.docx> [--output-dir <dir>] [--name <案号名>]
                     [--types check,bao] [--cause <案由>] [--court <法院名>]
                     [--amount <金额>] [--case-no <案件号>] [--preserve-no <保全案号>]
                     [--reason <撤诉/解封理由>]

说明:
  - 输入必须是 .docx（Word 2007+）。若为旧版 .doc，请先在 Word/WPS 中另存为 .docx。
  - --types 默认 check,bao（查控+保全）；撤诉/解封需加入 withdraw,unseal 并提供 --case-no。
  - 案由默认根据“事实与理由”中的关键词自动识别（租赁/买卖/借款/劳务/建设工程…），
    识别不准时用 --cause 覆盖；识别不出会退出并提示询问。
  - 法院名称：--court 指定；不给时若能从案号代字推断（如豫0291→开封城乡一体化示范区人民法院）
    则自动填入，否则留「人民法院」占位并标蓝提示。
  - 撤诉/解封理由：--reason 指定（不固定、可编辑）；不给则用默认措辞并标蓝提示核对。
  - 实际产出除“不确定内容”（未给定且无法推断的法院/理由）外均不标蓝。
"""

import argparse
import importlib
import json
import os
import re
import subprocess
import sys

DOCX_OK = False
for _ in range(2):
    try:
        from docx import Document
        from docx.shared import Pt, RGBColor
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.oxml.ns import qn
        DOCX_OK = True
        break
    except ImportError:
        try:
            subprocess.check_call(
                [sys.executable, "-m", "pip", "install", "--quiet", "python-docx"])
        except Exception:
            pass
if not DOCX_OK:
    sys.stderr.write("缺少依赖 python-docx，请先执行: pip install python-docx\n")
    sys.exit(2)

CN_NUM = {1: "一", 2: "二", 3: "三", 4: "四", 5: "五",
          6: "六", 7: "七", 8: "八", 9: "九", 10: "十"}


# ----------------------------- 解析起诉状 -----------------------------

def read_paragraphs(path):
    doc = Document(path)
    return [p.text for p in doc.paragraphs]


def split_sections(paras):
    """把起诉状/仲裁申请书切成：标题 / 当事人段落 / 诉讼请求(仲裁请求)段 / 事实与理由段。"""
    title_idx = claims_idx = reason_idx = None
    for i, t in enumerate(paras):
        s = t.strip()
        if title_idx is None and ("民事起诉状" in s or "起诉状" in s
                                  or "仲裁申请书" in s or "仲裁申请" in s):
            title_idx = i
        if claims_idx is None and (s.startswith("诉讼请求") or s.startswith("仲裁请求")):
            claims_idx = i
        if reason_idx is None and s.startswith("事实与理由"):
            reason_idx = i
    # 此致
    zhici_idx = None
    for i in range(len(paras) - 1, -1, -1):
        if paras[i].strip() == "此致" or paras[i].strip().startswith("此致"):
            zhici_idx = i
            break
    if zhici_idx is None:
        zhici_idx = len(paras)

    party_paras = paras[(title_idx or 0) + 1: claims_idx or reason_idx or len(paras)]
    reason_paras = paras[(reason_idx or claims_idx or 0) + 1: zhici_idx]
    return party_paras, reason_paras


def detect_party_type(main_line):
    """识别当事人类型：自然人 / 法人 / 非法人组织。

    依据（按优先级）：
      - 含「性别 + 出生/公民身份号码」→ 自然人
      - 含「经营者 / 个体工商户 / 个人独资企业 / 合伙企业 / 农民专业合作社」→ 非法人组织
      - 含「统一社会信用代码 / 公司 / 企业 / 厂 / 中心 …」→ 法人
      - 仅含性别而无组织机构特征 → 自然人
      - 其余默认按法人处理（便于写法代）
    """
    s = main_line
    if re.search(r"[男女]", s) and re.search(r"(出生|公民身份号码|身份证号|居民身份证)", s):
        return "自然人"
    if re.search(r"经营者|个体工商户|个体户|个人独资企业|合伙企业|农民专业合作社|租赁站|经营部|商行|门店|工作室|服务部|经销部", s):
        return "非法人"
    if re.search(r"统一社会信用代码|公司|企业|厂|中心|集团|合作社|银行|医院|学校|事务所|有限公司", s):
        return "法人"
    if re.search(r"[男女]", s):
        return "自然人"
    return "法人"


def decide_suffix(party):
    """按当事人类型决定「申请人/被申请人」下方写什么：

    自然人 → 不写；法人 → 法定代表人（有则用，无则占位）；
    非法人组织 → 经营者（有则用，无则占位）。
    """
    t = party.get("type")
    raw = party.get("raw_suffix")
    if t == "自然人":
        return None
    if t == "非法人":
        if raw and raw.startswith("经营者"):
            return raw
        return "经营者："
    # 法人
    if raw and raw.startswith("法定代表人"):
        return raw
    return "法定代表人："


def parse_parties(party_paras):
    """解析原告 / 被告，并自动识别各方类型、决定法代/经营者后缀。"""
    plaintiff = {"main": None, "raw_suffix": None}
    defendants = []
    cur = None  # 'plaintiff' or 'defendant'

    for t in party_paras:
        s = t.strip()
        if not s:
            continue
        if s.startswith("原告") or s.startswith("申请人"):
            plaintiff["main"] = s
            cur = "plaintiff"
        elif s.startswith("被告") or s.startswith("被申请人"):
            defendants.append({"main": s, "raw_suffix": None})
            cur = "defendant"
        elif s.startswith("法定代表人") or s.startswith("经营者"):
            if cur == "plaintiff" and plaintiff["raw_suffix"] is None:
                plaintiff["raw_suffix"] = s
            elif cur == "defendant" and defendants:
                if defendants[-1]["raw_suffix"] is None:
                    defendants[-1]["raw_suffix"] = s

    plaintiff["type"] = detect_party_type(plaintiff["main"]) if plaintiff["main"] else None
    plaintiff["suffix"] = decide_suffix(plaintiff)
    for d in defendants:
        d["type"] = detect_party_type(d["main"])
        d["suffix"] = decide_suffix(d)
    return plaintiff, defendants


def extract_amount(paras):
    """提取诉讼请求中“以上暂计 X元”的金额。"""
    for t in paras:
        m = re.search(r"以上暂计.*?([0-9][0-9,.\s]*?[0-9])\s*元", t)
        if m:
            num = m.group(1).replace(",", "").replace(" ", "")
            return num
    return None


def detect_cause(text):
    """根据事实与理由文本自动识别案由。

    规则按“具体在前、笼统在后”排序。全部不命中返回 None，
    交由调用方（人或 AI）向用户询问并显式传入 --cause。
    """
    rules = [
        ("民间借贷", "民间借贷纠纷"),
        ("借贷", "民间借贷纠纷"),
        ("金融借款", "金融借款合同纠纷"),
        ("借款", "借款合同纠纷"),
        ("房租", "租赁合同纠纷"),
        ("租金", "租赁合同纠纷"),
        ("房屋租赁", "租赁合同纠纷"),
        ("商铺租赁", "租赁合同纠纷"),
        ("租赁", "租赁合同纠纷"),
        ("买卖", "买卖合同纠纷"),
        ("交通事故", "机动车交通事故责任纠纷"),
        ("车祸", "机动车交通事故责任纠纷"),
        ("机动车", "机动车交通事故责任纠纷"),
        ("产品责任", "产品责任纠纷"),
        ("工伤", "劳动争议"),
        ("工资", "劳动争议"),
        ("社保", "劳动争议"),
        ("劳动", "劳动争议"),
        ("劳务", "劳务合同纠纷"),
        ("提供劳务", "劳务合同纠纷"),
        ("装饰装修", "装饰装修合同纠纷"),
        ("施工", "建设工程施工合同纠纷"),
        ("建设工程", "建设工程合同纠纷"),
        ("承揽", "承揽合同纠纷"),
        ("定作", "承揽合同纠纷"),
        ("运输", "运输合同纠纷"),
        ("股权转让", "股权转让纠纷"),
        ("合伙", "合伙协议纠纷"),
        ("居间", "居间合同纠纷"),
        ("委托", "委托合同纠纷"),
        ("服务合同", "服务合同纠纷"),
        ("不当得利", "不当得利纠纷"),
        ("无因管理", "无因管理纠纷"),
        ("担保", "担保合同纠纷"),
        ("保证", "保证合同纠纷"),
        ("肖像", "肖像权纠纷"),
        ("名誉", "名誉权纠纷"),
        ("诽谤", "名誉权纠纷"),
        ("离婚", "离婚纠纷"),
        ("婚姻", "离婚纠纷"),
        ("抚养", "抚养纠纷"),
        ("赡养", "赡养纠纷"),
        ("继承", "继承纠纷"),
        ("相邻", "相邻关系纠纷"),
        ("返还原物", "物权保护纠纷"),
        ("确权", "所有权确认纠纷"),
        ("侵权", "侵权责任纠纷"),
    ]
    for kw, c in rules:
        if kw in text:
            return c
    return None


def def_ref(n):
    if n <= 1:
        return "被申请人"
    if n <= 10:
        return CN_NUM[n] + "被申请人"
    return f"{n}个被申请人"


def strip_role_prefix(main, role=None):
    """去掉当事人行首的「原告/被告/申请人/被申请人」及紧随的冒号，返回剩余正文。"""
    m = re.match(r"^(原告|被告|申请人|被申请人)[:：]?\s*", main)
    return main[m.end():] if m else main


def extract_party_name(main_line, role):
    """从当事人行提取姓名（取角色前缀后、第一个逗号前的文本）。"""
    s = strip_role_prefix(main_line, role)
    return re.split(r"[，,]", s, 1)[0].strip()


def substitute(text):
    """事实与理由 -> 申请理由：原告->申请人，被告->被申请人。"""
    text = text.replace("二被告", "二被申请人")
    text = text.replace("被告", "被申请人")
    text = text.replace("原告", "申请人")
    return text


# 起诉状「事实与理由」末尾常见的“提起诉讼/立案受理/依法裁判”结语标记
# 注意：仅匹配“特向贵院/向贵院提起诉讼”“请求贵院立案受理”“依法裁判”等诉讼结语，
# 不误伤“由…人民法院提起诉讼”这类管辖约定条款。
CONCL_MARKS = [
    "故原告特向贵院提起诉讼", "特向贵院提起诉讼", "向贵院提起诉讼",
    "请求贵院立案受理", "依法裁判", "判如所请", "望判如所请",
    "向贵院起诉",
    # 仲裁文书结语（当事人称申请人/被申请人，向法院申请保全时不应保留“申请仲裁”结语）
    "特向贵委员会申请仲裁", "向贵委员会申请仲裁", "请求贵委员会立案受理",
]


def strip_conclusion(text):
    """剔除段落中“提起诉讼/立案受理/依法裁判”等诉讼结语（仅保留事实陈述）。

    若截断后末尾残留不完整的“特”（如“特向贵院提起诉讼”被截成“…合法权益，特”），
    一并清除，避免出现半截句。
    """
    idx = len(text)
    for m in CONCL_MARKS:
        j = text.find(m)
        if j != -1 and j < idx:
            idx = j
    if idx < len(text):
        text = text[:idx]
    text = text.rstrip("，。、及；： ")
    text = re.sub(r"[，,、]\s*特$", "", text)
    return text.strip()


def clean_reason_paragraphs(full_reason_text):
    """清洗「事实与理由」为保全申请理由段落：剔除诉讼结语，并做原告/被告替换。

    返回段落列表；若某段剔除后为空则丢弃。
    """
    out = []
    for p in full_reason_text.split("\n"):
        p = p.strip()
        if not p:
            continue
        p = strip_conclusion(p)          # 先剔除诉讼结语（基于原文“原告”字样）
        if not p:
            continue
        p = substitute(p)                # 再替换 原告->申请人 / 被告->被申请人
        if p:
            out.append(p)
    return out


# ----------------------------- 生成文档 -----------------------------

def set_base_style(doc):
    normal = doc.styles["Normal"]
    normal.font.name = "FangSong"          # 仿宋
    normal.font.size = Pt(14)              # 四号
    try:
        normal.element.rPr.rFonts.set(qn("w:eastAsia"), "FangSong")
    except Exception:
        pass


def set_no_space(p, before=0, after=0, line=1.5):
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line


def add_para(doc, text="", *, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT,
             first_indent_chars=None, size=None, style=None, color=None,
             space_before=0, space_after=0, line_spacing=1.5):
    p = doc.add_paragraph(style=style)
    p.alignment = align
    set_no_space(p, before=space_before, after=space_after, line=line_spacing)
    if first_indent_chars:
        p.paragraph_format.first_line_indent = Pt(first_indent_chars * 14)  # 14pt≈1字符
    if text:
        run = p.add_run(text)
        run.bold = bold
        if size:
            run.font.size = Pt(size)
        if color is not None:
            run.font.color.rgb = color
    return p


def set_word_wrap_on(p):
    """段落开启「允许西文在单词中间换行」(w:wordWrap val='on')。"""
    pPr = p._p.get_or_add_pPr()
    for ex in pPr.findall(qn("w:wordWrap")):
        pPr.remove(ex)
    ww = pPr.makeelement(qn("w:wordWrap"), {qn("w:val"): "on"})
    # 按 CT_PPr schema 顺序插入到 kinsoku/tabs/numPr/pStyle 之后
    for tag in ("w:kinsoku", "w:tabs", "w:numPr", "w:pStyle"):
        anchor = pPr.find(qn(tag))
        if anchor is not None:
            anchor.addnext(ww)
            return
    pPr.insert(0, ww)


def add_label_content(doc, label, content, *, bold_label=True,
                      first_indent_chars=None, align=WD_ALIGN_PARAGRAPH.LEFT):
    """一行内 label 加黑、content 正常；可整体首行缩进。"""
    p = doc.add_paragraph()
    p.alignment = align
    set_no_space(p)
    if first_indent_chars:
        p.paragraph_format.first_line_indent = Pt(first_indent_chars * 14)
    if label:
        r1 = p.add_run(label)
        r1.bold = True
    if content:
        p.add_run(content)
    return p


def build_party_block(doc, plaintiff, defendants):
    # 申请人（原告）/被申请人（被告）：label 加黑且首行缩进 2 字符；
    # 法定代表人/经营者行同样首行缩进 2 字符；自然人不写后缀
    add_label_content(doc, "申请人：", strip_role_prefix(plaintiff["main"], "原告"),
                      first_indent_chars=2)
    if plaintiff["suffix"]:
        add_para(doc, plaintiff["suffix"], first_indent_chars=2)
    for d in defendants:
        add_label_content(doc, "被申请人：", strip_role_prefix(d["main"], "被告"),
                          first_indent_chars=2)
        if d["suffix"]:
            add_para(doc, d["suffix"], first_indent_chars=2)


# 落款前置空格数：标签行 37 个空格（居中推到右侧），日期行 43 个（比标签多 6 = 角色名
# 3 个汉字宽度），使「年」字正对角色名首字下方（上下对齐）。依用户手改的经营者证明样本确定。
SIGNOFF_LABEL_LEAD = 37
SIGNOFF_DATE_LEAD = 43


def add_signoff(doc, role):
    """统一落款签名行（role+'：'），居中 + 前置空格推到右侧，年字在其正下方（上下对齐）。"""
    add_para(doc, " " * SIGNOFF_LABEL_LEAD + role + "：", align=WD_ALIGN_PARAGRAPH.CENTER)
    return doc


def add_signoff_date(doc):
    """统一落款日期行（年 月 日），居中 + 前置空格，与签名行年字上下对齐。"""
    add_para(doc, " " * SIGNOFF_DATE_LEAD + "年    月    日", align=WD_ALIGN_PARAGRAPH.CENTER)
    return doc


def build_doc(title, plaintiff, defendants, shenqing_shixiang, shenqing_liyou,
              include_legal_rep=True, court="人民法院", court_color=None):
    doc = Document()
    set_base_style(doc)
    # 标题：应用“标题一”样式并居中，文字颜色黑色
    add_para(doc, title, align=WD_ALIGN_PARAGRAPH.CENTER, style="Heading 1",
             space_after=12, color=RGBColor(0, 0, 0))

    build_party_block(doc, plaintiff, defendants)

    # 申请事项：标签加黑且首行缩进 2 字符，正文首行缩进 2 字符
    add_para(doc, "申请事项：", bold=True, first_indent_chars=2)
    add_para(doc, shenqing_shixiang, first_indent_chars=2)

    # 申请理由：标签加黑且首行缩进 2 字符，正文逐段首行缩进 2 字符
    add_para(doc, "申请理由：", bold=True, first_indent_chars=2)
    for para in shenqing_liyou.split("\n"):
        if para.strip():
            add_para(doc, para.strip(), first_indent_chars=2)

    # 此致 / 人民法院：左对齐，分别缩进 2 字符 / 4 字符
    add_para(doc, "此致", first_indent_chars=2)
    add_para(doc, court, first_indent_chars=4, color=court_color)

    # 落款（统一居中 + 前置空格推右侧，签名与年字上下对齐；申请人若为法人/非法人，
    # 居中写「法定代表人：/经营者：」占位行，同样前置空格与其他落款行齐平）
    add_signoff(doc, "申请人")
    if include_legal_rep:
        if plaintiff["type"] == "法人":
            add_signoff(doc, "法定代表人")
        elif plaintiff["type"] == "非法人":
            add_signoff(doc, "经营者")
    add_signoff_date(doc)

    # 所有段落开启「允许西文在单词中间换行」
    for p in doc.paragraphs:
        set_word_wrap_on(p)
    return doc


# ----------------------------- 撤诉 / 解除保全 辅助 -----------------------------

# 已知案号代字 -> 法院名称（从范本学到）。未知法院则留占位并标蓝提示用户。
COURT_MAP = {
    "豫0291": "开封城乡一体化示范区人民法院",
    "豫1381": "邓州市人民法院",
}


def court_from_case_no(case_no):
    """从案号（如（2026）豫0291民初7364号）提取法院代字，查表返回法院名。"""
    if not case_no:
        return None
    m = re.search(r"(?:[（(]\s*\d{4}\s*[）)])?\s*(\D{1,4}\d{3,5})\s*[民刑行]", case_no)
    if m:
        return COURT_MAP.get(m.group(1))
    return None


def resolve_court(case_no, court_arg):
    """返回 (法院文本, 是否标蓝)。显式 --court 或能推断则黑色，否则留「人民法院」并标蓝。"""
    if court_arg and court_arg != "人民法院":
        return court_arg, False
    inferred = court_from_case_no(case_no)
    if inferred:
        return inferred, False
    return "人民法院", True


def resolve_reason(default_text, reason_arg):
    """返回 (理由文本, 是否标蓝)。用户显式 --reason 则黑色，否则用默认并标蓝提示核对。"""
    if reason_arg:
        return reason_arg, False
    return default_text, True


def build_reason_para(doc, segments, first_indent_chars=2):
    """按 segments=[(文本, 颜色或None), ...] 拼出一段，支持段内部分标蓝。"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_no_space(p)
    p.paragraph_format.first_line_indent = Pt(first_indent_chars * 14)
    for text, color in segments:
        if not text:
            continue
        r = p.add_run(text)
        if color is not None:
            r.font.color.rgb = color
    return p


def build_generic_doc(title, plaintiff, defendants, shixiang, segments,
                      court_text, court_blue):
    """撤诉 / 解除保全通用骨架：复用既有格式函数（标题一居中、加黑标签、缩进、落款）。"""
    doc = Document()
    set_base_style(doc)
    add_para(doc, title, align=WD_ALIGN_PARAGRAPH.CENTER, style="Heading 1",
             space_after=12, color=RGBColor(0, 0, 0))
    build_party_block(doc, plaintiff, defendants)
    add_para(doc, "申请事项：", bold=True, first_indent_chars=2)
    add_para(doc, shixiang, first_indent_chars=2)
    add_para(doc, "申请理由：", bold=True, first_indent_chars=2)
    build_reason_para(doc, segments, first_indent_chars=2)
    add_para(doc, "此致", first_indent_chars=2)
    add_para(doc, court_text, first_indent_chars=4,
             color=(RGBColor(0, 0, 255) if court_blue else None))
    add_para(doc, "申请人：", align=WD_ALIGN_PARAGRAPH.RIGHT)
    add_para(doc, "年    月    日", align=WD_ALIGN_PARAGRAPH.RIGHT)
    for p in doc.paragraphs:
        set_word_wrap_on(p)
    return doc


def derive_casename(input_path, name_arg):
    if name_arg:
        return name_arg
    base = os.path.splitext(os.path.basename(input_path))[0]
    base = re.sub(r"^民事起诉状[修]*-?", "", base)
    base = base.replace("民事起诉状", "").strip(" -_")
    return base or "本案"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True, help="民事起诉状 .docx 路径")
    ap.add_argument("--output-dir", default=".", help="输出目录")
    ap.add_argument("--name", default=None, help="案号名（用于文件名），默认从起诉状文件名推断")
    ap.add_argument("--cause", default=None, help="案由，默认自动识别")
    ap.add_argument("--court", default="人民法院", help="法院名称，默认留「人民法院」占位（可推断则自动填）")
    ap.add_argument("--amount", default=None, help="保全/查控金额，默认自动提取")
    ap.add_argument("--types", default="check,bao",
                    help="生成类型，逗号分隔：check(网络查控),bao(财产保全),withdraw(撤诉),unseal(解除保全)")
    ap.add_argument("--case-no", default=None, help="案件号（民初号），撤诉/解除保全需要")
    ap.add_argument("--preserve-no", default=None, help="保全案号（执保号），可选")
    ap.add_argument("--reason", default=None, help="撤诉/解除保全理由，不填则用默认措辞并标蓝提示")
    args = ap.parse_args()

    paras = read_paragraphs(args.input)
    party_paras, reason_paras = split_sections(paras)
    plaintiff, defendants = parse_parties(party_paras)
    if plaintiff["main"] is None or not defendants:
        sys.stderr.write("解析失败：未能识别原告或被告，请检查起诉状格式。\n")
        sys.exit(3)

    types = [t.strip() for t in args.types.split(",") if t.strip()]
    if not types:
        sys.stderr.write("请通过 --types 指定生成类型（check,bao,withdraw,unseal）。\n")
        sys.exit(6)
    need_amount = ("check" in types or "bao" in types)
    need_case = ("withdraw" in types or "unseal" in types)

    amount = None
    if need_amount:
        amount = args.amount or extract_amount(paras)
        if amount is None:
            sys.stderr.write("未能自动提取金额，请用 --amount 指定。\n")
            sys.exit(4)

    if need_case and not args.case_no:
        sys.stderr.write("撤诉/解除保全需要案件号，请用 --case-no 指定（如（2026）豫0291民初7364号）。\n")
        sys.exit(7)

    full_reason = "\n".join(t.strip() for t in reason_paras if t.strip())
    cause_auto = False
    if args.cause:
        cause = args.cause
    else:
        cause = detect_cause(full_reason)
        cause_auto = cause is not None
    if not cause:
        # 无法自动识别案由：交由用户确认，避免滥用笼统案由
        sys.stderr.write(
            "未能自动识别案由。请向用户询问本案准确的案由"
            "（如“租赁合同纠纷”“民间借贷纠纷”等），\n"
            "然后用 --cause <案由> 重新运行本脚本。\n")
        sys.exit(5)

    n = len(defendants)
    ref = def_ref(n)
    case_no = args.case_no or ""
    preserve_no = args.preserve_no
    court_text, court_blue = resolve_court(case_no, args.court)
    reason_wd, reason_wd_blue = resolve_reason("申请人与被申请人已付清款项", args.reason)
    reason_un, reason_un_blue = resolve_reason("被申请人已履行完毕", args.reason)

    casename = derive_casename(args.input, args.name)
    # 后续输出按案件名称生成子文件夹，避免不同案件文书混在同一目录
    out_dir = os.path.join(args.output_dir, casename)
    os.makedirs(out_dir, exist_ok=True)

    meta = {
        "casename": casename,
        "cause": cause,
        "cause_auto": cause_auto,
        "types": types,
        "plaintiff": plaintiff["main"],
        "plaintiff_type": plaintiff["type"],
        "plaintiff_suffix": plaintiff["suffix"],
        "defendants": [d["main"] for d in defendants],
        "defendant_types": [d["type"] for d in defendants],
    }
    if need_amount:
        meta["amount"] = amount
        meta["defendant_ref"] = ref

    # 网络查控申请书
    if "check" in types:
        chk_shixiang = (f"请求通过网络查控系统查询并保全{ref}{amount}元的银行存款"
                        f"或者被申请人同等价值的其他财产。")
        chk_liyou = (f"申请人诉{ref}{cause}一案，申请人已向贵院申请财产保全，"
                     f"为了维护申请人的合法权益，确保本案将来的生效判决得以执行，"
                     f"现依据《最高人民法院关于人民法院办理财产保全案件若干问题的规定》"
                     f"第十一条之规定，请求贵院通过网络查控被申请人的财产并保全，请求予以准许。")
        chk_path = os.path.join(out_dir, f"网络查控申请书 - {casename}.docx")
        build_doc("网络查控申请书", plaintiff, defendants, chk_shixiang, chk_liyou,
                  include_legal_rep=True).save(chk_path)
        meta["查控申请书"] = chk_path

    # 财产保全申请书
    if "bao" in types:
        bao_shixiang = (f"请求人民法院依法冻结{ref}银行账户存款{amount}元"
                        f"或查封、扣押{ref}相当于{amount}元的财产。")
        bao_tail = ("鉴于被申请人存在不诚信的行为，为防止被申请人转移、隐匿财产，"
                    "使法院将来作出的判决或调解难以得到执行，故申请人依法申请对被申请人的"
                    "财产予以保全，如保全错误，申请人愿意承担由此给被申请人造成的损失。")
        bao_paras = clean_reason_paragraphs(full_reason)
        if bao_paras:
            last = bao_paras[-1]
            sep = "" if last.endswith(("。", "；")) else "。"
            bao_paras[-1] = last + sep + bao_tail
        else:
            bao_paras = [bao_tail]
        bao_liyou = "\n".join(bao_paras)
        bao_path = os.path.join(out_dir, f"财产保全申请书 - {casename}.docx")
        build_doc("财产保全申请书", plaintiff, defendants, bao_shixiang, bao_liyou,
                  include_legal_rep=False).save(bao_path)
        meta["保全申请书"] = bao_path

    # 撤诉申请书
    if "withdraw" in types:
        if len(defendants) == 1:
            def_name = extract_party_name(defendants[0]["main"], "被告")
            wd_shixiang = f"撤回对被申请人{def_name}的起诉。"
        else:
            wd_shixiang = "撤回对被申请人的起诉。"
        preserve_part = f"，保全案件号为：{preserve_no}" if preserve_no else ""
        wd_segs = [
            ("申请人与被申请人", None),
            (cause, None),
            ("一案，已经贵院立案受理，案号为：", None),
            (case_no, None),
            (preserve_part, None),
            ("，现", None),
            (reason_wd, RGBColor(0, 0, 255) if reason_wd_blue else None),
            ("，根据相关法律规定，现申请人特向贵院申请撤回对被申请人的起诉，望准许。", None),
        ]
        wd_path = os.path.join(out_dir, f"撤诉申请书 - {casename}.docx")
        build_generic_doc("撤诉申请书", plaintiff, defendants, wd_shixiang, wd_segs,
                          court_text, court_blue).save(wd_path)
        meta["撤诉申请书"] = wd_path

    # 解除保全申请书
    if "unseal" in types:
        un_shixiang = "申请解除对被申请人的财产保全措施。"
        preserve_part = f"，保全案件号为：{preserve_no}" if preserve_no else ""
        un_segs = [
            ("申请人与被申请人", None),
            (cause, None),
            ("一案，已经贵院立案受理，案号为：", None),
            (case_no, None),
            (preserve_part, None),
            ("，申请人已向贵院申请财产保全，现", None),
            (reason_un, RGBColor(0, 0, 255) if reason_un_blue else None),
            ("，申请人申请解除对被申请人的财产保全措施，请求贵院予以准许！", None),
        ]
        un_path = os.path.join(out_dir, f"解除保全申请书 - {casename}.docx")
        build_generic_doc("解除保全申请书", plaintiff, defendants, un_shixiang, un_segs,
                          court_text, court_blue).save(un_path)
        meta["解除保全申请书"] = un_path

    print(json.dumps(meta, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
