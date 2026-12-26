# -*- coding: utf-8 -*-
"""
法律文书 Markdown -> docx 生成器  (v13.2)
适用：民事起诉状、上诉状、答辩状、再审申请书、代理意见
依赖：pip install python-docx

==================== Markdown 标记约定 ====================
  # 标题            一级标题（宋体小三加粗居中，单倍行距，段前0段后1）
  ## 标题           顶格加粗小标题（诉讼请求/事实与理由/上诉请求/再审请求/答辩意见…）段前1段后0
  ### 标题          二级标题（加粗、顶格、段前1段后0）
  #### 标题         三级标题（加粗、缩进2、段前0.5段后0）
  ##### 标题        四级标题（加粗、缩进2、段前0段后0）
  @@身份行          诉讼参加人身份行（顶格、段前1段后0，身份词加粗）
  @从属行           诉讼参加人从属行（顶格、段前0段后0）
  @案由：XXX        案由（顶格、段前1段后0）
  @简述：XXX        案情简述（缩进2、段前1段后0）
  普通行            正文（五类文书统一缩进2、段前0段后0）
  综上…            自动识别：加粗、缩进2、段前1段后0
  此致/××法院/落款人/日期  自动识别
==========================================================
"""
import argparse
import re
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

SIZE = {"小三": Pt(15), "小四": Pt(12), "小五": Pt(9)}
F_TITLE = "宋体"
F_BODY = "方正仿宋_GB2312"
F_HEAD = "仿宋_GB2312"
F_EN = "Times New Roman"

LINE = Pt(22)          # 固定行距 22 磅
INDENT2 = 2            # 缩进 2 字符

# 诉状类文书（正文段前0.5段后0）；代理意见正文段前0段后0
PLEADING_TYPES = ("民事起诉状", "上诉状", "答辩状", "再审申请书")
HEADER_DOCS = ("代理意见",)   # 仅代理意见有页眉

# 诉讼参加人身份词（长词优先）
PARTY_HEAD = [
    "再审申请人", "再审被申请人", "申请执行人", "被执行人",
    "原审原告", "原审被告", "原审第三人",
    "被申请人", "上诉人", "被上诉人", "答辩人", "被答辩人",
    "原告一", "原告二", "被告一", "被告二",
    "原告", "被告", "第三人", "案外人",
]

# 落款（具状人等）
SIGN_RE = ("具状人：", "提交人：", "答辩人：", "被答辩人：",
           "再审申请人：", "再审被申请人：", "上诉人：", "被上诉人：",
           "申请人：", "被申请人：", "代理人：", "委托代理人：",
           "年　月　日", "年月日", "年 月 日")


def is_sign(text):
    return any(text.startswith(k) for k in SIGN_RE)


DATE_RE = re.compile(
    r'[〇零一二三四五六七八九十]{2,4}年[一二三四五六七八九十]{1,2}月[一二三四五六七八九十]{1,3}日'
    r'|\d{4}年\d{1,2}月\d{1,2}日'
    r'|\d{4}[-/.]\d{1,2}[-/.]\d{1,2}'
    r'|年\s*月\s*日'
)


def is_date(text):
    return bool(DATE_RE.fullmatch(text.strip()))


def normalize(text):
    text = text.replace("(", "（").replace(")", "）")
    text = re.sub(r"(?<=\d)\s*x\s*(?=\d)", "×", text)
    # 半角冒号紧跟中文时转全角（保留数字时间等场景不动）
    text = re.sub(r"(?<=[\u4e00-\u9fa5]):", "：", text)
    return text


def set_run(run, cn_font, size, bold=False):
    run.font.size = size
    run.bold = bold
    run.font.name = F_EN              # 西文/数字 -> Times New Roman
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn("w:eastAsia"), cn_font)   # 中文 -> 正文字体


def _set_spacing_lines(p, before_lines=0, after_lines=0):
    """段前段后以“行”为单位（1/100 行）。
    行单位非 0 时只写行、不写磅值，避免 WPS 把“行”读成“磅”；
    行单位为 0 时，额外显式写 0 磅，压制 WPS/样式默认的段后（如 10 磅）。"""
    pPr = p._p.get_or_add_pPr()
    sp = pPr.find(qn("w:spacing"))
    if sp is None:
        sp = OxmlElement("w:spacing")
        pPr.append(sp)
    sp.set(qn("w:beforeLines"), str(int(before_lines * 100)))
    sp.set(qn("w:afterLines"), str(int(after_lines * 100)))
    # 段前：为 0 就写 0 磅压默认；非 0 则删磅值只留行单位
    if before_lines == 0:
        sp.set(qn("w:before"), "0")
    elif sp.get(qn("w:before")) is not None:
        del sp.attrib[qn("w:before")]
    # 段后：为 0 就写 0 磅压默认（解决“段后 10 磅”）；非 0 则删磅值只留行单位
    if after_lines == 0:
        sp.set(qn("w:after"), "0")
    elif sp.get(qn("w:after")) is not None:
        del sp.attrib[qn("w:after")]


def _set_indent_chars(p, first_chars=0, left_chars=0):
    """用“字符”单位设置缩进，避免 WPS 显示成毫米。"""
    pPr = p._p.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    ind.set(qn("w:firstLineChars"), str(int(first_chars * 100)))
    ind.set(qn("w:firstLine"), str(int(first_chars * 240)))
    ind.set(qn("w:leftChars"), str(int(left_chars * 100)))
    ind.set(qn("w:left"), str(int(left_chars * 240)))


def _disable_grid(p):
    pPr = p._p.get_or_add_pPr()
    for tag in ("w:snapToGrid", "w:adjustRightInd"):
        el = pPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            pPr.append(el)
        el.set(qn("w:val"), "0")


def _disable_section_grid(section):
    sectPr = section._sectPr
    docGrid = sectPr.find(qn("w:docGrid"))
    if docGrid is None:
        docGrid = OxmlElement("w:docGrid")
        sectPr.append(docGrid)
    docGrid.set(qn("w:type"), "default")
    docGrid.set(qn("w:linePitch"), "0")
    docGrid.set(qn("w:charSpace"), "0")


def add_para(doc, text, cn_font=F_BODY, size=SIZE["小四"], bold=False,
             align=WD_ALIGN_PARAGRAPH.LEFT, indent_chars=0,
             line_rule=WD_LINE_SPACING.EXACTLY, line=LINE,
             before_lines=0, after_lines=0):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = align
    if line_rule is not None:
        pf.line_spacing_rule = line_rule
    if line is not None:
        pf.line_spacing = line
    run = p.add_run(normalize(text))
    set_run(run, cn_font, size, bold)
    _disable_grid(p)
    if indent_chars:
        _set_indent_chars(p, first_chars=indent_chars)
    _set_spacing_lines(p, before_lines, after_lines)
    return p


def add_party_identity(doc, text):
    """身份行：顶格、段前1段后0、身份词加粗。"""
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = LINE
    _disable_grid(p)
    _set_spacing_lines(p, 1, 0)
    first = normalize(text.strip())
    bold_word = None
    for role in PARTY_HEAD:
        if first.startswith(role):
            bold_word = role
            break
    if bold_word:
        r1 = p.add_run(bold_word)
        set_run(r1, F_BODY, SIZE["小四"], bold=True)
        r2 = p.add_run(first[len(bold_word):])
        set_run(r2, F_BODY, SIZE["小四"], bold=False)
    else:
        r = p.add_run(first)
        set_run(r, F_BODY, SIZE["小四"], bold=False)
    return p


def add_party_sub(doc, text):
    """从属行：顶格、段前0段后0、不加粗。"""
    return add_para(doc, text, indent_chars=0, before_lines=0, after_lines=0)


def add_page_number(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    def field(instr):
        a = OxmlElement("w:fldChar"); a.set(qn("w:fldCharType"), "begin")
        b = OxmlElement("w:instrText"); b.set(qn("xml:space"), "preserve"); b.text = instr
        c = OxmlElement("w:fldChar"); c.set(qn("w:fldCharType"), "end")
        return [a, b, c]
    r = paragraph.add_run("第 "); set_run(r, F_BODY, SIZE["小五"])
    for el in field("PAGE"): r._r.append(el)
    r2 = paragraph.add_run(" 页 共 "); set_run(r2, F_BODY, SIZE["小五"])
    for el in field("NUMPAGES"): r2._r.append(el)
    r3 = paragraph.add_run(" 页"); set_run(r3, F_BODY, SIZE["小五"])


def clear_header_border(header):
    p = header.paragraphs[0]
    pPr = p._p.get_or_add_pPr()
    for el in pPr.findall(qn("w:pBdr")):
        pPr.remove(el)


def add_header_line(header, party, case, section):
    from docx.enum.text import WD_TAB_ALIGNMENT
    clear_header_border(header)
    usable = section.page_width - section.left_margin - section.right_margin
    p = header.paragraphs[0]
    p.text = ""
    p.paragraph_format.tab_stops.add_tab_stop(usable - Cm(0.1), WD_TAB_ALIGNMENT.RIGHT)
    run = p.add_run(party + "\t" + case)
    set_run(run, F_HEAD, SIZE["小五"])
    _disable_grid(p)
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "000000")
    pBdr.append(bottom)
    pPr.append(pBdr)


def render_body_line(doc, body, doc_type):
    """普通行分派：案由 / 综上 / 尊敬的（称呼） / 此致 / 法院 / 落款 / 日期 / 正文。"""
    if body.startswith("案由"):
        add_para(doc, body, bold=True, indent_chars=0, before_lines=1, after_lines=0)
    elif body.startswith("综上"):
        add_para(doc, body, bold=True, indent_chars=INDENT2,
                 before_lines=1, after_lines=0)
    elif body.startswith("尊敬的"):
        add_para(doc, body, bold=True, indent_chars=0,
                 before_lines=0, after_lines=0)
    elif body.startswith("此致"):
        add_para(doc, body, bold=True, indent_chars=INDENT2,
                 before_lines=1, after_lines=0)
    elif body.endswith("人民法院") or body.endswith("法院"):
        add_para(doc, body, bold=True, indent_chars=0,
                 before_lines=1, after_lines=0)
    elif is_date(body):
        p = add_para(doc, body, bold=True, indent_chars=0,
                     align=WD_ALIGN_PARAGRAPH.RIGHT,
                     before_lines=0, after_lines=0)
        p.paragraph_format.right_indent = Cm(0)
        _set_spacing_lines(p, 0.5, 0)
    elif is_sign(body):
        p = add_para(doc, body, bold=True, indent_chars=0,
                     align=WD_ALIGN_PARAGRAPH.RIGHT,
                     before_lines=1, after_lines=0)
        p.paragraph_format.right_indent = Cm(0)
        # 日期段前改为0.5
        if any(body.startswith(k) for k in ("年　月　日", "年月日", "年 月 日")):
            _set_spacing_lines(p, 0.5, 0)
    else:
        # 正文：诉状类与代理意见统一段前0段后0
        # （原诉状类为段前0.5，按需求改为0；段后由 _set_spacing_lines 强制写0磅，压制WPS默认10磅）
        add_para(doc, body, indent_chars=INDENT2, before_lines=0, after_lines=0)


def render(doc, level, body, doc_type):
    if level == 1:
        add_para(doc, body, cn_font=F_TITLE, size=SIZE["小三"], bold=True,
                 align=WD_ALIGN_PARAGRAPH.CENTER, indent_chars=0,
                 line_rule=WD_LINE_SPACING.SINGLE, line=None,
                 before_lines=0, after_lines=1)
    elif level == 2:
        # 顶格加粗小标题：诉状类段后0.5；代理意见段后0
        after = 0 if doc_type == "代理意见" else 0.5
        add_para(doc, body, bold=True, indent_chars=0,
                 before_lines=1, after_lines=after)
    elif level == 3:
        # 二级标题：加粗、顶格、段前1段后0
        add_para(doc, body, bold=True, indent_chars=0,
                 before_lines=1, after_lines=0)
    elif level == 4:
        # 三级标题：加粗、缩进2、段前0.5段后0
        add_para(doc, body, bold=True, indent_chars=INDENT2,
                 before_lines=0.5, after_lines=0)
    elif level == 5:
        # 四级标题：加粗、缩进2、段前0段后0
        add_para(doc, body, bold=True, indent_chars=INDENT2,
                 before_lines=0, after_lines=0)
    else:
        render_body_line(doc, body, doc_type)


def build(md_path, out_path, doc_type, party=None, case=None):
    doc = Document()
    sec = doc.sections[0]
    # 纸张 A4
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    # 页边距：代理意见上 2.44cm、下 3.24cm；其余四类上下均 2.54cm；左右均 3.18cm
    if doc_type == "代理意见":
        sec.top_margin = Cm(2.44)
        sec.bottom_margin = Cm(3.24)
    else:
        sec.top_margin = Cm(2.54)
        sec.bottom_margin = Cm(2.54)
    sec.left_margin = Cm(3.18)
    sec.right_margin = Cm(3.18)

    _disable_section_grid(sec)
    add_page_number(sec.footer.paragraphs[0])

    if doc_type in HEADER_DOCS:
        add_header_line(sec.header, party or"", case or "", sec)
    else:
        clear_header_border(sec.header)

    lines = [raw.rstrip() for raw in open(md_path, encoding="utf-8").read().splitlines()]
    i = 0
    while i < len(lines):
        s = lines[i]
        if not s.strip():
            i += 1
            continue
        if s.startswith("@@"):
            add_party_identity(doc, s[2:])
            i += 1
            continue
        if s.startswith("@从属") or s.startswith("@-"):
            add_party_sub(doc, re.sub(r"^@(从属|-)\s*", "", s))
            i += 1
            continue
        if s.startswith("@案由"):
            add_para(doc, re.sub(r"^@案由\s*[:：]?\s*", "", s),
                     bold=True, indent_chars=0, before_lines=1, after_lines=0)
            i += 1
            continue
        if s.startswith("@简述"):
            add_para(doc, re.sub(r"^@简述\s*[:：]?\s*", "", s),
                     indent_chars=INDENT2, before_lines=1, after_lines=0)
            i += 1
            continue
        m = re.match(r"^(#{1,5})\s+(.*)$", s)
        if m:
            level = len(m.group(1))
            body = m.group(2).strip()
        else:
            level = 0
            body = s.strip()
        render(doc, level, body, doc_type)
        i += 1

    doc.save(out_path)
    print(f"已生成: {out_path}")
    print("提示：方正仿宋_GB2312 为 WPS 字体，建议用 WPS 打开或另存 PDF 交付。")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("md")
    ap.add_argument("out")
    ap.add_argument("--type", required=True,
                    choices=["民事起诉状", "上诉状", "答辩状", "再审申请书", "代理意见"])
    ap.add_argument("--party", default=None)
    ap.add_argument("--case", default=None)
    args = ap.parse_args()
    build(args.md, args.out, args.type, args.party, args.case)
