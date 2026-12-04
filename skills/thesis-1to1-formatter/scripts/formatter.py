"""
1:1 高校论文 Word (.docx) 排版引擎与模板规范解析器
包含：
1. 1:1 复刻「高等学历继续教育本科毕业论文（文科类）」完整引擎（封面校徽+信息表、自动目录域、摘要罗马页码、正文阿拉伯页码、中英文混排 Times New Roman、文内引用上标、仿宋五号参考文献、致谢与附录）
2. 通用 JSON 模板排版引擎与学校 .docx 模板自动解析器
3. 支持作为独立命令行脚本运行：python3 formatter.py draft.md output.docx
"""

from __future__ import annotations

import argparse
import copy
import json
import re
from pathlib import Path
from typing import Any, Dict, List, Optional

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

APP_DIR = Path(__file__).resolve().parent
ASSETS_DIR = APP_DIR / "assets"

CN_FONT_SIZES: Dict[str, float] = {
    "初号": 42.0,
    "小初": 36.0,
    "一号": 26.0,
    "小一": 24.0,
    "二号": 22.0,
    "小二": 18.0,
    "三号": 16.0,
    "小三": 15.0,
    "四号": 14.0,
    "小四": 12.0,
    "五号": 10.5,
    "小五": 9.0,
    "六号": 7.5,
    "小六": 6.5,
    "七号": 5.5,
    "八号": 5.0,
}

ALIGN_MAP = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}

DEFAULT_TEMPLATES: List[Dict[str, Any]] = [
    {
        "id": "gx_liberal_arts_undergrad",
        "name": "高等学历继续教育本科毕业论文（文科类 · 1:1复刻）",
        "school": "文科类官方格式模板（已按上传模板 1:1 复刻）",
        "engine": "liberal_arts_1to1",
        "description": (
            "1:1 复刻上传的《论文初稿、定稿写作格式模板（文科类）》：A4 页边距上2.54/下2.54/左2.50/右2.00cm；"
            "含校徽封面与信息表、自动目录页；中英文摘要节用大写罗马页码（Ⅰ, Ⅱ），正文节用阿拉伯数字页码（1, 2, 3）；"
            "一级黑体加粗小三居中、二级黑体加粗四号、三级黑体加粗小四、正文宋体小四+Times New Roman 固定值20磅段前段后各一行；"
            "参考文献仿宋五号固定值20磅；致谢同正文。"
        ),
        "page": {
            "width_cm": 21.0,
            "height_cm": 29.7,
            "margin_top_cm": 2.54,
            "margin_bottom_cm": 2.54,
            "margin_left_cm": 2.50,
            "margin_right_cm": 2.00,
            "header_text": "",
            "different_first_page": False,
            "footer_page_number": True,
            "footer_align": "center",
            "footer_size_pt": 10.5,
        },
        "styles": {
            "title": {"font_cn": "黑体", "font_en": "Times New Roman", "size_pt": 16.0, "bold": True, "align": "center", "line_spacing_pt": 24.0},
            "abstract_title": {"font_cn": "黑体", "font_en": "Times New Roman", "size_pt": 15.0, "bold": True, "align": "center", "line_spacing_pt": 20.0},
            "abstract_body": {"font_cn": "宋体", "font_en": "Times New Roman", "size_pt": 14.0, "bold": False, "align": "justify", "line_spacing_pt": 20.0, "first_line_indent_chars": 2},
            "h1": {"font_cn": "黑体", "font_en": "Times New Roman", "size_pt": 15.0, "bold": True, "align": "center", "space_before_lines": 0.0, "space_after_lines": 0.0, "line_spacing_pt": 20.0, "first_line_indent_chars": 0},
            "h2": {"font_cn": "黑体", "font_en": "Times New Roman", "size_pt": 14.0, "bold": True, "align": "left", "space_before_lines": 0.0, "space_after_lines": 0.0, "line_spacing_pt": 20.0, "first_line_indent_chars": 2, "blank_line_around": True},
            "h3": {"font_cn": "黑体", "font_en": "Times New Roman", "size_pt": 12.0, "bold": True, "align": "left", "space_before_lines": 0.0, "space_after_lines": 0.0, "line_spacing_multiple": 1.5, "first_line_indent_chars": 2},
            "body": {"font_cn": "宋体", "font_en": "Times New Roman", "size_pt": 12.0, "bold": False, "align": "justify", "space_before_lines": 1.0, "space_after_lines": 1.0, "line_spacing_pt": 20.0, "first_line_indent_chars": 2},
            "caption": {"font_cn": "楷体", "font_en": "Times New Roman", "size_pt": 12.0, "bold": False, "align": "center", "space_before_lines": 1.0, "space_after_lines": 0.0, "line_spacing_pt": 20.0, "first_line_indent_chars": 0},
            "reference": {"font_cn": "仿宋", "font_en": "Times New Roman", "size_pt": 10.5, "bold": False, "align": "justify", "space_before_pt": 0.0, "space_after_pt": 0.0, "line_spacing_pt": 20.0, "hanging_indent_chars": 0},
            "table": {"font_cn": "宋体", "font_en": "Times New Roman", "size_pt": 10.5, "three_line": True},
        },
    },
    {
        "id": "cn_undergrad_standard",
        "name": "通用本科毕业论文规范（国标/三线表）",
        "school": "通用高校本科标准版",
        "engine": "generic",
        "description": "A4 纸张，页边距上2.5/下2.5/左3.0/右2.5cm；正文宋体小四、Times New Roman、固定值20磅、首行缩进2字符；黑体分级标题；学术三线表与 GB/T 7714 参考文献悬挂缩进。",
        "page": {
            "width_cm": 21.0,
            "height_cm": 29.7,
            "margin_top_cm": 2.5,
            "margin_bottom_cm": 2.5,
            "margin_left_cm": 3.0,
            "margin_right_cm": 2.5,
            "header_text": "本科毕业论文（设计）",
            "header_font_cn": "宋体",
            "header_font_en": "Times New Roman",
            "header_size_pt": 9.0,
            "header_align": "center",
            "header_border_bottom": True,
            "different_first_page": True,
            "footer_page_number": True,
            "footer_align": "center",
            "footer_size_pt": 9.0,
        },
        "styles": {
            "title": {"font_cn": "黑体", "font_en": "Times New Roman", "size_pt": 18.0, "bold": True, "align": "center", "space_before_pt": 12.0, "space_after_pt": 18.0, "line_spacing_pt": 24.0, "first_line_indent_chars": 0},
            "abstract_title": {"font_cn": "黑体", "font_en": "Times New Roman", "size_pt": 15.0, "bold": True, "align": "center", "space_before_pt": 12.0, "space_after_pt": 12.0, "line_spacing_pt": 20.0, "first_line_indent_chars": 0},
            "h1": {"font_cn": "黑体", "font_en": "Times New Roman", "size_pt": 15.0, "bold": True, "align": "left", "space_before_pt": 18.0, "space_after_pt": 12.0, "line_spacing_pt": 22.0, "first_line_indent_chars": 0, "page_break_before": False},
            "h2": {"font_cn": "黑体", "font_en": "Times New Roman", "size_pt": 14.0, "bold": True, "align": "left", "space_before_pt": 12.0, "space_after_pt": 6.0, "line_spacing_pt": 20.0, "first_line_indent_chars": 0},
            "h3": {"font_cn": "黑体", "font_en": "Times New Roman", "size_pt": 12.0, "bold": True, "align": "left", "space_before_pt": 6.0, "space_after_pt": 6.0, "line_spacing_pt": 20.0, "first_line_indent_chars": 0},
            "body": {"font_cn": "宋体", "font_en": "Times New Roman", "size_pt": 12.0, "bold": False, "align": "justify", "space_before_pt": 0.0, "space_after_pt": 0.0, "line_spacing_pt": 20.0, "first_line_indent_chars": 2},
            "caption": {"font_cn": "宋体", "font_en": "Times New Roman", "size_pt": 10.5, "bold": True, "align": "center", "space_before_pt": 6.0, "space_after_pt": 6.0, "line_spacing_pt": 18.0, "first_line_indent_chars": 0},
            "reference": {"font_cn": "宋体", "font_en": "Times New Roman", "size_pt": 10.5, "bold": False, "align": "justify", "space_before_pt": 0.0, "space_after_pt": 2.0, "line_spacing_pt": 18.0, "hanging_indent_chars": 2},
            "table": {"font_cn": "宋体", "font_en": "Times New Roman", "size_pt": 10.5, "three_line": True},
        },
    },
]


def parse_size_pt(val: Any, default: float = 12.0) -> float:
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, str):
        s = val.strip()
        if s in CN_FONT_SIZES:
            return CN_FONT_SIZES[s]
        m = re.match(r"^([0-9]+(?:\.[0-9]+)?)", s)
        if m:
            return float(m.group(1))
    return default


def _set_run_font(
    run,
    font_cn: str,
    font_en: str,
    size_pt: float,
    bold: bool = False,
    italic: bool = False,
    superscript: bool = False,
):
    run.font.name = font_en
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.superscript = superscript
    run.font.color.rgb = RGBColor(0x00, 0x00, 0x00)
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), font_en)
    rFonts.set(qn("w:hAnsi"), font_en)
    rFonts.set(qn("w:cs"), font_en)
    rFonts.set(qn("w:eastAsia"), font_cn)
    rFonts.set(qn("w:hint"), "eastAsia")

    # Force explicit zh-CN eastAsia language so Word/WPS never falls back to Japanese/default fonts
    for old_lang in rPr.findall(qn("w:lang")):
        rPr.remove(old_lang)
    lang = OxmlElement("w:lang")
    lang.set(qn("w:val"), "en-US")
    lang.set(qn("w:eastAsia"), "zh-CN")
    rPr.append(lang)

    # Ensure pure black without themeColor
    for old_c in rPr.findall(qn("w:color")):
        rPr.remove(old_c)
    c_el = OxmlElement("w:color")
    c_el.set(qn("w:val"), "000000")
    rPr.append(c_el)


def _set_doc_defaults_zh(doc: Document):
    """将文档底层 docDefaults 设为中文 zh-CN + 宋体 + Times New Roman，与学校原模板一致"""
    styles_el = doc.styles.element
    dd = styles_el.find(qn("w:docDefaults"))
    if dd is None:
        dd = OxmlElement("w:docDefaults")
        styles_el.insert(0, dd)
    rPrDef = dd.find(qn("w:rPrDefault"))
    if rPrDef is None:
        rPrDef = OxmlElement("w:rPrDefault")
        dd.append(rPrDef)
    rPr = rPrDef.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        rPrDef.append(rPr)
    for old in rPr.findall(qn("w:rFonts")):
        rPr.remove(old)
    rf = OxmlElement("w:rFonts")
    rf.set(qn("w:ascii"), "Times New Roman")
    rf.set(qn("w:hAnsi"), "Times New Roman")
    rf.set(qn("w:eastAsia"), "宋体")
    rf.set(qn("w:cs"), "Times New Roman")
    rPr.insert(0, rf)
    for old_l in rPr.findall(qn("w:lang")):
        rPr.remove(old_l)
    lang = OxmlElement("w:lang")
    lang.set(qn("w:val"), "en-US")
    lang.set(qn("w:eastAsia"), "zh-CN")
    rPr.append(lang)


def _set_outline_level(p, level: int):
    """设置段落大纲级别 (0=一级标题, 1=二级标题, 2=三级标题)，使 Word 自动目录生效"""
    pPr = p._p.get_or_add_pPr()
    for old in pPr.findall(qn("w:outlineLvl")):
        pPr.remove(old)
    el = OxmlElement("w:outlineLvl")
    el.set(qn("w:val"), str(level))
    pPr.append(el)


def _configure_section_page(section, page: Dict[str, Any]):
    section.page_width = Cm(float(page.get("width_cm", 21.0)))
    section.page_height = Cm(float(page.get("height_cm", 29.7)))
    section.top_margin = Cm(float(page.get("margin_top_cm", 2.54)))
    section.bottom_margin = Cm(float(page.get("margin_bottom_cm", 2.54)))
    section.left_margin = Cm(float(page.get("margin_left_cm", 2.50)))
    section.right_margin = Cm(float(page.get("margin_right_cm", 2.00)))
    section.header_distance = Cm(1.5)
    section.footer_distance = Cm(1.75)


def _set_section_page_number(section, fmt: str = "decimal", start: int = 1, size_pt: float = 10.5):
    """为指定分节设置页码格式（upperRoman / decimal）与起始页码，并居中插入 PAGE 域"""
    sectPr = section._sectPr
    for old in sectPr.findall(qn("w:pgNumType")):
        sectPr.remove(old)
    pgNumType = OxmlElement("w:pgNumType")
    pgNumType.set(qn("w:fmt"), fmt)
    pgNumType.set(qn("w:start"), str(start))
    sectPr.append(pgNumType)

    section.footer.is_linked_to_previous = False
    fp = section.footer.paragraphs[0]
    fp.text = ""
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_page_number_field(fp, "Times New Roman", size_pt)


def _clear_section_footer(section):
    section.footer.is_linked_to_previous = False
    for p in section.footer.paragraphs:
        p.text = ""


def _add_page_number_field(p, font_en: str, size_pt: float):
    r1 = p.add_run()
    _set_run_font(r1, "宋体", font_en, size_pt)
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    r1._r.append(fld_begin)

    r2 = p.add_run()
    _set_run_font(r2, "宋体", font_en, size_pt)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    r2._r.append(instr)

    r3 = p.add_run()
    _set_run_font(r3, "宋体", font_en, size_pt)
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    r3._r.append(fld_sep)

    r4 = p.add_run("1")
    _set_run_font(r4, "宋体", font_en, size_pt)

    r5 = p.add_run()
    _set_run_font(r5, "宋体", font_en, size_pt)
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r5._r.append(fld_end)




def _configure_black_heading_styles(doc: Document, styles: Dict[str, Any]):
    """彻底清除 Word 默认蓝色主题样式（消除 AI/默认模板蓝色痕迹），将标题 1/2/3 与 Title 全部设为纯黑色 1:1 学校规范"""
    style_map = [
        ("Heading 1", styles.get("h1", {"font_cn": "黑体", "font_en": "Times New Roman", "size_pt": 15.0, "bold": True, "align": "center", "space_before_lines": 0.0, "space_after_lines": 0.0, "line_spacing_pt": 20.0, "first_line_indent_chars": 0}), 0),
        ("Heading 2", styles.get("h2", {"font_cn": "黑体", "font_en": "Times New Roman", "size_pt": 14.0, "bold": True, "align": "left", "space_before_lines": 1.0, "space_after_lines": 1.0, "line_spacing_pt": 20.0, "first_line_indent_chars": 2}), 1),
        ("Heading 3", styles.get("h3", {"font_cn": "黑体", "font_en": "Times New Roman", "size_pt": 12.0, "bold": True, "align": "left", "space_before_lines": 1.0, "space_after_lines": 1.0, "line_spacing_pt": 20.0, "first_line_indent_chars": 2}), 2),
        ("Title", styles.get("title", {"font_cn": "黑体", "font_en": "Times New Roman", "size_pt": 16.0, "bold": True, "align": "center", "line_spacing_pt": 24.0}), None),
    ]
    for sname, spec, lvl in style_map:
        if sname not in doc.styles:
            continue
        st = doc.styles[sname]
        font_cn = spec.get("font_cn", "黑体")
        font_en = spec.get("font_en", "Times New Roman")
        size_pt = parse_size_pt(spec.get("size_pt", 15.0))
        st.font.name = font_en
        st.font.size = Pt(size_pt)
        st.font.bold = bool(spec.get("bold", True))
        st.font.italic = False
        st.font.color.rgb = RGBColor(0x00, 0x00, 0x00)

        # Strip w:themeColor / w:themeShade / w:themeTint and force pure black 000000
        rPr = st._element.get_or_add_rPr()
        for old_c in rPr.findall(qn("w:color")):
            rPr.remove(old_c)
        c_el = OxmlElement("w:color")
        c_el.set(qn("w:val"), "000000")
        rPr.append(c_el)

        rf = rPr.find(qn("w:rFonts"))
        if rf is None:
            rf = OxmlElement("w:rFonts")
            rPr.insert(0, rf)
        for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
            if qn(attr) in rf.attrib:
                del rf.attrib[qn(attr)]
        rf.set(qn("w:ascii"), font_en)
        rf.set(qn("w:hAnsi"), font_en)
        rf.set(qn("w:cs"), font_en)
        rf.set(qn("w:eastAsia"), font_cn)

        # Configure paragraph properties on style itself (zero black dots + exact spacing)
        pPr = st._element.get_or_add_pPr()
        for tag in ("w:keepNext", "w:keepLines", "w:pageBreakBefore", "w:widowControl"):
            for old in pPr.findall(qn(tag)):
                pPr.remove(old)
            el = OxmlElement(tag)
            el.set(qn("w:val"), "0")
            pPr.append(el)
        if lvl is not None:
            for old in pPr.findall(qn("w:outlineLvl")):
                pPr.remove(old)
            ol = OxmlElement("w:outlineLvl")
            ol.set(qn("w:val"), str(lvl))
            pPr.append(ol)
        # Alignment
        for old_jc in pPr.findall(qn("w:jc")):
            pPr.remove(old_jc)
        jc = OxmlElement("w:jc")
        jc.set(qn("w:val"), spec.get("align", "left"))
        pPr.append(jc)
        # Spacing
        for old_sp in pPr.findall(qn("w:spacing")):
            pPr.remove(old_sp)
        sp = OxmlElement("w:spacing")
        bl = float(spec.get("space_before_lines", 1.0))
        al = float(spec.get("space_after_lines", 1.0))
        sp.set(qn("w:beforeLines"), str(int(round(bl * 100))))
        sp.set(qn("w:before"), str(int(round(bl * 312))))
        sp.set(qn("w:afterLines"), str(int(round(al * 100))))
        sp.set(qn("w:after"), str(int(round(al * 312))))
        sp.set(qn("w:line"), str(int(round(float(spec.get("line_spacing_pt", 20.0)) * 20))))
        sp.set(qn("w:lineRule"), "exact")
        pPr.append(sp)

def _configure_toc_styles(doc: Document):
    """按学校模板 1:1 配置自动目录样式：toc 1 小三黑体加粗 / toc 2 四号黑体加粗 / toc 3 小四黑体加粗，固定值 20 磅"""
    from docx.enum.style import WD_STYLE_TYPE
    toc_specs = [("toc 1", 15.0, 0), ("toc 2", 14.0, 14), ("toc 3", 12.0, 28)]
    for name, pt, left_pt in toc_specs:
        st = doc.styles[name] if name in doc.styles else doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        st.font.name = "Times New Roman"
        st.font.size = Pt(pt)
        st.font.bold = True
        st.font.color.rgb = RGBColor(0x00, 0x00, 0x00)
        rPr = st._element.get_or_add_rPr()
        rf = rPr.find(qn("w:rFonts"))
        if rf is None:
            rf = OxmlElement("w:rFonts")
            rPr.insert(0, rf)
        rf.set(qn("w:ascii"), "Times New Roman")
        rf.set(qn("w:hAnsi"), "Times New Roman")
        rf.set(qn("w:eastAsia"), "黑体")
        pPr = st._element.get_or_add_pPr()
        for old in pPr.findall(qn("w:spacing")):
            pPr.remove(old)
        sp = OxmlElement("w:spacing")
        sp.set(qn("w:line"), "400")
        sp.set(qn("w:lineRule"), "exact")
        sp.set(qn("w:before"), "0")
        sp.set(qn("w:after"), "0")
        pPr.append(sp)
        if left_pt > 0:
            st.paragraph_format.left_indent = Pt(left_pt)

def _build_wps_toc_sdt() -> OxmlElement:
    """构建 Word & WPS 原生识别的标准自动目录控件 (<w:sdt> Table of Contents)，点击「更新目录」可直接刷新"""
    sdt = parse_xml(
        f'<w:sdt {nsdecls("w")}>'
        f'  <w:sdtPr>'
        f'    <w:docPartObj>'
        f'      <w:docPartGallery w:val="Table of Contents"/>'
        f'      <w:docPartUnique/>'
        f'    </w:docPartObj>'
        f'  </w:sdtPr>'
        f'  <w:sdtContent>'
        f'    <w:p>'
        f'      <w:pPr><w:spacing w:line="400" w:lineRule="exact"/></w:pPr>'
        f'      <w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        f'      <w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r>'
        f'      <w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        f'      <w:r>'
        f'        <w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体" w:hint="eastAsia"/><w:sz w:val="24"/></w:rPr>'
        f'        <w:t>（在 Word / WPS 中点击「引用 → 更新目录」或右键「更新域」即可一键生成并同步最新页码）</w:t>'
        f'      </w:r>'
        f'      <w:r><w:fldChar w:fldCharType="end"/></w:r>'
        f'    </w:p>'
        f'  </w:sdtContent>'
        f'</w:sdt>'
    )
    return sdt


def _add_toc_field(doc: Document):
    """插入 Word/WPS 原生自动目录控件，并开启打开时自动更新域"""
    doc._element.body.append(_build_wps_toc_sdt())
    settings = doc.settings.element
    if settings.find(qn("w:updateFields")) is None:
        uf = OxmlElement("w:updateFields")
        uf.set(qn("w:val"), "true")
        settings.append(uf)


def _clear_black_dots(p):
    """彻底清除 Word/WPS 段落左侧的「小黑点」(▪)：显式关闭段中不分页、与下段同页、段前分页、孤行控制"""
    pPr = p._p.get_or_add_pPr()
    for tag in ("w:keepNext", "w:keepLines", "w:pageBreakBefore", "w:widowControl", "w:suppressLineNumbers"):
        for old in pPr.findall(qn(tag)):
            pPr.remove(old)
        el = OxmlElement(tag)
        el.set(qn("w:val"), "0")
        pPr.append(el)


def _apply_paragraph_style(p, spec: Dict[str, Any]):
    """精细控制行间距（固定值磅/倍数）、段前段后（精确到“行”与“磅”）、首行缩进（精确到“字符”），并彻底去除小黑点"""
    p.alignment = ALIGN_MAP.get(spec.get("align", "left"), WD_ALIGN_PARAGRAPH.LEFT)
    _clear_black_dots(p)

    pPr = p._p.get_or_add_pPr()
    for old_sp in pPr.findall(qn("w:spacing")):
        pPr.remove(old_sp)
    sp = OxmlElement("w:spacing")

    # 段前（优先使用“行”单位 beforeLines，1行=100）
    if "space_before_lines" in spec:
        bl = float(spec["space_before_lines"])
        sp.set(qn("w:beforeLines"), str(int(round(bl * 100))))
        sp.set(qn("w:before"), str(int(round(bl * 312))))
    else:
        sb_pt = float(spec.get("space_before_pt", 0))
        sp.set(qn("w:before"), str(int(round(sb_pt * 20))))
        if sb_pt > 0:
            sp.set(qn("w:beforeLines"), str(int(round((sb_pt / 15.6) * 100))))
        else:
            sp.set(qn("w:beforeLines"), "0")

    # 段后（优先使用“行”单位 afterLines，1行=100）
    if "space_after_lines" in spec:
        al = float(spec["space_after_lines"])
        sp.set(qn("w:afterLines"), str(int(round(al * 100))))
        sp.set(qn("w:after"), str(int(round(al * 312))))
    else:
        sa_pt = float(spec.get("space_after_pt", 0))
        sp.set(qn("w:after"), str(int(round(sa_pt * 20))))
        if sa_pt > 0:
            sp.set(qn("w:afterLines"), str(int(round((sa_pt / 15.6) * 100))))
        else:
            sp.set(qn("w:afterLines"), "0")

    # 行间距：固定值（磅）或倍数
    ls_mult = spec.get("line_spacing_multiple")
    ls_pt = float(spec.get("line_spacing_pt", 20.0))
    if ls_mult:
        sp.set(qn("w:line"), str(int(round(float(ls_mult) * 240))))
        sp.set(qn("w:lineRule"), "auto")
    elif ls_pt > 0:
        sp.set(qn("w:line"), str(int(round(ls_pt * 20))))
        sp.set(qn("w:lineRule"), "exact")
    pPr.append(sp)

    # 缩进（精确写入 firstLineChars，Word 段落设置直接显示“2 字符”）
    for old_ind in pPr.findall(qn("w:ind")):
        pPr.remove(old_ind)
    ind = OxmlElement("w:ind")
    size_pt = parse_size_pt(spec.get("size_pt", 12.0))
    indent_chars = float(spec.get("first_line_indent_chars", 0))
    hanging_chars = float(spec.get("hanging_indent_chars", 0))

    if hanging_chars > 0:
        twips = int(round(hanging_chars * size_pt * 20))
        ind.set(qn("w:left"), str(twips))
        ind.set(qn("w:leftChars"), str(int(round(hanging_chars * 100))))
        ind.set(qn("w:hanging"), str(twips))
        ind.set(qn("w:hangingChars"), str(int(round(hanging_chars * 100))))
    elif indent_chars > 0:
        twips = int(round(indent_chars * size_pt * 20))
        ind.set(qn("w:firstLine"), str(twips))
        ind.set(qn("w:firstLineChars"), str(int(round(indent_chars * 100))))
    else:
        ind.set(qn("w:firstLine"), "0")
        ind.set(qn("w:firstLineChars"), "0")
    pPr.append(ind)


def _add_bookmark(p, bm_name: str, bm_id: int):
    """在参考文献段落插入 Word 书签，供正文上标引用点击跳转"""
    bm_start = OxmlElement("w:bookmarkStart")
    bm_start.set(qn("w:id"), str(bm_id))
    bm_start.set(qn("w:name"), bm_name)
    bm_end = OxmlElement("w:bookmarkEnd")
    bm_end.set(qn("w:id"), str(bm_id))
    p._p.insert(1 if p._p.find(qn("w:pPr")) is not None else 0, bm_start)
    p._p.append(bm_end)


def _add_internal_citation_link(p, text: str, anchor: str, font_cn: str, font_en: str, size_pt: float):
    """创建纯黑无下划线、可 Ctrl+点击跳转至参考文献的内部超链接上标 [1]"""
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("w:anchor"), anchor)
    hl.set(qn("w:history"), "1")

    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rf = OxmlElement("w:rFonts")
    rf.set(qn("w:ascii"), font_en)
    rf.set(qn("w:hAnsi"), font_en)
    rf.set(qn("w:cs"), font_en)
    rf.set(qn("w:eastAsia"), font_cn)
    rf.set(qn("w:hint"), "eastAsia")
    rPr.append(rf)

    c = OxmlElement("w:color")
    c.set(qn("w:val"), "000000")
    rPr.append(c)

    u = OxmlElement("w:u")
    u.set(qn("w:val"), "none")
    rPr.append(u)

    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(round(size_pt * 2))))
    szCs = OxmlElement("w:szCs")
    szCs.set(qn("w:val"), str(int(round(size_pt * 2))))
    rPr.append(sz)
    rPr.append(szCs)

    va = OxmlElement("w:vertAlign")
    va.set(qn("w:val"), "superscript")
    rPr.append(va)

    r.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    r.append(t)
    hl.append(r)
    p._p.append(hl)


def _add_formatted_runs(p, text: str, spec: Dict[str, Any], auto_cite_sup: bool = False):
    font_cn = spec.get("font_cn", "宋体")
    font_en = spec.get("font_en", "Times New Roman")
    size_pt = parse_size_pt(spec.get("size_pt", 12.0))
    base_bold = bool(spec.get("bold", False))

    text = text.replace("\u3000", "  ")
    pattern = r"(\*\*.*?\*\*|\*[^*]+?\*|\[\d+(?:[-,]\d+)*\])" if auto_cite_sup else r"(\*\*.*?\*\*|\*[^*]+?\*)"
    tokens = re.split(pattern, text)
    for tok in tokens:
        if not tok:
            continue
        if auto_cite_sup and re.match(r"^\[(\d+)(?:[-,]\d+)*\]$", tok):
            first_num = re.match(r"^\[(\d+)", tok).group(1)
            _add_internal_citation_link(p, tok, f"ref_{first_num}", font_cn, font_en, size_pt)
        elif tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            r = p.add_run(tok[2:-2])
            _set_run_font(r, font_cn, font_en, size_pt, bold=True)
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = p.add_run(tok[1:-1])
            _set_run_font(r, font_cn, font_en, size_pt, bold=base_bold, italic=True)
        else:
            r = p.add_run(tok)
            _set_run_font(r, font_cn, font_en, size_pt, bold=base_bold)


def _set_header_bottom_border(p):
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="6" w:space="4" w:color="000000"/>'
        f"</w:pBdr>"
    )
    pPr.append(pBdr)


def _style_three_line_table(table, spec: Dict[str, Any]):
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    font_cn = spec.get("font_cn", "宋体")
    font_en = spec.get("font_en", "Times New Roman")
    size_pt = parse_size_pt(spec.get("size_pt", 10.5))
    three_line = bool(spec.get("three_line", True))

    tblPr = table._tbl.tblPr
    for existing in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(existing)

    if three_line:
        borders = parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            f'  <w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
            f'  <w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
            f'  <w:left w:val="none"/><w:right w:val="none"/>'
            f'  <w:insideH w:val="none"/><w:insideV w:val="none"/>'
            f"</w:tblBorders>"
        )
    else:
        borders = parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            f'  <w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            f'  <w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            f'  <w:left w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            f'  <w:right w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            f'  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            f"</w:tblBorders>"
        )
    tblPr.append(borders)

    for row_idx, row in enumerate(table.rows):
        for cell in row.cells:
            tcPr = cell._tc.get_or_add_tcPr()
            tcMar = parse_xml(
                f'<w:tcMar {nsdecls("w")}>'
                f'  <w:top w:w="60" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/>'
                f'  <w:left w:w="100" w:type="dxa"/><w:right w:w="100" w:type="dxa"/>'
                f"</w:tcMar>"
            )
            tcPr.append(tcMar)
            if three_line and row_idx == 0:
                tcBorders = parse_xml(
                    f'<w:tcBorders {nsdecls("w")}>'
                    f'  <w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
                    f"</w:tcBorders>"
                )
                tcPr.append(tcBorders)
            for p in cell.paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.space_before = Pt(2)
                p.paragraph_format.space_after = Pt(2)
                p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
                for run in p.runs:
                    _set_run_font(run, font_cn, font_en, size_pt, bold=False)


def _set_cell_bottom_border(cell, has_bottom: bool = True):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcBorders")):
        tcPr.remove(old)
    bottom_xml = '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>' if has_bottom else '<w:bottom w:val="none"/>'
    tcPr.append(
        parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            f'  <w:top w:val="none"/><w:left w:val="none"/><w:right w:val="none"/>'
            f"  {bottom_xml}"
            f"</w:tcBorders>"
        )
    )


def _parse_markdown_sections(markdown_text: str, paper_title_fallback: str) -> Dict[str, Any]:
    """将 Markdown 初稿拆解为：中文标题、英文标题、中文摘要、关键词、英文摘要、Keywords、正文行、参考文献、致谢、附录"""
    lines = markdown_text.splitlines()
    title_cn = ""
    title_en = ""
    cn_abs_lines: List[str] = []
    cn_keywords = ""
    en_abs_lines: List[str] = []
    en_keywords = ""
    body_lines: List[str] = []
    ref_lines: List[str] = []
    ack_lines: List[str] = []
    app_lines: List[str] = []

    mode = "pre"
    for raw in lines:
        s = raw.strip()
        if not s:
            if mode == "body":
                body_lines.append("")
            continue

        if s.startswith("# ") and not title_cn:
            title_cn = s[2:].strip()
            continue

        if re.match(r"^#{1,2}\s*(摘\s*要)\s*$", s):
            mode = "cn_abs"
            continue

        if re.match(r"^#{1,2}\s*(English\s+Title|英文题目)\s*[：:]?\s*(.*)$", s, re.I):
            m = re.match(r"^#{1,2}\s*(?:English\s+Title|英文题目)\s*[：:]?\s*(.*)$", s, re.I)
            if m and m.group(1).strip():
                title_en = m.group(1).strip()
            mode = "en_title"
            continue

        if re.match(r"^#{1,2}\s*Abstract\s*$", s, re.I):
            mode = "en_abs"
            continue

        if re.match(r"^#{1,2}\s*参考文献\s*$", s):
            mode = "refs"
            continue

        if re.match(r"^#{1,2}\s*致\s*谢\s*$", s):
            mode = "ack"
            continue

        if re.match(r"^#{1,2}\s*附\s*录.*$", s):
            mode = "app"
            continue

        # Any other ## starts main body
        if s.startswith("## ") and mode in {"pre", "cn_abs", "en_title", "en_abs"}:
            mode = "body"
            body_lines.append(raw)
            continue

        if mode == "cn_abs":
            m_kw = re.match(r"^(?:关键词|关键字)\s*[：:]\s*(.*)$", s)
            if m_kw:
                cn_keywords = re.sub(r"\s+", " ", re.sub(r"[；;、,，]+", " ", m_kw.group(1).strip())).strip()
            else:
                cn_abs_lines.append(s)
        elif mode == "en_title":
            if not title_en:
                title_en = s
        elif mode == "en_abs":
            m_ekw = re.match(r"^Keywords\s*[：:]\s*(.*)$", s, re.I)
            if m_ekw:
                en_keywords = re.sub(r"[；，,]+", "; ", m_ekw.group(1).strip())
            else:
                en_abs_lines.append(s)
        elif mode == "refs":
            ref_lines.append(s)
        elif mode == "ack":
            ack_lines.append(s)
        elif mode == "app":
            app_lines.append(s)
        else:
            mode = "body"
            body_lines.append(raw)

    return {
        "title_cn": title_cn or paper_title_fallback,
        "title_en": title_en,
        "cn_abs": cn_abs_lines,
        "cn_keywords": cn_keywords,
        "en_abs": en_abs_lines,
        "en_keywords": en_keywords,
        "body_lines": body_lines,
        "ref_lines": ref_lines,
        "ack_lines": ack_lines,
        "app_lines": app_lines,
    }


def _set_cover_para_spacing_align(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
    p.alignment = align
    pPr = p._p.get_or_add_pPr()
    for old_sp in pPr.findall(qn("w:spacing")):
        pPr.remove(old_sp)
    sp = OxmlElement("w:spacing")
    sp.set(qn("w:beforeLines"), "100")
    sp.set(qn("w:before"), "312")
    sp.set(qn("w:afterLines"), "0")
    sp.set(qn("w:after"), "0")
    sp.set(qn("w:line"), "240")
    sp.set(qn("w:lineRule"), "auto")
    pPr.append(sp)


def _fill_cell_preserve_style(cell, new_text: str, size_pt: float):
    """直接替换学校原模板封面单元格文本，统一两端对齐 + 段前1行，保留原单元格字体、字号、加粗与下划线"""
    p = cell.paragraphs[0]
    _clear_black_dots(p)
    _set_cover_para_spacing_align(p, WD_ALIGN_PARAGRAPH.JUSTIFY)
    if p.runs:
        # Keep the last non-empty styled run (in original template, run 0 is sometimes empty placeholder)
        styled_run = next((r for r in reversed(p.runs) if r.font.size or r.bold), p.runs[0])
        styled_run.text = str(new_text)
        _set_run_font(styled_run, "宋体", "Times New Roman", size_pt, bold=True)
        for r in list(p.runs):
            if r._r is not styled_run._r:
                r._r.getparent().remove(r._r)
    else:
        r = p.add_run(str(new_text))
        _set_run_font(r, "宋体", "Times New Roman", size_pt, bold=True)


def _fill_cover_page_from_base_template(doc: Document, title_cn: str, cover: Dict[str, Any]):
    """直接填充学校原版底模板的封面表格（Table 0），保证封面 100% 与学校原模板一模一样、永不乱版"""
    tbl = doc.tables[0]
    # Row 0: 题目 (18pt 宋体加粗)
    _fill_cell_preserve_style(tbl.rows[0].cells[1], title_cn, 18.0)
    # Row 1: 学院 (16pt 宋体加粗)
    _fill_cell_preserve_style(tbl.rows[1].cells[1], cover.get("college") or "继续教育学院", 16.0)
    # Row 2: 专业
    _fill_cell_preserve_style(tbl.rows[2].cells[1], cover.get("major") or "", 16.0)
    # Row 3: 年级
    _fill_cell_preserve_style(tbl.rows[3].cells[1], cover.get("grade") or "", 16.0)
    # Row 4: 学号
    _fill_cell_preserve_style(tbl.rows[4].cells[1], cover.get("student_id") or "", 16.0)
    # Row 5: 学生姓名
    _fill_cell_preserve_style(tbl.rows[5].cells[1], cover.get("student_name") or "", 16.0)
    # Row 6: 论文研究方向 (Row 6 merged cells: col 0-1 is label, col 2-4 is value)
    _fill_cell_preserve_style(tbl.rows[6].cells[2], cover.get("direction") or "", 16.0)
    # Row 7: 指导教师 (col 1) + 职称 (col 4)
    _fill_cell_preserve_style(tbl.rows[7].cells[1], cover.get("advisor") or "", 16.0)
    _fill_cell_preserve_style(tbl.rows[7].cells[4], cover.get("advisor_title") or "", 16.0)
    # 封面左侧标签全部两端对齐+段前1行，「职称」右对齐+段前1行
    for ri, row in enumerate(tbl.rows):
        _set_cover_para_spacing_align(row.cells[0].paragraphs[0], WD_ALIGN_PARAGRAPH.JUSTIFY)
        if ri == 7:
            _set_cover_para_spacing_align(row.cells[3].paragraphs[0], WD_ALIGN_PARAGRAPH.RIGHT)
    for row in tbl.rows:
        trPr = row._tr.get_or_add_trPr()
        for old_h in trPr.findall(qn("w:trHeight")):
            trPr.remove(old_h)
        trPr.append(parse_xml(f'<w:trHeight {nsdecls("w")} w:val="740" w:hRule="atLeast"/>'))


def format_liberal_arts_1to1(
    markdown_text: str,
    template: Dict[str, Any],
    output_path: Path,
    paper_title_fallback: str = "未命名论文",
    cover_meta: Optional[Dict[str, Any]] = None,
) -> Path:
    """直接以学校原版清理后的底模板（school_template_base.docx）为基础，1:1 复刻全篇排版"""
    base_tpl = ASSETS_DIR / "school_template_base.docx"
    doc = Document(str(base_tpl)) if base_tpl.exists() else Document()
    page = template.get("page", {})
    styles = template.get("styles", {})
    cover = cover_meta or {}

    parsed = _parse_markdown_sections(markdown_text, paper_title_fallback)
    title_cn = parsed["title_cn"]

    _set_doc_defaults_zh(doc)
    _configure_black_heading_styles(doc, styles)

    # ===== 分节 0：学校原版封面 + 目录（无页码）=====
    sec0 = doc.sections[0]
    _configure_section_page(sec0, page)
    _clear_section_footer(sec0)

    if doc.tables:
        _fill_cover_page_from_base_template(doc, title_cn, cover)

    # 目录页
    doc.add_page_break()
    p_toc_title = doc.add_paragraph()
    _clear_black_dots(p_toc_title)
    p_toc_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_toc_title.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    p_toc_title.paragraph_format.line_spacing = Pt(20.0)
    p_toc_title.paragraph_format.space_after = Pt(12.0)
    r_toc = p_toc_title.add_run("目  录")
    _set_run_font(r_toc, "黑体", "Times New Roman", 16.0, bold=True)
    _configure_toc_styles(doc)
    _add_toc_field(doc)

    # ===== 分节 1：中英文摘要（大写罗马数字页码 Ⅰ, Ⅱ 居中）=====
    sec1 = doc.add_section(WD_SECTION.NEW_PAGE)
    _configure_section_page(sec1, page)
    _set_section_page_number(sec1, fmt="upperRoman", start=1, size_pt=10.5)

    # 中文题目（黑体加粗三号 16pt 居中，1.5倍行距）+ 下空一行
    p_t = doc.add_paragraph()
    _apply_paragraph_style(p_t, {"align": "center", "line_spacing_multiple": 1.5, "space_before_lines": 0.0, "space_after_lines": 0.0, "first_line_indent_chars": 0})
    _set_run_font(p_t.add_run(title_cn), "黑体", "Times New Roman", 16.0, bold=True)
    p_t_blank = doc.add_paragraph()
    _apply_paragraph_style(p_t_blank, {"align": "center", "line_spacing_multiple": 1.0, "space_before_lines": 0.0, "space_after_lines": 0.0, "first_line_indent_chars": 0})

    # 摘要二字（黑体加粗小三号 15pt 居中，单倍行距，段前段后0行）
    p_abs_h = doc.add_paragraph(style="Heading 1")
    _apply_paragraph_style(p_abs_h, {"align": "center", "line_spacing_multiple": 1.0, "space_before_lines": 0.0, "space_after_lines": 0.0, "first_line_indent_chars": 0})
    _set_outline_level(p_abs_h, 0)
    _set_run_font(p_abs_h.add_run("摘要"), "黑体", "Times New Roman", 15.0, bold=True)

    # 摘要正文（四号宋体 14pt，固定值 20 磅，首行空 2 字符 28pt）
    abs_spec = styles.get("abstract_body", {
        "font_cn": "宋体", "font_en": "Times New Roman", "size_pt": 14.0,
        "align": "justify", "line_spacing_pt": 20.0, "first_line_indent_chars": 2,
    })
    for para_txt in (parsed["cn_abs"] or ["（待填写中文摘要，200～300字）"]):
        p = doc.add_paragraph()
        _apply_paragraph_style(p, abs_spec)
        _add_formatted_runs(p, para_txt, abs_spec)

    # 关键词（与摘要正文之间空一行，顶格；“关键词：”小三号黑体加粗，内容四号宋体，每个关键词之间空一格）
    p_kw_blank = doc.add_paragraph()
    _apply_paragraph_style(p_kw_blank, {"align": "left", "line_spacing_multiple": 1.0, "space_before_lines": 0.0, "space_after_lines": 0.0, "first_line_indent_chars": 0})
    p_kw = doc.add_paragraph()
    _apply_paragraph_style(p_kw, {"align": "left", "line_spacing_multiple": 1.0, "space_before_lines": 0.0, "space_after_lines": 0.0, "first_line_indent_chars": 0})
    _set_run_font(p_kw.add_run("关键词："), "黑体", "Times New Roman", 15.0, bold=True)
    _set_run_font(p_kw.add_run(parsed["cn_keywords"] or "关键词一 关键词二 关键词三"), "宋体", "Times New Roman", 14.0, bold=False)

    # 英文 Abstract 页（如有英文摘要或英文题目，或预留标准英文摘要页）
    if parsed["en_abs"] or parsed["title_en"]:
        doc.add_page_break()
        if parsed["title_en"]:
            p_et = doc.add_paragraph()
            _clear_black_dots(p_et)
            p_et.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_et.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            p_et.paragraph_format.line_spacing = Pt(20.0)
            p_et.paragraph_format.space_after = Pt(15.6)
            _set_run_font(p_et.add_run(parsed["title_en"]), "宋体", "Times New Roman", 16.0, bold=True)

        p_ea = doc.add_paragraph(style="Heading 1")
        _clear_black_dots(p_ea)
        p_ea.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_ea.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        p_ea.paragraph_format.line_spacing = Pt(20.0)
        p_ea.paragraph_format.space_after = Pt(6.0)
        _set_outline_level(p_ea, 0)
        _set_run_font(p_ea.add_run("Abstract"), "宋体", "Times New Roman", 15.0, bold=True)

        for ep in parsed["en_abs"]:
            p = doc.add_paragraph()
            _apply_paragraph_style(p, abs_spec)
            _add_formatted_runs(p, ep, abs_spec)

        if parsed["en_keywords"]:
            p_ekw = doc.add_paragraph()
            _clear_black_dots(p_ekw)
            p_ekw.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p_ekw.paragraph_format.space_before = Pt(15.6)
            p_ekw.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            p_ekw.paragraph_format.line_spacing = Pt(20.0)
            _set_run_font(p_ekw.add_run("Keywords: "), "宋体", "Times New Roman", 14.0, bold=True)
            _set_run_font(p_ekw.add_run(parsed["en_keywords"]), "宋体", "Times New Roman", 14.0, bold=False)

    # ===== 分节 2：正文、参考文献、致谢、附录（阿拉伯数字页码 1, 2, 3 居中）=====
    sec2 = doc.add_section(WD_SECTION.NEW_PAGE)
    _configure_section_page(sec2, page)
    _set_section_page_number(sec2, fmt="decimal", start=1, size_pt=10.5)

    body_lines = parsed["body_lines"]
    i = 0
    first_h2_after_h1 = False
    while i < len(body_lines):
        line = body_lines[i].strip()
        if not line:
            i += 1
            continue

        # Markdown 表格 -> 学术三线表
        if line.startswith("|") and line.endswith("|") and i + 1 < len(body_lines) and re.match(
            r"^\|[\s:\-|]+\|$", body_lines[i + 1].strip()
        ):
            table_lines = [line]
            i += 2
            while i < len(body_lines) and body_lines[i].strip().startswith("|") and body_lines[i].strip().endswith("|"):
                table_lines.append(body_lines[i].strip())
                i += 1
            rows_data = [[c.strip() for c in tl.strip("|").split("|")] for tl in table_lines]
            ncols = max(len(r) for r in rows_data)
            tbl = doc.add_table(rows=len(rows_data), cols=ncols)
            for r_idx, r_cells in enumerate(rows_data):
                for c_idx in range(ncols):
                    tbl.cell(r_idx, c_idx).text = r_cells[c_idx] if c_idx < len(r_cells) else ""
            _style_three_line_table(tbl, styles.get("table", {}))
            continue

        # 一级标题 (## 一、...)
        if line.startswith("## "):
            first_h2_after_h1 = True
            p = doc.add_paragraph(style="Heading 1")
            spec = styles.get("h1", {})
            _apply_paragraph_style(p, spec)
            _set_outline_level(p, 0)
            _add_formatted_runs(p, line[3:].strip(), spec)
            i += 1
            continue

        # 二级标题 (### （一）...)：一级标题下来第一个二级标题上下空一行；其余二级标题若底下紧接三级标题则下方空一行
        if line.startswith("### "):
            spec = styles.get("h2", {})
            need_before = bool(spec.get("blank_line_around")) and first_h2_after_h1
            next_non_empty = ""
            j = i + 1
            while j < len(body_lines):
                if body_lines[j].strip():
                    next_non_empty = body_lines[j].strip()
                    break
                j += 1
            next_is_h3 = next_non_empty.startswith("#### ")
            need_after = need_before or next_is_h3
            first_h2_after_h1 = False
            if need_before:
                pb = doc.add_paragraph()
                _clear_black_dots(pb)
                _apply_paragraph_style(pb, {"line_spacing_pt": 20.0, "space_before_lines": 0.0, "space_after_lines": 0.0})
            p = doc.add_paragraph(style="Heading 2")
            _apply_paragraph_style(p, spec)
            _set_outline_level(p, 1)
            _add_formatted_runs(p, line[4:].strip(), spec)
            if need_after:
                pa = doc.add_paragraph()
                _clear_black_dots(pa)
                _apply_paragraph_style(pa, {"line_spacing_pt": 20.0, "space_before_lines": 0.0, "space_after_lines": 0.0})
            i += 1
            continue

        # 三级标题 (#### 1.标题)：去除「1.」后面的空格
        if line.startswith("#### "):
            p = doc.add_paragraph(style="Heading 3")
            spec = styles.get("h3", {})
            _apply_paragraph_style(p, spec)
            _set_outline_level(p, 2)
            h3_txt = re.sub(r"^(\d+\.)\s+", r"\1", line[5:].strip())
            _add_formatted_runs(p, h3_txt, spec)
            i += 1
            continue

        # Markdown 图片 ![alt](path)
        m_img = re.match(r"^!\[(.*?)\]\((.+?)\)$", line)
        if m_img:
            img_path = Path(m_img.group(2).strip())
            if img_path.exists():
                p_img = doc.add_paragraph()
                _clear_black_dots(p_img)
                p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                _apply_paragraph_style(p_img, {"align": "center", "line_spacing_multiple": 1.0, "space_before_lines": 1.0, "space_after_lines": 0.0, "first_line_indent_chars": 0})
                p_img.add_run().add_picture(str(img_path), width=Cm(12.5))
            i += 1
            continue

        # 图题 / 表题：楷体小四(12pt)居中不加粗；表题在表上方(段前1行段后0行)，图题在图下方(段前0行段后1行)
        if _is_caption_line(line):
            p = doc.add_paragraph()
            is_fig = bool(re.match(r"^(图|Figure)", line, re.I))
            spec = {
                "font_cn": "楷体", "font_en": "Times New Roman", "size_pt": 12.0, "bold": False,
                "align": "center", "line_spacing_pt": 20.0, "first_line_indent_chars": 0,
                "space_before_lines": 0.0 if is_fig else 1.0,
                "space_after_lines": 1.0 if is_fig else 0.0,
            }
            _apply_paragraph_style(p, spec)
            cap_text = _normalize_fig_table_dots(re.sub(r"^(图|表)\s*(\d+[\.\-\d]*)\s+", r"\1\2 ", line).replace("\u3000", " "))
            _add_formatted_runs(p, cap_text, spec)
            i += 1
            continue

        # 表格资料来源 / 注释行
        if re.match(r"^(资料来源|数据来源|注)[：:]", line):
            p = doc.add_paragraph()
            note_spec = {"font_cn": "楷体", "font_en": "Times New Roman", "size_pt": 10.5, "bold": False, "align": "left", "space_before_lines": 0.0, "space_after_lines": 1.0, "line_spacing_pt": 20.0, "first_line_indent_chars": 0}
            _apply_paragraph_style(p, note_spec)
            _add_formatted_runs(p, line, note_spec)
            i += 1
            continue

        # 正文段落（自动上标 [1][2] 引用）
        p = doc.add_paragraph()
        spec = styles.get("body", {})
        _apply_paragraph_style(p, spec)
        _add_formatted_runs(p, _normalize_fig_table_dots(re.sub(r"^[\-\*•▪●◆]\s+", "", line)), spec, auto_cite_sup=True)
        i += 1

    # 参考文献（另起一页；标题黑体加粗小三居中后空一行；内容仿宋五号固定值20磅）
    if parsed["ref_lines"]:
        doc.add_page_break()
        p_rh = doc.add_paragraph(style="Heading 1")
        _clear_black_dots(p_rh)
        p_rh.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_rh.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        p_rh.paragraph_format.line_spacing = Pt(20.0)
        p_rh.paragraph_format.space_after = Pt(15.6)
        _set_outline_level(p_rh, 0)
        _set_run_font(p_rh.add_run("参考文献"), "黑体", "Times New Roman", 15.0, bold=True)

        ref_spec = styles.get("reference", {
            "font_cn": "仿宋", "font_en": "Times New Roman", "size_pt": 10.5,
            "align": "justify", "line_spacing_pt": 20.0,
        })
        for r_idx, rline in enumerate(parsed["ref_lines"], start=1):
            p = doc.add_paragraph()
            _apply_paragraph_style(p, ref_spec)
            _add_formatted_runs(p, rline, ref_spec)
            m_ref = re.match(r"^\[(\d+)\]", rline.strip())
            ref_num = m_ref.group(1) if m_ref else str(r_idx)
            _add_bookmark(p, f"ref_{ref_num}", 1000 + r_idx)

    # 致谢（另起一页；“致  谢”中间空2格黑体加粗小三居中；内容宋体小四固定值20磅首行缩进2字符）
    if parsed["ack_lines"]:
        doc.add_page_break()
        p_ah = doc.add_paragraph(style="Heading 1")
        _clear_black_dots(p_ah)
        p_ah.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_ah.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        p_ah.paragraph_format.line_spacing = Pt(20.0)
        p_ah.paragraph_format.space_after = Pt(15.6)
        _set_outline_level(p_ah, 0)
        _set_run_font(p_ah.add_run("致  谢"), "黑体", "Times New Roman", 15.0, bold=True)

        body_spec = styles.get("body", {})
        for aline in parsed["ack_lines"]:
            p = doc.add_paragraph()
            _apply_paragraph_style(p, body_spec)
            _add_formatted_runs(p, aline, body_spec)

    # 附录（如有）
    if parsed["app_lines"]:
        doc.add_page_break()
        p_ap = doc.add_paragraph(style="Heading 1")
        _clear_black_dots(p_ap)
        p_ap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_ap.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        p_ap.paragraph_format.line_spacing = Pt(20.0)
        p_ap.paragraph_format.space_after = Pt(15.6)
        _set_outline_level(p_ap, 0)
        _set_run_font(p_ap.add_run("附  录"), "黑体", "Times New Roman", 15.0, bold=True)

        body_spec = styles.get("body", {})
        for apl in parsed["app_lines"]:
            p = doc.add_paragraph()
            _apply_paragraph_style(p, body_spec)
            _add_formatted_runs(p, apl, body_spec)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return output_path


def check_manuscript_compliance(markdown_text: str, template: Dict[str, Any]) -> Dict[str, Any]:
    """排版前规范预检"""
    lines = [ln.rstrip() for ln in markdown_text.splitlines()]
    non_empty = [ln for ln in lines if ln.strip()]
    body_chars = len(re.sub(r"\s+", "", markdown_text))
    is_la = template.get("engine") == "liberal_arts_1to1"

    checks = []
    checks.append({
        "item": "论文主标题（# 标题）",
        "ok": any(ln.startswith("# ") for ln in non_empty),
        "detail": "已检测到主标题" if any(ln.startswith("# ") for ln in non_empty) else "建议首行使用 # 论文标题",
    })
    checks.append({
        "item": "中文摘要与关键词",
        "ok": bool(re.search(r"(^|\n)#{1,2}\s*摘\s*要", markdown_text)) and bool(re.search(r"关键词\s*[：:]", markdown_text)),
        "detail": "已包含摘要与关键词（排版后将自动归入大写罗马页码节）"
        if (re.search(r"(^|\n)#{1,2}\s*摘\s*要", markdown_text) and re.search(r"关键词\s*[：:]", markdown_text))
        else "建议包含「## 摘要」与「关键词：」",
    })
    if is_la:
        has_en = bool(re.search(r"(^|\n)#{1,2}\s*Abstract", markdown_text, re.I))
        checks.append({
            "item": "英文 Abstract（可选但学校模板含此页）",
            "ok": has_en,
            "detail": "已包含英文 Abstract" if has_en else "未检测到「## Abstract」，如需英文摘要可补充",
        })
        has_cn_num = any(re.match(r"^##\s*[一二三四五六七八九十]+、", ln) for ln in non_empty)
        checks.append({
            "item": "文科一级编号（一、二、三、...）",
            "ok": has_cn_num,
            "detail": "符合文科编号规范（一、/（一）/1.）" if has_cn_num else "建议使用文科编号：## 一、引言 / ### （一）... / #### 1....",
        })
    ref_lines = [ln for ln in non_empty if re.match(r"^\[\d+\]", ln)]
    has_ref_section = bool(re.search(r"(^|\n)#{1,2}\s*参考文献", markdown_text))
    checks.append({
        "item": "参考文献（[1] 编号，仿宋五号）",
        "ok": has_ref_section and len(ref_lines) >= 1,
        "detail": f"检测到 {len(ref_lines)} 条参考文献" if (has_ref_section and ref_lines) else "建议添加「## 参考文献」并使用 [1] 编号格式",
    })

    passed = sum(1 for c in checks if c["ok"])
    return {
        "total_chars": body_chars,
        "passed": passed,
        "total": len(checks),
        "template_name": template.get("name", ""),
        "checks": checks,
    }


def format_markdown_to_docx(
    markdown_text: str,
    template: Dict[str, Any],
    output_path: Path,
    paper_title_fallback: str = "未命名论文",
    cover_meta: Optional[Dict[str, Any]] = None,
) -> Path:
    """统一入口：自动路由至 1:1 学校专用引擎或通用模板引擎"""
    if template.get("engine") == "liberal_arts_1to1":
        return format_liberal_arts_1to1(markdown_text, template, output_path, paper_title_fallback, cover_meta)

    doc = Document()
    page = template.get("page", {})
    styles = template.get("styles", {})

    section = doc.sections[0]
    _configure_section_page(section, page)
    section.different_first_page_header_footer = bool(page.get("different_first_page", True))

    body_spec = styles.get("body", {})
    normal_style = doc.styles["Normal"]
    normal_style.font.name = body_spec.get("font_en", "Times New Roman")
    normal_style.font.size = Pt(parse_size_pt(body_spec.get("size_pt", 12.0)))
    rPr = normal_style._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
    if rFonts.getparent() is None:
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:eastAsia"), body_spec.get("font_cn", "宋体"))
    _set_doc_defaults_zh(doc)
    _configure_black_heading_styles(doc, styles)

    header_text = str(page.get("header_text", "")).strip()
    if header_text:
        hp = section.header.paragraphs[0]
        hp.alignment = ALIGN_MAP.get(page.get("header_align", "center"), WD_ALIGN_PARAGRAPH.CENTER)
        hr = hp.add_run(header_text)
        _set_run_font(
            hr,
            page.get("header_font_cn", "宋体"),
            page.get("header_font_en", "Times New Roman"),
            parse_size_pt(page.get("header_size_pt", 9.0)),
        )
        if page.get("header_border_bottom", True):
            _set_header_bottom_border(hp)

    if page.get("footer_page_number", True):
        fp = section.footer.paragraphs[0]
        fp.alignment = ALIGN_MAP.get(page.get("footer_align", "center"), WD_ALIGN_PARAGRAPH.CENTER)
        _add_page_number_field(fp, page.get("header_font_en", "Times New Roman"), parse_size_pt(page.get("footer_size_pt", 9.0)))

    lines = markdown_text.splitlines()
    in_references = False
    i = 0
    has_any_title = False

    while i < len(lines):
        line = lines[i].strip()
        if not line:
            i += 1
            continue

        if line.startswith("|") and line.endswith("|") and i + 1 < len(lines) and re.match(
            r"^\|[\s:\-|]+\|$", lines[i + 1].strip()
        ):
            table_lines = [line]
            i += 2
            while i < len(lines) and lines[i].strip().startswith("|") and lines[i].strip().endswith("|"):
                table_lines.append(lines[i].strip())
                i += 1
            rows_data = [[c.strip() for c in tl.strip("|").split("|")] for tl in table_lines]
            ncols = max(len(r) for r in rows_data)
            tbl = doc.add_table(rows=len(rows_data), cols=ncols)
            for r_idx, r_cells in enumerate(rows_data):
                for c_idx in range(ncols):
                    tbl.cell(r_idx, c_idx).text = r_cells[c_idx] if c_idx < len(r_cells) else ""
            _style_three_line_table(tbl, styles.get("table", {}))
            continue

        if line.startswith("# ") and not has_any_title:
            has_any_title = True
            p = doc.add_paragraph()
            spec = styles.get("title", {})
            _apply_paragraph_style(p, spec)
            _add_formatted_runs(p, line[2:].strip(), spec)
            i += 1
            continue

        if line.startswith("## ") or (line.startswith("# ") and has_any_title):
            heading_text = re.sub(r"^#{1,2}\s+", "", line).strip()
            in_references = "参考文献" in heading_text or heading_text.lower() == "references"
            is_abstract = bool(re.match(r"^(摘\s*要|abstract)$", heading_text, re.I))
            spec = styles.get("abstract_title", styles.get("h1", {})) if is_abstract else styles.get("h1", {})
            p = doc.add_paragraph()
            _apply_paragraph_style(p, spec)
            _set_outline_level(p, 0)
            _add_formatted_runs(p, heading_text, spec)
            i += 1
            continue

        if line.startswith("### "):
            p = doc.add_paragraph()
            spec = styles.get("h2", {})
            _apply_paragraph_style(p, spec)
            _set_outline_level(p, 1)
            _add_formatted_runs(p, line[4:].strip(), spec)
            i += 1
            continue

        if line.startswith("#### "):
            p = doc.add_paragraph()
            spec = styles.get("h3", {})
            _apply_paragraph_style(p, spec)
            _set_outline_level(p, 2)
            _add_formatted_runs(p, line[5:].strip(), spec)
            i += 1
            continue

        if _is_caption_line(line):
            p = doc.add_paragraph()
            spec = styles.get("caption", {})
            _apply_paragraph_style(p, spec)
            _add_formatted_runs(p, line, spec)
            i += 1
            continue

        if in_references or re.match(r"^\[\d+\]", line):
            p = doc.add_paragraph()
            spec = styles.get("reference", {})
            _apply_paragraph_style(p, spec)
            _add_formatted_runs(p, line, spec)
            m_ref = re.match(r"^\[(\d+)\]", line)
            if m_ref:
                _add_bookmark(p, f"ref_{m_ref.group(1)}", 2000 + i)
            i += 1
            continue

        kw_match = re.match(r"^(关键词|关键字|Keywords)\s*([：:])\s*(.*)$", line, re.I)
        if kw_match:
            spec = copy.deepcopy(styles.get("body", {}))
            spec["first_line_indent_chars"] = 0
            p = doc.add_paragraph()
            _apply_paragraph_style(p, spec)
            label_run = p.add_run(f"{kw_match.group(1)}{kw_match.group(2)} ")
            _set_run_font(label_run, spec.get("font_cn", "宋体"), spec.get("font_en", "Times New Roman"), parse_size_pt(spec.get("size_pt", 12.0)), bold=True)
            _add_formatted_runs(p, kw_match.group(3), spec)
            i += 1
            continue

        p = doc.add_paragraph()
        spec = styles.get("body", {})
        _apply_paragraph_style(p, spec)
        _add_formatted_runs(p, _normalize_fig_table_dots(re.sub(r"^[\-\*•▪●◆]\s+", "", line)), spec, auto_cite_sup=True)
        i += 1

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return output_path


def extract_template_from_docx(docx_path: Path, template_name: str, school_name: str = "") -> Dict[str, Any]:
    """从学校 .docx 模板提取基础页面与样式参数"""
    doc = Document(str(docx_path))
    base = copy.deepcopy(DEFAULT_TEMPLATES[1])
    slug = re.sub(r"[^a-zA-Z0-9_\u4e00-\u9fff]+", "_", template_name).strip("_") or "custom_school"
    base["id"] = f"tpl_{slug}"
    base["name"] = template_name
    base["school"] = school_name or template_name
    base["description"] = f"从模板文件 {docx_path.name} 自动提取，可在下方逐项 1:1 微调。"

    if doc.sections:
        sec = doc.sections[0]
        if sec.page_width:
            base["page"]["width_cm"] = round(sec.page_width.cm, 2)
        if sec.page_height:
            base["page"]["height_cm"] = round(sec.page_height.cm, 2)
        if sec.top_margin:
            base["page"]["margin_top_cm"] = round(sec.top_margin.cm, 2)
        if sec.bottom_margin:
            base["page"]["margin_bottom_cm"] = round(sec.bottom_margin.cm, 2)
        if sec.left_margin:
            base["page"]["margin_left_cm"] = round(sec.left_margin.cm, 2)
        if sec.right_margin:
            base["page"]["margin_right_cm"] = round(sec.right_margin.cm, 2)
        header_texts = [p.text.strip() for p in sec.header.paragraphs if p.text.strip()]
        if header_texts:
            base["page"]["header_text"] = header_texts[0]
    return base





def _normalize_fig_table_dots(text: str) -> str:
    """将正文、图题、表题中的「图1-1」「表 3-2」横杠编号统一纠正为点号「图1.1」「表3.2」"""
    return re.sub(r"(图|表)\s*(\d+)[-－—](\d+)", r"\1\2.\3", text)

def _is_caption_line(line: str) -> bool:
    """严格区分真正的图题/表题与以「图3.4…」「表3.1…」开头的正文句子"""
    s = line.strip()
    if len(s) > 48 or re.search(r"[。？！；]", s):
        return False
    if re.search(r"(显示|表明|列出|比较了|汇总|说明|可见|计算|保留|展示|如下|将第)", s):
        return False
    return bool(re.match(r"^(图|表|Figure|Table)\s*\d+[\.\-\d]*\s+\S+", s))


def format_docx_inplace(
    src_docx: Path,
    output_path: Path,
    template: Optional[Dict[str, Any]] = None,
) -> Path:
    """
    原位洗版引擎（面向已有 .docx 稿件）：
    - 100% 保留原稿中的 Word 原生可编辑图表（word/charts/*.xml）与合并单元格三线表（绝不转图片！）
    - 将封面替换为学校原版底模板的 5 列精确封面表格（不乱版、无全角方框）
    - 精准应用学校规范：二级标题段前段后0行+前后空一行、三级标题1.5倍行距段前段后0行、正文固定值20磅段前段后1行、
      不误判以「图/表」开头的正文、清除多余空白页与小黑点、修复断链引用并绑定可点击跳转书签。
    """
    tpl = template or DEFAULT_TEMPLATES[0]
    page = tpl.get("page", {})
    styles = tpl.get("styles", {})

    doc = Document(str(src_docx))
    _set_doc_defaults_zh(doc)
    _configure_black_heading_styles(doc, styles)
    _configure_toc_styles(doc)

    # 1. Extract cover metadata from original cover paragraphs/table before replacing cover
    cover = {
        "title": "", "college": "继续教育学院", "major": "", "grade": "",
        "student_id": "", "student_name": "", "direction": "", "advisor": "", "advisor_title": "",
    }
    raw_front = [p.text.strip() for p in doc.paragraphs[:25] if p.text.strip()]
    for idx, ln in enumerate(raw_front):
        if re.match(r"^题\s*目", ln):
            val = re.sub(r"^题\s*目\s*", "", ln).strip()
            # Handle 2-line title on cover
            if idx + 1 < len(raw_front) and raw_front[idx + 1].startswith("——"):
                val += raw_front[idx + 1]
            cover["title"] = val.replace("\n", "")
        elif re.match(r"^学\s*院", ln):
            cover["college"] = re.sub(r"^学\s*院\s*", "", ln).strip()
        elif re.match(r"^专\s*业", ln):
            cover["major"] = re.sub(r"^专\s*业\s*", "", ln).strip()
        elif re.match(r"^年\s*级", ln):
            cover["grade"] = re.sub(r"^年\s*级\s*", "", ln).strip()
        elif re.match(r"^学\s*号", ln):
            cover["student_id"] = re.sub(r"^学\s*号\s*", "", ln).strip()
        elif ln.startswith("学生姓名"):
            cover["student_name"] = re.sub(r"^学生姓名\s*", "", ln).strip()
        elif ln.startswith("论文研究方向"):
            cover["direction"] = re.sub(r"^论文研究方向\s*", "", ln).strip()
        elif ln.startswith("指导教师"):
            rest = re.sub(r"^指导教师\s*", "", ln).strip()
            if "职称" in rest:
                parts = rest.split("职称", 1)
                cover["advisor"] = parts[0].strip()
                cover["advisor_title"] = parts[1].strip()
            else:
                cover["advisor"] = rest

    # 2. Clone exact cover table from school_template_base.docx & replace original cover paragraphs (keeping original logo)
    base_tpl_path = ASSETS_DIR / "school_template_base.docx"
    if base_tpl_path.exists():
        base_doc = Document(str(base_tpl_path))
        _fill_cover_page_from_base_template(base_doc, cover["title"], cover)
        cover_tbl_xml = copy.deepcopy(base_doc.tables[0]._tbl)

        # Find cover field paragraphs (between 高等学历... and 目  录) and replace with cover_tbl_xml
        body = doc._element.body
        p_list = list(doc.paragraphs)
        start_idx = None
        end_idx = None
        for i, p in enumerate(p_list[:35]):
            t = p.text.strip()
            if "高等学历继续教育" in t:
                start_idx = i
            elif re.match(r"^目\s*录$", t):
                end_idx = i
                break
        if start_idx is not None and end_idx is not None and end_idx > start_idx + 1:
            # Remove old tab-underlined cover paragraphs between start_idx+1 and end_idx-1 (preserve section break if any on last)
            # 规范化封面大标题（黑体加粗小一号居中）并清理上方校徽行多余空格，标题下空一行再放封面表格
            if start_idx > 0:
                p_logo = p_list[start_idx - 1]
                p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for r in p_logo.runs:
                    if r.text and not r._r.xpath(".//*[local-name()='drawing']"):
                        r.text = ""
            p_cov_title = p_list[start_idx]
            p_cov_title.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p_cov_title.paragraph_format.space_before = Pt(15.6)
            p_cov_title.paragraph_format.space_after = Pt(0)
            p_cov_title.text = ""
            _clear_black_dots(p_cov_title)
            _set_run_font(p_cov_title.add_run("高等学历继续教育本科毕业论文（设计）"), "宋体", "Times New Roman", 24.0, bold=True)

            blank_after_title = OxmlElement("w:p")
            b_pPr = OxmlElement("w:pPr")
            b_sp = OxmlElement("w:spacing")
            b_sp.set(qn("w:before"), "312")
            b_sp.set(qn("w:beforeLines"), "100")
            b_sp.set(qn("w:after"), "0")
            b_pPr.append(b_sp)
            b_jc = OxmlElement("w:jc")
            b_jc.set(qn("w:val"), "center")
            b_pPr.append(b_jc)
            b_rPr = OxmlElement("w:rPr")
            b_rf = OxmlElement("w:rFonts")
            b_rf.set(qn("w:ascii"), "Times New Roman")
            b_rf.set(qn("w:hAnsi"), "Times New Roman")
            b_rf.set(qn("w:eastAsia"), "宋体")
            b_rPr.append(b_rf)
            b_rPr.append(OxmlElement("w:b"))
            b_sz = OxmlElement("w:sz")
            b_sz.set(qn("w:val"), "48")
            b_rPr.append(b_sz)
            b_szCs = OxmlElement("w:szCs")
            b_szCs.set(qn("w:val"), "48")
            b_rPr.append(b_szCs)
            b_pPr.append(b_rPr)
            blank_after_title.append(b_pPr)
            insert_anchor = p_cov_title._p
            insert_anchor.addnext(blank_after_title)
            blank_after_title.addnext(cover_tbl_xml)
            for j in range(start_idx + 1, end_idx):
                p_el = p_list[j]._p
                # If this paragraph carries a sectPr, move a clean page break instead of losing structure
                if p_el.find(f".//{qn('w:sectPr')}") is None and p_el.getparent() is body:
                    body.remove(p_el)

    # 3. Remove empty stray section breaks (fixes blank page 4 between TOC and 摘要!)
    body = doc._element.body
    for p_el in list(body.findall(qn("w:p"))):
        pPr = p_el.find(qn("w:pPr"))
        if pPr is not None and pPr.find(qn("w:sectPr")) is not None:
            txt = "".join(p_el.xpath(".//*[local-name()='t']/text()")).strip()
            has_media = bool(p_el.xpath(".//*[local-name()='blip' or local-name()='chart']"))
            if not txt and not has_media:
                # Check if previous sibling already ended a section -> redundant empty section!
                prev = p_el.getprevious()
                if prev is not None and prev.find(f".//{qn('w:sectPr')}") is not None:
                    body.remove(p_el)

    # 4. Walk all paragraphs after 目  录 and normalize styles, spacing, headings, citations, references
    h1_spec = styles.get("h1", {})
    h2_spec = styles.get("h2", {})
    h3_spec = styles.get("h3", {})
    body_spec = styles.get("body", {})
    abs_spec = styles.get("abstract_body", {
        "font_cn": "宋体", "font_en": "Times New Roman", "size_pt": 14.0,
        "align": "justify", "line_spacing_pt": 20.0, "first_line_indent_chars": 2,
    })
    cap_spec = styles.get("caption", {
        "font_cn": "宋体", "font_en": "Times New Roman", "size_pt": 10.5,
        "bold": False, "align": "center", "space_before_pt": 6.0, "space_after_pt": 6.0, "line_spacing_pt": 20.0,
    })
    ref_spec = styles.get("reference", {
        "font_cn": "仿宋", "font_en": "Times New Roman", "size_pt": 10.5,
        "bold": False, "align": "justify", "space_before_lines": 0.0, "space_after_lines": 0.0, "line_spacing_pt": 20.0,
    })

    zone = "front"
    ref_counter = 1
    first_h2_after_h1 = False
    paras_snapshot = list(doc.paragraphs)

    for p in paras_snapshot:
        txt = p.text.strip()
        has_chart_or_img = bool(p._p.xpath(".//*[local-name()='chart' or local-name()='blip']"))
        if has_chart_or_img:
            if zone == "body":
                _apply_paragraph_style(p, {"align": "center", "line_spacing_multiple": 1.0, "space_before_lines": 1.0, "space_after_lines": 0.0, "first_line_indent_chars": 0})
            else:
                _clear_black_dots(p)
            continue
        if not txt:
            _clear_black_dots(p)
            continue

        sname = p.style.name
        if sname.lower().startswith("toc"):
            # Clear old static/broken TOC entries; a clean native <w:sdt> TOC control will be placed under 目  录
            if p._p.getparent() is body and p._p.find(f".//{qn('w:sectPr')}") is None:
                body.remove(p._p)
            continue

        if zone == "front":
            if txt == cover["title"] and p._p.getparent() is body:
                zone = "cn_abs_title"
            elif txt == "摘要":
                zone = "cn_abs"
            else:
                _clear_black_dots(p)
                continue

        if zone == "cn_abs_title":
            _clear_black_dots(p)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for r in p.runs:
                _set_run_font(r, "黑体", "Times New Roman", 16.0, bold=True)
            zone = "wait_cn_abs"
            continue

        if zone == "wait_cn_abs" and txt == "摘要":
            zone = "cn_abs"
            p.style = doc.styles["Heading 1"]
            _apply_paragraph_style(p, {"align": "center", "line_spacing_multiple": 1.0, "space_before_lines": 0.0, "space_after_lines": 0.0, "first_line_indent_chars": 0})
            for r in p.runs:
                _set_run_font(r, "黑体", "Times New Roman", 15.0, bold=True)
            # 论文题目下空一行居中“摘要”二字
            prev_el = p._p.getprevious()
            if prev_el is None or "".join(prev_el.xpath(".//*[local-name()='t']/text()")).strip() != "":
                p._p.addprevious(OxmlElement("w:p"))
            continue

        if zone == "cn_abs":
            if re.match(r"^关键词[：:]", txt):
                _apply_paragraph_style(p, {"align": "left", "line_spacing_multiple": 1.0, "space_before_lines": 0.0, "space_after_lines": 0.0, "first_line_indent_chars": 0})
                kw_body = re.sub(r"^关键词[：:]\s*", "", txt)
                kw_body = re.sub(r"\s+", " ", re.sub(r"[；;、,，]+", " ", kw_body)).strip()
                p.text = ""
                _set_run_font(p.add_run("关键词："), "黑体", "Times New Roman", 15.0, bold=True)
                _set_run_font(p.add_run(kw_body), "宋体", "Times New Roman", 14.0, bold=False)
                prev_el = p._p.getprevious()
                if prev_el is None or "".join(prev_el.xpath(".//*[local-name()='t']/text()")).strip() != "":
                    p._p.addprevious(OxmlElement("w:p"))
                zone = "wait_en"
            else:
                _apply_paragraph_style(p, abs_spec)
                for r in p.runs:
                    _set_run_font(r, "宋体", "Times New Roman", 14.0, bold=False)
            continue

        if zone == "wait_en":
            if txt.lower() == "abstract":
                p.style = doc.styles["Heading 1"]
                _apply_paragraph_style(p, {"align": "center", "line_spacing_pt": 20.0, "space_before_lines": 0.0, "space_after_lines": 0.0})
                for r in p.runs:
                    _set_run_font(r, "宋体", "Times New Roman", 15.0, bold=True)
                zone = "en_abs"
            else:
                _apply_paragraph_style(p, {"align": "center", "line_spacing_pt": 20.0, "space_before_lines": 0.0, "space_after_lines": 0.0})
                for r in p.runs:
                    _set_run_font(r, "宋体", "Times New Roman", 16.0, bold=True)
            continue

        if zone == "en_abs":
            if re.match(r"^Keywords[：:]", txt, re.I):
                _apply_paragraph_style(p, {"align": "left", "line_spacing_pt": 20.0, "space_before_lines": 1.0, "space_after_lines": 0.0, "first_line_indent_chars": 0})
                ekw_body = re.sub(r"^Keywords[：:]\s*", "", txt, flags=re.I)
                p.text = ""
                _set_run_font(p.add_run("Keywords: "), "宋体", "Times New Roman", 14.0, bold=True)
                _set_run_font(p.add_run(ekw_body), "宋体", "Times New Roman", 14.0, bold=False)
                zone = "body"
            else:
                _apply_paragraph_style(p, abs_spec)
                for r in p.runs:
                    _set_run_font(r, "宋体", "Times New Roman", 14.0, bold=False)
            continue

        # Zone switches for 参考文献 / 致谢 / 附录
        if txt == "参考文献":
            zone = "refs"
            p.style = doc.styles["Heading 1"]
            _apply_paragraph_style(p, {"align": "center", "line_spacing_pt": 20.0, "space_before_lines": 0.0, "space_after_lines": 1.0})
            for r in p.runs:
                _set_run_font(r, "黑体", "Times New Roman", 15.0, bold=True)
            continue

        if re.match(r"^致\s*谢$", txt):
            zone = "ack"
            p.style = doc.styles["Heading 1"]
            _apply_paragraph_style(p, {"align": "center", "line_spacing_pt": 20.0, "space_before_lines": 0.0, "space_after_lines": 1.0})
            for r in p.runs:
                _set_run_font(r, "黑体", "Times New Roman", 15.0, bold=True)
            continue

        if re.match(r"^附\s*录", txt):
            zone = "app"
            p.style = doc.styles["Heading 1"]
            _apply_paragraph_style(p, {"align": "center", "line_spacing_pt": 20.0, "space_before_lines": 0.0, "space_after_lines": 1.0})
            for r in p.runs:
                _set_run_font(r, "黑体", "Times New Roman", 15.0, bold=True)
            continue

        if zone == "refs":
            # Strip Word auto-numbering numPr and write clean [1] text + bookmark ref_N
            pPr = p._p.get_or_add_pPr()
            for old_num in pPr.findall(qn("w:numPr")):
                pPr.remove(old_num)
            clean_ref = txt if re.match(r"^\[\d+\]", txt) else f"[{ref_counter}] {txt}"
            m_rn = re.match(r"^\[(\d+)\]", clean_ref)
            rnum = m_rn.group(1) if m_rn else str(ref_counter)
            ref_counter += 1
            p.text = ""
            _apply_paragraph_style(p, ref_spec)
            _add_formatted_runs(p, clean_ref, ref_spec)
            _add_bookmark(p, f"ref_{rnum}", 3000 + ref_counter)
            continue

        if zone in {"ack", "app"}:
            _apply_paragraph_style(p, body_spec if zone == "ack" else {"align": "left", "line_spacing_pt": 20.0, "space_before_lines": 0.0, "space_after_lines": 0.0, "first_line_indent_chars": 0})
            for r in p.runs:
                _set_run_font(r, "宋体", "Times New Roman", 12.0, bold=bool(r.bold))
            continue

        # Main Body formatting
        if sname == "Heading 1" or re.match(r"^[一二三四五六七八九十]+、", txt):
            first_h2_after_h1 = True
            p.style = doc.styles["Heading 1"]
            _apply_paragraph_style(p, {"align": "center", "line_spacing_pt": 20.0, "space_before_lines": 0.0, "space_after_lines": 0.0, "first_line_indent_chars": 0})
            for r in p.runs:
                _set_run_font(r, "黑体", "Times New Roman", 15.0, bold=True)
        elif sname == "Heading 2" or re.match(r"^（[一二三四五六七八九十]+）", txt):
            p.style = doc.styles["Heading 2"]
            # 二级标题：黑体加粗四号，段前0行段后0行，固定值20磅；一级标题下来第一个二级标题上下空一行；其余二级标题若底下是三级标题则下方空一行
            _apply_paragraph_style(p, {"align": "left", "line_spacing_pt": 20.0, "space_before_lines": 0.0, "space_after_lines": 0.0, "first_line_indent_chars": 2})
            for r in p.runs:
                _set_run_font(r, "黑体", "Times New Roman", 14.0, bold=True)
            need_before = first_h2_after_h1
            first_h2_after_h1 = False
            # Peek next non-empty paragraph to check if it is Heading 3
            next_is_h3 = False
            cur_idx = paras_snapshot.index(p)
            for np_p in paras_snapshot[cur_idx + 1:]:
                nt = np_p.text.strip()
                if nt:
                    if np_p.style.name == "Heading 3" or re.match(r"^\d+\.[^\d]", nt):
                        next_is_h3 = True
                    break
            if need_before:
                prev_el = p._p.getprevious()
                if prev_el is None or "".join(prev_el.xpath(".//*[local-name()='t']/text()")).strip() != "":
                    p._p.addprevious(OxmlElement("w:p"))
            if need_before or next_is_h3:
                next_el = p._p.getnext()
                if next_el is None or "".join(next_el.xpath(".//*[local-name()='t']/text()")).strip() != "":
                    p._p.addnext(OxmlElement("w:p"))
        elif sname == "Heading 3" or re.match(r"^\d+\.[^\d]", txt):
            p.style = doc.styles["Heading 3"]
            # 三级标题：黑体加粗小四，1.5倍行距，段前0行段后0行，去除「1.」后的空格
            clean_h3 = re.sub(r"^(\d+\.)\s+", r"\1", txt)
            p.text = ""
            _apply_paragraph_style(p, {"align": "left", "line_spacing_multiple": 1.5, "space_before_lines": 0.0, "space_after_lines": 0.0, "first_line_indent_chars": 2})
            _set_run_font(p.add_run(clean_h3), "黑体", "Times New Roman", 12.0, bold=True)
        elif _is_caption_line(txt):
            is_fig = bool(re.match(r"^(图|Figure)", txt, re.I))
            cap_clean = _normalize_fig_table_dots(re.sub(r"^(图|表)\s*(\d+[\.\-\d]*)\s+", r"\1\2 ", txt).replace("\u3000", " "))
            p.text = ""
            _apply_paragraph_style(p, {
                "align": "center", "line_spacing_pt": 20.0, "first_line_indent_chars": 0,
                "space_before_lines": 0.0 if is_fig else 1.0,
                "space_after_lines": 1.0 if is_fig else 0.0,
            })
            _set_run_font(p.add_run(cap_clean), "楷体", "Times New Roman", 12.0, bold=False)
        elif re.match(r"^(资料来源|数据来源|图片来源|附注|注)[：:]", txt):
            _apply_paragraph_style(p, {"align": "left", "line_spacing_pt": 20.0, "space_before_lines": 0.0, "space_after_lines": 1.0, "first_line_indent_chars": 0})
            for r in p.runs:
                _set_run_font(r, "楷体", "Times New Roman", 10.5, bold=False)
        else:
            # 正文段落：宋体小四 + Times New Roman，固定值20磅，首行缩进2字符，段前段后各1行
            # 同时修复断链 REF 域并重新绑定可点击跳转的 [1]~[N] 内部超链接上标
            clean_body = _normalize_fig_table_dots(re.sub(r"Error:\s*Reference source not found\.?", "[1]", txt))
            p.text = ""
            _apply_paragraph_style(p, body_spec)
            _add_formatted_runs(p, clean_body, body_spec, auto_cite_sup=True)

    # 5. Format all data tables (skipping cover table 0) to unbolded 10.5pt SimSun while preserving merged cells!
    for tbl in doc.tables[1:]:
        _style_three_line_table(tbl, {"font_cn": "宋体", "font_en": "Times New Roman", "size_pt": 10.5, "three_line": True})

    # 5.5 Insert clean native Word/WPS <w:sdt> TOC control right below 目  录 so user can click "更新目录" directly
    for p in list(doc.paragraphs):
        if re.match(r"^目\s*录$", p.text.strip()):
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            _clear_black_dots(p)
            p.text = ""
            _set_run_font(p.add_run("目  录"), "黑体", "Times New Roman", 16.0, bold=True)
            p._p.addnext(_build_wps_toc_sdt())
            settings = doc.settings.element
            if settings.find(qn("w:updateFields")) is None:
                uf = OxmlElement("w:updateFields")
                uf.set(qn("w:val"), "true")
                settings.append(uf)
            break

    # 6. Center all footers & strictly enforce exact page margins (上2.54/下2.54/左2.50/右2.00cm) on EVERY sectPr XML
    for sec in doc.sections:
        _configure_section_page(sec, page)
        for fp in sec.footer.paragraphs:
            fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            fp.paragraph_format.left_indent = Pt(0)
            fp.paragraph_format.first_line_indent = Pt(0)
            pPr = fp._p.get_or_add_pPr()
            for old_ind in pPr.findall(qn("w:ind")):
                pPr.remove(old_ind)

    # Double-check every w:sectPr in XML has exact margins: T=2.54cm(1440), B=2.54cm(1440), L=2.50cm(1417), R=2.00cm(1134)
    for sectPr in doc._element.body.xpath(".//*[local-name()='sectPr']"):
        pgMar = sectPr.find(qn("w:pgMar"))
        if pgMar is None:
            pgMar = OxmlElement("w:pgMar")
            sectPr.append(pgMar)
        pgMar.set(qn("w:top"), str(int(round(float(page.get("margin_top_cm", 2.54)) * 566.93))))
        pgMar.set(qn("w:bottom"), str(int(round(float(page.get("margin_bottom_cm", 2.54)) * 566.93))))
        pgMar.set(qn("w:left"), str(int(round(float(page.get("margin_left_cm", 2.50)) * 566.93))))
        pgMar.set(qn("w:right"), str(int(round(float(page.get("margin_right_cm", 2.00)) * 566.93))))
        pgMar.set(qn("w:gutter"), "0")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return output_path


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="1:1 学校论文模板命令行排版脚本")
    parser.add_argument("input_md", help="输入 Markdown 论文初稿路径")
    parser.add_argument("output_docx", help="输出 Word (.docx) 成稿路径")
    parser.add_argument("--template", default="gx_liberal_arts_undergrad", help="模板 ID（默认文科 1:1 模板）")
    parser.add_argument("--cover-json", help="可选：封面元信息 JSON 文件路径")
    args = parser.parse_args()

    tpl = next((t for t in DEFAULT_TEMPLATES if t["id"] == args.template), DEFAULT_TEMPLATES[0])
    cover_data = json.loads(Path(args.cover_json).read_text(encoding="utf-8")) if args.cover_json else {}
    md_text = Path(args.input_md).read_text(encoding="utf-8")
    out = format_markdown_to_docx(md_text, tpl, Path(args.output_docx), Path(args.input_md).stem, cover_data)
    print(f"已按「{tpl['name']}」完成 1:1 排版输出：{out.resolve()}")
