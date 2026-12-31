# -*- coding: utf-8 -*-
"""DOCX 生成器共用的底层 OOXML 读写与版式辅助函数。"""
from __future__ import annotations

from xml.sax.saxutils import escape as _xml_escape
from docx.shared import Pt, Cm
from docx.enum.text import (
    WD_ALIGN_PARAGRAPH,
    WD_LINE_SPACING,
    WD_TAB_ALIGNMENT,
    WD_TAB_LEADER,
)
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from build.docx.hyphenation import apply_paragraph_text_flow

ALIGN = {
    "justified": WD_ALIGN_PARAGRAPH.JUSTIFY,
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
}
RULE = {
    "single": WD_LINE_SPACING.SINGLE,
    "oneAndHalf": WD_LINE_SPACING.ONE_POINT_FIVE,
    "double": WD_LINE_SPACING.DOUBLE,
    "multiple": WD_LINE_SPACING.MULTIPLE,
    "minimum": WD_LINE_SPACING.AT_LEAST,
    "fixed": WD_LINE_SPACING.EXACTLY,
}

_FIT_ID = [-350900000]


def _el(tag, **attrs):
    """创建带 w: 命名空间属性的 XML 元素。"""
    e = OxmlElement(tag)
    for k, v in attrs.items():
        e.set(qn("w:" + k), str(v))
    return e


def _child(parent, tag, **attrs):
    """创建子元素并追加到父元素。"""
    e = _el(tag, **attrs)
    parent.append(e)
    return e


def _clear_ppr_tags(pPr, *tags):
    """从段落属性中移除指定标签。"""
    for tag in tags:
        for e in pPr.findall(qn("w:" + tag)):
            pPr.remove(e)


def set_rfonts(rPr, chinese=None, western=None):
    """把中西文字体声明写入 run 属性。"""
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = _el("w:rFonts")
        rPr.insert(0, rFonts)
    if western:
        rFonts.set(qn("w:ascii"), western)
        rFonts.set(qn("w:hAnsi"), western)
        rFonts.set(qn("w:cs"), western)
    if chinese:
        rFonts.set(qn("w:eastAsia"), chinese)
        # 中西文共用的字符（全角引号、破折号等）按中文字体渲染。
        rFonts.set(qn("w:hint"), "eastAsia")


def apply_character(style, cf):
    """把规则里的字符格式套用到样式。"""
    if not cf:
        return
    fam = cf.get("fontFamily") or {}
    if fam and fam.get("western"):
        style.font.name = fam["western"]
    if "fontSize" in cf:
        style.font.size = Pt(cf["fontSize"]["value"])
    if cf.get("bold") is not None:
        style.font.bold = bool(cf["bold"])
    if cf.get("italic") is not None:
        style.font.italic = bool(cf["italic"])
    if cf.get("superscript") is not None:
        style.font.superscript = bool(cf["superscript"])
    rPr = style.element.get_or_add_rPr()
    if cf.get("underline") is not None:
        # 「无下划线」必须显式写 <w:u w:val="none"/>：Word 内置的超链接样式
        # 自带 single 下划线，只靠不写属性是清不掉的。
        _clear_ppr_tags(rPr, "u")
        u = _el("w:u", val="none" if cf["underline"] in (False, "none") else "single")
        rPr.insert_element_before(
            u, "w:effect", "w:bdr", "w:shd", "w:fitText",
            "w:vertAlign", "w:rtl", "w:cs", "w:em", "w:lang",
            "w:eastAsianLayout", "w:specVanish", "w:oMath",
        )
    if cf.get("color"):
        # 只写 w:val，不写 themeColor：带主题色时 Word 点击后会换成
        # FollowedHyperlink 的主题色（紫色）。
        _clear_ppr_tags(rPr, "color")
        color = _el("w:color", val=str(cf["color"]).upper())
        rPr.insert_element_before(
            color, "w:spacing", "w:w", "w:kern", "w:position",
            "w:sz", "w:szCs", "w:highlight", "w:u", "w:effect",
            "w:bdr", "w:shd", "w:fitText", "w:vertAlign", "w:rtl",
            "w:cs", "w:em", "w:lang", "w:eastAsianLayout",
            "w:specVanish", "w:oMath",
        )
    set_rfonts(rPr, (fam or {}).get("chinese"), (fam or {}).get("western"))
    if cf.get("characterSpacing"):
        _clear_ppr_tags(rPr, "spacing")
        sp = _el("w:spacing", val=int(round(cf["characterSpacing"]["value"] * 20)))
        rPr.append(sp)


def apply_paragraph(style, pf, base_font_pt=12):
    """把规则里的段落格式套用到样式。"""
    if not pf:
        return
    p = style.paragraph_format
    if "widowControl" in pf:
        p.widow_control = pf["widowControl"]
    if "alignment" in pf:
        p.alignment = ALIGN[pf["alignment"]]
    ls = pf.get("lineSpacing")
    if ls:
        rule = RULE[ls["rule"]]
        if ls["rule"] in ("single", "oneAndHalf", "double"):
            p.line_spacing = {"single": 1.0, "oneAndHalf": 1.5, "double": 2.0}[ls["rule"]]
        elif ls["rule"] == "multiple":
            p.line_spacing = ls["amount"]["value"]
        else:  # 最小值 / 固定值
            p.line_spacing = Pt(ls["amount"]["value"])
        p.line_spacing_rule = rule
    if "spaceBefore" in pf:
        p.space_before = Pt(pf["spaceBefore"]["value"])
    if "spaceAfter" in pf:
        p.space_after = Pt(pf["spaceAfter"]["value"])
    pPr = style.element.get_or_add_pPr()
    apply_paragraph_text_flow(pPr, pf)
    ind = None
    if any(k in pf for k in ("firstLineIndent", "leftIndent", "hangingIndent")):
        ind = pPr.get_or_add_ind()
    if "firstLineIndent" in pf:
        chars = pf["firstLineIndent"]["value"]
        ind.set(qn("w:firstLineChars"), str(int(round(chars * 100))))
        ind.set(qn("w:firstLine"), str(int(round(chars * base_font_pt * 20))))
    if "leftIndent" in pf:
        left = pf["leftIndent"]
        unit = left.get("unit", "character")
        value = float(left["value"])
        if unit == "character":
            ind.set(qn("w:leftChars"), str(int(round(value * 100))))
            ind.set(qn("w:left"), str(int(round(value * base_font_pt * 20))))
        else:
            twips_per_unit = {"cm": 566.929, "mm": 56.6929, "pt": 20}[unit]
            if ind.get(qn("w:leftChars")) is not None:
                del ind.attrib[qn("w:leftChars")]
            ind.set(qn("w:left"), str(int(round(value * twips_per_unit))))
    if "hangingIndent" in pf:
        hang = pf["hangingIndent"]
        unit = hang.get("unit", "character")
        value = float(hang["value"])
        if unit == "character":
            ind.set(qn("w:hangingChars"), str(int(round(value * 100))))
            ind.set(qn("w:hanging"), str(int(round(value * base_font_pt * 20))))
        else:
            twips_per_unit = {"cm": 566.929, "mm": 56.6929, "pt": 20}[unit]
            twips = str(int(round(value * twips_per_unit)))
            for _attr in ("w:hangingChars", "w:leftChars"):
                if ind.get(qn(_attr)) is not None:
                    del ind.attrib[qn(_attr)]
            ind.set(qn("w:left"), twips)
            ind.set(qn("w:hanging"), twips)
    if pf.get("outlineLevel") is not None:
        _clear_ppr_tags(pPr, "outlineLvl")
        lvl = pf["outlineLevel"]
        val = 9 if lvl == "bodyText" else int(lvl) - 1
        _child(pPr, "w:outlineLvl", val=val)
    for flag, tag, after in (("autoSpaceDE", "autoSpaceDE", "w:autoSpaceDN"),
                             ("autoSpaceDN", "autoSpaceDN", "w:bidi")):
        if flag in pf:
            _clear_ppr_tags(pPr, tag)
            tag = "w:" + tag
            pPr.insert_element_before(
                _el(tag, val="1" if pf[flag] else "0"),
                after, "w:bidi", "w:adjustRightInd", "w:snapToGrid", "w:spacing",
                "w:ind", "w:contextualSpacing", "w:mirrorIndents", "w:suppressOverlap",
                "w:jc", "w:textDirection", "w:textAlignment", "w:textboxTightWrap",
                "w:outlineLvl", "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr",
                "w:pPrChange",
            )
    for flag, attr in (("keepLinesTogether", "keep_together"),
                       ("keepWithNext", "keep_with_next"),
                       ("pageBreakBefore", "page_break_before")):
        if flag in pf:
            setattr(p, attr, bool(pf[flag]))
    border = pf.get("borderBottom")
    if border:
        _clear_ppr_tags(pPr, "pBdr")
        pBdr = _el("w:pBdr")
        bottom = _el(
            "w:bottom",
            val="single",
            sz=int(round(border["width"]["value"] * 8)),
            space=int(border.get("spacing", {}).get("value", 1)),
            color="auto",
        )
        pBdr.append(bottom)
        pPr.insert_element_before(
            pBdr, "w:shd", "w:tabs", "w:suppressAutoHyphens", "w:kinsoku",
            "w:wordWrap", "w:overflowPunct", "w:topLinePunct", "w:autoSpaceDE",
            "w:autoSpaceDN", "w:bidi", "w:adjustRightInd", "w:snapToGrid",
            "w:spacing", "w:ind", "w:contextualSpacing", "w:mirrorIndents",
            "w:suppressOverlap", "w:jc", "w:textDirection", "w:textAlignment",
            "w:textboxTightWrap", "w:outlineLvl", "w:divId", "w:cnfStyle",
            "w:rPr", "w:sectPr", "w:pPrChange",
        )
    if "tabs" in pf:
        _clear_ppr_tags(pPr, "tabs")
    for tab in pf.get("tabs", []) or []:
        align = {"left": WD_TAB_ALIGNMENT.LEFT, "right": WD_TAB_ALIGNMENT.RIGHT,
                 "center": WD_TAB_ALIGNMENT.CENTER}[tab["alignment"]]
        leader = {"dots": WD_TAB_LEADER.DOTS, "none": WD_TAB_LEADER.SPACES}.get(
            tab.get("leader", "none"), WD_TAB_LEADER.SPACES)
        p.tab_stops.add_tab_stop(Cm(tab["position"]["value"]), align, leader)


def apply_paragraph_to_ppr(pPr, pf, size_pt=12):
    """把规则里的段落格式写到裸 w:pPr 上（docDefaults 的 pPrDefault 用）。"""
    attrs = {}
    ls = pf.get("lineSpacing")
    if ls:
        rule = ls["rule"]
        if rule in ("single", "oneAndHalf", "double"):
            attrs["line"] = {"single": 240, "oneAndHalf": 360, "double": 480}[rule]
            attrs["lineRule"] = "auto"
        elif rule == "multiple":
            attrs["line"] = int(round(ls["amount"]["value"] * 240))
            attrs["lineRule"] = "auto"
        else:
            attrs["line"] = int(round(ls["amount"]["value"] * 20))
            attrs["lineRule"] = "atLeast" if rule == "minimum" else "exact"
    if "spaceBefore" in pf:
        attrs["before"] = int(round(pf["spaceBefore"]["value"] * 20))
    if "spaceAfter" in pf:
        attrs["after"] = int(round(pf["spaceAfter"]["value"] * 20))
    if not attrs:
        return
    _clear_ppr_tags(pPr, "spacing")
    sp = _el("w:spacing", **attrs)
    pPr.insert_element_before(
        sp, "w:ind", "w:contextualSpacing", "w:mirrorIndents",
        "w:suppressOverlap", "w:jc", "w:textDirection",
        "w:textAlignment", "w:textboxTightWrap", "w:outlineLvl",
        "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange",
    )


def _set_fit_text(run, width_twips=1280):
    """把短标签压缩/拉伸到固定字符宽度。"""
    fit = OxmlElement("w:fitText")
    fit.set(qn("w:val"), str(width_twips))
    fit.set(qn("w:id"), str(_FIT_ID[0]))
    _FIT_ID[0] -= 1
    run._r.get_or_add_rPr().append(fit)
    return run


def _cc_run_xml(text, rpr):
    """内容控件里的一个 run；保留开头制表符与行内换行。"""
    tabs = len(text) - len(text.lstrip("\t"))
    body = '</w:t><w:br/><w:t xml:space="preserve">'.join(
        _xml_escape(line) for line in text[tabs:].split("\n"))
    return '<w:r>%s%s<w:t xml:space="preserve">%s</w:t></w:r>' % (
        rpr, "<w:tab/>" * tabs, body)


def _cc_list_items_xml(items):
    """为下拉或组合框生成 w:listItem 子元素。"""
    pieces = []
    for item in items:
        if isinstance(item, (tuple, list)) and len(item) == 2:
            display, value = item
        else:
            display = value = item
        pieces.append(
            '<w:listItem w:displayText="%s" w:value="%s"/>'
            % (_xml_escape(str(display)), _xml_escape(str(value)))
        )
    return "".join(pieces)


def _exact_line(p, points):
    """把段落行距设为固定磅值。"""
    pf = p.paragraph_format
    pf.line_spacing = Pt(points)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY


def _cover_table_properties(table, width_pt):
    """设置单列封面表格：固定宽度、无边框、无单元格边距。"""
    tblPr = table._tbl.tblPr
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.insert(0, tblW)
    tblW.set(qn("w:w"), str(int(round(width_pt * 20))))
    tblW.set(qn("w:type"), "dxa")

    for tag in ("w:tblBorders", "w:tblLayout", "w:tblCellMar"):
        for old in tblPr.findall(qn(tag)):
            tblPr.remove(old)

    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement("w:%s" % edge)
        el.set(qn("w:val"), "nil")
        el.set(qn("w:sz"), "0")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "auto")
        borders.append(el)

    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")

    margins = OxmlElement("w:tblCellMar")
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement("w:%s" % edge)
        el.set(qn("w:w"), "0")
        el.set(qn("w:type"), "dxa")
        margins.append(el)

    for el in (borders, layout, margins):
        if tblPr.find(qn("w:tblLook")) is not None:
            tblPr.insert_element_before(el, "w:tblLook")
        else:
            tblPr.append(el)
