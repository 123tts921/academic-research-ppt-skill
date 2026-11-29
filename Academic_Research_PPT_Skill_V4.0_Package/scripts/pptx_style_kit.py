"""Academic Research PPT Style Kit (V4.2)

供 Stage ⑦ 使用的 python-pptx 排版与组件基础库：
- 内置蓝白（blue）与紫色（purple）两套官方色板，支持 brand.md 自定义色覆盖；
- 强制清零主题投影（<a:effectRef idx="0"> + 空 <a:effectLst/>），保证直角扁平零阴影；
- 自动同时写入西文字体（Arial）与东亚字体（微软雅黑），避免中文回退宋体；
- 提供像素级对齐的 HDR-A/B/C/D 页眉、观点条、结论条、页脚、原生表格与原生图表样式函数。
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Iterable, Sequence

from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt


@dataclass(frozen=True)
class ThemePalette:
    name: str
    primary: RGBColor
    deep: RGBColor
    mid: RGBColor
    pale: RGBColor
    pale2: RGBColor
    border: RGBColor
    ink: RGBColor
    grey: RGBColor
    red: RGBColor
    light: RGBColor
    gray_series: RGBColor
    white: RGBColor = RGBColor(0xFF, 0xFF, 0xFF)
    border_hex: str = "C9D6E8"
    font_en: str = "Arial"
    font_zh: str = "微软雅黑"


BLUE_THEME = ThemePalette(
    name="blue",
    primary=RGBColor(0x24, 0x49, 0x8C),
    deep=RGBColor(0x16, 0x30, 0x5E),
    mid=RGBColor(0x3F, 0x6F, 0xB5),
    pale=RGBColor(0xEA, 0xF1, 0xFA),
    pale2=RGBColor(0xF5, 0xF8, 0xFC),
    border=RGBColor(0xC9, 0xD6, 0xE8),
    ink=RGBColor(0x1F, 0x2A, 0x3C),
    grey=RGBColor(0x7A, 0x84, 0x94),
    red=RGBColor(0xC0, 0x3A, 0x2B),
    light=RGBColor(0xD6, 0xE3, 0xF5),
    gray_series=RGBColor(0x9A, 0xA7, 0xB8),
    border_hex="C9D6E8",
)

PURPLE_THEME = ThemePalette(
    name="purple",
    primary=RGBColor(0x6F, 0x43, 0x85),
    deep=RGBColor(0x4B, 0x2B, 0x5E),
    mid=RGBColor(0x9C, 0x7B, 0xB0),
    pale=RGBColor(0xD9, 0xC3, 0xDF),
    pale2=RGBColor(0xF3, 0xEB, 0xF7),
    border=RGBColor(0xD8, 0xC6, 0xE0),
    ink=RGBColor(0x2B, 0x23, 0x33),
    grey=RGBColor(0x7A, 0x84, 0x94),
    red=RGBColor(0xC0, 0x3A, 0x2B),
    light=RGBColor(0xE3, 0xD5, 0xEE),
    gray_series=RGBColor(0x9A, 0xA7, 0xB8),
    border_hex="D8C6E0",
)

THEMES = {"blue": BLUE_THEME, "purple": PURPLE_THEME}

DEFAULT_NAV_B = ["背景与意义", "内容与目的", "方法与思路", "难点与创新", "进度与安排", "结果与分析"]
DEFAULT_NAV_C = ["研究背景", "目标与内容", "方法与路线", "难点与创新", "结果与分析"]


def hex_to_rgb(code: str) -> RGBColor:
    s = code.strip().lstrip("#")
    return RGBColor(int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))


def get_theme(name: str = "blue", overrides: dict[str, str] | None = None) -> ThemePalette:
    base = THEMES.get(name.lower(), BLUE_THEME)
    if not overrides:
        return base
    kwargs = base.__dict__.copy()
    for key in ("primary", "deep", "mid", "pale", "pale2", "border", "ink", "grey", "red", "light"):
        if key in overrides and overrides[key]:
            kwargs[key] = hex_to_rgb(overrides[key])
            if key == "border":
                kwargs["border_hex"] = overrides[key].strip().lstrip("#").upper()
    if overrides.get("font_en"):
        kwargs["font_en"] = overrides["font_en"]
    if overrides.get("font_zh"):
        kwargs["font_zh"] = overrides["font_zh"]
    return ThemePalette(**kwargs)


# ── Low-level Flat Academic Primitives ────────────────────────────────────────

def strip_shadow(shape) -> None:
    """清除形状/连接线的主题默认阴影与效果列表，保证绝对扁平。"""
    shape.shadow.inherit = False
    el = shape._element
    p_style = el.find(qn("p:style"))
    if p_style is not None:
        eff_ref = p_style.find(qn("a:effectRef"))
        if eff_ref is not None:
            eff_ref.set("idx", "0")
    spPr = el.find(qn("p:spPr"))
    if spPr is not None:
        eff = spPr.find(qn("a:effectLst"))
        if eff is not None:
            spPr.remove(eff)
        spPr.append(parse_xml('<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>'))


def set_run_font(run, size_pt: float, color: RGBColor, bold: bool = False,
                 font_en: str = "Arial", font_zh: str = "微软雅黑") -> None:
    """同时设置 Latin 与 East Asian 字体，严格防止中文字体回退。"""
    run.font.name = font_en
    run.font.size = Pt(max(size_pt, 12.0))
    run.font.bold = bold
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        old = rPr.find(qn(tag))
        if old is not None:
            rPr.remove(old)
    rPr.append(parse_xml(f'<a:ea xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" typeface="{font_zh}"/>'))


def add_rect(slide, x: float, y: float, w: float, h: float,
             fill: RGBColor | None = None, line: RGBColor | None = None,
             line_pt: float = 1.0, dashed: bool = False,
             shape_type=MSO_SHAPE.RECTANGLE):
    sh = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is not None:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    else:
        sh.fill.background()
    if line is not None:
        sh.line.color.rgb = line
        sh.line.width = Pt(line_pt)
        if dashed:
            ln = sh.line._get_or_add_ln()
            ln.append(parse_xml('<a:prstDash xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" val="dash"/>'))
    else:
        sh.line.fill.background()
    strip_shadow(sh)
    return sh


def add_box_text(slide, x: float, y: float, w: float, h: float, runs,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE,
                 margin=(0.06, 0.06, 0.04, 0.04), line_spacing: float = 1.15,
                 space_after: float = 2, theme: ThemePalette = BLUE_THEME):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(margin[0])
    tf.margin_right = Inches(margin[1])
    tf.margin_top = Inches(margin[2])
    tf.margin_bottom = Inches(margin[3])

    paragraphs = [runs] if (runs and isinstance(runs[0], tuple)) else runs
    for p_idx, p_runs in enumerate(paragraphs):
        p = tf.paragraphs[0] if p_idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        p.space_after = Pt(space_after)
        for txt, sz, col, bld in p_runs:
            r = p.add_run()
            r.text = txt
            set_run_font(r, sz, col, bld, theme.font_en, theme.font_zh)
    return tb


def set_shape_text(shape, runs, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
                   margin=(0.08, 0.08, 0.03, 0.03), line_spacing: float = 1.12,
                   space_after: float = 0, theme: ThemePalette = BLUE_THEME):
    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(margin[0])
    tf.margin_right = Inches(margin[1])
    tf.margin_top = Inches(margin[2])
    tf.margin_bottom = Inches(margin[3])

    paragraphs = [runs] if (runs and isinstance(runs[0], tuple)) else runs
    for p_idx, p_runs in enumerate(paragraphs):
        p = tf.paragraphs[0] if p_idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        p.space_after = Pt(space_after)
        for txt, sz, col, bld in p_runs:
            r = p.add_run()
            r.text = txt
            set_run_font(r, sz, col, bld, theme.font_en, theme.font_zh)
    return shape


def add_line(slide, x1: float, y1: float, x2: float, y2: float,
             color: RGBColor, width_pt: float = 1.25,
             dashed: bool = False, arrow_end: bool = False):
    conn = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2)
    )
    conn.line.color.rgb = color
    conn.line.width = Pt(width_pt)
    ln = conn.line._get_or_add_ln()
    if dashed:
        ln.append(parse_xml('<a:prstDash xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" val="dash"/>'))
    if arrow_end:
        ln.append(parse_xml('<a:tailEnd xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" type="triangle" w="med" len="med"/>'))
    strip_shadow(conn)
    return conn


def add_arrow_shape(slide, x: float, y: float, w: float, h: float,
                    direction: str = "right", fill: RGBColor | None = None):
    stype = {
        "right": MSO_SHAPE.RIGHT_ARROW,
        "down": MSO_SHAPE.DOWN_ARROW,
        "chevron": MSO_SHAPE.CHEVRON,
    }[direction]
    return add_rect(slide, x, y, w, h, fill=fill, line=None, shape_type=stype)


def style_table_cell(cell, text: str, size_pt: float = 13.0, color: RGBColor | None = None,
                     bold: bool = False, fill: RGBColor | None = None,
                     align=PP_ALIGN.LEFT, theme: ThemePalette = BLUE_THEME) -> None:
    if color is None:
        color = theme.ink
    if fill is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.08)
    cell.margin_right = Inches(0.08)
    cell.margin_top = Inches(0.04)
    cell.margin_bottom = Inches(0.04)

    tf = cell.text_frame
    tf.word_wrap = True
    for li, line_txt in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if li == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = 1.14
        r = p.add_run()
        r.text = line_txt
        set_run_font(r, size_pt, color, bold, theme.font_en, theme.font_zh)

    tcPr = cell._tc.get_or_add_tcPr()
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        old = tcPr.find(qn(f"a:{edge}"))
        if old is not None:
            tcPr.remove(old)
        tcPr.append(parse_xml(
            f'<a:{edge} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            f'w="9525" cap="flat" cmpd="sng" algn="ctr">'
            f'<a:solidFill><a:srgbClr val="{theme.border_hex}"/></a:solidFill>'
            f'</a:{edge}>'
        ))


def style_chart_fonts(chart, theme: ThemePalette = BLUE_THEME, has_legend: bool = True,
                      legend_pos=XL_LEGEND_POSITION.BOTTOM, y_title: str | None = None,
                      x_title: str | None = None, font_pt: float = 12.0,
                      y_min: float | None = None, y_max: float | None = None) -> None:
    font_pt = max(font_pt, 12.0)
    chart.has_title = False
    chart.has_legend = has_legend
    if has_legend:
        chart.legend.position = legend_pos
        chart.legend.include_in_layout = False
        chart.legend.font.name = theme.font_en
        chart.legend.font.size = Pt(font_pt)
        chart.legend.font.color.rgb = theme.ink

    cat_ax = chart.category_axis
    cat_ax.tick_labels.font.name = theme.font_en
    cat_ax.tick_labels.font.size = Pt(font_pt)
    cat_ax.tick_labels.font.color.rgb = theme.ink
    cat_ax.format.line.color.rgb = theme.border
    if x_title:
        cat_ax.has_title = True
        cat_ax.axis_title.text_frame.text = x_title
        for r in cat_ax.axis_title.text_frame.paragraphs[0].runs:
            set_run_font(r, font_pt, theme.grey, False, theme.font_en, theme.font_zh)

    val_ax = chart.value_axis
    val_ax.tick_labels.font.name = theme.font_en
    val_ax.tick_labels.font.size = Pt(font_pt)
    val_ax.tick_labels.font.color.rgb = theme.ink
    val_ax.has_major_gridlines = True
    val_ax.major_gridlines.format.line.color.rgb = theme.border
    val_ax.format.line.color.rgb = theme.border
    if y_min is not None:
        val_ax.minimum_scale = y_min
    if y_max is not None:
        val_ax.maximum_scale = y_max
    if y_title:
        val_ax.has_title = True
        val_ax.axis_title.text_frame.text = y_title
        for r in val_ax.axis_title.text_frame.paragraphs[0].runs:
            set_run_font(r, font_pt, theme.grey, False, theme.font_en, theme.font_zh)


# ── Standard Headers (HDR-A/B/C/D), Bars & Footers ────────────────────────────

def add_hdr_a(slide, title_text: str, theme: ThemePalette = BLUE_THEME, org_name: str = "学校 / 学院"):
    add_rect(slide, 11.90, 0.40, 0.50, 0.50, fill=None, line=theme.primary, line_pt=1.0)
    add_box_text(slide, 10.15, 0.40, 1.68, 0.50, [(org_name, 12, theme.grey, True)], align=PP_ALIGN.RIGHT, theme=theme)
    add_box_text(slide, 0.40, 0.44, 9.70, 0.54, [(title_text, 24, theme.primary, True)],
                 align=PP_ALIGN.LEFT, margin=(0, 0, 0, 0), theme=theme)


def add_hdr_b(slide, active_idx: int, title_text: str, theme: ThemePalette = BLUE_THEME,
              nav_items: Sequence[str] = DEFAULT_NAV_B, org_name: str = "学校 / 学院"):
    add_rect(slide, 0.40, 0.32, 0.50, 0.50, fill=None, line=theme.primary, line_pt=1.0)
    add_box_text(slide, 0.97, 0.32, 1.60, 0.50, [(org_name, 12, theme.primary, True)],
                 align=PP_ALIGN.LEFT, margin=(0, 0, 0, 0), theme=theme)
    n = len(nav_items)
    total_w = 9.90
    gap = 0.06
    tab_w = (total_w - gap * (n - 1)) / max(n, 1)
    for i, label in enumerate(nav_items):
        x = 2.75 + i * (tab_w + gap)
        active = (i == active_idx)
        sh = add_rect(slide, x, 0.32, tab_w, 0.50,
                      fill=theme.primary if active else theme.white,
                      line=theme.border, line_pt=1.0)
        set_shape_text(sh, [(label, 12, theme.white if active else theme.primary, active)],
                       align=PP_ALIGN.CENTER, margin=(0.02, 0.02, 0.02, 0.02), theme=theme)
    add_box_text(slide, 0.40, 0.90, 12.53, 0.52, [(title_text, 24, theme.primary, True)],
                 align=PP_ALIGN.LEFT, margin=(0, 0, 0, 0), theme=theme)


def add_hdr_c(slide, active_idx: int, title_text: str, theme: ThemePalette = BLUE_THEME,
              nav_items: Sequence[str] = DEFAULT_NAV_C, org_name: str = "学校 / 学院"):
    nav_runs = []
    for i, label in enumerate(nav_items):
        if i > 0:
            nav_runs.append(("    ·    ", 12, theme.grey, False))
        nav_runs.append((label, 12, theme.primary if i == active_idx else theme.grey, i == active_idx))
    add_box_text(slide, 0.40, 0.36, 9.80, 0.36, nav_runs, align=PP_ALIGN.LEFT, margin=(0, 0, 0, 0), theme=theme)
    add_box_text(slide, 10.60, 0.36, 2.33, 0.36, [(org_name, 12, theme.grey, True)],
                 align=PP_ALIGN.RIGHT, margin=(0, 0, 0, 0), theme=theme)
    add_box_text(slide, 0.40, 0.84, 12.53, 0.52, [(title_text, 24, theme.primary, True)],
                 align=PP_ALIGN.LEFT, margin=(0, 0, 0, 0), theme=theme)


def add_hdr_d(slide, title_text: str, theme: ThemePalette = BLUE_THEME, logo_label: str = "LOGO"):
    bar = add_rect(slide, 0.0, 0.0, 13.333, 0.75, fill=theme.primary, line=None)
    set_shape_text(bar, [(title_text, 20, theme.white, True)], align=PP_ALIGN.LEFT,
                   margin=(0.40, 1.30, 0.04, 0.04), theme=theme)
    circ = add_rect(slide, 12.12, 0.04, 0.68, 0.68, fill=None, line=theme.white, line_pt=1.0, shape_type=MSO_SHAPE.OVAL)
    circ.text_frame.word_wrap = False
    set_shape_text(circ, [(logo_label, 12, theme.white, True)], align=PP_ALIGN.CENTER,
                   margin=(0.0, 0.0, 0.0, 0.0), theme=theme)


def add_claim_bar(slide, y: float, runs, theme: ThemePalette = BLUE_THEME,
                  fill: RGBColor | None = None, h: float = 0.42):
    add_rect(slide, 0.40, y, 12.53, h, fill=fill or theme.pale, line=None)
    add_box_text(slide, 0.54, y, 12.25, h, runs, align=PP_ALIGN.LEFT, margin=(0, 0, 0, 0), theme=theme)


def add_conclusion_bar(slide, runs, theme: ThemePalette = BLUE_THEME,
                       y: float = 6.50, h: float = 0.45, dark: bool = False):
    add_rect(slide, 0.40, y, 12.53, h, fill=theme.deep if dark else theme.pale, line=None)
    add_box_text(slide, 0.54, y, 12.25, h, runs, align=PP_ALIGN.LEFT, margin=(0, 0, 0, 0), theme=theme)


def add_footer(slide, note_text: str, page_num: int, total_pages: int,
               theme: ThemePalette = BLUE_THEME, left_x: float = 0.40):
    add_box_text(slide, left_x, 7.06, 11.10 - left_x, 0.32, [(note_text, 12, theme.grey, False)],
                 align=PP_ALIGN.LEFT, margin=(0, 0, 0, 0), theme=theme)
    add_box_text(slide, 11.20, 7.06, 1.73, 0.32, [(f"{page_num:02d} / {total_pages}", 12, theme.grey, False)],
                 align=PP_ALIGN.RIGHT, margin=(0, 0, 0, 0), theme=theme)


# ── Deck Utilities ────────────────────────────────────────────────────────────

def move_slide(prs, old_idx: int, new_idx: int) -> None:
    """在 XML 层移动幻灯片位置，保留全部对象与关系。"""
    sldIdLst = prs.slides._sldIdLst
    sldIds = list(sldIdLst)
    el = sldIds[old_idx]
    sldIdLst.remove(el)
    sldIdLst.insert(new_idx, el)


def strip_all_shadows(prs) -> int:
    """清除整份 PPT 中所有形状与连接线的主题投影，返回清理数量。"""
    cleaned = 0
    for slide in prs.slides:
        for sh in slide.shapes:
            p_style = sh._element.find(qn("p:style"))
            changed = False
            if p_style is not None:
                eff_ref = p_style.find(qn("a:effectRef"))
                if eff_ref is not None and eff_ref.get("idx") not in (None, "0"):
                    eff_ref.set("idx", "0")
                    changed = True
            spPr = sh._element.find(qn("p:spPr"))
            if spPr is not None:
                eff = spPr.find(qn("a:effectLst"))
                if eff is not None and len(eff) > 0:
                    spPr.remove(eff)
                    spPr.append(parse_xml('<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>'))
                    changed = True
            if changed:
                cleaned += 1
    return cleaned


def update_all_page_numbers(prs, old_totals: Iterable[int] = (16, 30, 42)) -> None:
    total = len(prs.slides)
    markers = tuple(f"/ {t}" for t in old_totals)
    for idx, slide in enumerate(prs.slides, start=1):
        for sh in slide.shapes:
            if not sh.has_text_frame:
                continue
            txt = sh.text_frame.text.strip()
            if any(m in txt for m in markers) and len(txt) <= 12:
                new_str = f"{idx:02d} / {total}"
                if idx == 4 and txt.startswith("01"):
                    new_str = f"01 / {total}"
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        if "/" in r.text:
                            r.text = new_str
                            break
