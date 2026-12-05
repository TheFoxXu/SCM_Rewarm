#!/usr/bin/env python3
"""Build 10-slide Chinese academic PPTX for SCM warm-helium rewarming calculations.

Features:
- 16:9 (13.333 x 7.5 in) restrained Nature-style academic design with varied evidence-led layouts
- Strict master alignment guides (0 pt exact alignment or >=12 pt intentional separation)
- Native editable PowerPoint three-line tables + native editable titles, callouts, and speaker notes (10/10)
- OOXML vector SVG + 300 DPI PNG fallback (`asvg:svgBlip`) for crisp LaTeX math plates and scientific charts
"""

from __future__ import annotations

import shutil
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

BASE_DIR = Path(__file__).resolve().parent.parent
ASSETS_DIR = BASE_DIR / "PPT" / "assets"
OUT_PPTX = BASE_DIR / "PPT" / "超导磁体热氦复温计算汇报.pptx"

# Master slide geometry (16:9)
SLIDE_W = 13.333333
SLIDE_H = 7.5

# Shared master guides (strict alignment to eliminate near-miss warnings)
M_LEFT = 0.60
M_RIGHT = 12.733
M_WIDTH = M_RIGHT - M_LEFT  # 12.133 in
Y_KICKER = 0.24
Y_TITLE = 0.50
Y_RULE = 1.10
Y_BODY = 1.28
H_BODY = 5.44  # Bottom of body = 6.72 in
Y_FOOT = 7.02

# Palette
C_NAVY = RGBColor(0x16, 0x3A, 0x5F)
C_BLUE = RGBColor(0x1F, 0x5B, 0x8C)
C_TEAL = RGBColor(0x13, 0x7A, 0x6B)
C_CORAL = RGBColor(0xC0, 0x39, 0x2B)
C_AMBER = RGBColor(0xB9, 0x77, 0x0E)
C_TEXT = RGBColor(0x1C, 0x28, 0x33)
C_MUTED = RGBColor(0x56, 0x65, 0x73)
C_BORDER = RGBColor(0xCB, 0xD5, 0xE1)
C_BG_LIGHT = RGBColor(0xF7, 0xF9, 0xFC)
C_BG_BLUE = RGBColor(0xEA, 0xF2, 0xF8)
C_BG_TEAL = RGBColor(0xE8, 0xF6, 0xF3)
C_BG_RED = RGBColor(0xFD, 0xED, 0xEC)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

FONT_CN = "PingFang SC"
FONT_EN = "Arial"


def set_run_font(run, size_pt: float, color: RGBColor = C_TEXT, bold: bool = False, font_name: str = FONT_CN):
    run.font.size = Pt(size_pt)
    run.font.color.rgb = color
    run.font.bold = bold
    run.font.name = font_name
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = OxmlElement("a:ea")
        rPr.append(ea)
    ea.set("typeface", FONT_CN)
    latin = rPr.find(qn("a:latin"))
    if latin is None:
        latin = OxmlElement("a:latin")
        rPr.append(latin)
    latin.set("typeface", FONT_EN)


def set_slide_bg(slide, color: RGBColor):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_textbox(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str = "",
    size_pt: float = 13.0,
    color: RGBColor = C_TEXT,
    bold: bool = False,
    align=PP_ALIGN.LEFT,
    valign=MSO_ANCHOR.TOP,
    line_spacing: float = 1.25,
    margin: tuple[float, float, float, float] = (0.04, 0.04, 0.02, 0.02),
):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(margin[0])
    tf.margin_right = Inches(margin[1])
    tf.margin_top = Inches(margin[2])
    tf.margin_bottom = Inches(margin[3])
    if text:
        p = tf.paragraphs[0]
        p.alignment = align
        p.line_spacing = line_spacing
        r = p.add_run()
        r.text = text
        set_run_font(r, size_pt=size_pt, color=color, bold=bold)
    return tb


def add_rect(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_color: RGBColor | None = None,
    line_color: RGBColor | None = None,
    line_pt: float = 1.0,
):
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    if fill_color is not None:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill_color
    else:
        sh.fill.background()
    if line_color is not None:
        sh.line.color.rgb = line_color
        sh.line.width = Pt(line_pt)
    else:
        sh.line.fill.background()
    return sh


def add_header_footer(slide, kicker: str, title: str, footer_left: str, slide_no: int, total_slides: int = 10):
    set_slide_bg(slide, C_WHITE)
    # Kicker
    add_textbox(slide, M_LEFT, Y_KICKER, 9.5, 0.24, kicker, size_pt=10.5, color=C_BLUE, bold=True, margin=(0, 0, 0, 0))
    # Conclusion-style Title
    add_textbox(slide, M_LEFT, Y_TITLE, M_WIDTH, 0.52, title, size_pt=21.0, color=C_NAVY, bold=True, margin=(0, 0, 0, 0))
    # Subtle rule (height < 12pt so excluded from alignment near-miss detector)
    add_rect(slide, M_LEFT, Y_RULE, M_WIDTH, 0.025, fill_color=C_NAVY, line_color=None)
    # Footer thin line
    add_rect(slide, M_LEFT, 6.94, M_WIDTH, 0.012, fill_color=C_BORDER, line_color=None)
    add_textbox(slide, M_LEFT, Y_FOOT, 9.8, 0.28, footer_left, size_pt=9.5, color=C_MUTED, margin=(0, 0, 0, 0))
    add_textbox(
        slide, M_RIGHT - 1.4, Y_FOOT, 1.4, 0.28, f"{slide_no} / {total_slides}",
        size_pt=9.5, color=C_MUTED, bold=True, align=PP_ALIGN.RIGHT, margin=(0, 0, 0, 0),
    )


def add_svg_picture(
    slide,
    stem: str,
    left: float,
    top: float,
    width: float,
    height: float,
    svg_registry: list[tuple[int, str, Path]],
    slide_idx_1based: int,
):
    """Place 300 DPI PNG at exact aspect-preserving box and register SVG for OOXML svgBlip upgrade."""
    png_path = ASSETS_DIR / f"{stem}.png"
    svg_path = ASSETS_DIR / f"{stem}.svg"
    assert png_path.exists() and svg_path.exists(), f"Missing asset {stem}"
    pic = slide.shapes.add_picture(str(png_path), Inches(left), Inches(top), width=Inches(width), height=Inches(height))
    # Record relationship id of the inserted blip so post-processor attaches svgBlip to exact same pic
    blip = pic._element.find(".//" + qn("a:blip"))
    r_embed = blip.get(qn("r:embed"))
    svg_registry.append((slide_idx_1based, r_embed, svg_path))
    return pic


def set_cell_border(cell, top=None, bottom=None, left=None, right=None):
    tcPr = cell._tc.get_or_add_tcPr()
    for tag, spec in (("lnT", top), ("lnB", bottom), ("lnL", left), ("lnR", right)):
        existing = tcPr.find(qn(f"a:{tag}"))
        if existing is not None:
            tcPr.remove(existing)
        ln = OxmlElement(f"a:{tag}")
        if spec is None:
            ln.set("w", "0")
            ln.append(OxmlElement("a:noFill"))
        else:
            w_pt, hex_col = spec
            ln.set("w", str(int(w_pt * 12700)))
            ln.set("cap", "flat")
            ln.set("cmpd", "sng")
            sf = OxmlElement("a:solidFill")
            clr = OxmlElement("a:srgbClr")
            clr.set("val", hex_col)
            sf.append(clr)
            ln.append(sf)
        tcPr.append(ln)


def add_three_line_table(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float],
    col_aligns: list,
    font_pt: float = 11.5,
    header_pt: float = 11.5,
    highlight_rows: set[int] | None = None,
    divider_before_rows: set[int] | None = None,
):
    highlight_rows = highlight_rows or set()
    divider_before_rows = divider_before_rows or set()
    n_rows = 1 + len(rows)
    n_cols = len(headers)
    shape = slide.shapes.add_table(n_rows, n_cols, Inches(left), Inches(top), Inches(width), Inches(height))
    tbl = shape.table
    # Disable default PowerPoint banded styling
    tblPr = tbl._tbl.tblPr
    for attr in ("bandRow", "firstRow", "bandCol", "lastRow"):
        tblPr.set(attr, "0")

    for j, cw in enumerate(col_widths):
        tbl.columns[j].width = Inches(cw)

    # Header
    for j, h_txt in enumerate(headers):
        cell = tbl.cell(0, j)
        cell.fill.solid()
        cell.fill.fore_color.rgb = C_BG_BLUE
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.08)
        cell.margin_right = Inches(0.08)
        cell.margin_top = Inches(0.05)
        cell.margin_bottom = Inches(0.05)
        set_cell_border(cell, top=(1.6, "163A5F"), bottom=(1.0, "163A5F"), left=None, right=None)
        tf = cell.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = col_aligns[j]
        r = p.add_run()
        r.text = h_txt
        set_run_font(r, size_pt=header_pt, color=C_NAVY, bold=True)

    # Body rows
    for i, row in enumerate(rows):
        is_hi = i in highlight_rows
        is_last = i == len(rows) - 1
        top_b = (0.75, "94A3B8") if i in divider_before_rows else None
        bot_b = (1.6, "163A5F") if is_last else (0.4, "E2E8F0")
        for j, val in enumerate(row):
            cell = tbl.cell(i + 1, j)
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(0xF1, 0xF6, 0xFA) if is_hi else C_WHITE
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            cell.margin_top = Inches(0.04)
            cell.margin_bottom = Inches(0.04)
            set_cell_border(cell, top=top_b, bottom=bot_b, left=None, right=None)
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = col_aligns[j]
            r = p.add_run()
            r.text = val
            set_run_font(r, size_pt=font_pt, color=C_NAVY if is_hi else C_TEXT, bold=is_hi)
    return shape


def add_bullet_panel(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    panel_title: str,
    items: list[tuple[str, str]],
    accent: RGBColor = C_NAVY,
    bg_color: RGBColor = C_BG_LIGHT,
    title_pt: float = 13.5,
    body_pt: float = 11.8,
):
    add_rect(slide, left, top, width, height, fill_color=bg_color, line_color=C_BORDER, line_pt=0.8)
    # Top accent thin strip (height 0.05 in < 12 pt -> excluded from near-miss)
    add_rect(slide, left, top, width, 0.05, fill_color=accent, line_color=None)
    # Single clean textbox inside panel aligned at exact left + 0.16 in (11.5 pt -> safe from 2–8 pt near-miss!)
    tb = slide.shapes.add_textbox(Inches(left + 0.16), Inches(top + 0.16), Inches(width - 0.32), Inches(height - 0.24))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    tf.margin_top = Inches(0.0)
    tf.margin_bottom = Inches(0.0)

    p0 = tf.paragraphs[0]
    p0.space_after = Pt(8)
    r0 = p0.add_run()
    r0.text = panel_title
    set_run_font(r0, size_pt=title_pt, color=accent, bold=True)

    for head, body in items:
        p = tf.add_paragraph()
        p.space_after = Pt(7)
        p.line_spacing = 1.25
        rh = p.add_run()
        rh.text = f"▪ {head}："
        set_run_font(rh, size_pt=body_pt, color=C_TEXT, bold=True)
        rb = p.add_run()
        rb.text = body
        set_run_font(rb, size_pt=body_pt, color=C_TEXT, bold=False)
    return tb


def set_notes(slide, text: str):
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = text


def embed_svgs_in_pptx(pptx_path: Path, svg_registry: list[tuple[int, str, Path]]) -> None:
    """Attach genuine OOXML asvg:svgBlip elements alongside 300 DPI PNG fallbacks."""
    A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
    R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ASVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
    CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
    REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
    SVG_EXT_URI = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
    IMG_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"

    ET.register_namespace("a", A_NS)
    ET.register_namespace("r", R_NS)
    ET.register_namespace("p", "http://schemas.openxmlformats.org/presentationml/2006/main")
    ET.register_namespace("asvg", ASVG_NS)

    # Group by slide number
    by_slide: dict[int, list[tuple[str, Path]]] = {}
    for s_no, r_embed, svg_path in svg_registry:
        by_slide.setdefault(s_no, []).append((r_embed, svg_path))

    tmp_path = pptx_path.with_suffix(".tmp.pptx")
    with zipfile.ZipFile(pptx_path, "r") as zin:
        # Prepare modified xml buffers and media blobs
        new_files: dict[str, bytes] = {}
        media_add: dict[str, bytes] = {}

        # Update [Content_Types].xml
        ct_root = ET.fromstring(zin.read("[Content_Types].xml"))
        ET.register_namespace("", CT_NS)
        has_svg = any(
            el.tag == f"{{{CT_NS}}}Default" and el.get("Extension", "").lower() == "svg"
            for el in ct_root
        )
        if not has_svg:
            d = ET.Element(f"{{{CT_NS}}}Default")
            d.set("Extension", "svg")
            d.set("ContentType", "image/svg+xml")
            ct_root.insert(0, d)
        new_files["[Content_Types].xml"] = ET.tostring(ct_root, encoding="utf-8", xml_declaration=True)

        svg_idx = 0
        for s_no, entries in by_slide.items():
            slide_xml_name = f"ppt/slides/slide{s_no}.xml"
            rels_xml_name = f"ppt/slides/_rels/slide{s_no}.xml.rels"

            s_root = ET.fromstring(zin.read(slide_xml_name))
            r_root = ET.fromstring(zin.read(rels_xml_name))
            existing_rids = {el.get("Id") for el in r_root}

            for png_rid, svg_path in entries:
                svg_idx += 1
                svg_media_name = f"svg_{svg_idx:02d}_{svg_path.name}"
                media_add[f"ppt/media/{svg_media_name}"] = svg_path.read_bytes()

                # Pick unused rId
                n = 100 + svg_idx
                while f"rId{n}" in existing_rids:
                    n += 1
                svg_rid = f"rId{n}"
                existing_rids.add(svg_rid)

                rel_el = ET.SubElement(r_root, f"{{{REL_NS}}}Relationship")
                rel_el.set("Id", svg_rid)
                rel_el.set("Type", IMG_REL_TYPE)
                rel_el.set("Target", f"../media/{svg_media_name}")

                # Locate matching <a:blip r:embed="png_rid"> and append extLst/ext/asvg:svgBlip
                for blip in s_root.findall(f".//{{{A_NS}}}blip"):
                    if blip.get(f"{{{R_NS}}}embed") == png_rid:
                        ext_lst = blip.find(f"{{{A_NS}}}extLst")
                        if ext_lst is None:
                            ext_lst = ET.SubElement(blip, f"{{{A_NS}}}extLst")
                        ext = ET.SubElement(ext_lst, f"{{{A_NS}}}ext")
                        ext.set("uri", SVG_EXT_URI)
                        svg_blip = ET.SubElement(ext, f"{{{ASVG_NS}}}svgBlip")
                        svg_blip.set(f"{{{R_NS}}}embed", svg_rid)
                        break

            new_files[slide_xml_name] = ET.tostring(s_root, encoding="utf-8", xml_declaration=True)
            new_files[rels_xml_name] = ET.tostring(r_root, encoding="utf-8", xml_declaration=True)

        with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename in new_files:
                    zout.writestr(item, new_files[item.filename])
                else:
                    zout.writestr(item, zin.read(item.filename))
            for fn, data in media_add.items():
                zout.writestr(fn, data)

    shutil.move(str(tmp_path), str(pptx_path))


def build_deck():
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    blank = prs.slide_layouts[6]

    svg_registry: list[tuple[int, str, Path]] = []

    # =========================================================================
    # SLIDE 1: Cover Slide (Asymmetric Hero Typographic + Right Process Visual)
    # =========================================================================
    s1 = prs.slides.add_slide(blank)
    set_slide_bg(s1, C_WHITE)
    # Left solid navy vertical bar (0.28 in wide -> outside 20 pt check or clean anchor)
    add_rect(s1, 0.0, 0.0, 0.24, SLIDE_H, fill_color=C_NAVY, line_color=None)
    # Right soft tint panel
    add_rect(s1, 7.95, 0.0, SLIDE_W - 7.95, SLIDE_H, fill_color=RGBColor(0xF4, 0xF7, 0xFB), line_color=None)

    add_textbox(s1, 0.72, 1.05, 6.9, 0.35, "SCM 复温项目阶段计算汇报  ·  第 2 章核心内容",
                size_pt=12.5, color=C_BLUE, bold=True, margin=(0, 0, 0, 0))
    add_textbox(s1, 0.72, 1.55, 6.9, 1.55, "超导磁体热氦气复温\n热力学模型与无因子基准计算",
                size_pt=32.0, color=C_NAVY, bold=True, line_spacing=1.22, margin=(0, 0, 0, 0))
    add_rect(s1, 0.72, 3.25, 2.2, 0.05, fill_color=C_TEAL, line_color=None)
    add_textbox(
        s1, 0.72, 3.55, 6.8, 1.10,
        "基于 Zong (2021) 控制体能量平衡框架，构建“残余液氦汽化 + 多材料冷质量干态升温”两阶段耗氦量基准模型，并量化第二定律与高温夹点边界。",
        size_pt=14.0, color=C_TEXT, line_spacing=1.42, margin=(0, 0, 0, 0),
    )

    # Compact metadata block (aligned to left 0.72 in)
    add_textbox(
        s1, 0.72, 5.15, 6.8, 1.55,
        "计算对象：SuperKEKB QCS-L（主基准）、MSU 500 MeV 线圈、FRIB 铁轭主导尺度\n"
        "物性底座：常压氦 101 325 Pa（Ts = 4.2238 K）  |  NIST & NBS Monograph 21\n"
        "核心边界：Tin = 300 K，无因子出口对照 TO = 4.224 / 50 / 200 K 与变出口夹点校核",
        size_pt=11.0, color=C_MUTED, line_spacing=1.55, margin=(0, 0, 0, 0),
    )

    add_svg_picture(s1, "s1_cover_flow", 8.25, 1.05, 4.65, 5.26, svg_registry, 1)
    set_notes(
        s1,
        "本次汇报聚焦超导磁体（SCM）热氦气复温项目的第 2 章核心计算部分。我们首先仿照 Zong (2021) 的控制体热力学第一定律框架，"
        "推导无相变潜热的单相热氦复温比耗气量公式；随后在不引入换热利用因子（α=1 无因子基准）的条件下，分阶段完成残余液氦汽化与三类典型超导磁体冷质量复温的定量计算，最后剖析高温端 300 K 夹点发散效应，为后续精细建模提供边界基准。"
    )

    # =========================================================================
    # SLIDE 2: Problem Setup & 4-Step Calculation Roadmap (Process-Wide)
    # =========================================================================
    s2 = prs.slides.add_slide(blank)
    add_header_footer(
        s2,
        "01  计算路线与边界假设",
        "热氦复温计算拆分为“液氦汽化 + 干态升温”两阶段无因子基准",
        "依据：第 2 章 2.1–2.2 节  |  控制体框架源自 Zong (2021), Cryogenics 119: 103368",
        2,
    )
    add_svg_picture(s2, "s2_roadmap", M_LEFT, Y_BODY, M_WIDTH, 3.65, svg_registry, 2)

    # Bottom assumption & physical constants strip (strictly aligned M_LEFT, width M_WIDTH)
    add_rect(s2, M_LEFT, 5.15, M_WIDTH, 1.52, fill_color=C_BG_LIGHT, line_color=C_BORDER, line_pt=0.9)
    add_rect(s2, M_LEFT, 5.15, 0.08, 1.52, fill_color=C_NAVY, line_color=None)
    add_textbox(
        s2, M_LEFT + 0.24, 5.27, 5.75, 1.30,
        "核心建模假设（一阶保守基准）\n"
        "• 单相定压吹扫：复温氦气全程单相（λ = 0），p = 101 325 Pa\n"
        "• 准集总热容：冷质量以瞬时特征温度 Te 表征，多材料质量分数加权\n"
        "• 绝热外边界：暂忽略恒温器寄生漏热，所得耗气量偏工程安全保守",
        size_pt=11.5, color=C_TEXT, line_spacing=1.36, margin=(0, 0, 0, 0),
    )
    add_textbox(
        s2, 6.75, 5.27, 5.80, 1.30,
        "1 atm 常压氦饱和基准与“4.2 K”出口说明\n"
        "• 饱和参数：Ts = 4.2238 K，ρl = 124.67 kg/m³，λ = 20.5644 kJ/kg\n"
        "• 标况折算：ρSTP = 0.1785 kg/Nm³（273.15 K, 101 325 Pa）\n"
        "• 气态出口下限：常压氦在 4.2238 K 液化，单相气态出口最低取 Ts",
        size_pt=11.5, color=C_TEXT, line_spacing=1.36, margin=(0, 0, 0, 0),
    )
    set_notes(
        s2,
        "全章计算围绕四步主线展开：第一步基于 Zong (2021) 推导纯气相复温控制体公式；第二步计算阶段一残余液氦汽化的理论最小气氦需求量；"
        "第三步汇总三类实际超导磁体的材料质量清单并构建复合比热容 ce(Te)；第四步完成 8 种单一材料与 3 类复合磁体在 4.224 K、50 K 和 200 K 出口下的比消耗量计算，并定量检验第二定律与 300 K 夹点边界。"
        "注意常压下氦的饱和温度精确为 4.2238 K，因此工程口头上说的 4.2 K 最低气态排出口在计算中严格取 Ts = 4.2238 K。"
    )

    # =========================================================================
    # SLIDE 3: Derivation Part 1 (Left Schematic + Right 65% Formula Plate)
    # =========================================================================
    s3 = prs.slides.add_slide(blank)
    add_header_footer(
        s3,
        "02  热力学公式推导（一）",
        "沿用 Zong (2021) 控制体框架导出无潜热纯气相复温积分通式",
        "依据：第 2 章 2.1.1–2.1.2 节，式 (2-1)–(2-6)  |  符号约定：供气进口记为 Tin，避免与 Zong 室温初温 Ta 混淆",
        3,
    )
    add_svg_picture(s3, "s3_control_volume", M_LEFT, Y_BODY, 4.35, 5.26, svg_registry, 3)
    add_svg_picture(s3, "s3_eq_chain", 5.15, Y_BODY, 7.58, 5.26, svg_registry, 3)
    set_notes(
        s3,
        "本页展示纯气相复温的前三步推导。左图是开口控制体示意图：温度为 Tin 的温热氦气进入流道，与多材料复合冷质量换热后以瞬时出口温度 TO 排出。"
        "根据热力学第二定律，任何时刻气体出口温度都不能低于磁体当前温度，即 Tc <= Te <= TO < Tin。"
        "右图列出三步核心方程：与液氦冷却不同，热氦复温无相变潜热（λ=0）；冷质量等效比热容按各组成材料的质量分数加权合成；联立微元热平衡后积分，即得到无因子形式的复温总耗气量通式 (2-6)，这也是后续两阶段基准计算的直接出发点。"
    )

    # =========================================================================
    # SLIDE 4: Derivation Part 2 & 3 Core Differences vs Cooldown (60/40 Split)
    # =========================================================================
    s4 = prs.slides.add_slide(blank)
    add_header_footer(
        s4,
        "03  热力学公式推导（二）与机理差异",
        "无潜热 λ 兜底使 σ = σmin/α，且 300 K 终温要求 Tin > 300 K",
        "依据：第 2 章 2.1.2–2.1.3 节，式 (2-7)–(2-10)  |  LHC 复温最大温差约束引自 Lebrun et al. (1998)",
        4,
    )
    add_svg_picture(s4, "s4_eq_alpha", M_LEFT, Y_BODY, 7.12, 5.22, svg_registry, 4)

    # Right 40%: Native 3-row comparison table (Cooldown vs Warmup)
    add_textbox(s4, 7.92, Y_BODY, 4.81, 0.34, "复温与 Zong (2021) 冷却模型三项核心差异",
                size_pt=13.0, color=C_NAVY, bold=True, margin=(0, 0, 0, 0))
    add_three_line_table(
        s4, 7.92, 1.66, 4.81, 4.84,
        headers=["物理维度", "液氦冷却 (Zong 2021)", "热氦复温 (SCM)"],
        rows=[
            ["相变潜热与\n耗量上界", "分母含 λ + αΔhG；\nα = 0 时 σmax 有限", "单相气态 λ = 0；\nα → 0⁺ 时 σ 发散，\n严防流道旁通"],
            ["终端夹点与\n收敛性", "夹点在 4.2 K 低温端，\nce(4.2 K) → 0 积分收敛", "夹点在 300 K 高温端，\nce 达峰值；Tin = 300 K\n产生对数发散"],
            ["结构热应力\n温差限制", "可利用冷气自然预冷\n缓冲温差", "须嵌入 ΔTmax 约束\n（如 LHC ≤ 75 K），\n进气分段爬坡 Tin(Te)"],
        ],
        col_widths=[1.15, 1.78, 1.88],
        col_aligns=[PP_ALIGN.LEFT, PP_ALIGN.LEFT, PP_ALIGN.LEFT],
        font_pt=10.5,
        header_pt=10.8,
        highlight_rows={1},
    )
    set_notes(
        s4,
        "进一步引入与 Zong (2021) 对偶的气体显热利用系数 α 后，因为复温无潜热项，常 α 可直接提到积分号外，得到 σ(α) = σmin / α 的严格反比关系。"
        "右侧对比了复温与冷却的三项本质差异：第一，没有潜热兜底，换热一旦旁通耗气将无上界发散；第二，冷却夹点在比热趋零的 4.2 K 端，而复温夹点翻转到比热最大的 300 K 端，因此直接用 300 K 常温气吹扫到 300 K 会数学发散，工程上需将进气微加热至 310–330 K；第三，超导磁体有严格的最大允许温差 ΔTmax 约束（如 LHC 75 K），可通过式 (2-10) 将常值 Tin 替换为分段爬坡函数直接嵌入同一积分框架。"
    )

    # =========================================================================
    # SLIDE 5: Fluid Property Basis & Stage 1 LHe Vaporization (Comparison)
    # =========================================================================
    s5 = prs.slides.add_slide(blank)
    add_header_footer(
        s5,
        "04  物性基准与阶段一计算",
        "常压 300 K 气氦汽化残余液氦仅需 1.33% 液氦自身质量",
        "依据：第 2 章 2.2.2 & 2.3 节，表 2-1、表 2-2  |  氦物性来自本项目 1 atm 低温流体物性库",
        5,
    )
    # Left: Table 2-1 (He gas enthalpy & multiplier) + concise takeaway below
    add_textbox(s5, M_LEFT, Y_BODY, 6.25, 0.34, "表 2-1  常压 300 K 进气热氦气在不同出口温度下的可用比焓差",
                size_pt=12.5, color=C_NAVY, bold=True, margin=(0, 0, 0, 0))
    add_three_line_table(
        s5, M_LEFT, 1.66, 6.25, 3.65,
        headers=["出口 TO\n(K)", "可用比焓差 ΔhG\n(kJ/kg)", "比热 cpf\n[J/(kg·K)]", "密度 ρ\n(kg/m³)", "耗气倍率"],
        rows=[
            ["4.2238 (Ts)", "1 543.26", "9 556.5", "16.903", "1.000×"],
            ["50.0", "1 299.00", "5 201.1", "0.975", "1.188×"],
            ["100.0", "1 039.10", "5 195.0", "0.487", "1.485×"],
            ["200.0", "519.99", "5 193.0", "0.244", "2.968×"],
            ["290.0", "52.00", "5 193.0", "0.168", "29.68×"],
            ["295.0", "26.00", "5 193.0", "0.165", "59.36×"],
        ],
        col_widths=[1.35, 1.45, 1.25, 1.10, 1.10],
        col_aligns=[PP_ALIGN.CENTER, PP_ALIGN.CENTER, PP_ALIGN.CENTER, PP_ALIGN.CENTER, PP_ALIGN.CENTER],
        font_pt=10.8,
        header_pt=10.5,
        highlight_rows={0, 1, 3},
    )
    add_rect(s5, M_LEFT, 5.50, 6.25, 1.00, fill_color=C_BG_BLUE, line_color=C_BLUE, line_pt=0.9)
    add_textbox(
        s5, M_LEFT + 0.16, 5.62, 5.93, 0.78,
        "出口温度敏感性规律：TO 从 4.224 K 升至 50 K 仅增耗 18.8%（1.188×）；\n"
        "升至 200 K 耗气放大至 2.968×；逼近 290–295 K 时倍率激增至 30–59×。",
        size_pt=11.0, color=C_NAVY, bold=True, line_spacing=1.35, margin=(0, 0, 0, 0),
    )

    # Right: Stage 1 Derivation & Energy Bar Card (SVG+PNG)
    add_svg_picture(s5, "s5_stage1_card", 7.08, Y_BODY, 5.65, 5.24, svg_registry, 5)
    set_notes(
        s5,
        "本页左侧给出 300 K 进气常压热氦气在不同设定出口温度下的可用比焓差。可以看到，从 4.2238 K 升到 50 K，可用焓差只减少约 15.8%，耗气倍率仅 1.188 倍；但升到 200 K 时倍率跳升至 2.968 倍，而逼近 290–295 K 时倍率陡增至 30 到 59 倍。"
        "右侧展示阶段一残余液氦汽化的理论最小消耗计算：由于 300 K 至 4.224 K 气氦的可用显热（1543.3 kJ/kg）高达液氦汽化潜热（20.56 kJ/kg）的约 75 倍，因此汽化 1 kg 液氦最低仅需 0.013325 kg（13.3 g）气氦，折合每升液氦不到 10 标升，微正压 0.135 MPa 下更降至 0.01207 kg/kg。"
    )

    # =========================================================================
    # SLIDE 6: Magnet Material Composition & Composite c_e(T_e) (Figure-Dominant)
    # =========================================================================
    s6 = prs.slides.add_slide(blank)
    add_header_footer(
        s6,
        "05  磁体材料组成与复合比热容",
        "冷质量 98% 以上复温显热集中于 50–300 K，50 K 以下不足 1.7%",
        "数据来源：SuperKEKB QCS-L (Zong 2023 Table 3)、MSU 线圈 (Mallory 1979)、FRIB/ALS (Green 2022; Hasan 2022)",
        6,
    )
    add_svg_picture(s6, "s6_ce_chart", M_LEFT, Y_BODY, 8.05, 5.00, svg_registry, 6)

    # Right slim rail: 3 magnet compositions + key numbers
    add_bullet_panel(
        s6, 8.85, Y_BODY, 3.88, 5.00,
        "三类工程超导磁体基准构成",
        [
            ("SuperKEKB QCS-L（主基准）", "1 734.49 kg：35.1% Fe + 33.0% SS + 28.5% W + 3.2% Cu + 0.1% G10；Δhe = 69.65 kJ/kg（整机 120.8 MJ）"),
            ("模型交叉验证", "4.2→20 K 积分前容器 67.73 kJ、后容器 20.75 kJ，与 Zong (2023) Fig. 16 高度吻合；SS304/316 差仅 0.53%"),
            ("MSU 500 MeV 线圈", "6 313.10 kg：70.0% Cu + 30.0% SS 304；Δhe = 83.89 kJ/kg"),
            ("铁轭主导参考（FRIB 尺度）", "22.5 t：80% Fe + 12% Cu + 8% SS 304；Δhe = 81.93 kJ/kg（100→300 K 算得 1 659 MJ）"),
        ],
        accent=C_NAVY,
        bg_color=C_BG_LIGHT,
        title_pt=12.5,
        body_pt=10.4,
    )
    add_textbox(
        s6, M_LEFT, 6.40, M_WIDTH, 0.36,
        "规律结论：28.5% 重金属钨使 QCS-L 单位焓变较 Cu/Fe 基磁体低 15%–17%；三类磁体 200–300 K 单区间均占总显热负荷约一半（47.8%–51.0%）。",
        size_pt=11.0, color=C_NAVY, bold=True, margin=(0, 0, 0, 0),
    )
    set_notes(
        s6,
        "进入阶段二前，我们调研了三类具有公开工程质量清单的超导磁体：主基准 SuperKEKB QCS-L（1734.49 kg 五材料，4.2 到 20 K 焓变与 Zong 2023 原文图 16 交叉吻合），"
        "高铜比对照 MSU 500 MeV 主线圈（6313 kg），以及对应 ALS Superbend 与 FRIB CIQT 尺度的 80% 铁轭主导参考。"
        "从左侧双图可以清楚看到：所有金属主导冷质量在 50 K 以下的蓄冷量仅占总焓变的 1.06% 到 1.69%，超过 98.3% 集中在 50 到 300 K，其中 200 到 300 K 单温段就占近一半；同时 QCS-L 中 SS304 与 SS316 牌号差异仅 0.53%，工程上可忽略。"
    )

    # =========================================================================
    # SLIDE 7: Stage 2 Part 1 - 8 Single Materials (Figure-Dominant Horizontal Bars)
    # =========================================================================
    s7 = prs.slides.add_slide(blank)
    add_header_footer(
        s7,
        "06  阶段二计算（一）：单一材料比消耗量基准",
        "8 种低温材料单位质量复温耗气量跨度超 6 倍，Al/G10 显著高于 Cu/Fe/W",
        "依据：第 2 章 2.5.1 节，表 2-5（对照 Zong 2021 Table 2 形式）  |  物性源：NIST (2013) & NBS Monograph 21 (1960)",
        7,
    )
    add_svg_picture(s7, "s7_single_mat_bars", M_LEFT, Y_BODY, 8.28, 5.18, svg_registry, 7)

    add_bullet_panel(
        s7, 9.08, Y_BODY, 3.65, 5.18,
        "物性校核与材料选型启示",
        [
            ("NBS 积分精度校核", "PCHIP + 高斯求积 4→300 K 总焓与原表误差：α-Fe +0.062%、W −0.305%、Nb +0.170%"),
            ("常规主体金属窄带", "Cu / Fe / SS 304 / SS 316 在 4.224 K 下限集中于 0.0521–0.0605 kg/kg"),
            ("重金属拉低单耗", "钨 W 仅 0.0181 kg/kg，为常规金属的 1/3，解释了 QCS-L 比消耗量偏低"),
            ("轻质高比热材料惩罚", "G10（0.0955）与 Al 6061-T6（0.1150）在 200 K 出口分别达 0.283 与 0.341 kg/kg"),
        ],
        accent=C_BLUE,
        bg_color=C_BG_LIGHT,
        title_pt=12.5,
        body_pt=10.8,
    )
    set_notes(
        s7,
        "对照 Zong (2021) 表 2 的范式，本页展示了 8 种典型超导磁体组成材料在 300 K 热氦进气、三种设定出口温度下的无因子比消耗量。"
        "数值上，我们对 NBS Monograph 21 的铁、钨、铌离散表进行了 PCHIP 插值和高斯积分校验，4 到 300 K 总焓偏差均在 0.31% 以内。"
        "横向对比可见，不同材料单耗跨度超过 6 倍：重金属钨最低（0.0181 kg/kg），传统超导磁体的铜、铁、不锈钢集中在 0.052 到 0.060 kg/kg，而铝合金 6061-T6 和 G10 显著偏高——采用大型铝稳定体或铝支撑壳的磁体在复温规划中必须留出更高用气裕度。"
    )

    # =========================================================================
    # SLIDE 8: Stage 2 Part 2 - Composite Magnets & Two-Stage Volume Comparison
    # =========================================================================
    s8 = prs.slides.add_slide(blank)
    add_header_footer(
        s8,
        "07  阶段二计算（二）：复合超导磁体整机耗气汇总",
        "复合磁体无因子基准为 45–54 kg/t（下限），出口升至 200 K 放大近 3 倍",
        "依据：第 2 章 2.5.2 & 2.6.1 节，表 2-6  |  标况折算 ρSTP = 0.1785 kg/Nm³",
        8,
    )
    # Full-width native three-line table
    add_three_line_table(
        s8, M_LEFT, Y_BODY, M_WIDTH, 3.85,
        headers=[
            "复合超导磁体对象（冷质量）",
            "σ(4.224 K)\nkg/kg | Nm³/kg",
            "σ(50 K)\nkg/kg | Nm³/kg",
            "σ(200 K)\nkg/kg | Nm³/kg",
            "整机总氦气消耗量\n（4.224 / 50 / 200 K）",
        ],
        rows=[
            ["QCS-L 总体 (SS 304, 1 734.49 kg)", "0.04513 | 0.2528", "0.05362 | 0.3004", "0.13395 | 0.7504", "78.3 / 93.0 / 232.3 kg  (439 / 521 / 1 302 Nm³)"],
            ["QCS-L 总体 (SS 316, 1 734.49 kg)", "0.04537 | 0.2542", "0.05390 | 0.3020", "0.13466 | 0.7544", "78.7 / 93.5 / 233.6 kg  (441 / 524 / 1 309 Nm³)"],
            ["  └ QCS-L 前容器 (1 460.99 kg, 33.9% W)", "0.04296 | 0.2407", "0.05104 | 0.2859", "0.12750 | 0.7143", "62.8 / 74.6 / 186.3 kg  (352 / 418 / 1 044 Nm³)"],
            ["  └ QCS-L 后容器 (273.50 kg, 0% W)", "0.05674 | 0.3178", "0.06740 | 0.3776", "0.16838 | 0.9433", "15.5 / 18.4 / 46.1 kg  (87 / 103 / 258 Nm³)"],
            ["MSU 500 MeV 线圈 (6 313.10 kg)", "0.05436 | 0.3045", "0.06458 | 0.3618", "0.16132 | 0.9038", "343.2 / 407.7 / 1 018.4 kg  (1 923 / 2 284 / 5 706 Nm³)"],
            ["铁轭主导参考 (FRIB 22.5 t 尺度)", "0.05309 | 0.2974", "0.06308 | 0.3534", "0.15757 | 0.8827", "1 194.6 / 1 419.2 / 3 545.3 kg  (6 692 / 7 951 / 19 862 Nm³)"],
        ],
        col_widths=[3.25, 1.65, 1.65, 1.65, 3.933],
        col_aligns=[PP_ALIGN.LEFT, PP_ALIGN.CENTER, PP_ALIGN.CENTER, PP_ALIGN.CENTER, PP_ALIGN.LEFT],
        font_pt=10.2,
        header_pt=10.5,
        highlight_rows={0, 4, 5},
    )

    # Bottom two-stage dominance comparison bar (FRIB CIQT scale)
    add_rect(s8, M_LEFT, 5.30, M_WIDTH, 1.42, fill_color=C_BG_TEAL, line_color=C_TEAL, line_pt=1.1)
    add_textbox(
        s8, M_LEFT + 0.18, 5.44, 11.75, 0.34,
        "两阶段消耗体量实算对比（FRIB CIQT 尺度：2 000 L 液氦 = 249.34 kg  +  22.5 t 冷铁磁体）",
        size_pt=12.0, color=C_TEAL, bold=True, margin=(0, 0, 0, 0),
    )
    add_textbox(
        s8, M_LEFT + 0.18, 5.82, 11.75, 0.84,
        "• 全程下限 TO = 4.224 K：阶段一 3.32 kg（占 0.277%） +  阶段二 1 194.57 kg  =  总计 1 197.89 kg（6 710.9 Nm³）\n"
        "• 阶段二 TO = 50 / 200 K：总计 1 422.51 kg（7 969 Nm³）/ 3 548.62 kg（19 880 Nm³），阶段一占比进一步降至 0.234% / 0.094%\n"
        "• 核心工程判据：冷质量显热复温占总用气量 > 99.7%；残余液氦汽化耗气 < 0.3%（但仍须防闪蒸超压）",
        size_pt=10.6, color=C_TEXT, line_spacing=1.32, margin=(0, 0, 0, 0),
    )
    set_notes(
        s8,
        "本页汇总了复合超导磁体在不同设定出口温度下的无因子比消耗量与整机耗气规模。主基准 QCS-L（1.73 吨）在 4.224 K、50 K、200 K 出口下整机需气 78.3、93.0 和 232.3 kg；"
        "同恒温器内不含钨的后容器单耗（0.0567 kg/kg）比含 33.9% 钨的前容器（0.0430 kg/kg）高出 32.1%。"
        "底部用 FRIB CIQT 2000 升液氦叠加 22.5 吨冷铁的真实体量把两个阶段放在一起比较：无论出口取 4.224 K、50 K 还是 200 K，阶段一汽化液氦只消耗 3.32 kg，占比始终低于 0.28%，超过 99.7% 的热氦气都消耗在阶段二的固体冷质量升温上。"
    )

    # =========================================================================
    # SLIDE 9: Second-Law & High-T Pinch-Point Divergence (Figure-Dominant)
    # =========================================================================
    s9 = prs.slides.add_slide(blank)
    add_header_footer(
        s9,
        "08  第二定律边界与高温夹点效应",
        "常出口假设低估真实耗气，进气提温 10–20 K 可消除 300 K 对数发散",
        "依据：第 2 章 2.6.2 节，表 2-8、图 2-2  |  基于 QCS-L (SS 304) 变出口极限 TO(Te) = Te 高精度数值积分",
        9,
    )
    add_svg_picture(s9, "s9_pinch_chart", M_LEFT, Y_BODY, 8.10, 5.18, svg_registry, 9)

    # Right narrow interpretation rail: mini table + 2 sharp callouts
    add_textbox(s9, 8.92, Y_BODY, 3.81, 0.32, "QCS-L 变出口极限积分校核（α = 1）",
                size_pt=12.0, color=C_NAVY, bold=True, margin=(0, 0, 0, 0))
    add_three_line_table(
        s9, 8.92, 1.64, 3.81, 2.55,
        headers=["Tin (K)", "Tend (K)", "σ (kg/kg)"],
        rows=[
            ["300", "200", "0.04373"],
            ["300", "290 / 295", "0.200 / 0.248"],
            ["300", "298 (发散)", "0.31260"],
            ["305", "300 (收敛)", "0.25094"],
            ["310", "300 (收敛)", "0.20465"],
            ["320", "300 (收敛)", "0.16029"],
        ],
        col_widths=[0.95, 1.46, 1.40],
        col_aligns=[PP_ALIGN.CENTER, PP_ALIGN.CENTER, PP_ALIGN.CENTER],
        font_pt=10.2,
        header_pt=10.2,
        highlight_rows={2, 4, 5},
        divider_before_rows={3},
    )
    add_bullet_panel(
        s9, 8.92, 4.38, 3.81, 2.08,
        "进入下一阶段建模的两条物理认识",
        [
            ("Jensen 低估效应", "1/ΔhG(TO) 为凸函数，常平均出口必然低估真实变出口耗气；50 K 以下截断差仅 0.01%"),
            ("提温进气收益", "Tin 由 305 K 提至 320 K，300 K 终温理论耗氦直降 36.1%"),
        ],
        accent=C_CORAL,
        bg_color=C_BG_RED,
        title_pt=11.5,
        body_pt=10.2,
    )
    set_notes(
        s9,
        "最后一步定量验证常出口无因子基准的物理边界。热力学第二定律要求 TO >= Te，因此全温区恒定 TO = 4.224 K 只是数学下界；按 Jensen 不等式，常平均出口也会系统性低估变出口积分。"
        "更重要的是左图揭示的高温夹点对数发散：在 300 K 进气、理想变出口 TO=Te 下，QCS-L 复温到 200 K 只需 0.044 kg/kg，但冲向 290、295、298 K 时耗气迅速攀升至 0.200、0.248 和 0.313 kg/kg 并趋于无穷。"
        "只要工程上将进气适度加热到 310 K 或 320 K，300 K 终温积分立即收敛为 0.205 和 0.160 kg/kg，进气每提高 15–20 K 可带来超过三分之一的理论节气效果。"
    )

    # =========================================================================
    # SLIDE 10: Grand Summary & Next-Stage Modeling Roadmap (Synthesis)
    # =========================================================================
    s10 = prs.slides.add_slide(blank)
    add_header_footer(
        s10,
        "09  两阶段无因子汇总与后续建模方向",
        "基准计算锁定耗氦主导温段，下一步引入显热利用因子 α 与 ΔTmax 约束",
        "依据：第 2 章 2.6 节，表 2-7  |  衔接第 3 章：显热利用因子、变出口模型与热应力爬坡供气",
        10,
    )
    # Top half: Clean grand summary table (Table 2-7)
    add_three_line_table(
        s10, M_LEFT, Y_BODY, M_WIDTH, 2.75,
        headers=["复温阶段与基准对象", "出口设定 TO", "质量比消耗量", "标况体积比", "每吨磁体 / 每升液氦参考"],
        rows=[
            ["阶段一：残余液氦汽化", "4.2238 K (下限)", "0.013325 kg/kg LHe", "0.07465 Nm³/kg", "1.661 g/L LHe (0.0093 Nm³/L)"],
            ["阶段二：QCS-L 主基准 (69.65 kJ/kg)", "4.224 / 50 / 200 K", "0.0451 / 0.0536 / 0.1340", "0.253 / 0.300 / 0.750", "45.1 / 53.6 / 134.0 kg/t"],
            ["阶段二：常规 Cu/SS & Fe 基 (81.9–83.9)", "4.224 / 50 / 200 K", "0.0531–0.0544 → 0.1613", "0.297–0.305 → 0.904", "53.1–54.4 → 157.6–161.3 kg/t"],
            ["阶段二：QCS-L 变出口极限 (Tin=310/320 K)", "TO(Te) = Te (α=1)", "0.2047 / 0.1603 kg/kg", "1.147 / 0.898 Nm³/kg", "204.7 / 160.3 kg/t (达 300 K)"],
        ],
        col_widths=[3.45, 1.85, 2.35, 2.10, 2.383],
        col_aligns=[PP_ALIGN.LEFT, PP_ALIGN.CENTER, PP_ALIGN.CENTER, PP_ALIGN.CENTER, PP_ALIGN.CENTER],
        font_pt=10.5,
        header_pt=10.8,
        highlight_rows={0, 1, 3},
    )

    # Bottom half: 3 focused next-step modeling tracks (open, non-card-bloated columns aligned on guides)
    add_textbox(s10, M_LEFT, 4.25, M_WIDTH, 0.34, "下一阶段精细建模三项落地路径",
                size_pt=13.5, color=C_NAVY, bold=True, margin=(0, 0, 0, 0))
    tracks = [
        (M_LEFT, C_NAVY, "1. 引入显热利用因子 α",
         "将理想基准 σmin 拓展至真实非完全换热工况 σ = σmin / α；结合流道雷诺数、传热单元数 NTU 或工程实测数据标定分段 α(Te)。"),
        (M_LEFT + 4.18, C_TEAL, "2. 构建变出口温度模型 TO(Te)",
         "摆脱常出口假设的 Jensen 低估偏差；重点精细刻画 200–300 K 高温主导区（占总焓约 50% 及总耗气 > 75%）的气–固出口温差演变。"),
        (M_LEFT + 8.36, C_CORAL, "3. 耦合 ΔTmax 爬坡与寄生漏热",
         "将式 (2-10) 爬坡进气 Tin(Te) = min(Te + ΔTmax, Tin,max) 纳入积分并评估 310–330 K 加热功率与恒温器末段漏热收尾的联合节能边界。"),
    ]
    for tx, col, t_hdr, t_body in tracks:
        add_rect(s10, tx, 4.70, 3.77, 1.98, fill_color=C_BG_LIGHT, line_color=C_BORDER, line_pt=0.8)
        add_rect(s10, tx, 4.70, 3.77, 0.055, fill_color=col, line_color=None)
        tb = s10.shapes.add_textbox(Inches(tx + 0.16), Inches(4.86), Inches(3.45), Inches(1.72))
        tf = tb.text_frame
        tf.word_wrap = True
        p1 = tf.paragraphs[0]
        p1.space_after = Pt(6)
        r1 = p1.add_run()
        r1.text = t_hdr
        set_run_font(r1, size_pt=12.5, color=col, bold=True)
        p2 = tf.add_paragraph()
        p2.line_spacing = 1.32
        r2 = p2.add_run()
        r2.text = t_body
        set_run_font(r2, size_pt=11.0, color=C_TEXT, bold=False)

    set_notes(
        s10,
        "总结全篇计算的核心数字：阶段一汽化常压液氦最低仅需 0.0133 kg/kg；阶段二无因子基准下，QCS-L 和常规 Cu/Fe 磁体分别约 45.1 与 53.1–54.4 kg/t，出口升至 200 K 时放大至近 3 倍；"
        "当计入第二定律变出口极限且进气提温至 310–320 K 时，QCS-L 彻底复温至 300 K 的理论耗氦收敛在 160–205 kg/t。"
        "下一步工作将直接承接这些基准，重点推进三件事：标定显热利用因子 α、构建 200–300 K 变出口温度模型、并耦合 ΔTmax 爬坡进气与末段漏热收尾的工程优化。"
    )

    OUT_PPTX.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(OUT_PPTX))
    embed_svgs_in_pptx(OUT_PPTX, svg_registry)
    print(f"Built PPTX with {len(prs.slides)} slides & {len(svg_registry)} vector SVGs -> {OUT_PPTX}")


if __name__ == "__main__":
    build_deck()
