#!/usr/bin/env python3
"""Rebuild 超导磁体复温过程相关的计算.docx from cover to bibliography with UCAS thesis styling,
reorganized Chapter 1 & Chapter 2 logic, native Word OMML equations, three-line tables,
automatic GB/T 7714-2015 sequential bibliography & cross-references, and unified 600 DPI figures."""

from __future__ import annotations

import copy
import os
import re
import shutil
import struct
import subprocess
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

WARMUP_DIR = Path("/Users/caijinpeng/Desktop/Database/课题/SCM-Warmup")
DOCX_PATH = WARMUP_DIR / "Text" / "超导磁体复温过程相关的计算.docx"
BASE_TEMPLATE_DOCX = WARMUP_DIR / "Text" / "archive" / "超导磁体复温过程相关的计算.pre_reorg.backup.docx"
FIGURES_DIR = WARMUP_DIR / "Figures"
LATEX_IMG_DIR = WARMUP_DIR / "LaTeX" / "Img"

FIG_PATHS = {
    "fig1_1": FIGURES_DIR / "fig1_1_critical_phase_diagram.png",
    "fig1_2": FIGURES_DIR / "fig1_1_warmup_schematic.png",
    "fig2_1": FIGURES_DIR / "fig_2_1_ce_enthalpy.png",
    "fig2_2": FIGURES_DIR / "fig1_stage1_lhe_vaporization.png",
    "fig2_3": FIGURES_DIR / "fig2_stage2_scm_vs_TO.png",
    "fig2_4": FIGURES_DIR / "fig4_stage2_vs_Tc_zong_dual.png",
    "fig2_5": FIGURES_DIR / "fig3_both_stages_vs_Tin.png",
    "fig2_6": FIGURES_DIR / "fig_2_2_sigma_pinch.png",
}

# Exact printable width: A4 (11906) - left (1800) - right (1800) = 8306 twips (~14.65 cm)
TEXT_WIDTH_TWIPS = 8306
FIG_WIDTH_EMU = 5220000  # 14.50 cm

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
XML_NS = "http://www.w3.org/XML/1998/namespace"
REL_PKG_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

NAMESPACES = {
    "wpc": "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
    "cx": "http://schemas.microsoft.com/office/drawing/2014/chartex",
    "cx1": "http://schemas.microsoft.com/office/drawing/2015/9/8/chartex",
    "cx2": "http://schemas.microsoft.com/office/drawing/2015/10/21/chartex",
    "cx3": "http://schemas.microsoft.com/office/drawing/2016/5/9/chartex",
    "cx4": "http://schemas.microsoft.com/office/drawing/2016/5/10/chartex",
    "cx5": "http://schemas.microsoft.com/office/drawing/2016/5/11/chartex",
    "cx6": "http://schemas.microsoft.com/office/drawing/2016/5/12/chartex",
    "cx7": "http://schemas.microsoft.com/office/drawing/2016/5/13/chartex",
    "cx8": "http://schemas.microsoft.com/office/drawing/2016/5/14/chartex",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "o": "urn:schemas-microsoft-com:office:office",
    "r": R_NS,
    "m": M_NS,
    "v": "urn:schemas-microsoft-com:vml",
    "wp14": "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
    "wp": WP_NS,
    "a": A_NS,
    "pic": PIC_NS,
    "w": W_NS,
    "w14": W14_NS,
    "w10": "urn:schemas-microsoft-com:office:word",
    "w15": "http://schemas.microsoft.com/office/word/2012/wordml",
    "wpg": "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
    "wpi": "http://schemas.microsoft.com/office/word/2010/wordprocessingInk",
    "wne": "http://schemas.microsoft.com/office/word/2006/wordml",
    "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    "wpsCustomData": "http://www.wps.cn/officeDocument/2013/wpsCustomData",
}

for _prefix, _uri in NAMESPACES.items():
    ET.register_namespace(_prefix, _uri)


def wtag(local: str) -> str:
    return f"{{{W_NS}}}{local}"


def w14tag(local: str) -> str:
    return f"{{{W14_NS}}}{local}"


def mtag(local: str) -> str:
    return f"{{{M_NS}}}{local}"


def rtag(local: str) -> str:
    return f"{{{R_NS}}}{local}"


def wptag(local: str) -> str:
    return f"{{{WP_NS}}}{local}"


def atag(local: str) -> str:
    return f"{{{A_NS}}}{local}"


def pictag(local: str) -> str:
    return f"{{{PIC_NS}}}{local}"


_para_counter = 0x3A000000
_bm_counter = 300
_docpr_counter = 20


def next_para_id() -> str:
    global _para_counter
    _para_counter += 1
    return f"{_para_counter:08X}"


def next_bm_id() -> str:
    global _bm_counter
    _bm_counter += 1
    return str(_bm_counter)


def next_docpr_id() -> str:
    global _docpr_counter
    _docpr_counter += 1
    return str(_docpr_counter)


def read_png_size(path: Path) -> tuple[int, int]:
    data = path.read_bytes()
    if data[:8] != b"\x89PNG\r\n\x1a\n":
        raise ValueError(f"Not a PNG file: {path}")
    w, h = struct.unpack(">II", data[16:24])
    return w, h


# =============================================================================
# Bibliography Catalog (resolved dynamically in first-appearance order)
# =============================================================================
BIB_CATALOG: dict[str, list[tuple[str, bool]]] = {
    "sanfilippo2024": [
        ("SANFILIPPO S. Superconducting accelerator magnets[R/OL]. Geneva: CERN Accelerator School Proceedings, 2024 [2026-12-03]. ", False),
        ("https://arxiv.org/abs/2602.19830.", False),
    ],
    "yao2021": [
        ("YAO C, MA Y W. Superconducting materials: Challenges and opportunities for large-scale applications[J]. ", False),
        ("iScience", True),
        (", 2021, 24(6): 102541. DOI:10.1016/j.isci.2021.102541.", False),
    ],
    "lebrun2014": [
        ("LEBRUN P, TAVIAN L. Cooling with superfluid helium[R]//CERN-2014-005. Geneva: CERN, 2014: 453-476. DOI:10.5170/CERN-2014-005.453.", False),
    ],
    "green2022": [
        ("GREEN M A. Methods of speeding up the cool-down of superconducting magnets that are cooled using small coolers at temperatures below 30 K[J]. ", False),
        ("IOP Conference Series: Materials Science and Engineering", True),
        (", 2022, 1240(1): 012139. DOI:10.1088/1757-899X/1240/1/012139.", False),
    ],
    "lebrun1998": [
        ("LEBRUN P, RIDDONE G, TAVIAN L, et al. Cooldown and warmup studies for the Large Hadron Collider[R]//LHC Project Report 214. Geneva: CERN, 1998.", False),
    ],
    "zong2023": [
        ("ZONG Z. Cryogenic processes of SuperKEKB superconducting magnet cryostat with continuous flow of saturated liquid helium[J]. ", False),
        ("Applied Thermal Engineering", True),
        (", 2023, 219: 119349. DOI:10.1016/j.applthermaleng.2022.119349.", False),
    ],
    "parma2014": [
        ("PARMA V. Cryostat design[R]//CERN-2014-005. Geneva: CERN, 2014: 353-399. DOI:10.5170/CERN-2014-005.353.", False),
    ],
    "zong2017": [
        ("ZONG Z, OHUCHI N, TSUCHIYA K, et al. Experimental study on heat transfer through a few layers of multilayer insulation from 300 K to 4.2 K[J]. ", False),
        ("IOP Conference Series: Materials Science and Engineering", True),
        (", 2017, 171(1): 012089. DOI:10.1088/1757-899X/171/1/012089.", False),
    ],
    "ohuchi2022": [
        ("OHUCHI N, ARIMOTO Y, AKAI K, et al. SuperKEKB beam final focus superconducting magnet system[J]. ", False),
        ("Nuclear Instruments and Methods in Physics Research Section A", True),
        (", 2022, 1021: 165930. DOI:10.1016/j.nima.2021.165930.", False),
    ],
    "bradley2013": [
        ("BRADLEY P E, RADEBAUGH R. Properties of selected materials at cryogenic temperatures[R]. Boulder: National Institute of Standards and Technology (NIST PubID 913059), 2013.", False),
    ],
    "zong2021": [
        ("ZONG Z. Specific liquid requirement to cool down cryogenic equipment[J]. ", False),
        ("Cryogenics", True),
        (", 2021, 119: 103368. DOI:10.1016/j.cryogenics.2021.103368.", False),
    ],
    "corruccini1960": [
        ("CORRUCCINI R J, GNIEWEK J J. Specific heats and enthalpies of technical solids at low temperatures: a compilation from the literature[R]. Washington, D. C.: National Bureau of Standards Monograph 21, 1960.", False),
    ],
    "mallory1979": [
        ("MALLORY M L. Operating experience with the Michigan State University superconducting cyclotron cryogenic system[C]//Proceedings of the Eighth International Conference on Cyclotrons and their Applications. Bloomington: IEEE, 1979: 2138-2141.", False),
    ],
    "hasan2022": [
        ("HASAN N, GANNI V, FILA A, et al. Design of cryogenic heat exchangers and associated sub-systems for controlled cool-down and testing of superconducting magnets at FRIB[J]. ", False),
        ("IOP Conference Series: Materials Science and Engineering", True),
        (", 2022, 1240(1): 012063. DOI:10.1088/1757-899X/1240/1/012063.", False),
    ],
}

_CIT_ORDER: list[str] = []
_CIT_INDEX: dict[str, int] = {}
_INLINE_OMML: dict[str, ET.Element] = {}
_SEC_NUM_LABELS: dict[str, str] = {}


def get_bib_num(key: str) -> int:
    if key not in BIB_CATALOG:
        raise KeyError(f"Unknown bibliography key: {key}")
    if key not in _CIT_INDEX:
        _CIT_ORDER.append(key)
        _CIT_INDEX[key] = len(_CIT_ORDER)
    return _CIT_INDEX[key]


# =============================================================================
# OOXML Element Helpers & Recursive Rich Markup Parser
# =============================================================================
def make_rpr(
    bold: bool = False,
    italic: bool = False,
    vert_align: str | None = None,
    sz: int | None = None,
    east_asia_font: str | None = "SimSun",
    ascii_font: str | None = "Times New Roman",
    color: str | None = None,
) -> ET.Element:
    rpr = ET.Element(wtag("rPr"))
    if ascii_font or east_asia_font:
        rf = ET.SubElement(rpr, wtag("rFonts"))
        if ascii_font:
            rf.set(wtag("ascii"), ascii_font)
            rf.set(wtag("hAnsi"), ascii_font)
        if east_asia_font:
            rf.set(wtag("eastAsia"), east_asia_font)
        rf.set(wtag("cs"), ascii_font or "Times New Roman")
    if bold:
        ET.SubElement(rpr, wtag("b"))
        ET.SubElement(rpr, wtag("bCs"))
    if italic:
        ET.SubElement(rpr, wtag("i"))
        ET.SubElement(rpr, wtag("iCs"))
    if color:
        ET.SubElement(rpr, wtag("color")).set(wtag("val"), color)
    if sz is not None:
        ET.SubElement(rpr, wtag("sz")).set(wtag("val"), str(sz))
        ET.SubElement(rpr, wtag("szCs")).set(wtag("val"), str(sz))
    if vert_align:
        ET.SubElement(rpr, wtag("vertAlign")).set(wtag("val"), vert_align)
    lang = ET.SubElement(rpr, wtag("lang"))
    lang.set(wtag("val"), "en-US")
    lang.set(wtag("eastAsia"), "zh-CN")
    return rpr


def add_run(
    p: ET.Element,
    text: str,
    bold: bool = False,
    italic: bool = False,
    vert_align: str | None = None,
    sz: int | None = None,
    east_asia_font: str | None = "SimSun",
    ascii_font: str | None = "Times New Roman",
    color: str | None = None,
) -> None:
    if not text:
        return
    r = ET.SubElement(p, wtag("r"))
    r.append(
        make_rpr(
            bold=bold,
            italic=italic,
            vert_align=vert_align,
            sz=sz,
            east_asia_font=east_asia_font,
            ascii_font=ascii_font,
            color=color,
        )
    )
    t = ET.SubElement(r, wtag("t"))
    if text.startswith(" ") or text.endswith(" ") or "  " in text:
        t.set(f"{{{XML_NS}}}space", "preserve")
    t.text = text


def add_field(
    p: ET.Element,
    instr: str,
    display_text: str,
    vert_align: str | None = None,
    sz: int | None = None,
    bold: bool = False,
    east_asia_font: str | None = "SimSun",
    ascii_font: str | None = "Times New Roman",
) -> None:
    def _mk_r() -> ET.Element:
        r = ET.SubElement(p, wtag("r"))
        r.append(
            make_rpr(
                bold=bold,
                vert_align=vert_align,
                sz=sz,
                east_asia_font=east_asia_font,
                ascii_font=ascii_font,
            )
        )
        return r

    r1 = _mk_r()
    ET.SubElement(r1, wtag("fldChar")).set(wtag("fldCharType"), "begin")

    r2 = _mk_r()
    it = ET.SubElement(r2, wtag("instrText"))
    it.set(f"{{{XML_NS}}}space", "preserve")
    it.text = f" {instr} "

    r3 = _mk_r()
    ET.SubElement(r3, wtag("fldChar")).set(wtag("fldCharType"), "separate")

    r4 = _mk_r()
    t = ET.SubElement(r4, wtag("t"))
    if display_text.startswith(" ") or display_text.endswith(" "):
        t.set(f"{{{XML_NS}}}space", "preserve")
    t.text = display_text

    r5 = _mk_r()
    ET.SubElement(r5, wtag("fldChar")).set(wtag("fldCharType"), "end")


def add_ref_field(p: ET.Element, ref_key: str, sz: int | None = None) -> None:
    ref_num = get_bib_num(ref_key)
    add_field(p, f"REF _RefBib{ref_num} \\r \\h", f"[{ref_num}]", vert_align="superscript", sz=sz)


def add_eq_ref_field(p: ET.Element, eq_label: str, sz: int | None = None) -> None:
    bm = f"_RefEq{eq_label.replace('-', '_')}"
    add_field(p, f"REF {bm} \\h", f"({eq_label})", sz=sz)


def add_tab_ref_field(p: ET.Element, tab_label: str, sz: int | None = None) -> None:
    bm = f"_RefTab{tab_label.replace('-', '_')}"
    add_field(p, f"REF {bm} \\h", f"表 {tab_label}", sz=sz)


def add_fig_ref_field(p: ET.Element, fig_label: str, sz: int | None = None) -> None:
    bm = f"_RefFig{fig_label.replace('-', '_')}"
    add_field(p, f"REF {bm} \\h", f"图 {fig_label}", sz=sz)


def add_sec_ref_field(p: ET.Element, sec_id: str, sz: int | None = None) -> None:
    bm = f"_RefSec{sec_id.replace('.', '_')}"
    disp = _SEC_NUM_LABELS.get(sec_id, sec_id)
    add_field(p, f"REF {bm} \\r \\h", disp, sz=sz)


def append_inline_omml(p: ET.Element, key: str, sz: int | None = None) -> None:
    om = copy.deepcopy(_INLINE_OMML[key])
    val = str(sz if sz is not None else 24)
    for mr in om.findall(f".//{mtag('r')}"):
        wrpr = mr.find(wtag("rPr"))
        if wrpr is None:
            wrpr = ET.Element(wtag("rPr"))
            idx = 1 if mr.find(mtag("rPr")) is not None else 0
            mr.insert(idx, wrpr)
        rf = wrpr.find(wtag("rFonts"))
        if rf is None:
            rf = ET.SubElement(wrpr, wtag("rFonts"))
        rf.set(wtag("ascii"), "Cambria Math")
        rf.set(wtag("hAnsi"), "Cambria Math")
        rf.set(wtag("cs"), "Cambria Math")
        for tag in ("sz", "szCs"):
            el = wrpr.find(wtag(tag))
            if el is None:
                el = ET.SubElement(wrpr, wtag(tag))
            el.set(wtag("val"), val)
    p.append(om)


# Recursive rich-text tokenizer: supports arbitrary nesting of **...**, *...*, <sub>...</sub>, <sup>...</sup>
_LEAF_TOKEN_RE = re.compile(
    r"(\*\*|<sub>|</sub>|<sup>|</sup>|\*|"
    r"\[ref:[a-zA-Z0-9_]+\]|\[eq:[\d\-]+\]|\[tab:[\d\-]+\]|"
    r"\[fig:[\d\-]+\]|\[sec:[\d.]+\]|\[imath:[a-zA-Z0-9_]+\])"
)


def append_rich_runs(
    p: ET.Element,
    markup: str,
    base_bold: bool = False,
    base_italic: bool = False,
    vert_align: str | None = None,
    sz: int | None = None,
    color: str | None = None,
    east_asia_font: str | None = "SimSun",
    ascii_font: str | None = "Times New Roman",
) -> None:
    """Parse nested bold (**), italic (*), <sub>/<sup>, and cross-reference tokens cleanly."""
    i = 0
    n = len(markup)
    while i < n:
        m = _LEAF_TOKEN_RE.search(markup, i)
        if not m:
            add_run(
                p,
                markup[i:],
                bold=base_bold,
                italic=base_italic,
                vert_align=vert_align,
                sz=sz,
                color=color,
                east_asia_font=east_asia_font,
                ascii_font=ascii_font,
            )
            break
        if m.start() > i:
            add_run(
                p,
                markup[i : m.start()],
                bold=base_bold,
                italic=base_italic,
                vert_align=vert_align,
                sz=sz,
                color=color,
                east_asia_font=east_asia_font,
                ascii_font=ascii_font,
            )
        tok = m.group(0)
        if tok == "**":
            end = markup.find("**", m.end())
            if end == -1:
                raise ValueError(f"Unclosed ** in markup: {markup}")
            append_rich_runs(
                p,
                markup[m.end() : end],
                base_bold=True,
                base_italic=base_italic,
                vert_align=vert_align,
                sz=sz,
                color=color,
                east_asia_font=east_asia_font,
                ascii_font=ascii_font,
            )
            i = end + 2
        elif tok == "*":
            end = markup.find("*", m.end())
            if end == -1:
                raise ValueError(f"Unclosed * in markup: {markup}")
            append_rich_runs(
                p,
                markup[m.end() : end],
                base_bold=base_bold,
                base_italic=True,
                vert_align=vert_align,
                sz=sz,
                color=color,
                east_asia_font=east_asia_font,
                ascii_font=ascii_font,
            )
            i = end + 1
        elif tok == "<sub>":
            end = markup.find("</sub>", m.end())
            if end == -1:
                raise ValueError(f"Unclosed <sub> in markup: {markup}")
            append_rich_runs(
                p,
                markup[m.end() : end],
                base_bold=base_bold,
                base_italic=base_italic,
                vert_align="subscript",
                sz=sz,
                color=color,
                east_asia_font=east_asia_font,
                ascii_font=ascii_font,
            )
            i = end + 6
        elif tok == "<sup>":
            end = markup.find("</sup>", m.end())
            if end == -1:
                raise ValueError(f"Unclosed <sup> in markup: {markup}")
            append_rich_runs(
                p,
                markup[m.end() : end],
                base_bold=base_bold,
                base_italic=base_italic,
                vert_align="superscript",
                sz=sz,
                color=color,
                east_asia_font=east_asia_font,
                ascii_font=ascii_font,
            )
            i = end + 6
        elif tok.startswith("[ref:"):
            add_ref_field(p, tok[5:-1], sz=sz)
            i = m.end()
        elif tok.startswith("[eq:"):
            add_eq_ref_field(p, tok[4:-1], sz=sz)
            i = m.end()
        elif tok.startswith("[tab:"):
            add_tab_ref_field(p, tok[5:-1], sz=sz)
            i = m.end()
        elif tok.startswith("[fig:"):
            add_fig_ref_field(p, tok[5:-1], sz=sz)
            i = m.end()
        elif tok.startswith("[sec:"):
            add_sec_ref_field(p, tok[5:-1], sz=sz)
            i = m.end()
        elif tok.startswith("[imath:"):
            append_inline_omml(p, tok[7:-1], sz=sz)
            i = m.end()
        else:
            raise ValueError(f"Unexpected token {tok!r} in markup: {markup}")


def make_heading(
    style_id: str,
    text: str,
    *,
    no_num: bool = False,
    page_break: bool = False,
    center: bool = False,
    bookmark_sec: str | None = None,
    sec_num_label: str | None = None,
) -> ET.Element:
    if bookmark_sec and sec_num_label:
        _SEC_NUM_LABELS[bookmark_sec] = sec_num_label

    p = ET.Element(wtag("p"))
    p.set(w14tag("paraId"), next_para_id())
    ppr = ET.SubElement(p, wtag("pPr"))
    ET.SubElement(ppr, wtag("pStyle")).set(wtag("val"), style_id)
    if page_break:
        ET.SubElement(ppr, wtag("pageBreakBefore"))
    if no_num:
        np = ET.SubElement(ppr, wtag("numPr"))
        ET.SubElement(np, wtag("ilvl")).set(wtag("val"), "0")
        ET.SubElement(np, wtag("numId")).set(wtag("val"), "0")
    if center:
        ET.SubElement(ppr, wtag("jc")).set(wtag("val"), "center")

    if bookmark_sec:
        bm_id = next_bm_id()
        bm_name = f"_RefSec{bookmark_sec.replace('.', '_')}"
        bs = ET.SubElement(p, wtag("bookmarkStart"))
        bs.set(wtag("id"), bm_id)
        bs.set(wtag("name"), bm_name)

    r = ET.SubElement(p, wtag("r"))
    rrpr = ET.SubElement(r, wtag("rPr"))
    rf = ET.SubElement(rrpr, wtag("rFonts"))
    rf.set(wtag("ascii"), "Times New Roman")
    rf.set(wtag("hAnsi"), "Times New Roman")
    rf.set(wtag("eastAsia"), "SimHei")
    rf.set(wtag("hint"), "eastAsia")
    rlang = ET.SubElement(rrpr, wtag("lang"))
    rlang.set(wtag("val"), "en-US")
    rlang.set(wtag("eastAsia"), "zh-CN")
    t = ET.SubElement(r, wtag("t"))
    if text.startswith(" ") or text.endswith(" "):
        t.set(f"{{{XML_NS}}}space", "preserve")
    t.text = text

    if bookmark_sec:
        be = ET.SubElement(p, wtag("bookmarkEnd"))
        be.set(wtag("id"), bm_id)

    return p


def make_rich_paragraph(
    markup: str,
    style_id: str = "1",
    keep_next: bool = False,
    no_indent: bool = False,
    sz: int | None = None,
    space_before: int | None = None,
    space_after: int | None = None,
    line: str = "300",
    jc: str | None = None,
    color: str | None = None,
    east_asia_font: str | None = "SimSun",
    ascii_font: str | None = "Times New Roman",
    page_break: bool = False,
) -> ET.Element:
    p = ET.Element(wtag("p"))
    p.set(w14tag("paraId"), next_para_id())
    ppr = ET.SubElement(p, wtag("pPr"))
    ET.SubElement(ppr, wtag("pStyle")).set(wtag("val"), style_id)
    if page_break:
        ET.SubElement(ppr, wtag("pageBreakBefore"))
    if keep_next:
        ET.SubElement(ppr, wtag("keepNext"))
    if space_before is not None or space_after is not None or line != "300":
        sp = ET.SubElement(ppr, wtag("spacing"))
        if space_before is not None:
            sp.set(wtag("before"), str(space_before))
        if space_after is not None:
            sp.set(wtag("after"), str(space_after))
        sp.set(wtag("line"), line)
        sp.set(wtag("lineRule"), "auto")
    if no_indent:
        ind = ET.SubElement(ppr, wtag("ind"))
        ind.set(wtag("firstLine"), "0")
        ind.set(wtag("firstLineChars"), "0")
    if jc:
        ET.SubElement(ppr, wtag("jc")).set(wtag("val"), "center" if jc == "center" else jc)

    append_rich_runs(
        p,
        markup,
        sz=sz,
        color=color,
        east_asia_font=east_asia_font,
        ascii_font=ascii_font,
    )
    return p


def make_section_break_paragraph(
    *,
    header_rid: str | None = None,
    footer_rid: str | None = None,
    pg_num_fmt: str | None = None,
    pg_num_start: str | None = None,
) -> ET.Element:
    """Create a paragraph carrying sectPr to end the preceding section cleanly."""
    p = ET.Element(wtag("p"))
    p.set(w14tag("paraId"), next_para_id())
    ppr = ET.SubElement(p, wtag("pPr"))
    sect = build_sect_pr(
        header_rid=header_rid,
        footer_rid=footer_rid,
        pg_num_fmt=pg_num_fmt,
        pg_num_start=pg_num_start,
    )
    ppr.append(sect)
    return p


def build_sect_pr(
    *,
    header_rid: str | None = None,
    footer_rid: str | None = None,
    pg_num_fmt: str | None = None,
    pg_num_start: str | None = None,
) -> ET.Element:
    sect = ET.Element(wtag("sectPr"))
    if header_rid:
        hr = ET.SubElement(sect, wtag("headerReference"))
        hr.set(rtag("id"), header_rid)
        hr.set(wtag("type"), "default")
    if footer_rid:
        fr = ET.SubElement(sect, wtag("footerReference"))
        fr.set(rtag("id"), footer_rid)
        fr.set(wtag("type"), "default")
    pgsz = ET.SubElement(sect, wtag("pgSz"))
    pgsz.set(wtag("w"), "11906")
    pgsz.set(wtag("h"), "16838")
    pgmar = ET.SubElement(sect, wtag("pgMar"))
    for k, v in (("top", "1440"), ("right", "1800"), ("bottom", "1440"), ("left", "1800"), ("header", "851"), ("footer", "851"), ("gutter", "0")):
        pgmar.set(wtag(k), v)
    if pg_num_fmt or pg_num_start:
        pnum = ET.SubElement(sect, wtag("pgNumType"))
        if pg_num_fmt:
            pnum.set(wtag("fmt"), pg_num_fmt)
        if pg_num_start:
            pnum.set(wtag("start"), pg_num_start)
    cols = ET.SubElement(sect, wtag("cols"))
    cols.set(wtag("space"), "720")
    cols.set(wtag("num"), "1")
    grid = ET.SubElement(sect, wtag("docGrid"))
    grid.set(wtag("linePitch"), "360")
    grid.set(wtag("charSpace"), "0")
    return sect


def compile_omml_equations(latex_map: dict[str, str]) -> dict[str, ET.Element]:
    keys = list(latex_map.keys())
    md_src = "\n".join(f"EQMARKER_{k}\n\n$$\n{latex_map[k].strip()}\n$$\n" for k in keys)

    with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tf:
        tmp_path = Path(tf.name)
    try:
        subprocess.run(
            ["pandoc", "-f", "markdown+tex_math_dollars", "-t", "docx", "-o", str(tmp_path)],
            input=md_src.encode("utf-8"),
            check=True,
        )
        with zipfile.ZipFile(tmp_path, "r") as z:
            doc_root = ET.fromstring(z.read("word/document.xml"))
    finally:
        tmp_path.unlink(missing_ok=True)

    body = doc_root.find(wtag("body"))
    assert body is not None
    result: dict[str, ET.Element] = {}
    current_key: str | None = None
    for child in list(body):
        if child.tag != wtag("p"):
            continue
        txt = "".join(t.text for t in child.findall(f".//{wtag('t')}") if t.text).strip()
        if txt.startswith("EQMARKER_"):
            current_key = txt[len("EQMARKER_") :]
            continue
        mp = child.find(mtag("oMathPara"))
        if mp is not None and current_key is not None:
            for mr in mp.findall(f".//{mtag('r')}"):
                wrpr = mr.find(wtag("rPr"))
                if wrpr is None:
                    wrpr = ET.Element(wtag("rPr"))
                    idx = 1 if mr.find(mtag("rPr")) is not None else 0
                    mr.insert(idx, wrpr)
                rf = wrpr.find(wtag("rFonts"))
                if rf is None:
                    rf = ET.SubElement(wrpr, wtag("rFonts"))
                rf.set(wtag("ascii"), "Cambria Math")
                rf.set(wtag("hAnsi"), "Cambria Math")
                rf.set(wtag("cs"), "Cambria Math")
                if wrpr.find(wtag("sz")) is None:
                    ET.SubElement(wrpr, wtag("sz")).set(wtag("val"), "24")
                if wrpr.find(wtag("szCs")) is None:
                    ET.SubElement(wrpr, wtag("szCs")).set(wtag("val"), "24")
            result[current_key] = copy.deepcopy(mp)
            current_key = None

    missing = [k for k in keys if k not in result]
    if missing:
        raise RuntimeError(f"Failed to compile OMML equations: {missing}")
    return result


def compile_inline_omml(latex_map: dict[str, str]) -> dict[str, ET.Element]:
    keys = list(latex_map.keys())
    md_src = "\n\n".join(f"IMARK_{k} ${latex_map[k]}$" for k in keys)
    with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tf:
        tmp_path = Path(tf.name)
    try:
        subprocess.run(
            ["pandoc", "-f", "markdown+tex_math_dollars", "-t", "docx", "-o", str(tmp_path)],
            input=md_src.encode("utf-8"),
            check=True,
        )
        with zipfile.ZipFile(tmp_path, "r") as z:
            doc_root = ET.fromstring(z.read("word/document.xml"))
    finally:
        tmp_path.unlink(missing_ok=True)

    body = doc_root.find(wtag("body"))
    assert body is not None
    out: dict[str, ET.Element] = {}
    for p in body.findall(wtag("p")):
        txt = "".join(t.text for t in p.findall(f".//{wtag('t')}") if t.text).strip()
        om = p.find(mtag("oMath"))
        if txt.startswith("IMARK_") and om is not None:
            key = txt.split()[0][len("IMARK_") :]
            out[key] = copy.deepcopy(om)
    return out


def make_equation_table(eq_label: str, omath_para: ET.Element) -> ET.Element:
    col_left, col_mid, col_right = 950, TEXT_WIDTH_TWIPS - 1900, 950
    tbl = ET.Element(wtag("tbl"))
    tblPr = ET.SubElement(tbl, wtag("tblPr"))
    tw = ET.SubElement(tblPr, wtag("tblW"))
    tw.set(wtag("w"), str(TEXT_WIDTH_TWIPS))
    tw.set(wtag("type"), "dxa")
    ET.SubElement(tblPr, wtag("jc")).set(wtag("val"), "center")
    borders = ET.SubElement(tblPr, wtag("tblBorders"))
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = ET.SubElement(borders, wtag(side))
        b.set(wtag("val"), "none")
        b.set(wtag("sz"), "0")
        b.set(wtag("space"), "0")
        b.set(wtag("color"), "auto")
    ET.SubElement(tblPr, wtag("tblLayout")).set(wtag("type"), "fixed")
    mar = ET.SubElement(tblPr, wtag("tblCellMar"))
    for side, val in (("top", "80"), ("bottom", "80"), ("left", "0"), ("right", "0")):
        m_el = ET.SubElement(mar, wtag(side))
        m_el.set(wtag("w"), val)
        m_el.set(wtag("type"), "dxa")

    grid = ET.SubElement(tbl, wtag("tblGrid"))
    for cw in (col_left, col_mid, col_right):
        ET.SubElement(grid, wtag("gridCol")).set(wtag("w"), str(cw))

    tr = ET.SubElement(tbl, wtag("tr"))
    ET.SubElement(ET.SubElement(tr, wtag("trPr")), wtag("cantSplit"))

    # Spacer cell
    tc1 = ET.SubElement(tr, wtag("tc"))
    tc1Pr = ET.SubElement(tc1, wtag("tcPr"))
    w1 = ET.SubElement(tc1Pr, wtag("tcW"))
    w1.set(wtag("w"), str(col_left))
    w1.set(wtag("type"), "dxa")
    ET.SubElement(tc1Pr, wtag("vAlign")).set(wtag("val"), "center")
    p1 = ET.SubElement(tc1, wtag("p"))
    p1.set(w14tag("paraId"), next_para_id())
    ET.SubElement(ET.SubElement(p1, wtag("pPr")), wtag("spacing")).set(wtag("after"), "0")

    # OMML cell
    tc2 = ET.SubElement(tr, wtag("tc"))
    tc2Pr = ET.SubElement(tc2, wtag("tcPr"))
    w2 = ET.SubElement(tc2Pr, wtag("tcW"))
    w2.set(wtag("w"), str(col_mid))
    w2.set(wtag("type"), "dxa")
    ET.SubElement(tc2Pr, wtag("vAlign")).set(wtag("val"), "center")
    p2 = ET.SubElement(tc2, wtag("p"))
    p2.set(w14tag("paraId"), next_para_id())
    p2pr = ET.SubElement(p2, wtag("pPr"))
    ET.SubElement(p2pr, wtag("spacing")).set(wtag("after"), "0")
    ind2 = ET.SubElement(p2pr, wtag("ind"))
    ind2.set(wtag("firstLine"), "0")
    ind2.set(wtag("firstLineChars"), "0")
    ET.SubElement(p2pr, wtag("jc")).set(wtag("val"), "center")
    p2.append(copy.deepcopy(omath_para))

    # Label cell
    tc3 = ET.SubElement(tr, wtag("tc"))
    tc3Pr = ET.SubElement(tc3, wtag("tcPr"))
    w3 = ET.SubElement(tc3Pr, wtag("tcW"))
    w3.set(wtag("w"), str(col_right))
    w3.set(wtag("type"), "dxa")
    ET.SubElement(tc3Pr, wtag("vAlign")).set(wtag("val"), "center")
    p3 = ET.SubElement(tc3, wtag("p"))
    p3.set(w14tag("paraId"), next_para_id())
    p3pr = ET.SubElement(p3, wtag("pPr"))
    ET.SubElement(p3pr, wtag("spacing")).set(wtag("after"), "0")
    ind3 = ET.SubElement(p3pr, wtag("ind"))
    ind3.set(wtag("firstLine"), "0")
    ind3.set(wtag("firstLineChars"), "0")
    ET.SubElement(p3pr, wtag("jc")).set(wtag("val"), "right")

    bm_id = next_bm_id()
    bm_name = f"_RefEq{eq_label.replace('-', '_')}"
    bs = ET.SubElement(p3, wtag("bookmarkStart"))
    bs.set(wtag("id"), bm_id)
    bs.set(wtag("name"), bm_name)
    add_run(p3, f"({eq_label})", sz=24)
    be = ET.SubElement(p3, wtag("bookmarkEnd"))
    be.set(wtag("id"), bm_id)
    return tbl


def make_table_caption(tab_label: str, title: str) -> ET.Element:
    p = ET.Element(wtag("p"))
    p.set(w14tag("paraId"), next_para_id())
    ppr = ET.SubElement(p, wtag("pPr"))
    ET.SubElement(ppr, wtag("pStyle")).set(wtag("val"), "15")
    ET.SubElement(ppr, wtag("keepNext"))
    sp = ET.SubElement(ppr, wtag("spacing"))
    sp.set(wtag("before"), "180")
    sp.set(wtag("after"), "80")
    sp.set(wtag("line"), "240")
    sp.set(wtag("lineRule"), "auto")
    ind = ET.SubElement(ppr, wtag("ind"))
    ind.set(wtag("firstLine"), "0")
    ind.set(wtag("firstLineChars"), "0")
    ET.SubElement(ppr, wtag("jc")).set(wtag("val"), "center")

    bm_id = next_bm_id()
    bm_name = f"_RefTab{tab_label.replace('-', '_')}"
    bs = ET.SubElement(p, wtag("bookmarkStart"))
    bs.set(wtag("id"), bm_id)
    bs.set(wtag("name"), bm_name)
    add_run(p, f"表 {tab_label}", bold=True, sz=21, east_asia_font="SimHei")
    be = ET.SubElement(p, wtag("bookmarkEnd"))
    be.set(wtag("id"), bm_id)

    add_run(p, "  ", bold=True, sz=21, east_asia_font="SimHei")
    append_rich_runs(p, title, base_bold=True, sz=21, east_asia_font="SimHei")
    return p


def make_three_line_table(
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[int],
    alignments: list[str],
    cell_sz: int = 20,
    divider_before_rows: set[int] | None = None,
) -> ET.Element:
    assert sum(col_widths) == TEXT_WIDTH_TWIPS, f"Widths sum {sum(col_widths)} != {TEXT_WIDTH_TWIPS}"
    divider_before_rows = divider_before_rows or set()

    tbl = ET.Element(wtag("tbl"))
    tblPr = ET.SubElement(tbl, wtag("tblPr"))
    tw = ET.SubElement(tblPr, wtag("tblW"))
    tw.set(wtag("w"), str(TEXT_WIDTH_TWIPS))
    tw.set(wtag("type"), "dxa")
    ET.SubElement(tblPr, wtag("jc")).set(wtag("val"), "center")

    borders = ET.SubElement(tblPr, wtag("tblBorders"))
    for side in ("top", "bottom"):
        b = ET.SubElement(borders, wtag(side))
        b.set(wtag("val"), "single")
        b.set(wtag("sz"), "12")
        b.set(wtag("space"), "0")
        b.set(wtag("color"), "000000")
    for side in ("left", "right", "insideH", "insideV"):
        b = ET.SubElement(borders, wtag(side))
        b.set(wtag("val"), "none")
        b.set(wtag("sz"), "0")
        b.set(wtag("space"), "0")
        b.set(wtag("color"), "auto")

    ET.SubElement(tblPr, wtag("tblLayout")).set(wtag("type"), "fixed")
    mar = ET.SubElement(tblPr, wtag("tblCellMar"))
    for side, val in (("top", "55"), ("bottom", "55"), ("left", "65"), ("right", "65")):
        m_el = ET.SubElement(mar, wtag(side))
        m_el.set(wtag("w"), val)
        m_el.set(wtag("type"), "dxa")

    grid = ET.SubElement(tbl, wtag("tblGrid"))
    for cw in col_widths:
        ET.SubElement(grid, wtag("gridCol")).set(wtag("w"), str(cw))

    def _fill_cell(
        tr: ET.Element,
        text: str,
        width: int,
        align: str,
        is_header: bool = False,
        top_rule: tuple[str, str] | None = None,
        bottom_rule: tuple[str, str] | None = None,
    ) -> None:
        tc = ET.SubElement(tr, wtag("tc"))
        tcPr = ET.SubElement(tc, wtag("tcPr"))
        w_el = ET.SubElement(tcPr, wtag("tcW"))
        w_el.set(wtag("w"), str(width))
        w_el.set(wtag("type"), "dxa")
        if top_rule or bottom_rule:
            tcB = ET.SubElement(tcPr, wtag("tcBorders"))
            if top_rule:
                tb = ET.SubElement(tcB, wtag("top"))
                tb.set(wtag("val"), "single")
                tb.set(wtag("sz"), top_rule[0])
                tb.set(wtag("space"), "0")
                tb.set(wtag("color"), top_rule[1])
            if bottom_rule:
                bb = ET.SubElement(tcB, wtag("bottom"))
                bb.set(wtag("val"), "single")
                bb.set(wtag("sz"), bottom_rule[0])
                bb.set(wtag("space"), "0")
                bb.set(wtag("color"), bottom_rule[1])
        ET.SubElement(tcPr, wtag("vAlign")).set(wtag("val"), "center")

        for line in text.split("\n"):
            p = ET.SubElement(tc, wtag("p"))
            p.set(w14tag("paraId"), next_para_id())
            ppr = ET.SubElement(p, wtag("pPr"))
            sp = ET.SubElement(ppr, wtag("spacing"))
            sp.set(wtag("before"), "0")
            sp.set(wtag("after"), "0")
            sp.set(wtag("line"), "240")
            sp.set(wtag("lineRule"), "auto")
            ind = ET.SubElement(ppr, wtag("ind"))
            ind.set(wtag("firstLine"), "0")
            ind.set(wtag("firstLineChars"), "0")
            ET.SubElement(ppr, wtag("jc")).set(wtag("val"), align)
            append_rich_runs(p, line, base_bold=is_header, sz=cell_sz)

    tr_h = ET.SubElement(tbl, wtag("tr"))
    trPr_h = ET.SubElement(tr_h, wtag("trPr"))
    ET.SubElement(trPr_h, wtag("tblHeader"))
    ET.SubElement(trPr_h, wtag("cantSplit"))
    for h_txt, cw, al in zip(headers, col_widths, alignments):
        _fill_cell(tr_h, h_txt, cw, "center" if al != "left" else "left", is_header=True, bottom_rule=("6", "000000"))

    for r_idx, row in enumerate(rows):
        tr = ET.SubElement(tbl, wtag("tr"))
        ET.SubElement(ET.SubElement(tr, wtag("trPr")), wtag("cantSplit"))
        top_r = ("4", "A6A6A6") if r_idx in divider_before_rows else None
        for cell_txt, cw, al in zip(row, col_widths, alignments):
            _fill_cell(tr, cell_txt, cw, al, is_header=False, top_rule=top_r)

    return tbl


def make_table_note(text: str) -> ET.Element:
    return make_rich_paragraph(
        text,
        style_id="1",
        no_indent=True,
        sz=19,
        space_before=50,
        space_after=140,
        line="260",
        jc="both",
        color="333333",
    )


def make_figure_elements(fig_label: str, caption: str, r_id: str, png_path: Path) -> list[ET.Element]:
    w_px, h_px = read_png_size(png_path)
    cx = FIG_WIDTH_EMU
    cy = int(round(cx * h_px / w_px))
    docpr_id = next_docpr_id()

    p_img = ET.Element(wtag("p"))
    p_img.set(w14tag("paraId"), next_para_id())
    ppr = ET.SubElement(p_img, wtag("pPr"))
    ET.SubElement(ppr, wtag("pStyle")).set(wtag("val"), "1")
    ET.SubElement(ppr, wtag("keepNext"))
    sp = ET.SubElement(ppr, wtag("spacing"))
    sp.set(wtag("before"), "140")
    sp.set(wtag("after"), "60")
    sp.set(wtag("line"), "240")
    sp.set(wtag("lineRule"), "auto")
    ind = ET.SubElement(ppr, wtag("ind"))
    ind.set(wtag("firstLine"), "0")
    ind.set(wtag("firstLineChars"), "0")
    ET.SubElement(ppr, wtag("jc")).set(wtag("val"), "center")

    r = ET.SubElement(p_img, wtag("r"))
    drawing = ET.SubElement(r, wtag("drawing"))
    inline = ET.SubElement(drawing, wptag("inline"))
    for attr in ("distT", "distB", "distL", "distR"):
        inline.set(attr, "0")
    ext = ET.SubElement(inline, wptag("extent"))
    ext.set("cx", str(cx))
    ext.set("cy", str(cy))
    eff = ET.SubElement(inline, wptag("effectExtent"))
    for attr in ("l", "t", "r", "b"):
        eff.set(attr, "0")
    docPr = ET.SubElement(inline, wptag("docPr"))
    docPr.set("id", docpr_id)
    docPr.set("name", f"Figure_{fig_label}")
    cNv = ET.SubElement(inline, wptag("cNvGraphicFramePr"))
    ET.SubElement(cNv, atag("graphicFrameLocks")).set("noChangeAspect", "1")

    graphic = ET.SubElement(inline, atag("graphic"))
    gdata = ET.SubElement(graphic, atag("graphicData"))
    gdata.set("uri", PIC_NS)

    pic = ET.SubElement(gdata, pictag("pic"))
    nvPicPr = ET.SubElement(pic, pictag("nvPicPr"))
    cNvPr = ET.SubElement(nvPicPr, pictag("cNvPr"))
    cNvPr.set("id", docpr_id)
    cNvPr.set("name", png_path.name)
    ET.SubElement(nvPicPr, pictag("cNvPicPr"))

    blipFill = ET.SubElement(pic, pictag("blipFill"))
    ET.SubElement(blipFill, atag("blip")).set(rtag("embed"), r_id)
    ET.SubElement(ET.SubElement(blipFill, atag("stretch")), atag("fillRect"))

    spPr = ET.SubElement(pic, pictag("spPr"))
    xfrm = ET.SubElement(spPr, atag("xfrm"))
    off = ET.SubElement(xfrm, atag("off"))
    off.set("x", "0")
    off.set("y", "0")
    aext = ET.SubElement(xfrm, atag("ext"))
    aext.set("cx", str(cx))
    aext.set("cy", str(cy))
    prstGeom = ET.SubElement(spPr, atag("prstGeom"))
    prstGeom.set("prst", "rect")
    ET.SubElement(prstGeom, atag("avLst"))

    p_cap = ET.Element(wtag("p"))
    p_cap.set(w14tag("paraId"), next_para_id())
    cpr = ET.SubElement(p_cap, wtag("pPr"))
    ET.SubElement(cpr, wtag("pStyle")).set(wtag("val"), "15")
    csp = ET.SubElement(cpr, wtag("spacing"))
    csp.set(wtag("before"), "40")
    csp.set(wtag("after"), "160")
    csp.set(wtag("line"), "240")
    csp.set(wtag("lineRule"), "auto")
    cind = ET.SubElement(cpr, wtag("ind"))
    cind.set(wtag("firstLine"), "0")
    cind.set(wtag("firstLineChars"), "0")
    ET.SubElement(cpr, wtag("jc")).set(wtag("val"), "center")

    bm_id = next_bm_id()
    bm_name = f"_RefFig{fig_label.replace('-', '_')}"
    bs = ET.SubElement(p_cap, wtag("bookmarkStart"))
    bs.set(wtag("id"), bm_id)
    bs.set(wtag("name"), bm_name)
    add_run(p_cap, f"图 {fig_label}", bold=True, sz=21, east_asia_font="SimHei")
    be = ET.SubElement(p_cap, wtag("bookmarkEnd"))
    be.set(wtag("id"), bm_id)

    add_run(p_cap, "  ", sz=21)
    append_rich_runs(p_cap, caption, base_bold=False, sz=21)
    return [p_img, p_cap]


def make_toc_elements() -> list[ET.Element]:
    """Generate a native Word TOC field block + initial preview entries (auto-refreshed via F9/updateFields)."""
    elems: list[ET.Element] = []
    # TOC heading (non-heading style so it doesn't include itself in TOC)
    p_hdr = make_rich_paragraph(
        "**目  录**",
        style_id="1",
        no_indent=True,
        sz=32,
        space_before=240,
        space_after=240,
        line="240",
        jc="center",
        east_asia_font="SimHei",
        page_break=True,
    )
    elems.append(p_hdr)

    # Field begin + instrText + separate + placeholder TOC lines + field end
    p_start = ET.Element(wtag("p"))
    p_start.set(w14tag("paraId"), next_para_id())
    ppr = ET.SubElement(p_start, wtag("pPr"))
    ET.SubElement(ppr, wtag("pStyle")).set(wtag("val"), "25")

    r1 = ET.SubElement(p_start, wtag("r"))
    ET.SubElement(r1, wtag("fldChar")).set(wtag("fldCharType"), "begin")
    r2 = ET.SubElement(p_start, wtag("r"))
    it = ET.SubElement(r2, wtag("instrText"))
    it.set(f"{{{XML_NS}}}space", "preserve")
    it.text = ' TOC \\o "1-3" \\h \\z \\u '
    r3 = ET.SubElement(p_start, wtag("r"))
    ET.SubElement(r3, wtag("fldChar")).set(wtag("fldCharType"), "separate")
    add_run(p_start, "（在 Word/WPS 中全选按 F9 或右键“更新域”自动生成最新目录与页码）", sz=21, color="666666")
    r4 = ET.SubElement(p_start, wtag("r"))
    ET.SubElement(r4, wtag("fldChar")).set(wtag("fldCharType"), "end")
    elems.append(p_start)
    return elems


def make_bib_paragraph(bib_num: int, segments: list[tuple[str, bool]]) -> ET.Element:
    p = ET.Element(wtag("p"))
    p.set(w14tag("paraId"), next_para_id())
    ppr = ET.SubElement(p, wtag("pPr"))
    ET.SubElement(ppr, wtag("pStyle")).set(wtag("val"), "1")
    np = ET.SubElement(ppr, wtag("numPr"))
    ET.SubElement(np, wtag("ilvl")).set(wtag("val"), "0")
    ET.SubElement(np, wtag("numId")).set(wtag("val"), "2")
    sp = ET.SubElement(ppr, wtag("spacing"))
    sp.set(wtag("before"), "0")
    sp.set(wtag("after"), "60")
    sp.set(wtag("line"), "276")
    sp.set(wtag("lineRule"), "auto")
    ind = ET.SubElement(ppr, wtag("ind"))
    ind.set(wtag("left"), "520")
    ind.set(wtag("hanging"), "520")
    ind.set(wtag("firstLine"), "0")
    ind.set(wtag("firstLineChars"), "0")
    ET.SubElement(ppr, wtag("jc")).set(wtag("val"), "both")

    bm_id = str(100 + bib_num)
    bs = ET.SubElement(p, wtag("bookmarkStart"))
    bs.set(wtag("id"), bm_id)
    bs.set(wtag("name"), f"_RefBib{bib_num}")
    for text, is_italic in segments:
        add_run(p, text, italic=is_italic, sz=21)
    be = ET.SubElement(p, wtag("bookmarkEnd"))
    be.set(wtag("id"), bm_id)
    return p


# =============================================================================
# Package Part Updaters (UCAS Styles, Numbering, Headers/Footers, Settings)
# =============================================================================
def update_styles_xml(raw_xml: bytes) -> bytes:
    """Standardize UCAS thesis typography on Normal, heading 1-3, caption, TOC, header, footer."""
    root = ET.fromstring(raw_xml)

    def _find_style(sid: str) -> ET.Element | None:
        for s in root.findall(wtag("style")):
            if s.get(wtag("styleId")) == sid:
                return s
        return None

    def _set_rfonts(rpr: ET.Element, east_asia: str, ascii_font: str = "Times New Roman") -> None:
        rf = rpr.find(wtag("rFonts"))
        if rf is None:
            rf = ET.SubElement(rpr, wtag("rFonts"))
        rf.set(wtag("ascii"), ascii_font)
        rf.set(wtag("hAnsi"), ascii_font)
        rf.set(wtag("eastAsia"), east_asia)
        rf.set(wtag("cs"), ascii_font)

    def _set_sz(rpr: ET.Element, val: str) -> None:
        for tag in ("sz", "szCs"):
            el = rpr.find(wtag(tag))
            if el is None:
                el = ET.SubElement(rpr, wtag(tag))
            el.set(wtag("val"), val)

    def _set_bold(rpr: ET.Element) -> None:
        if rpr.find(wtag("b")) is None:
            ET.SubElement(rpr, wtag("b"))
        if rpr.find(wtag("bCs")) is None:
            ET.SubElement(rpr, wtag("bCs"))

    # Normal (style 1): 12pt (小四), 1.25x line spacing, 2-char indent
    s1 = _find_style("1")
    if s1 is not None:
        rpr = s1.find(wtag("rPr"))
        if rpr is not None:
            _set_rfonts(rpr, "SimSun")
            _set_sz(rpr, "24")

    # heading 1 (style 2): 16pt (三号) SimHei Bold, centered
    s2 = _find_style("2")
    if s2 is not None:
        ppr = s2.find(wtag("pPr"))
        if ppr is not None:
            sp = ppr.find(wtag("spacing"))
            if sp is not None:
                sp.set(wtag("before"), "360")
                sp.set(wtag("after"), "280")
        rpr = s2.find(wtag("rPr"))
        if rpr is not None:
            _set_rfonts(rpr, "SimHei")
            _set_bold(rpr)
            _set_sz(rpr, "32")

    # heading 2 (style 3): 14pt (四号) SimHei Bold, left
    s3 = _find_style("3")
    if s3 is not None:
        ppr = s3.find(wtag("pPr"))
        if ppr is not None:
            sp = ppr.find(wtag("spacing"))
            if sp is not None:
                sp.set(wtag("before"), "300")
                sp.set(wtag("after"), "120")
        rpr = s3.find(wtag("rPr"))
        if rpr is not None:
            _set_rfonts(rpr, "SimHei")
            _set_bold(rpr)
            _set_sz(rpr, "28")

    # heading 3 (style 4): 12pt (小四) SimHei Bold, left
    s4 = _find_style("4")
    if s4 is not None:
        ppr = s4.find(wtag("pPr"))
        if ppr is not None:
            sp = ppr.find(wtag("spacing"))
            if sp is not None:
                sp.set(wtag("before"), "200")
                sp.set(wtag("after"), "80")
        rpr = s4.find(wtag("rPr"))
        if rpr is not None:
            _set_rfonts(rpr, "SimHei")
            _set_bold(rpr)
            _set_sz(rpr, "24")

    # TOC 标题1 (style 48): 16pt SimHei Bold centered, outlineLvl=0, numId=0
    s48 = _find_style("48")
    if s48 is not None:
        rpr = s48.find(wtag("rPr"))
        if rpr is None:
            rpr = ET.SubElement(s48, wtag("rPr"))
        _set_rfonts(rpr, "SimHei")
        _set_bold(rpr)
        _set_sz(rpr, "32")

    # header (style 21) & footer (style 20)
    s21 = _find_style("21")
    if s21 is not None:
        rpr = s21.find(wtag("rPr"))
        if rpr is None:
            rpr = ET.SubElement(s21, wtag("rPr"))
        _set_rfonts(rpr, "SimSun")
        _set_sz(rpr, "18")

    s20 = _find_style("20")
    if s20 is not None:
        rpr = s20.find(wtag("rPr"))
        if rpr is None:
            rpr = ET.SubElement(s20, wtag("rPr"))
        _set_rfonts(rpr, "SimSun")
        _set_sz(rpr, "18")

    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def update_numbering_xml(raw_xml: bytes) -> bytes:
    """Fix level restart bug and align UCAS multilevel heading fonts/sizes."""
    root = ET.fromstring(raw_xml)
    lvl_specs = {
        "0": ("32", "SimHei", True, "第%1章 "),
        "1": ("28", "SimHei", True, "%1.%2"),
        "2": ("24", "SimHei", True, "%1.%2.%3"),
    }
    for an in root.findall(wtag("abstractNum")):
        if an.get(wtag("abstractNumId")) == "0":
            for lvl in an.findall(wtag("lvl")):
                ilvl = lvl.get(wtag("ilvl"))
                if ilvl == "1":
                    lr = lvl.find(wtag("lvlRestart"))
                    if lr is not None and lr.get(wtag("val")) == "0":
                        lvl.remove(lr)
                if ilvl in lvl_specs:
                    sz_val, ea_font, is_bold, lvl_txt = lvl_specs[ilvl]
                    lt = lvl.find(wtag("lvlText"))
                    if lt is not None:
                        lt.set(wtag("val"), lvl_txt)
                    rpr = lvl.find(wtag("rPr"))
                    if rpr is None:
                        rpr = ET.SubElement(lvl, wtag("rPr"))
                    rf = rpr.find(wtag("rFonts"))
                    if rf is None:
                        rf = ET.SubElement(rpr, wtag("rFonts"))
                    rf.set(wtag("ascii"), "Times New Roman")
                    rf.set(wtag("hAnsi"), "Times New Roman")
                    rf.set(wtag("eastAsia"), ea_font)
                    for tag in ("sz", "szCs"):
                        el = rpr.find(wtag(tag))
                        if el is None:
                            el = ET.SubElement(rpr, wtag(tag))
                        el.set(wtag("val"), sz_val)
                    b_el = rpr.find(wtag("b"))
                    if is_bold:
                        if b_el is None:
                            b_el = ET.SubElement(rpr, wtag("b"))
                        b_el.attrib.clear()
                        if rpr.find(wtag("bCs")) is None:
                            ET.SubElement(rpr, wtag("bCs"))
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def make_header_xml(dynamic_chapter: bool, static_text: str = "超导磁体复温过程相关的计算") -> bytes:
    hdr = ET.Element(wtag("hdr"))
    p = ET.SubElement(hdr, wtag("p"))
    p.set(w14tag("paraId"), next_para_id())
    ppr = ET.SubElement(p, wtag("pPr"))
    ET.SubElement(ppr, wtag("pStyle")).set(wtag("val"), "21")
    ind = ET.SubElement(ppr, wtag("ind"))
    ind.set(wtag("firstLine"), "0")
    ind.set(wtag("firstLineChars"), "0")
    ET.SubElement(ppr, wtag("jc")).set(wtag("val"), "center")

    if dynamic_chapter:
        # Cross-locale outline level 1 references work across English Word, Chinese Word, and WPS
        add_field(p, "STYLEREF 1 \\n \\* MERGEFORMAT", "第1章", sz=18)
        add_run(p, "  ", sz=18)
        add_field(p, "STYLEREF 1 \\* MERGEFORMAT", "复温的背景", sz=18)
    else:
        add_run(p, static_text, sz=18)
    return ET.tostring(hdr, encoding="utf-8", xml_declaration=True)


def make_footer_xml(sample_text: str = "1") -> bytes:
    ftr = ET.Element(wtag("ftr"))
    p = ET.SubElement(ftr, wtag("p"))
    p.set(w14tag("paraId"), next_para_id())
    ppr = ET.SubElement(p, wtag("pPr"))
    ET.SubElement(ppr, wtag("pStyle")).set(wtag("val"), "20")
    ind = ET.SubElement(ppr, wtag("ind"))
    ind.set(wtag("firstLine"), "0")
    ind.set(wtag("firstLineChars"), "0")
    ET.SubElement(ppr, wtag("jc")).set(wtag("val"), "center")
    add_field(p, "PAGE \\* MERGEFORMAT", sample_text, sz=18)
    return ET.tostring(ftr, encoding="utf-8", xml_declaration=True)


def update_settings_xml(raw_xml: bytes) -> bytes:
    root = ET.fromstring(raw_xml)
    if root.find(wtag("updateFields")) is None:
        uf = ET.Element(wtag("updateFields"))
        uf.set(wtag("val"), "true")
        root.insert(0, uf)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def update_content_types(raw_xml: bytes, extra_overrides: list[tuple[str, str]]) -> bytes:
    ET.register_namespace("", CT_NS)
    root = ET.fromstring(raw_xml)
    has_png = any(el.tag == f"{{{CT_NS}}}Default" and el.get("Extension", "").lower() == "png" for el in root)
    if not has_png:
        d = ET.Element(f"{{{CT_NS}}}Default")
        d.set("Extension", "png")
        d.set("ContentType", "image/png")
        root.insert(0, d)
    existing_parts = {el.get("PartName") for el in root if el.tag == f"{{{CT_NS}}}Override"}
    for el in list(root):
        if el.tag == f"{{{CT_NS}}}Override" and el.get("PartName") == "/word/footer1.xml":
            root.remove(el)
    for part_name, ctype in extra_overrides:
        if part_name not in existing_parts:
            ov = ET.SubElement(root, f"{{{CT_NS}}}Override")
            ov.set("PartName", part_name)
            ov.set("ContentType", ctype)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def update_doc_rels(raw_xml: bytes, entries: list[tuple[str, str, str]]) -> bytes:
    ET.register_namespace("", REL_PKG_NS)
    root = ET.fromstring(raw_xml)
    # Remove stale image/header/footer relationships so rebuilt package stays clean
    stale_types = {
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer",
    }
    for el in list(root):
        if el.get("Type") in stale_types:
            root.remove(el)
    for r_id, rel_type, target in entries:
        rel = ET.SubElement(root, f"{{{REL_PKG_NS}}}Relationship")
        rel.set("Id", r_id)
        rel.set("Type", rel_type)
        rel.set("Target", target)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


# =============================================================================
# Document Content Builders (Cover, Front Matter, Ch1, Ch2, Bibliography)
# =============================================================================
def build_cover_and_frontmatter() -> list[ET.Element]:
    elems: list[ET.Element] = []

    # -------------------------------------------------------------------------
    # Section 1: Cover Page (no header/footer)
    # -------------------------------------------------------------------------
    for _ in range(4):
        elems.append(make_rich_paragraph("", no_indent=True, sz=24, jc="center"))

    elems.append(
        make_rich_paragraph(
            "超导磁体低温工程热力学计算专题研究",
            no_indent=True,
            sz=24,
            space_after=480,
            jc="center",
            color="4A5568",
            east_asia_font="SimHei",
        )
    )
    elems.append(
        make_rich_paragraph(
            "**超导磁体复温过程相关的计算**",
            no_indent=True,
            sz=44,
            space_before=240,
            space_after=200,
            jc="center",
            east_asia_font="SimHei",
        )
    )
    elems.append(
        make_rich_paragraph(
            "**Thermodynamic Modeling and Consumption Calculation of Superconducting Magnet Warm-up Processes**",
            no_indent=True,
            sz=28,
            space_before=60,
            space_after=720,
            line="280",
            jc="center",
            color="2D3748",
        )
    )

    for _ in range(5):
        elems.append(make_rich_paragraph("", no_indent=True, sz=24, jc="center"))

    elems.append(
        make_rich_paragraph(
            "工作文件：热氦气强制吹扫复温热力学建模与无因子基准计算",
            no_indent=True,
            sz=22,
            space_after=100,
            jc="center",
            color="4A5568",
        )
    )
    elems.append(
        make_rich_paragraph(
            "2026 年 12 月",
            no_indent=True,
            sz=24,
            jc="center",
            color="2D3748",
        )
    )
    # End Section 1 (Cover)
    elems.append(make_section_break_paragraph())

    # -------------------------------------------------------------------------
    # Section 2: Front Matter (Abstract CN/EN, TOC, Nomenclature) - Roman i, ii...
    # -------------------------------------------------------------------------
    elems.append(make_heading("48", "摘  要", no_num=True, center=True))
    elems.append(
        make_rich_paragraph(
            "大型高场超导磁体通常运行在 1.8–4.5 K 深冷温区，并采用高真空多层绝热与多级冷屏封装，以抑制稳态漏热。然而，当磁体因定期检修、失超排查或低温部件维护需返回常温时，极佳的绝热屏障使自然漏热复温极为缓慢（往往长达数周甚至数月），工程上必须借助温热氦气强制吹扫等受控手段实施复温，并严格限制复合冷质量内部热应力温差（如 LHC 要求 Δ*T*<sub>max</sub> ≤ 75 K）。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "针对湿式或流道冷却超导磁体的热氦气强制复温过程，本文从控制体能量守恒与热力学第二定律出发，将完整复温过程物理拆解为**阶段一（残余液氦定压汽化）**与**阶段二（多材料复合冷质量干态升温至 300 K）**，推导了与 Zong（2021）低温冷却比液体需求量模型严格对偶的通用控制体积分方程，并进一步给出显热利用系数 α 参数化与 Δ*T*<sub>max</sub> 爬坡供气拓展边界。依托 NIST 与 NBS Monograph 21 权威低温物性库，构建了 SuperKEKB QCS-L 主基准、MSU 500 MeV 高铜线圈与 80% 铁轭主导磁体三类复合比热容模型。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "定量计算结果表明：（1）常温至 4.2238 K 气氦的可用显热（1 543.26 kJ/kg）高达液氦汽化潜热（20.56 kJ/kg）的约 75 倍，阶段一理论最小耗氦仅 0.013325 kg GHe/kg LHe（在 22.5 t 级 FRIB 磁体尺度上占比不足 0.3%），阶段二固体显热复温占全过程耗氦量的绝对主导（>99.7%）；（2）三类磁体 50 K 以下冷能仅占总焓变的 1.06%–1.69%，98.31%–98.94% 的复温热负荷集中在 50–300 K（其中 200–300 K 单段占约 50%）；（3）在 *T*<sub>in</sub> = 300 K 常出口基准下，8 种单材比耗气量跨度达 6.3 倍（W 为 0.01809 kg/kg，Al 6061-T6 为 0.11504 kg/kg），QCS-L 为 0.04513 kg/kg（4.224 K 出口）至 0.13395 kg/kg（200 K 出口）；（4）受第二定律 *T*<sub>O</sub> ≥ *T*<sub>e</sub> 约束，常出口假设必然系统低估耗氦，且 *T*<sub>in</sub> = 300 K 吹扫在 300 K 热端因固体比热达到峰值而诱发不可积对数发散（298 K 时已升至 0.31260 kg/kg），将供气温度适度提高至 305–320 K 可消除热端奇点并实现 36.1% 的理论节氦收益。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "**关键词：**超导磁体；热氦气复温；控制体模型；残余液氦汽化；复合比热容；高温夹点发散",
            no_indent=True,
            space_before=120,
        )
    )

    # English Abstract
    elems.append(make_heading("48", "Abstract", no_num=True, page_break=True, center=True))
    elems.append(
        make_rich_paragraph(
            "Large high-field superconducting magnets typically operate at cryogenic temperatures of 1.8–4.5 K inside high-vacuum multilayer-insulated cryostats to minimize steady-state heat loads. When maintenance, quench inspection, or component replacement requires returning the magnet to room temperature, this extreme thermal insulation causes natural warm-up to take weeks or months, making controlled forced-convection warm-up with warm helium gas (GHe) essential while respecting thermal-stress limits (e.g., Δ*T*<sub>max</sub> ≤ 75 K in the LHC)."
        )
    )
    elems.append(
        make_rich_paragraph(
            "In this work, a two-stage open control-volume thermodynamic framework—comprising **Stage 1 (isobaric vaporization of residual liquid helium)** and **Stage 2 (dry-state warming of composite cold mass to 300 K)**—is formulated as the strict thermodynamic dual to Zong’s (2021) cooldown specific liquid requirement theory. General factor-free integral equations, sensible-heat utilization factor (α) extensions, and Δ*T*<sub>max</sub>-ramped inlet constraints are established. Using validated NIST and NBS Monograph 21 cryogenic property databases, composite specific heat models are constructed for three representative magnets: SuperKEKB QCS-L, the MSU 500 MeV cyclotron coil, and an 80% iron-yoke-dominated reference magnet."
        )
    )
    elems.append(
        make_rich_paragraph(
            "Results reveal four quantitative benchmarks: (1) Because the sensible enthalpy of 300 K GHe down to 4.2238 K (1,543.26 kJ/kg) is ~75 times the latent heat of LHe (20.56 kJ/kg), Stage 1 consumes only 0.013325 kg GHe/kg LHe (<0.3% of total GHe demand for a 22.5 t FRIB-scale magnet), leaving solid sensible warming dominant (>99.7%); (2) Less than 1.7% of total magnet enthalpy resides below 50 K, whereas 98.31%–98.94% lies within 50–300 K (~50% within 200–300 K alone); (3) Across eight cryogenic engineering materials at *T*<sub>in</sub> = 300 K and *T*<sub>O</sub> = 4.224 K, specific consumption spans a factor of 6.3 (0.01809 kg/kg for W vs. 0.11504 kg/kg for Al 6061-T6), with QCS-L requiring 0.04513 to 0.13395 kg/kg as *T*<sub>O</sub> rises from 4.224 K to 200 K; (4) Under the Second-Law constraint *T*<sub>O</sub> ≥ *T*<sub>e</sub>, constant-*T*<sub>O</sub> estimates exhibit Jensen underprediction, and *T*<sub>in</sub> = 300 K triggers a logarithmic pinch singularity as *T*<sub>e</sub> → 300 K (reaching 0.31260 kg/kg at 298 K for QCS-L), which is eliminated by heating the inlet gas to 305–320 K (yielding a 36.1% reduction from 305 K to 320 K)."
        )
    )
    elems.append(
        make_rich_paragraph(
            "**Keywords:** Superconducting magnet; Warm-helium rewarming; Control-volume model; Residual LHe vaporization; Composite specific heat; High-temperature pinch singularity",
            no_indent=True,
            space_before=120,
        )
    )

    # TOC page
    elems.extend(make_toc_elements())

    # Nomenclature page
    elems.append(make_heading("48", "主要符号表", no_num=True, page_break=True, center=True))
    elems.append(
        make_rich_paragraph(
            "为保持热力学对偶体系的一致性并避免符号歧义，本文主要物理量符号在沿用 Zong（2021）冷却模型习惯的基础上作如下统一界定（特别以 *T*<sub>in</sub> 表征热氦气进口温度，以示与冷却模型中设备初温 *T*<sub>a</sub> 的区别）："
        )
    )
    elems.append(make_table_caption("0-1", "本文主要物理量符号、单位与物理含义说明"))
    elems.append(
        make_three_line_table(
            headers=["符号", "物理含义", "单位", "说明与物理边界"],
            rows=[
                ["*m*<sub>e</sub>", "超导磁体冷质量总质量", "kg", "多材料复合结构体按 *m*<sub>e,*k*</sub> 求和"],
                ["*w*<sub>*k*</sub>", "第 *k* 种组成材料的质量分数", "—", "*w*<sub>*k*</sub> = *m*<sub>e,*k*</sub> / *m*<sub>e</sub>，∑*w*<sub>*k*</sub> = 1"],
                ["*m*<sub>f</sub>", "复温消耗热氦气总质量", "kg", "阶段一、阶段二分别记为 *m*<sub>GHe,1</sub>、*m*<sub>GHe,2</sub>"],
                ["*m*<sub>LHe</sub>", "阶段一待汽化的残余液氦质量", "kg", "含饱和态或初始过冷态残余液氦"],
                ["*T*<sub>c</sub>", "磁体或残余液氦初始低温温度", "K", "常压饱和态取 *T*<sub>s</sub> = 4.2238 K"],
                ["*T*<sub>s</sub>", "对应系统压力下氦的饱和沸点", "K", "标准大气压 101 325 Pa 下为 4.2238 K"],
                ["*T*<sub>e</sub>", "冷质量瞬时特征温度", "K", "准集总热容模型状态变量"],
                ["*T*<sub>in</sub>", "温热氦气进口温度", "K", "绝热复温至 300 K 须满足 *T*<sub>in</sub> > 300 K"],
                ["*T*<sub>O</sub>", "氦气离开控制体的瞬时出口温度", "K", "阶段二受第二定律约束 *T*<sub>O</sub> ≥ *T*<sub>e</sub>"],
                ["*T*<sub>end</sub>", "磁体复温停机目标终温", "K", "工程常温基准取 300 K"],
                ["Δ*T*<sub>max</sub>", "磁体结构允许的最大温差极限", "K", "如 LHC 规定任一磁体 Δ*T*<sub>max</sub> ≤ 75 K"],
                ["*c*<sub>e</sub>(*T*<sub>e</sub>)", "复合冷质量等效定压比热容", "J/(kg·K)", "随温度跨越约 4 个数量级"],
                ["*c*<sub>pf</sub>", "复温氦气定压比热容", "J/(kg·K)", "常温区近似恒定，约 5 193 J/(kg·K)"],
                ["*h*<sub>G</sub>, *h*<sub>L</sub>", "气态氦、液态氦定压比焓", "kJ/kg 或 J/kg", "定压下 ∫*c*<sub>pf</sub>d*T* 严格等于比焓差"],
                ["λ", "对应压力下液氦汽化潜热", "kJ/kg", "101 325 Pa 下为 20.5644 kJ/kg"],
                ["Δ*h*<sub>sub</sub>", "过冷液氦升温至饱和态的显热亏损", "kJ/kg", "Δ*h*<sub>sub</sub> = *h*<sub>L</sub>(*T*<sub>s</sub>) − *h*<sub>L</sub>(*T*<sub>c</sub>)"],
                ["Δ*h*<sub>e</sub>", "单位质量冷质量复温总比焓变", "kJ/kg", "Δ*h*<sub>e</sub> = ∫*c*<sub>e</sub>(*T*<sub>e</sub>)d*T*<sub>e</sub>"],
                ["α", "阶段二气体显热利用系数", "—", "α ∈ (0, 1]，α = 1 对应 *T*<sub>O</sub> = *T*<sub>e</sub>"],
                ["Υ", "阶段一液氦汽化比气体氦消耗量", "kg GHe/kg LHe", "Υ ≡ *m*<sub>GHe,1</sub> / *m*<sub>LHe</sub>"],
                ["σ", "阶段二冷质量复温比气体氦消耗量", "kg GHe/kg", "σ ≡ *m*<sub>GHe,2</sub> / *m*<sub>e</sub>"],
                ["ρ<sub>STP</sub>", "标准状况下氦气密度", "kg/Nm<sup>3</sup>", "273.15 K、101 325 Pa 下取 0.1785 kg/Nm<sup>3</sup>"],
            ],
            col_widths=[1450, 2400, 1450, 3006],
            alignments=["center", "left", "center", "left"],
            cell_sz=18,
        )
    )
    # End Section 2 (Front Matter)
    elems.append(make_section_break_paragraph(header_rid="rId20", footer_rid="rId21", pg_num_fmt="lowerRoman", pg_num_start="1"))

    return elems


def build_chapter1() -> list[ET.Element]:
    elems: list[ET.Element] = []

    elems.append(make_heading("2", " 复温的背景", bookmark_sec="1", sec_num_label="第1章"))

    # 1.1
    elems.append(make_heading("3", " 超导磁体的工作环境与热力约束", bookmark_sec="1.1", sec_num_label="1.1"))
    elems.append(
        make_rich_paragraph(
            "超导磁体凭借零电阻载流特性和高电流密度优势，已成为高能粒子加速器、同步辐射光源插入件、磁约束核聚变装置及高端医学成像等大科学工程与特种装备中的核心电磁部件[ref:sanfilippo2024]。"
            "与常规室温铜绕组磁体不同，超导磁体的正常运行高度依赖于极低温、高真空、多级绝热以及严苛的热–力耦合环境。"
            "全面认识超导磁体的工作环境，是分析其停机复温过程物理机制、边界约束及热力消耗规律的逻辑起点。"
        )
    )

    elems.append(make_heading("4", " 极端低温与超导临界相图边界", bookmark_sec="1.1.1", sec_num_label="1.1.1"))
    elems.append(
        make_rich_paragraph(
            "实用超导材料（如以 NbTi、Nb<sub>3</sub>Sn 为代表的低温超导体 LTS，以及以 REBCO、Bi-2212 为代表的高温超导体 HTS）只有在由临界温度 *T*<sub>c</sub>、上临界磁场 *B*<sub>c2</sub> 和临界电流密度 *J*<sub>c</sub> 共同围成的三维临界曲面 (*T*, *B*, *J*) 内部时，才能维持零电阻超导态与稳定的磁通钉扎状态（[fig:1-1]（a））[ref:sanfilippo2024]。"
            "一旦受热扰动、励磁跃变或失超诱导使局部工作点越过 *T*<sub>cs</sub>（或 *T*<sub>c</sub>）跨越临界曲面，导体即丧失零电阻特性进入有阻正常态。"
            "为在高运行磁场与大载流密度下保留足够的温度裕度，抑制交流损耗、磁通跳跃或束流与机械扰动诱发的局部失超，工程上通常结合不同超导材料的 *B*<sub>c2</sub>(*T*) 与不可逆场 *B*<sub>irr</sub>(*T*) 相图边界（[fig:1-1]（b），据 Yao & Ma 图 3 汇编边界重绘[ref:yao2021]），将磁体工作温度设定在远低于 *T*<sub>c</sub> 的深冷温区[ref:sanfilippo2024]："
        )
    )
    elems.append(
        make_rich_paragraph(
            "（1）**常规液氦温区（约 4.2–4.5 K）**：绝大多数 NbTi 及 Nb<sub>3</sub>Sn 超导磁体在液氦、过冷或超临界氦环境中运行（文献 [ref:sanfilippo2024] 归纳为 1.9–4.5 K，典型常压基准为 4.2 K）；在工程装置上，常压饱和液氦冷却温度约为 4.2 K，而强迫对流过冷液氦回路多运行在约 4.4–4.5 K 区间[ref:zong2023][ref:hasan2022]。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "（2）**超流氦温区（1.8–1.9 K）**：对于大型高场加速器磁体（如欧洲核子研究中心大型强子对撞机 LHC 主二极/四极磁体），为进一步提升 NbTi 的上临界场并利用超流氦（He II）极高的表观导热能力，磁体工作在低于氦 λ 转变线的约 1.8–1.9 K 加压超流氦环境中[ref:lebrun2014]（常压下液氦 λ 点约为 2.17 K）。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "（3）**小型制冷机传导冷却与高温超导温区（< 30 K 至 20–77 K）**：部分采用 G–M 或脉管制冷机及热虹吸回路冷却的紧凑型超导磁体，可在 30 K 以下（如以单级低温制冷机实现约 12 K 级基底冷却或在 20–40 K 级预冷/维持）直接运行[ref:green2022]；而 Bi-2212、Bi-2223 及 REBCO 等高温超导体（HTS）可采用机械制冷机传导冷却或液氮体系，在 20–77 K 温区运行[ref:sanfilippo2024]。"
        )
    )
    elems.extend(
        make_figure_elements(
            "1-1",
            "超导磁体三维临界曲面 (*T*, *B*, *J*) 与温度裕度示意（a，参考 Sanfilippo[ref:sanfilippo2024] 原理绘制）及实用超导材料 *B*<sub>c2</sub>(*T*)/*B*<sub>irr</sub>(*T*) 相图边界（b，据 Yao & Ma[ref:yao2021] 图 3 汇编数据重绘，空心圆点标示原图数据起止端点）",
            "rId10",
            FIG_PATHS["fig1_1"],
        )
    )

    elems.append(make_heading("4", " 低温冷却方式与工质存量特征", bookmark_sec="1.1.2", sec_num_label="1.1.2"))
    elems.append(
        make_rich_paragraph(
            "为将磁体冷质量持续稳定在目标工作温区并及时导出静态漏热与动态热负荷，超导磁体通常采用两类典型的低温冷却环境，其内部制冷剂存量与流道特征直接决定了后续复温过程的工艺路径："
        )
    )
    elems.append(
        make_rich_paragraph(
            "（1）**液氦/低温氦流冷却环境（湿式或流道冷却）**：包括液氦浸泡式浴冷、连续饱和两相流冷却以及强迫对流过冷/超临界氦冷却。"
            "例如，LHC 长约 3.3 km 的扇区采用多点分配与 1.9 K 超流氦冷却回路，单台 18 kW@4.5 K 等效制冷机对应约 4 500 t 冷质量与约 8 t 氦工质存量[ref:lebrun1998]；"
            "SuperKEKB 终端聚焦超导磁体系统（QCS）在加速器线上采用约 20 g/s 过冷液氦闭环强迫对流冷却（地面试验阶段亦验证了低于 3.0 g/s 的连续饱和两相液氦冷却工况）[ref:zong2023]。"
            "此类工作环境中，磁体氦容器与冷却管路内部驻留有相当质量的低温液氦或高密度冷氦气；在磁体进入升温程序前，主排液与残余液氦蒸干构成复温初始阶段的必要热力环节。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "（2）**小型制冷机传导冷却环境（干式或热虹吸微液量冷却）**：针对无大型氦制冷站配套的紧凑型磁体，常采用 G–M 制冷机或脉管制冷机通过高导热金属导冷带与磁体冷质量直接耦合，或借助闭式热虹吸回路实现冷量输运[ref:green2022]。"
            "该环境下系统内部不含或仅含极少量液氦库存，但冷头与导冷通路在停机后仍对复温速率形成显著热阻约束。"
        )
    )

    elems.append(make_heading("4", " 高真空多层绝热恒温器与极低静态漏热", bookmark_sec="1.1.3", sec_num_label="1.1.3"))
    elems.append(
        make_rich_paragraph(
            "在深冷温区维持低温的能耗代价极为高昂。受卡诺循环效率与实际制冷机性能限制，从 1.8 K 温区向 300 K 环境排出 1 W 热负荷所需的实际电功率可达约 1 kW 量级[ref:parma2014]。因此，超导磁体必须封装于精密设计的低温恒温器内，构成“极端隔热”的物理屏障："
        )
    )
    elems.append(
        make_rich_paragraph(
            "一方面，外真空室与冷质量之间维持高真空度，彻底抑制残余气体分子的导热与自然对流换热；同时在 300 K 真空室外壁与 1.9–4.5 K 冷质量之间设置主动冷却的中间辐射热屏（如 LHC 热屏维持在 50–75 K），并在层间包覆多层绝热材料（MLI）按 *T*<sup>4</sup> 规律逐级削弱热辐射[ref:parma2014][ref:zong2017]。"
            "另一方面，冷质量通过低导热玻璃纤维环氧复合材料（G10/GFRP）或钛合金支撑件精准定位，将固体导热漏热降至最低[ref:parma2014]。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "得益于上述多级绝热设计，大型超导磁体稳态运行下的静态漏热极低（如 LHC 弧区恒温器 1.9 K 温区静态热负荷设计值仅为约 0.21 W/m）[ref:parma2014]。"
            "然而，这种在运行阶段至关重要的极致绝热环境，在磁体需要返回常温时却形成了天然的热隔离屏障——若仅依赖外部环境寄生漏热自然复温，数吨乃至上千吨的冷质量往往需要耗费数周甚至数月时间，从而迫使工程上必须借助主动加热、热氦气吹除或受控破真空等手段实施强制复温[ref:lebrun1998]。"
        )
    )

    elems.append(make_heading("4", " 多材料复合冷质量与热–力耦合边界", bookmark_sec="1.1.4", sec_num_label="1.1.4"))
    elems.append(
        make_rich_paragraph(
            "从传热与力学本体来看，超导磁体的冷质量并非均质单一介质，而是由多种物性迥异的材料紧密装配而成的复合结构体：包括绕组中的超导股线与高纯铜稳定体（NbTi/Cu、Nb<sub>3</sub>Sn/Cu）、抑制电磁洛伦兹力变形的机械支撑与导磁组件（奥氏体不锈钢 SS 304/316L 套环与氦容器、α-铁/高饱和铁钴磁轭、钨质辐射屏蔽件）以及环氧树脂/G10 绝缘垫块[ref:sanfilippo2024][ref:zong2023][ref:ohuchi2022]。"
            "这一复合冷质量特征给复温过程带来两项决定性约束："
        )
    )
    elems.append(
        make_rich_paragraph(
            "（1）**物性跨温区强非线性与显热高温端集中效应**：在 1.9–300 K 跨度近两个数量级的温区内，金属与非金属固体比热容 *c*(*T*) 跨越约 3–4 个数量级[ref:bradley2013]。绝大多数金属在 80 K 时的比焓仅占 300 K 常温总比焓的 4%–6%，冷质量逾 90% 的显热负荷蓄积在 80–300 K 温区[ref:green2022]，决定了复温耗氦负荷高度集中于中高温段。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "（2）**热膨胀失配与结构允许温差极限**：高场磁体在室温装配阶段往往施加极高的机械预紧力（如 LHC 偶极磁体室温预应力约 70 MPa，以保证低温松弛后仍维持 40 MPa 压紧）[ref:sanfilippo2024]。由于铜、不锈钢、铁轭与环氧复合材料热膨胀系数不同，复温过程中若冷质量内部出现过大空间温度梯度，极易诱发局部热应力集中、绝缘开裂甚至不可逆磁中心偏移。为此，大型超导磁体规程严格限制单台磁体内部及气–固进出口最大允许温差（如 LHC 规定 Δ*T*<sub>max</sub> ≤ 75 K）[ref:lebrun1998]。"
        )
    )

    # 1.2
    elems.append(make_heading("3", " 超导磁体停机复温的工程动因与方法分类", bookmark_sec="1.2", sec_num_label="1.2"))

    elems.append(make_heading("4", " 停机复温的典型场景与工艺目标", bookmark_sec="1.2.1", sec_num_label="1.2.1"))
    elems.append(
        make_rich_paragraph(
            "虽然超导磁体在设计寿命期内应尽量保持低温稳态运行以减少热循环疲劳，但在大型装置建设、调试与长期运行期间，受以下四类工程工况驱动，磁体系统仍需执行受控停机复温程序："
        )
    )
    elems.append(
        make_rich_paragraph(
            "（1）**计划性停机检修与非计划维护干预**：长期运行期间，遇到低温系统或磁体故障排查、低温阀门与恒温器部件维护以及大型加速器长停机或非计划检修干预时，需将相关磁体扇区或单台恒温器恢复至室温以开展作业[ref:lebrun1998][ref:sanfilippo2024]；"
        )
    )
    elems.append(
        make_rich_paragraph(
            "（2）**失超异常排查与硬件故障处置**：当磁体发生不可恢复失超导致绕组绝缘损伤、内部冷氦泄漏进绝缘真空或小型制冷机冷头故障更换时，必须完成泄能退磁并安全复温至常温方能定位修复；"
        )
    )
    elems.append(
        make_rich_paragraph(
            "（3）**地面低温测试与装机转运**：如 SuperKEKB QCS 与 FRIB 冷铁磁体在地面低温实验室完成性能测试后，需安全复温至室温以备后续吊装转运与线位安装（地面低温测试工程背景参见 [ref:zong2023][ref:hasan2022]）；"
        )
    )
    elems.append(
        make_rich_paragraph(
            "（4）**高纯干燥复温防结露与防超压**：工艺控制上不仅要求冷质量充分升至常温（通常以 *T*<sub>end</sub> = 300 K 为停机准则），避免开启恒温器或接口时空气湿气凝结侵蚀超导绝缘，还必须有序排空并汽化残余液氦，防范密封腔体急剧相变闪蒸超压。"
        )
    )

    elems.append(make_heading("4", " 主流工程复温方式对比与热氦气吹扫定位", bookmark_sec="1.2.2", sec_num_label="1.2.2"))
    elems.append(
        make_rich_paragraph(
            "根据冷质量体量、制冷机配套条件与工期要求，目前超导磁体工程界主要采用四类复温技术路径，其传热机理、耗时特征与适用边界对比汇总于 [tab:1-1]。"
        )
    )
    elems.append(make_table_caption("1-1", "超导磁体典型工程复温方式对比与适用场景"))
    elems.append(
        make_three_line_table(
            headers=["复温技术路径", "主要传热与驱动机制", "典型温控与耗时特征", "工程优缺点与典型应用"],
            rows=[
                [
                    "**自然漏热回温**",
                    "切断主动冷源，仅依靠恒温器固有固体导热与辐射漏热缓慢升温",
                    "温差梯度最小，但速率极慢（如 QCS-L 断氦静置一夜仅回温至 45–50 K[ref:zong2023]；大型磁体需数周至数月）",
                    "零附加耗气与能耗，但占用宝贵检修工期，多用于小型磁体短期停机保温",
                ],
                [
                    "**受控破真空回温**",
                    "向绝缘真空夹层充入干燥氮气或氦气，引入气体导热与自然对流",
                    "大幅削弱 MLI 绝热屏障，加速末段回温，但低温段温差不易精确分配",
                    "常作为高温末段收尾手段（如 LHC 吹扫至 275 K 后破真空收尾[ref:lebrun1998]）；须严防潮气污染 MLI",
                ],
                [
                    "**内置电加热器复温**",
                    "利用冷质量内部或容器外壁预埋电加热片/加热棒直接焦耳放热",
                    "可定点提供高热流，常用于深冷段加速液氦汽化（如 LHC 配置 200/400 g/s 等效蒸发功率[ref:lebrun1998]）",
                    "结构简单、不消耗吹扫氦气，但局部热流密度高，易诱发局部热应力，单独使用难以均匀加热大型铁轭",
                ],
                [
                    "**热氦气强制吹扫复温**",
                    "将常温或微加热高纯氦气（GHe）通入磁体冷却流道与冷质量充分对流换热",
                    "可通过进气斜坡精确约束 Δ*T*<sub>max</sub>（如 LHC 5.2 K/h 线性爬坡[ref:lebrun1998]），周期可压缩至数日",
                    "传热均匀可控、可同步置换并蒸干残余液氦，是大型超导磁体最核心的主流强制复温方案",
                ],
            ],
            col_widths=[1600, 2100, 2250, 2356],
            alignments=["left", "left", "left", "left"],
            cell_sz=18,
        )
    )
    elems.append(
        make_rich_paragraph(
            "由 [tab:1-1] 可见，**热氦气强制吹扫复温**既能依托高纯氦气避免冷腔内部引入氮/水等可凝杂质，又能通过调节供气流量与进气温度曲线在全温区范围内平抑热应力梯度，同时完成残余液氦蒸干与冷质量整体升温。"
            "无论是借助制冷站压缩机闭环循环（如 LHC 770 g/s 循环流道[ref:lebrun1998]）还是采用高压钢瓶/管束车开式吹扫，准确核算复温全过程所需的热氦气质量规模及其热力学边界，均是工程方案设计、气源储备与工期估算的首要依据。"
        )
    )

    # 1.3
    elems.append(make_heading("3", " 国内外研究现状与本文主要工作", bookmark_sec="1.3", sec_num_label="1.3"))

    elems.append(make_heading("4", " 超导磁体复温与冷却热力计算研究进展", bookmark_sec="1.3.1", sec_num_label="1.3.1"))
    elems.append(
        make_rich_paragraph(
            "在大型超导磁体瞬态升降温工程仿真与试验方面，国内外大科学工程装置已积累了重要经验。Lebrun 等（1998）针对 LHC 4 500 t 弧区扇区建立了非线性一维分布参数有限差分热模型，在单台磁体最大允许温差 Δ*T*<sub>max</sub> ≤ 75 K 约束下，对“正常（770 g/s）”与“快速（1 540 g/s）”两种复温工况进行了系统模拟：复温初期先通过磁体内置电加热器实现 200–400 g/s 液氦蒸发，随后以 5.2 K/h 斜坡控制进气温度，直至末段磁体出口达 275 K 后辅以破真空完成，全扇区总复温周期分别约为 10.8 天与 5.6 天[ref:lebrun1998]。"
            "Hasan 等（2022）面向 FRIB 装置重达 22.5 t、液氦存量约 2 000 L 的冷铁四极磁体，研发了温差可控（约 50 K）的螺旋翅片管换热与吹扫测试系统，指出大型铁轭磁体 300–4.5 K 总热负荷高达约 2.0 GJ 量级[ref:hasan2022]。"
            "Zong（2023）对 SuperKEKB QCS-L 恒温器（冷质量 1 734.48 kg）开展连续饱和液氦冷却与停机自然回温测试，验证了多材料分段热容与停机自然温升特征[ref:zong2023]。"
            "Green（2022）系统分析了小型制冷机冷却磁体的热时间常数特征，明确揭示了绝大多数金属冷质量在 80 K 时的比焓仅占 300 K 的 4%–6%，因此 80–300 K 高温段主导了冷却与复温的绝大部分热量交换[ref:green2022]。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "在热力学解析基准理论方面，Zong（2021）从微元控制体能量守恒出发，引入无量纲气相显热利用系数 α ∈ [0, 1]，建立了低温设备冷却过程中**比液体需求量**（Specific Liquid Requirement）的简洁积分基准理论，并系统给出了多种低温工程材料在不同出口设定温度下的标准消耗标尺[ref:zong2021]。"
            "然而，现有研究多集中于正向降温预冷或特定装置的一维数值仿真，**尚缺乏与 Zong（2021）冷却框架形成严格热力学对偶、同时涵盖“残余液氦汽化”与“多材料复合冷质量复温”的两阶段热氦耗气量通用基准理论**，亦缺少对复温方向特有的**高温端夹点发散效应**及 **300 K 终温奇异性**的系统定量揭示。"
        )
    )

    elems.append(make_heading("4", " 本文研究内容与组织结构", bookmark_sec="1.3.2", sec_num_label="1.3.2"))
    elems.append(
        make_rich_paragraph(
            "针对上述研究缺口，本文围绕“超导磁体热氦气强制复温过程耗氦量计算”展开系统研究，整体物理模型与技术路线如 [fig:1-2] 所示。全文共分两章："
        )
    )
    elems.extend(
        make_figure_elements(
            "1-2",
            "超导磁体两阶段热氦强制复温工艺拆解（a）与单相热氦吹扫开口控制体模型（b）",
            "rId17",
            FIG_PATHS["fig1_2"],
        )
    )
    elems.append(
        make_rich_paragraph(
            "**第 1 章（复温的背景）**：从超导临界相图、冷却与工质存量环境、高真空多层绝热屏障及复合冷质量热–力约束出发，阐明超导磁体停机复温的工程动因与方法分类，梳理国内外研究进展并确立热氦气强制吹扫的研究定位。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "**第 2 章（热氦气复温热力学模型与基准计算）**：建立同时覆盖阶段一（残余液氦汽化）与阶段二（多材料复合冷质量升温）的开口控制体能量守恒模型，阐明显热利用系数 α 对偶拓展与 Δ*T*<sub>max</sub> 爬坡约束边界；依托 NIST 与 NBS Monograph 21 物性底座，构建 SuperKEKB QCS-L、MSU 500 MeV 线圈与 80% 铁轭主导磁体的复合比热容模型；系统完成阶段一、阶段二及两阶段耦合的基准比耗气量计算与 Zong（2021）对偶参数图谱绘制，最后定量揭示第二定律变出口极限 *T*<sub>O</sub>(*T*<sub>e</sub>) = *T*<sub>e</sub> 下的 Jensen 低估效应、300 K 高温夹点对数发散及提温进气收敛规律。"
        )
    )

    # 1.4
    elems.append(make_heading("3", " 本章小结", bookmark_sec="1.4", sec_num_label="1.4"))
    elems.append(
        make_rich_paragraph(
            "本章剖析了超导磁体“深冷运行、高真空绝热、工质与多材料复合冷质量紧耦合、结构允许温差受限”的物理工作环境，对比了四类工程复温方法并明确了热氦气强制吹扫复温的工程优势与核心地位。"
            "分析表明，超导磁体复温热力学建模必须同时抓住三项本质特征：（1）湿式/流道磁体复温在物理上包含残余液氦汽化与干态冷质量升温两个连续阶段；（2）80–300 K 高温区段集中了逾 90% 的冷质量显热负荷，主导全过程耗气量；（3）热力学第二定律与结构最大允许温差 Δ*T*<sub>max</sub> 共同界定了复温过程的可达温度边界。上述物理图像为第 2 章热力学模型的严谨推导与定量基准计算奠定了基础。"
        )
    )
    return elems


def build_chapter2() -> list[ET.Element]:
    latex_eqs = {
        "2-1": r"T_c \le T_s \le T_O < T_{\mathrm{in}}\ (\text{阶段一}); \qquad T_s \le T_e \le T_O < T_{\mathrm{in}}, \quad T_{\mathrm{end}} < T_{\mathrm{in}}\ (\text{阶段二})",
        "2-2": r"\delta Q_f = \mathrm{d}m_f \int_{T_O}^{T_{\mathrm{in}}} c_{pf}\,\mathrm{d}T_f = \mathrm{d}m_f \left[h_G(T_{\mathrm{in}}) - h_G(T_O)\right]",
        "2-3": r"\Upsilon(T_O, T_c) \equiv \frac{m_{\mathrm{GHe},1}}{m_{\mathrm{LHe}}} = \frac{\lambda + \Delta h_{\mathrm{sub}}(T_c)}{h_G(T_{\mathrm{in}}) - h_G(T_O)}, \qquad \Delta h_{\mathrm{sub}}(T_c) = h_L(T_s) - h_L(T_c)",
        "2-4": r"\delta H_e = \delta Q_e = m_e c_e(T_e)\,\mathrm{d}T_e",
        "2-5": r"c_e(T_e) = \frac{1}{m_e}\sum_{k} m_{e,k}\, c_{e,k}(T_e) = \sum_{k} w_k\, c_{e,k}(T_e)",
        "2-6": r"m_e c_e(T_e)\,\mathrm{d}T_e = \mathrm{d}m_f \left[h_G(T_{\mathrm{in}}) - h_G(T_O)\right]",
        "2-7": r"\sigma \equiv \frac{m_{\mathrm{GHe},2}}{m_e} = \int_{T_c}^{T_{\mathrm{end}}} \frac{c_e(T_e)}{\int_{T_O}^{T_{\mathrm{in}}} c_{pf}\,\mathrm{d}T_f}\,\mathrm{d}T_e = \int_{T_c}^{T_{\mathrm{end}}} \frac{c_e(T_e)}{h_G(T_{\mathrm{in}}) - h_G(T_O)}\,\mathrm{d}T_e",
        "2-8": r"\sigma(T_O) = \frac{\Delta h_e(T_c \to T_{\mathrm{end}})}{h_G(T_{\mathrm{in}}) - h_G(T_O)}, \qquad \Delta h_e(T_c \to T_{\mathrm{end}}) = \int_{T_c}^{T_{\mathrm{end}}} c_e(T_e)\,\mathrm{d}T_e",
        "2-9": r"\alpha \equiv \frac{\int_{T_O}^{T_{\mathrm{in}}} c_{pf}\,\mathrm{d}T_f}{\int_{T_e}^{T_{\mathrm{in}}} c_{pf}\,\mathrm{d}T_f} = \frac{h_G(T_{\mathrm{in}}) - h_G(T_O)}{h_G(T_{\mathrm{in}}) - h_G(T_e)} \in (0,\, 1]",
        "2-10": r"\sigma(\alpha) = \int_{T_c}^{T_{\mathrm{end}}} \frac{c_e(T_e)}{\alpha \left[h_G(T_{\mathrm{in}}) - h_G(T_e)\right]}\,\mathrm{d}T_e \;\xrightarrow{\alpha = \mathrm{const}}\; \frac{1}{\alpha}\int_{T_c}^{T_{\mathrm{end}}} \frac{c_e(T_e)}{h_G(T_{\mathrm{in}}) - h_G(T_e)}\,\mathrm{d}T_e = \frac{\sigma_{\min}}{\alpha}",
        "2-11": r"T_{\mathrm{in}}(T_e) = \min\!\left(T_e + \Delta T_{\max},\, T_{\mathrm{in,\max}}\right)",
        "2-12": r"\Upsilon_{\min} = \frac{20.5644}{1543.2575} = 0.013325\ \mathrm{kg\ GHe / kg\ LHe}",
        "2-13": r"\sigma_{\min}(T_{\mathrm{in}}) \sim \frac{c_e(300\ \mathrm{K})}{c_{p,\mathrm{GHe}}(300\ \mathrm{K})}\ln\!\left(\frac{1}{T_{\mathrm{in}} - 300\ \mathrm{K}}\right) \to +\infty \qquad (T_{\mathrm{in}} \to 300\ \mathrm{K}^+)",
    }
    omml = compile_omml_equations(latex_eqs)
    _INLINE_OMML.clear()
    _INLINE_OMML.update(compile_inline_omml({"ce_bar": r"\bar{c}_e", "TO_bar": r"\bar{T}_O"}))

    elems: list[ET.Element] = []

    elems.append(make_heading("2", " 热氦气复温热力学模型与基准计算", page_break=True, bookmark_sec="2", sec_num_label="第2章"))
    elems.append(
        make_rich_paragraph(
            "第 1 章分析表明，采用温热氦气（GHe）强制吹扫复温的湿式或流道冷却超导磁体，在热力学上可依次拆解为“残余液氦汽化（阶段一）”与“多材料冷质量干态升温（阶段二）”两个连续环节。"
            "本章首先从统一开口控制体能量守恒出发，同时建立阶段一与阶段二的无因子积分通式，并给出显热利用系数 α 对偶形式及 Δ*T*<sub>max</sub> 温差斜坡拓展边界；随后先明确低温氦与固体物性数据源及三类典型超导磁体复合比热容模型，再依序开展阶段一汽化耗气、阶段二冷质量复温耗气及两阶段综合对比计算；最后严格考察第二定律变出口极限 *T*<sub>O</sub>(*T*<sub>e</sub>) = *T*<sub>e</sub>（即 α = 1）下的 Jensen 低估效应、300 K 高温夹点对数发散及提温进气收敛规律，形成从理想无因子基准到物理可达热力学边界的完整定量闭环。"
        )
    )

    # -------------------------------------------------------------------------
    # 2.1
    # -------------------------------------------------------------------------
    elems.append(make_heading("3", " 两阶段热氦复温控制体热力学模型", bookmark_sec="2.1", sec_num_label="2.1"))

    elems.append(make_heading("4", " 物理过程拆解、基本假设与温度序关系", bookmark_sec="2.1.1", sec_num_label="2.1.1"))
    elems.append(
        make_rich_paragraph(
            "考虑由前期主排液后进入热氦气强制吹扫的超导磁体系统：设待汽化的残余液氦质量为 *m*<sub>LHe</sub>（初温 *T*<sub>c</sub> ≤ *T*<sub>s</sub>），多材料复合冷质量总质量为 *m*<sub>e</sub>，由低温初温（阶段一结束后通常记为 *T*<sub>s</sub>）在定压条件下复温至常温停机目标终温 *T*<sub>end</sub> = 300 K。"
            "通入磁体冷却流道的热氦气进口温度记为 *T*<sub>in</sub>，经气–液或气–固充分换热后离开控制体的瞬时出口温度记为 *T*<sub>O</sub>。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "一阶宏观控制体建模采用以下四项基本假设：（1）复温气体全程处于单相定压气态，不发生凝结，即供气侧相变潜热贡献为零；（2）阶段一残余液氦在系统压力对应饱和温度 *T*<sub>s</sub> 下定压汽化，且生成冷氦蒸气直接排出控制体（不吸收来流热氦额外过热，从而给出阶段一的最小/基准蒸干尺度）；（3）阶段二冷质量在任一瞬时以特征温度 *T*<sub>e</sub> 表征（准集总热容模型），保留其比热容 *c*<sub>e</sub>(*T*<sub>e</sub>) 随温度的强非线性；（4）暂忽略恒温器外部寄生漏热（绝热控制体假设），由于环境漏热在复温方向上起辅助加热作用，绝热假设在工程用气估算上偏于安全保守。"
            "依据热力学第二定律，热氦气放热后出口温度不得低于冷端特征温度，两阶段特征温度严格满足式 [eq:2-1] 所示单调序关系：",
            keep_next=True,
        )
    )
    elems.append(make_equation_table("2-1", omml["2-1"]))

    elems.append(make_heading("4", " 阶段一与阶段二控制体平衡及无因子积分通式", bookmark_sec="2.1.2", sec_num_label="2.1.2"))
    elems.append(
        make_rich_paragraph(
            "沿用 Zong（2021）建立的微元控制体热力学第一定律推导路径[ref:zong2021]，两阶段控制体能量平衡可统一分以下四步确立："
        )
    )
    elems.append(
        make_rich_paragraph(
            "**（1）微元温热氦气的定压放热量（对应 Zong 式 1）**：对于两阶段共用的热氦气微元质量 d*m*<sub>f</sub>，其在定压下由进口温度 *T*<sub>in</sub> 放热冷却至瞬时出口温度 *T*<sub>O</sub>，所释放的显热为：",
            keep_next=True,
        )
    )
    elems.append(make_equation_table("2-2", omml["2-2"]))
    elems.append(
        make_rich_paragraph(
            "式中，*c*<sub>pf</sub> 为氦气在对应压力下的定压比热容，J/(kg·K)；*h*<sub>G</sub>(*T*) 为气态氦在温度 *T* 下的比焓，J/kg。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "**（2）阶段一残余液氦汽化的能量平衡与比消耗量**：对于微元质量 d*m*<sub>LHe</sub> 的残余液氦，若初始处于过冷态（*T*<sub>c</sub> < *T*<sub>s</sub>），需先吸收显热亏损 Δ*h*<sub>sub</sub>(*T*<sub>c</sub>) 升至饱和沸点 *T*<sub>s</sub>，再吸收汽化潜热 λ 完全转为饱和蒸气。由绝热微元能量平衡 δ*Q*<sub>LHe</sub> = δ*Q*<sub>f</sub> 联立式 [eq:2-2]，并在稳态代表性出口温度 *T*<sub>O</sub> 下积分，即得阶段一热氦气比消耗量 Υ：",
            keep_next=True,
        )
    )
    elems.append(make_equation_table("2-3", omml["2-3"]))
    elems.append(
        make_rich_paragraph(
            "式中，*m*<sub>GHe,1</sub> 为阶段一消耗的热氦气质量，kg；*h*<sub>L</sub>(*T*) 为饱和/过冷液氦比焓，kJ/kg；当残余液氦处于饱和态（*T*<sub>c</sub> = *T*<sub>s</sub>）时，Δ*h*<sub>sub</sub> = 0，式 [eq:2-3] 退化为 λ / [*h*<sub>G</sub>(*T*<sub>in</sub>) − *h*<sub>G</sub>(*T*<sub>O</sub>)]。需要指出，若实际蒸干过程中冷氦蒸气在腔内与热氦充分混合升温至 *T*<sub>O</sub> 排出，分子可附加气体过热吸热项；本文式 [eq:2-3] 对应蒸气及时排出的基准标尺，当取最低气态出口下限 *T*<sub>O</sub> = *T*<sub>s</sub> 时对应理论最小耗氦量 Υ<sub>min</sub>。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "**（3）阶段二多材料复合冷质量的微元吸热量（对应 Zong 式 2）**：残余液氦蒸干后，质量为 *m*<sub>e</sub> 的超导磁体冷质量由温度 *T*<sub>e</sub> 升温至 *T*<sub>e</sub> + d*T*<sub>e</sub>（d*T*<sub>e</sub> > 0）所吸收的热量（焓增）为：",
            keep_next=True,
        )
    )
    elems.append(make_equation_table("2-4", omml["2-4"]))
    elems.append(
        make_rich_paragraph(
            "如 [sec:1.1.4] 节所述，实际超导磁体冷质量由超导绕组与铜稳定体、奥氏体不锈钢氦容器、铁轭、钨屏蔽体及 G10 绝缘件等复合构成[ref:sanfilippo2024][ref:zong2023][ref:ohuchi2022]。设第 *k* 种组成材料质量为 *m*<sub>e,*k*</sub>、质量分数 *w*<sub>*k*</sub> = *m*<sub>e,*k*</sub> / *m*<sub>e</sub>（∑*w*<sub>*k*</sub> = 1），则复合冷质量等效比热容 *c*<sub>e</sub>(*T*<sub>e</sub>) 按质量分数线性加权合成：",
            keep_next=True,
        )
    )
    elems.append(make_equation_table("2-5", omml["2-5"]))
    elems.append(
        make_rich_paragraph(
            "**（4）阶段二能量平衡与无因子积分通式（对应 Zong 式 3–5）**：由阶段二绝热能量平衡 δ*Q*<sub>e</sub> = δ*Q*<sub>f</sub> 联立式 [eq:2-2] 与式 [eq:2-4] 可得：",
            keep_next=True,
        )
    )
    elems.append(make_equation_table("2-6", omml["2-6"]))
    elems.append(
        make_rich_paragraph(
            "定义阶段二复温单位质量冷质量所需的氦气质量为**比消耗量** σ ≡ *m*<sub>GHe,2</sub> / *m*<sub>e</sub>（kg GHe/kg），对冷质量温度由初温 *T*<sub>c</sub>（通常取 *T*<sub>s</sub>）积分至终温 *T*<sub>end</sub>，即得显式保留出口温度 *T*<sub>O</sub> 的无因子积分通式：",
            keep_next=True,
        )
    )
    elems.append(make_equation_table("2-7", omml["2-7"]))
    elems.append(
        make_rich_paragraph(
            "当仿照 Zong（2021）表 2 设定恒定代表性出口温度 *T*<sub>O</sub> 建立参数基准时[ref:zong2021]，分母 *h*<sub>G</sub>(*T*<sub>in</sub>) − *h*<sub>G</sub>(*T*<sub>O</sub>) 与 *T*<sub>e</sub> 无关并可提至积分号外，式 [eq:2-7] 退化为如下简洁代数标尺：",
            keep_next=True,
        )
    )
    elems.append(make_equation_table("2-8", omml["2-8"]))

    elems.append(make_heading("4", " 显热利用系数对偶拓展、物理差异与本文研究边界", bookmark_sec="2.1.3", sec_num_label="2.1.3"))
    elems.append(
        make_rich_paragraph(
            "式 [eq:2-7] 在实测出口轨迹 *T*<sub>O</sub>(*T*<sub>e</sub>) 已知时可直接积分求解，无需任何经验系数；而在理论拓展与事前设计阶段，当冷质量处于瞬时温度 *T*<sub>e</sub> 时，热力学可逆极限对应气体充分冷却至 *T*<sub>O</sub> = *T*<sub>e</sub> 排出。完全仿照 Zong（2021）式 (6)[ref:zong2021]，可定义阶段二无量纲**气体显热利用系数** α：",
            keep_next=True,
        )
    )
    elems.append(make_equation_table("2-9", omml["2-9"]))
    elems.append(
        make_rich_paragraph(
            "将 *h*<sub>G</sub>(*T*<sub>in</sub>) − *h*<sub>G</sub>(*T*<sub>O</sub>) = α[*h*<sub>G</sub>(*T*<sub>in</sub>) − *h*<sub>G</sub>(*T*<sub>e</sub>)] 代入式 [eq:2-7]，即得与 Zong（2021）式 (8) 数学结构严格对偶的复温主公式（若取全过程等效常数 α，则呈现反比标度律）：",
            keep_next=True,
        )
    )
    elems.append(make_equation_table("2-10", omml["2-10"]))
    elems.append(
        make_rich_paragraph(
            "对比式 [eq:2-10] 与 Zong（2021）液氦冷却模型[ref:zong2021]，复温过程存在三项决定性的物理差异："
        )
    )
    elems.append(
        make_rich_paragraph(
            "（1）**无相变潜热兜底导致上界发散**：正向冷却分母为 λ + α[*h*<sub>G</sub>(*T*<sub>e</sub>) − *h*<sub>G</sub>(*T*<sub>s</sub>)]，即便显热完全未利用（α = 0），潜热 λ 仍使最大耗液量保持有限；而在纯气相复温中 λ = 0，由式 [eq:2-10] 可见 α → 0<sup>+</sup>（热氦旁通短路）时 σ → +∞，故复温流道必须严防热气旁通。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "（2）**300 K 终温硬约束与高温夹点翻转**：纯绝热吹扫复温至 *T*<sub>end</sub> = 300 K 在热力学上严格要求 *T*<sub>in</sub> > 300 K。若使用常温氦气（*T*<sub>in</sub> = 300 K），当出口受第二定律 *T*<sub>O</sub> ≥ *T*<sub>e</sub> 约束逼近 300 K 时，分母趋于零而固体比热 *c*<sub>e</sub>(300 K) 恰好处于全温区峰值，引发不可积对数发散（与冷却时夹点位于 *c*<sub>e</sub> → 0 的 4.2 K 低温端截然相反）。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "（3）**结构温差 Δ*T*<sub>max</sub> 约束的无缝嵌入**：如 [sec:1.1.4] 节所述，大型超导磁体不允许在 4.5 K 时直接通入 300 K 以上高温氦气，供气温度需按最大允许温差 Δ*T*<sub>max</sub>（如 LHC 为 75 K[ref:lebrun1998]）实行受控爬坡：",
            keep_next=True,
        )
    )
    elems.append(make_equation_table("2-11", omml["2-11"]))
    elems.append(
        make_rich_paragraph(
            "只需将式 [eq:2-7] 或式 [eq:2-10] 中的常值 *T*<sub>in</sub> 替换为分段函数 *T*<sub>in</sub>(*T*<sub>e</sub>)，同一积分框架即可覆盖受控斜坡复温。"
            "为建立清晰、可溯源的基准定量标尺，**本章下文 [sec:2.2]–[sec:2.4] 节首先采用无因子恒定代表性出口参考框架（式 [eq:2-3] 与式 [eq:2-8]），以常温 *T*<sub>in</sub> = 300 K 基准（兼顾升温进气对比）构建各材料与磁体的标准耗气图谱；随后在 [sec:2.5] 节正面检验第二定律变出口极限 *T*<sub>O</sub>(*T*<sub>e</sub>) = *T*<sub>e</sub>（即 α = 1）下的真实夹点发散行为，定量给出 *T*<sub>in</sub> > 300 K 提温消奇点的工程收益**（至于非均匀 α(*T*<sub>e</sub>) 与 Δ*T*<sub>max</sub> 瞬态爬坡耦合工程算例，可在上述基准之上直接调用数值积分拓展实现）。"
        )
    )

    # -------------------------------------------------------------------------
    # 2.2
    # -------------------------------------------------------------------------
    elems.append(make_heading("3", " 物性基准与代表性超导磁体冷质量模型", bookmark_sec="2.2", sec_num_label="2.2"))

    elems.append(make_heading("4", " 氦工质与低温固体物性数据源及积分校核", bookmark_sec="2.2.1", sec_num_label="2.2.1"))
    elems.append(
        make_rich_paragraph(
            "**（1）常压氦流体物性基准**：在标准大气压 *p* = 101 325 Pa 下，氦的饱和与气态热物性取自 NIST 标准参考流体热物性数据表：饱和沸点 *T*<sub>s</sub> = 4.2238 K，饱和液相密度 ρ<sub>l</sub> = 124.6693 kg/m<sup>3</sup>，饱和气相密度 ρ<sub>v</sub> = 16.9026 kg/m<sup>3</sup>，汽化潜热 λ = 20.5644 kJ/kg；标准状况（273.15 K、101 325 Pa）下氦气密度统一取 ρ<sub>STP</sub> = 0.1785 kg/Nm<sup>3</sup>。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "需要特别说明工程中常简记的“4.2 K 出口下限”：在 101 325 Pa 下，单相气态排出口热力学最低只能达到 *T*<sub>O</sub> = *T*<sub>s</sub> = 4.2238 K（即文中简称的 4.2 K 饱和排出口，与 Zong（2021）表 1 列出 *T*<sub>s</sub> = 4.23 K、表 2 简记为 4.2 K 的规范一致[ref:zong2021]）。"
            "[tab:2-1] 给出了 *T*<sub>in</sub> = 300 K 热氦气在不同设定出口温度 *T*<sub>O</sub> 下的可用比焓差 Δ*h*<sub>G</sub>(*T*<sub>in</sub> → *T*<sub>O</sub>) = *h*<sub>G</sub>(300 K) − *h*<sub>G</sub>(*T*<sub>O</sub>) 及出口物性参数。"
        )
    )
    elems.append(make_table_caption("2-1", "常压（101 325 Pa）300 K 进气热氦气在不同设定出口温度下的可用焓差与物性参数"))
    elems.append(
        make_three_line_table(
            headers=[
                "设定出口温度 *T*<sub>O</sub>\n(K)",
                "可用比焓差 Δ*h*<sub>G</sub>\n(kJ/kg)",
                "出口比热 *c*<sub>pf</sub>(*T*<sub>O</sub>)\n[J/(kg·K)]",
                "出口密度 ρ(*T*<sub>O</sub>)\n(kg/m<sup>3</sup>)",
                "相对耗气倍率\nΔ*h*<sub>G,max</sub> / Δ*h*<sub>G</sub>",
            ],
            rows=[
                ["**4.2238 (*T*<sub>s</sub> 下限)**", "**1 543.2575**", "9 556.51", "16.9026", "**1.0000×**"],
                ["**50.0**", "**1 298.9975**", "5 201.05", "0.9753", "**1.1880×**"],
                ["100.0", "1 039.0975", "5 195.00", "0.4872", "1.4852×"],
                ["**200.0**", "**519.9923**", "5 193.00", "0.2438", "**2.9678×**"],
                ["290.0", "51.9975", "5 193.00", "0.1683", "29.6795×"],
                ["295.0", "25.9975", "5 193.00", "0.1654", "59.3618×"],
            ],
            col_widths=[1900, 1700, 1650, 1550, 1506],
            alignments=["center", "center", "center", "center", "center"],
            cell_sz=20,
        )
    )
    elems.append(
        make_table_note(
            "注：表中加粗行对应本文重点考察的最低理论下限（*T*<sub>O</sub> = 4.2238 K）及典型对照出口温度（50 K、200 K）；出口温度由 4.2238 K 升至 50 K 与 200 K 时，常出口无因子基准耗气量分别放大至下限值的 1.1880 倍和 2.9678 倍。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "**（2）低温固体比热容数据源与数值积分精度校核**：由于固体冷质量比热容 *c*<sub>e</sub>(*T*<sub>e</sub>) 在 4.2–300 K 温区内跨越约 4 个数量级（典型低温材料表见 [ref:bradley2013]），全温区计算不可采用常物性近似。本文涵盖两类权威低温固体数据源：无氧铜（OFHC Cu）、奥氏体不锈钢（SS 304、SS 316）、铝合金 6061-T6 及玻纤环氧 G10 的连续物性拟合关联式来自 NIST 低温材料物性数据库汇编（文献 [ref:bradley2013] 收录了上述全部五类材料的低温比热容编纂数据表）；导磁铁轭用 α-铁（α-Fe）、辐射屏蔽用钨（W）及超导芯材基体铌（Nb）取自美国国家标准局 NBS Monograph 21 文献汇编表[ref:corruccini1960]。针对 NBS 离散表，采用保单调三次埃尔米特插值（PCHIP）重构连续比热容函数，并以四点复化高斯–勒让德求积法计算各温段焓变。校核表明，4–300 K 积分总焓变与由 NBS 原表 300 K 总焓值（81.1、28.0、59.2 kJ/kg）扣除 4 K 焓值所得基准偏差极小：α-Fe 为 81.1498 kJ/kg（基准 81.0993 kJ/kg，偏差 +0.062%），W 为 27.9145 kJ/kg（基准 27.9999 kJ/kg，偏差 −0.305%），Nb 为 59.3002 kJ/kg（基准 59.1993 kJ/kg，偏差 +0.170%），满足工程高精度计算需求。"
        )
    )

    elems.append(make_heading("4", " 三类代表性超导磁体冷质量清单", bookmark_sec="2.2.2", sec_num_label="2.2.2"))
    elems.append(
        make_rich_paragraph(
            "不同结构类型超导磁体的材料构成差异显著，直接决定其复合比热容 *c*<sub>e</sub>(*T*<sub>e</sub>) 与总蓄冷焓变 Δ*h*<sub>e</sub>。结合已公开发表的工程设计文献，本文选取三类具有明确质量清单的代表性超导磁体作为研究对象（以 SuperKEKB QCS-L 恒温器为主基准）："
        )
    )
    elems.append(
        make_rich_paragraph(
            "（1）**主基准：SuperKEKB 终端聚焦超导磁体 QCS-L 液氦容器冷质量**[ref:zong2023][ref:ohuchi2022]。文献 [ref:zong2023] 表 3 详细披露了 QCS-L 前、后两段液氦容器分材料质量清单，打印总重 1 734.48 kg（五类材料分项加和为 1 734.49 kg，其中前容器 1 460.99 kg、后容器 273.50 kg；文献 [ref:ohuchi2022] 所列 1 522 kg 为不含部分附加配重与后容器口径）。其构成为：α-Fe 608.19 kg（35.06%）、不锈钢 573.01 kg（33.04%）、钨 495.03 kg（28.54%）、无氧铜 56.23 kg（3.24%）与 G10 2.03 kg（0.12%）。在 4.2–20 K 温区积分校核得前容器焓变 67.73 kJ、后容器 20.75 kJ，与文献 [ref:zong2023] 图 16 中前容器约 60–70 kJ 的实测曲线高度吻合。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "（2）**高铜比绕组磁体对照：MSU 500 MeV 超导回旋加速器主线圈冷质量**[ref:mallory1979]。其主线圈冷质量为 9 747 lbs 铜与 4 171 lbs 不锈钢，合计 6 313.10 kg（质量分数 70.03% OFHC Cu + 29.97% SS 304），典型代表高铜稳定体占比的线圈类对象。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "（3）**铁轭主导大型磁体参考（80% Fe + 12% Cu + 8% SS 304）**[ref:green2022][ref:hasan2022]。参照 ALS Superbend（铁占比约 80%[ref:green2022]）与 FRIB 冷铁四极三联体 CIQT（冷质量约 22.5 t、标称液氦存量约 2 000 L[ref:hasan2022]）构建 80% α-Fe + 12% Cu + 8% SS 304 典型铁轭主导比例模型。其在 100–300 K 温区比焓变为 73.721 kJ/kg（折合 22.5 t 约 1 658.7 MJ），与 Hasan 等（2022）报告含附加支撑结构件在内的 1 871 MJ 处于同一工程量级[ref:hasan2022]。三类对象的材料构成汇总于 [tab:2-2]。"
        )
    )
    elems.append(make_table_caption("2-2", "三类代表性超导磁体冷质量材料组成与质量分数汇总"))
    elems.append(
        make_three_line_table(
            headers=[
                "超导磁体对象",
                "总冷质量\n(kg)",
                "α-铁 Fe\n(kg / %)",
                "不锈钢 SS\n(kg / %)",
                "钨 W\n(kg / %)",
                "无氧铜 Cu\n(kg / %)",
                "G10 绝缘\n(kg / %)",
            ],
            rows=[
                ["**QCS-L 总体**[ref:zong2023]", "**1 734.49**", "608.19\n(35.06%)", "573.01\n(33.04%)", "495.03\n(28.54%)", "56.23\n(3.24%)", "2.03\n(0.12%)"],
                ["  └ QCS-L 前容器", "1 460.99", "490.53\n(33.58%)", "418.94\n(28.68%)", "495.03\n(33.88%)", "55.27\n(3.78%)", "1.22\n(0.08%)"],
                ["  └ QCS-L 后容器", "273.50", "117.66\n(43.02%)", "154.07\n(56.33%)", "0\n(0%)", "0.96\n(0.35%)", "0.81\n(0.30%)"],
                ["**MSU 500 MeV 线圈**[ref:mallory1979]", "**6 313.10**", "0\n(0%)", "1 891.93\n(29.97%)", "0\n(0%)", "4 421.17\n(70.03%)", "0\n(0%)"],
                ["**铁轭主导参考**[ref:green2022][ref:hasan2022]", "**22 500.0**\n(FRIB 尺度)", "18 000.0\n(80.00%)", "1 800.0\n(8.00%)", "0\n(0%)", "2 700.0\n(12.00%)", "0\n(0%)"],
            ],
            col_widths=[1856, 1100, 1100, 1100, 1050, 1100, 1000],
            alignments=["left", "right", "center", "center", "center", "center", "center"],
            cell_sz=18,
        )
    )
    elems.append(
        make_table_note(
            "注：QCS-L 总体质量由文献 [ref:zong2023] 表 3 五类材料分项直接相加得 1 734.49 kg（原表打印总重为 1 734.48 kg，尾数舍入差 0.01 kg）；MSU 线圈由原始英制质量 9 747 lbs Cu + 4 171 lbs SS 按 1 lb = 0.45359237 kg 换算。"
        )
    )

    elems.append(make_heading("4", " 复合等效比热容与分段蓄冷特性", bookmark_sec="2.2.3", sec_num_label="2.2.3"))
    elems.append(
        make_rich_paragraph(
            "将 [tab:2-2] 所列组分质量分数代入式 [eq:2-5]，计算得到三类代表性超导磁体（其中 QCS-L 分别按 SS 304 与 SS 316 校核）在 4.224–300 K 典型温度节点上的复合等效比热容 *c*<sub>e</sub>(*T*<sub>e</sub>)、总比焓变 Δ*h*<sub>e</sub>(*T*<sub>s</sub> → 300 K)、温区平均比热容及各温段蓄冷焓占比，列于 [tab:2-3] 并绘于 [fig:2-1]。"
        )
    )
    elems.append(make_table_caption("2-3", "典型超导磁体冷质量复合比热容 *c*<sub>e</sub>(*T*<sub>e</sub>)、总比焓变与分温段焓占比"))
    elems.append(
        make_three_line_table(
            headers=[
                "温度 *T*<sub>e</sub> / 指标",
                "QCS-L (SS 304)\n[J/(kg·K)]",
                "QCS-L (SS 316)\n[J/(kg·K)]",
                "MSU 线圈\n[J/(kg·K)]",
                "铁轭主导参考\n[J/(kg·K)]",
            ],
            rows=[
                ["4.224 K", "0.844", "0.844", "0.697", "0.504"],
                ["10 K", "2.290", "2.266", "2.181", "1.517"],
                ["20 K", "6.86", "6.91", "9.29", "5.58"],
                ["40 K", "36.82", "36.44", "58.10", "34.84"],
                ["50 K", "63.67", "65.22", "96.10", "63.21"],
                ["77 K", "144.26", "144.31", "198.49", "155.23"],
                ["100 K", "200.75", "199.93", "261.37", "225.48"],
                ["150 K", "276.75", "278.27", "335.49", "327.01"],
                ["200 K", "320.31", "323.08", "376.22", "383.60"],
                ["250 K", "349.85", "350.87", "403.78", "419.66"],
                ["300 K", "364.43", "371.29", "413.39", "441.88"],
                ["**Δ*h*<sub>e</sub>(*T*<sub>s</sub> → 300 K)**", "**69.6514 kJ/kg**", "**70.0216 kJ/kg**", "**83.8862 kJ/kg**", "**81.9346 kJ/kg**"],
                ["平均比热 [imath:ce_bar]", "235.49 J/(kg·K)", "236.74 J/(kg·K)", "283.61 J/(kg·K)", "277.02 J/(kg·K)"],
                ["[*T*<sub>s</sub>, 50 K] 焓占比", "1.33%", "1.33%", "1.69%", "1.06%"],
                ["[50 K, 200 K] 焓占比", "48.78%", "48.73%", "50.53%", "47.98%"],
                ["[200 K, 300 K] 焓占比", "49.89%", "49.94%", "47.78%", "50.96%"],
            ],
            col_widths=[1906, 1600, 1600, 1600, 1600],
            alignments=["left", "center", "center", "center", "center"],
            cell_sz=19,
            divider_before_rows={11},
        )
    )
    elems.append(
        make_table_note(
            "注：温区跨度 Δ*T* = 300 − 4.2238 = 295.7762 K，平均比热 [imath:ce_bar] = Δ*h*<sub>e</sub> / Δ*T*；QCS-L（SS 304）1 734.49 kg 整机总显热负荷为 120.810 MJ。"
        )
    )
    elems.extend(
        make_figure_elements(
            "2-1",
            "典型超导磁体冷质量复合比热容 *c*<sub>e</sub>(*T*<sub>e</sub>) 随温度变化曲线（a）与分温段累计蓄冷焓占比分布（b）",
            "rId11",
            FIG_PATHS["fig2_1"],
        )
    )
    elems.append(
        make_rich_paragraph(
            "分析 [tab:2-3] 与 [fig:2-1] 可归纳出三项定量规律：第一，**低温段蓄冷量微弱、高温段负荷高度集中**——三类金属主导超导磁体在 50 K 以下深冷区的焓变仅占总复温热负荷的 **1.06%–1.69%**，**98.31%–98.94%** 的显热负荷集中在 50–300 K，其中 200–300 K 单一高温区段即占约一半（47.78%–50.96%），定量印证了 [sec:1.1.4] 节所述显热高温端集中效应[ref:green2022]；"
            "第二，**重金属配重拉低单位质量复温负荷**——QCS-L 因含 28.54% 的高原子量低比热钨（300 K 时比热仅 136.0 J/(kg·K)），其总比焓变（69.65 kJ/kg）较 MSU 线圈（83.89 kJ/kg）与铁轭主导磁体（81.93 kJ/kg）低约 15%–17%；"
            "第三，**奥氏体不锈钢牌号敏感性可忽略**——QCS-L 按 SS 304 与 SS 316 取值时总比焓变相差仅 0.3702 kJ/kg（相对差异 **0.53%**）。"
        )
    )

    # -------------------------------------------------------------------------
    # 2.3
    # -------------------------------------------------------------------------
    elems.append(make_heading("3", " 阶段一：残余液氦汽化耗氦量与参数规律", bookmark_sec="2.3", sec_num_label="2.3"))
    elems.append(
        make_rich_paragraph(
            "对于湿式浴冷或流道内残留液氦的超导磁体，进入冷质量主体升温前须先将容器内残余液氦完全汽化。"
            "将常压液氦汽化潜热 λ = 20.5644 kJ/kg 以及 300 K 进气热氦气冷却至最低气态出口温度 *T*<sub>O</sub> = *T*<sub>s</sub> = 4.2238 K 时的最大可用显热 Δ*h*<sub>G</sub> = 1 543.2575 kJ/kg 代入式 [eq:2-3]（饱和态 Δ*h*<sub>sub</sub> = 0），即得阶段一理论最小热氦气比消耗量：",
            keep_next=True,
        )
    )
    elems.append(make_equation_table("2-12", omml["2-12"]))
    elems.append(
        make_rich_paragraph(
            "按标况密度 ρ<sub>STP</sub> = 0.1785 kg/Nm<sup>3</sup> 与常压液氦密度 ρ<sub>l</sub> = 124.6693 kg/m<sup>3</sup> 换算至质量、液氦容积及典型工程库存尺度，汇总结果见 [tab:2-4]。"
        )
    )
    elems.append(make_table_caption("2-4", "阶段一常压残余液氦汽化的最小热氦气消耗量（*T*<sub>in</sub> = 300 K，*T*<sub>O</sub> = *T*<sub>s</sub> = 4.2238 K）"))
    elems.append(
        make_three_line_table(
            headers=[
                "计价基准",
                "最小热氦气质量消耗",
                "折合标况体积\n(ρ<sub>STP</sub> = 0.1785 kg/Nm<sup>3</sup>)",
                "对比与工程参考说明",
            ],
            rows=[
                [
                    "**每 1 kg 液氦**",
                    "**0.013325 kg**\n(13.325 g)",
                    "**0.07465 Nm<sup>3</sup>**",
                    "按 Zong（2021）表 1 原数[ref:zong2021]（20.8 / 1 542.7）为 0.013483 kg/kg，差值 1.17%",
                ],
                [
                    "**每 1 L 液氦**\n(0.12467 kg)",
                    "**0.001661 kg**\n(1.6613 g)",
                    "**0.009307 Nm<sup>3</sup>**",
                    "单升液氦汽化所需 300 K 气氦不足 10 NL",
                ],
                [
                    "每 500 L 液氦\n(62.33 kg)",
                    "0.8306 kg",
                    "4.653 Nm<sup>3</sup>",
                    "中型超导磁体残液量级，汽化耗气量极小",
                ],
            ],
            col_widths=[1600, 1750, 1950, 3006],
            alignments=["left", "center", "center", "left"],
            cell_sz=19,
        )
    )
    elems.append(
        make_rich_paragraph(
            "进一步考察工作压力与运行初始温度对阶段一耗气量的影响：若液氦容器在微正压下吹扫汽化（例如 SuperKEKB QCS 地面试验实测运行压力约 0.13–0.14 MPa、对应 *T*<sub>s</sub> ≈ 4.5 K、λ ≈ 18.6 kJ/kg[ref:zong2023]），由于汽化潜热随压力升高略有下降，Υ<sub>min</sub> 进一步降至约 0.01207 kg GHe/kg LHe。"
            "由此可得出一项重要的热力学结论：**因为常温至 4.2 K 气氦的可用显热（1 543.3 kJ/kg）高达液氦汽化潜热（20.56 kJ/kg）的约 75 倍，仅从热平衡角度看，汽化残余液氦所需的热氦气质量微乎其微，仅占液氦自身质量的约 1.33%**。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "[fig:2-2] 绘制了阶段一比消耗量 Υ 随出口温度 *T*<sub>O</sub> 及过冷液氦初始温度 *T*<sub>c</sub> 的连续变化规律。"
            "由 [fig:2-2]（a）可见，在 *T*<sub>in</sub> = 300 K 基准进气条件下，当 *T*<sub>O</sub> 由饱和下限 4.224 K 逐步升至 50 K、100 K、200 K 和 250 K 时，Υ 依次从 0.01333 增至 0.01583、0.01979、0.03955 和 0.07909 kg GHe/kg LHe，并在 *T*<sub>O</sub> → *T*<sub>in</sub> 处发生剧烈发散；提高进气温度（320 K、350 K）则将发散渐近线右移并整体压低消耗量。"
            "对于运行前处于过冷液氦状态（2.2 K ≤ *T*<sub>c</sub> ≤ *T*<sub>s</sub>）的浴冷磁体，由式 [eq:2-3] 与 [fig:2-2]（b）可知，当液氦初温由 4.2238 K 降至 2.2 K 时，显热亏损 Δ*h*<sub>sub</sub>(2.2 K) = 6.5786 kJ/kg 使总汽化吸热由 20.5644 kJ/kg 增至 27.1430 kJ/kg（相对增加 31.99%）；在 *T*<sub>in</sub> = 300 K 下，*T*<sub>O</sub> = 4.224 K 时的 Υ 由 0.01333 升至 0.01759 kg GHe/kg LHe，*T*<sub>O</sub> = 250 K 时则由 0.07909 升至 0.10440 kg GHe/kg LHe。"
        )
    )
    elems.extend(
        make_figure_elements(
            "2-2",
            "阶段一液氦汽化比气体氦消耗量 Υ 随出口温度 *T*<sub>O</sub>（a）及过冷液氦初始温度 *T*<sub>c</sub>（b）的变化规律",
            "rId12",
            FIG_PATHS["fig2_2"],
        )
    )

    # -------------------------------------------------------------------------
    # 2.4
    # -------------------------------------------------------------------------
    elems.append(make_heading("3", " 阶段二：冷质量复温耗氦量与参数规律", bookmark_sec="2.4", sec_num_label="2.4"))

    elems.append(make_heading("4", " 单一低温工程材料无因子基准比消耗量", bookmark_sec="2.4.1", sec_num_label="2.4.1"))
    elems.append(
        make_rich_paragraph(
            "对照 Zong（2021）表 2 针对单一低温工程材料的系统列举方法[ref:zong2021]，将 8 种超导磁体常见组成材料在 *T*<sub>s</sub> → 300 K 温区的积分比焓变 Δ*h* 与 [tab:2-1] 中三个设定出口温度（*T*<sub>O</sub> = 4.224 K、50 K、200 K）下的 300 K 热氦气可用焓差代入式 [eq:2-8]，所得无因子比消耗量 σ(*T*<sub>O</sub>) 按比焓变由低到高汇总于 [tab:2-5]。"
        )
    )
    elems.append(make_table_caption("2-5", "单一典型低温材料复温（*T*<sub>s</sub> → 300 K，*T*<sub>in</sub> = 300 K）的比焓变与无因子热氦气比消耗量"))
    elems.append(
        make_three_line_table(
            headers=[
                "材料名称及典型用途",
                "Δ*h*(*T*<sub>s</sub> → 300 K)\n(kJ/kg)",
                "σ(*T*<sub>O</sub> = 4.224 K)\n(kg GHe/kg)",
                "σ(*T*<sub>O</sub> = 50 K)\n(kg GHe/kg)",
                "σ(*T*<sub>O</sub> = 200 K)\n(kg GHe/kg)",
            ],
            rows=[
                ["钨 W（屏蔽/配重）", "27.9145", "0.01809", "0.02149", "0.05368"],
                ["铌 Nb（超导芯材基体）", "59.3001", "0.03843", "0.04565", "0.11404"],
                ["无氧铜 OFHC Cu（稳定体）", "80.3369", "0.05206", "0.06185", "0.15450"],
                ["α-铁 Fe（导磁铁轭）", "81.1497", "0.05258", "0.06247", "0.15606"],
                ["不锈钢 SS 304（氦容器/套环）", "92.1803", "0.05973", "0.07096", "0.17727"],
                ["不锈钢 SS 316（氦容器/内筒）", "93.3008", "0.06046", "0.07183", "0.17943"],
                ["玻纤环氧 G10（绝缘支撑）", "147.3920", "0.09551", "0.11347", "0.28345"],
                ["铝合金 6061-T6（支撑/筒体）", "177.5394", "0.11504", "0.13667", "0.34143"],
            ],
            col_widths=[2506, 1500, 1450, 1425, 1425],
            alignments=["left", "center", "center", "center", "center"],
            cell_sz=19,
        )
    )
    elems.append(
        make_rich_paragraph(
            "由 [tab:2-5] 可见，不同材料的单位质量复温耗气量跨度超过 6 倍（6.36 倍）：在理论最低出口 *T*<sub>O</sub> = 4.224 K 下，重金属钨仅需 0.01809 kg GHe/kg，常规主体金属（Cu、Fe、SS 304/316）集中于 0.05206–0.06046 kg GHe/kg 窄带内，而轻质高比热的 G10 与铝合金 6061-T6 分别高达 0.09551 与 0.11504 kg GHe/kg（200 K 出口时铝合金达 0.34143 kg GHe/kg）。"
            "因此，采用铝稳定体或大型铝合金支撑壳体的超导磁体（如部分探测螺线管磁体），其单位质量热氦复温消耗将显著高于传统铁轭/铜/不锈钢结构磁体。"
        )
    )

    elems.append(make_heading("4", " 复合超导磁体比消耗量与整机耗气估算", bookmark_sec="2.4.2", sec_num_label="2.4.2"))
    elems.append(
        make_rich_paragraph(
            "进一步对 [tab:2-2] 所列复合超导磁体冷质量（含 QCS-L 前、后两段独立液氦容器）应用式 [eq:2-8]，同时给出质量比消耗量 σ（kg/kg）、标况体积比消耗量（Nm<sup>3</sup>/kg）以及对应实际整机冷质量尺度的总热氦气需求量，结果列于 [tab:2-6]。"
        )
    )
    elems.append(make_table_caption("2-6", "复合超导磁体在不同设定出口温度下的无因子比消耗量与整机耗气量汇总（*T*<sub>in</sub> = 300 K）"))
    elems.append(
        make_three_line_table(
            headers=[
                "复合磁体对象\n（冷质量尺度）",
                "σ(4.224 K)\nkg/kg / Nm<sup>3</sup>/kg",
                "σ(50 K)\nkg/kg / Nm<sup>3</sup>/kg",
                "σ(200 K)\nkg/kg / Nm<sup>3</sup>/kg",
                "整机总氦气消耗量\n(4.224 / 50 / 200 K)",
            ],
            rows=[
                [
                    "**QCS-L 总体 (SS 304)**\n(1 734.49 kg)",
                    "**0.04513** kg/kg\n(0.2528 Nm<sup>3</sup>/kg)",
                    "**0.05362** kg/kg\n(0.3004 Nm<sup>3</sup>/kg)",
                    "**0.13395** kg/kg\n(0.7504 Nm<sup>3</sup>/kg)",
                    "**78.28 / 93.00 / 232.33 kg**\n(438.6 / 521.0 / 1 301.6 Nm<sup>3</sup>)",
                ],
                [
                    "QCS-L 总体 (SS 316)\n(1 734.49 kg)",
                    "0.04537 kg/kg\n(0.2542 Nm<sup>3</sup>/kg)",
                    "0.05390 kg/kg\n(0.3020 Nm<sup>3</sup>/kg)",
                    "0.13466 kg/kg\n(0.7544 Nm<sup>3</sup>/kg)",
                    "78.70 / 93.50 / 233.56 kg\n(440.9 / 523.8 / 1 308.5 Nm<sup>3</sup>)",
                ],
                [
                    "  └ QCS-L 前容器\n  (1 460.99 kg)",
                    "0.04296 kg/kg\n(0.2407 Nm<sup>3</sup>/kg)",
                    "0.05104 kg/kg\n(0.2859 Nm<sup>3</sup>/kg)",
                    "0.12750 kg/kg\n(0.7143 Nm<sup>3</sup>/kg)",
                    "62.77 / 74.57 / 186.28 kg\n(351.6 / 417.7 / 1 043.6 Nm<sup>3</sup>)",
                ],
                [
                    "  └ QCS-L 后容器\n  (273.50 kg)",
                    "0.05674 kg/kg\n(0.3178 Nm<sup>3</sup>/kg)",
                    "0.06740 kg/kg\n(0.3776 Nm<sup>3</sup>/kg)",
                    "0.16838 kg/kg\n(0.9433 Nm<sup>3</sup>/kg)",
                    "15.52 / 18.43 / 46.05 kg\n(86.9 / 103.3 / 258.0 Nm<sup>3</sup>)",
                ],
                [
                    "**MSU 500 MeV 线圈**\n(6 313.10 kg)",
                    "**0.05436** kg/kg\n(0.3045 Nm<sup>3</sup>/kg)",
                    "**0.06458** kg/kg\n(0.3618 Nm<sup>3</sup>/kg)",
                    "**0.16132** kg/kg\n(0.9038 Nm<sup>3</sup>/kg)",
                    "**343.16 / 407.69 / 1 018.44 kg**\n(1 922.5 / 2 283.9 / 5 705.6 Nm<sup>3</sup>)",
                ],
                [
                    "**铁轭主导参考 (80% Fe)**\n(以 22.5 t 尺度为例)",
                    "**0.05309** kg/kg\n(0.2974 Nm<sup>3</sup>/kg)",
                    "**0.06308** kg/kg\n(0.3534 Nm<sup>3</sup>/kg)",
                    "**0.15757** kg/kg\n(0.8827 Nm<sup>3</sup>/kg)",
                    "**1 194.57 / 1 419.19 / 3 545.30 kg**\n(6 692.3 / 7 950.7 / 19 861.6 Nm<sup>3</sup>)",
                ],
            ],
            col_widths=[1856, 1360, 1360, 1360, 2370],
            alignments=["left", "center", "center", "center", "left"],
            cell_sz=18,
        )
    )
    elems.append(
        make_rich_paragraph(
            "对比 [tab:2-6] 数据可知，就主基准 SuperKEKB QCS-L（SS 304）而言，当出口温度由 4.224 K 提高至 50 K 时，比消耗量由 0.04513 kg/kg 增至 0.05362 kg/kg（增幅 18.80%，整机耗气由 78.28 kg 升至 93.00 kg）；若出口升至 200 K，比消耗量激增至 0.13395 kg/kg（整机高达 232.33 kg / 1 301.6 Nm<sup>3</sup>）。"
            "此外，同一恒温器内部不同分段亦存在显著差异：QCS-L 前容器因包含 33.88% 钨屏蔽体，其比消耗量（0.04296 kg/kg）明显低于不含钨的后容器（0.05674 kg/kg，高出约 32.1%）。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "[fig:2-3] 给出了阶段二单材料与复合超导磁体比耗气量 σ 随出口温度 *T*<sub>O</sub> 连续变化的全温区参数图谱。"
            "在 [fig:2-3]（a）的 *T*<sub>in</sub> = 300 K 基准下，六种低温材料曲线保持近乎平行的对数垂向间距（由上至下依次为 Al 6061-T6、G10、SS 304、OFHC Cu、Nb 与 W），出口温度逼近 300 K 时曲线陡峭发散。"
            "[fig:2-3]（b）进一步对比了 QCS-L、MSU 500 MeV 线圈与 Al 6061-T6 在 *T*<sub>in</sub> = 300 K（实心标记）与升温进气 *T*<sub>in</sub> = 350 K（空心标记）下的差异：在整个 *T*<sub>O</sub> ∈ [4.224, 200] K 区间，将进气温度提高 50 K 可使三类对象的 σ 一致下降 14.40%–33.30%（其中 QCS-L 在 *T*<sub>O</sub> = 200 K 处由 0.13395 降至 0.08934 kg GHe/kg），同时将高温发散渐近线右推 50 K。"
        )
    )
    elems.extend(
        make_figure_elements(
            "2-3",
            "阶段二单一低温工程材料（a）及复合超导磁体在不同进气温度下（b）的比气体氦消耗量 σ 随出口温度 *T*<sub>O</sub> 的变化",
            "rId13",
            FIG_PATHS["fig2_3"],
        )
    )

    elems.append(make_heading("4", " 设备初始温度影响与 Zong (2021) 对偶参数图谱", bookmark_sec="2.4.3", sec_num_label="2.4.3"))
    elems.append(
        make_rich_paragraph(
            "固定常温进气 *T*<sub>in</sub> = 300 K，仿照 Zong（2021）图 13 与图 14 关于装备初始温度的研究范式[ref:zong2021]，[fig:2-4] 展示了阶段二比消耗量 σ 随超导磁体初始温度 *T*<sub>c</sub> 变化的完整对偶图谱。"
            "因热力学第二定律约束冷质量升温过程必满足 *T*<sub>c</sub> ≤ *T*<sub>O</sub> < 300 K，任一固定 *T*<sub>O</sub> 曲线均物理截断于右端点 *T*<sub>c</sub> = *T*<sub>O</sub>，并无缝落在理论可逆下包络线 *T*<sub>O</sub> = *T*<sub>c</sub>（即对应各初始温度的最小比耗气量 σ<sub>min</sub>(*T*<sub>c</sub>)）之上。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "由 [fig:2-4]（a）可见，对于 QCS-L 磁体，在 *T*<sub>c</sub> ≤ 50 K 深冷段由于固体蓄冷量仅占总焓变的 1.33%，各固定 *T*<sub>O</sub> 曲线近乎水平；随着 *T*<sub>c</sub> 向 *T*<sub>O</sub> 逼近，Δ*h*<sub>e</sub>(*T*<sub>c</sub> → 300 K) 单调减小，其中 *T*<sub>O</sub> = 280 K 曲线由 4.224 K 时的 0.66974 降至 280 K 端点处的 0.06982 kg GHe/kg。"
            "值得注意的是，与 Zong（2021）降温过程中 σ<sub>min</sub> 随初始温度升高单调递增不同，复温可逆下包络线 *T*<sub>O</sub> = *T*<sub>c</sub>（空心圆圈曲线）仅在 0.04513（*T*<sub>c</sub> = 4.224 K）至 0.07006 kg GHe/kg（*T*<sub>c</sub> = 296 K）之间平缓抬升，并在 *T*<sub>c</sub> → 300 K 极限下收敛至常温固气比热容比值 *c*<sub>e</sub>(300 K)/*c*<sub>pf</sub>(300 K) = 364.43 / 5 193 ≈ 0.07018 kg GHe/kg。"
            "[fig:2-4]（b）在统一坐标系下揭示了 Al 6061-T6、SS 304、OFHC Cu、QCS-L 与 W 五类对象在 *T*<sub>O</sub> = 280 K、*T*<sub>O</sub> = 200 K 及下包络极限 *T*<sub>O</sub> = *T*<sub>c</sub> 三组参数束之间的清晰分层结构。"
        )
    )
    elems.extend(
        make_figure_elements(
            "2-4",
            "阶段二比消耗量 σ 随设备初始温度 *T*<sub>c</sub> 在固定出口温度下的变化（Zong 2021 对偶图谱）：（a）QCS-L 单磁体多 *T*<sub>O</sub> 曲线与 *T*<sub>O</sub> = *T*<sub>c</sub> 可逆下包络；（b）五类材料与磁体在三组 *T*<sub>O</sub> 束下的对比",
            "rId14",
            FIG_PATHS["fig2_4"],
        )
    )

    # -------------------------------------------------------------------------
    # 2.5
    # -------------------------------------------------------------------------
    elems.append(make_heading("3", " 两阶段综合对比与第二定律热力学边界分析", bookmark_sec="2.5", sec_num_label="2.5"))

    elems.append(make_heading("4", " 两阶段无因子基准总汇总、体量比例与进气温度敏感性", bookmark_sec="2.5.1", sec_num_label="2.5.1"))
    elems.append(
        make_rich_paragraph(
            "综合 [sec:2.3] 节与 [sec:2.4] 节计算结果，将常压 300 K 进气条件下超导磁体两阶段复温的无因子比消耗量与每吨冷质量工程换算指标统一汇总于 [tab:2-7]。"
        )
    )
    elems.append(make_table_caption("2-7", "超导磁体两阶段热氦气复温无因子基准比消耗量总汇总（*T*<sub>in</sub> = 300 K）"))
    elems.append(
        make_three_line_table(
            headers=[
                "复温阶段与对象",
                "出口设定温度 *T*<sub>O</sub>",
                "比消耗量\n(质量比)",
                "折合标况体积比",
                "工程尺度参考换算",
            ],
            rows=[
                [
                    "**阶段一：残余液氦汽化**",
                    "*T*<sub>s</sub> = 4.2238 K\n(理论下限)",
                    "**0.013325**\nkg/kg LHe",
                    "0.07465\nNm<sup>3</sup>/kg LHe",
                    "1.6613 g/L LHe\n(0.00931 Nm<sup>3</sup>/L)",
                ],
                [
                    "**阶段二：磁体复温**\nQCS-L 主基准\n(Δ*h*<sub>e</sub> = 69.65 kJ/kg)",
                    "4.2238 K (下限)\n50 K\n200 K",
                    "**0.04513** kg/kg\n**0.05362** kg/kg\n**0.13395** kg/kg",
                    "0.2528 Nm<sup>3</sup>/kg\n0.3004 Nm<sup>3</sup>/kg\n0.7504 Nm<sup>3</sup>/kg",
                    "45.13 kg/t (252.8 Nm<sup>3</sup>/t)\n53.62 kg/t (300.4 Nm<sup>3</sup>/t)\n133.95 kg/t (750.4 Nm<sup>3</sup>/t)",
                ],
                [
                    "**阶段二：磁体复温**\n常规 Cu/SS 及 Fe 基磁体\n(Δ*h*<sub>e</sub> = 81.9–83.9 kJ/kg)",
                    "4.2238 K (下限)\n50 K\n200 K",
                    "0.0531–0.0544 kg/kg\n0.0631–0.0646 kg/kg\n0.1576–0.1613 kg/kg",
                    "0.297–0.305 Nm<sup>3</sup>/kg\n0.353–0.362 Nm<sup>3</sup>/kg\n0.883–0.904 Nm<sup>3</sup>/kg",
                    "53.1–54.4 kg/t\n63.1–64.6 kg/t\n157.6–161.3 kg/t",
                ],
            ],
            col_widths=[1856, 1450, 1550, 1550, 1900],
            alignments=["left", "center", "center", "center", "left"],
            cell_sz=18,
        )
    )
    elems.append(
        make_rich_paragraph(
            "以 FRIB CIQT 冷铁磁体参数尺度（标称液氦存量 2 000 L，合 249.34 kg；冷质量 22.5 t[ref:hasan2022]）为例叠加测算两阶段体量比例：若均按理论最低出口 *T*<sub>O</sub> = 4.224 K 计，阶段一液氦汽化仅需 **3.32 kg**（占全过程总耗气量的 **0.277%**），阶段二冷质量复温需 **1 194.57 kg**，合计 **1 197.89 kg**（6 710.9 Nm<sup>3</sup>）；若阶段二出口分别取 50 K 与 200 K，阶段二升至 **1 419.19 kg** 与 **3 545.30 kg**，叠加阶段一 3.32 kg 后总耗气为 **1 422.51 kg**（7 969.3 Nm<sup>3</sup>）与 **3 548.62 kg**（19 880.2 Nm<sup>3</sup>），阶段一占比进一步降至 **0.234%** 与 **0.094%**。"
            "可见：**在超导磁体热氦复温全过程中，固体冷质量的显热复温占总用气量的绝对主导（>99.7%），残余液氦汽化的直接耗氦占比不足 0.3%**；工程上仍须关注残液急剧闪蒸导致的局部瞬态超压。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "针对热氦入口温度 *T*<sub>in</sub> 的协同敏感性，[fig:2-5] 对比了固定代表性出口温度下阶段一与阶段二耗气量随 *T*<sub>in</sub> 的演化特征。"
            "在阶段一（[fig:2-5]（a）），*T*<sub>in</sub> 越逼近 *T*<sub>O</sub> 则比消耗量 Υ 急剧陡升；当 *T*<sub>in</sub> 提至 400 K 时，所有工况（*T*<sub>O</sub> = 4.224–250 K）的 Υ 均收敛至 0.00997–0.02639 kg GHe/kg LHe 极低区间。"
            "在阶段二 QCS-L 全温区复温过程（[fig:2-5]（b）），当 *T*<sub>in</sub> 由 300 K 提温至 400 K 时，低温出口（*T*<sub>O</sub> = 4.224 K）的 σ 温和下降 25.18%（0.04513 → 0.03377 kg/kg），而高温出口（*T*<sub>O</sub> = 200 K、250 K、280 K）则分别骤降 49.97%（0.13395 → 0.06702）、66.64%（0.26789 → 0.08938）与 83.32%（0.66974 → 0.11174 kg/kg，降幅接近 6 倍），说明提高供气初温 *T*<sub>in</sub> 在低换热效率区间具有极显著的节气收益。"
        )
    )
    elems.extend(
        make_figure_elements(
            "2-5",
            "固定出口温度 *T*<sub>O</sub> 下热氦初始入口温度 *T*<sub>in</sub> 对阶段一液氦汽化（a）与阶段二 QCS-L 复温（b）比消耗量的影响",
            "rId15",
            FIG_PATHS["fig2_5"],
        )
    )

    elems.append(make_heading("4", " 常出口 Jensen 低估效应与高温夹点对数发散校核", bookmark_sec="2.5.2", sec_num_label="2.5.2"))
    elems.append(
        make_rich_paragraph(
            "上述恒定 *T*<sub>O</sub> 基准标尺（[tab:2-5]–[tab:2-7]）虽直观反映材料与温区尺度，但必须结合热力学第二定律与高温夹点特性加以物理修正："
        )
    )
    elems.append(
        make_rich_paragraph(
            "（1）**常出口基准的物理界限与 Jensen 低估效应**：由式 [eq:2-1] 可知，阶段二全程严格满足 *T*<sub>O</sub> ≥ *T*<sub>e</sub>。因此，在整个 [4.224, 300 K] 区间令 *T*<sub>O</sub> 恒为 4.224 K 仅构成不考虑第二定律夹点约束的纯数学能量下界；即使将恒定 *T*<sub>O</sub> 视为全过程平均出口温度 [imath:TO_bar]，因被积因子 1 / [*h*<sub>G</sub>(*T*<sub>in</sub>) − *h*<sub>G</sub>(*T*<sub>O</sub>)] 关于 *T*<sub>O</sub> 为严格凸函数，依据 Jensen 不等式，采用常平均出口温度 [imath:TO_bar] 替代真实单调递增的 *T*<sub>O</sub>(*T*<sub>e</sub>) 必然系统性地**低估**实际总耗气量。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "（2）**300 K 终温高温夹点对数发散效应**：在理想可逆变出口极限 *T*<sub>O</sub>(*T*<sub>e</sub>) = *T*<sub>e</sub>（α = 1）下，若采用常温进气（*T*<sub>in</sub> = 300 K），积分上限 *T*<sub>e</sub> → 300 K 处气体可用焓差 *h*<sub>G</sub>(*T*<sub>in</sub>) − *h*<sub>G</sub>(*T*<sub>e</sub>) ≈ *c*<sub>p,GHe</sub>(*T*<sub>in</sub> − *T*<sub>e</sub>) → 0，而冷质量比热 *c*<sub>e</sub>(300 K) 处于峰值，从而引发式 [eq:2-13] 所示的**对数发散**奇异性：",
            keep_next=True,
        )
    )
    elems.append(make_equation_table("2-13", omml["2-13"]))
    elems.append(
        make_rich_paragraph(
            "为定量检验这一夹点发散行为并验证提温进气的收敛特性，以主基准 QCS-L（SS 304）为对象，采用式 [eq:2-7] 对 *T*<sub>O</sub>(*T*<sub>e</sub>) = *T*<sub>e</sub> 及截断出口模型 *T*<sub>O</sub>(*T*<sub>e</sub>) = max(*T*<sub>O,0</sub>, *T*<sub>e</sub>) 进行高精度数值积分校核，所得结果列于 [tab:2-8] 并连同常出口基准一并绘于 [fig:2-6]。"
        )
    )
    elems.append(make_table_caption("2-8", "QCS-L（SS 304）在第二定律变出口极限 *T*<sub>O</sub>(*T*<sub>e</sub>) = *T*<sub>e</sub> 下的比耗气量校核"))
    elems.append(
        make_three_line_table(
            headers=[
                "供气温度 *T*<sub>in</sub>\n(K)",
                "出口温度模型 *T*<sub>O</sub>(*T*<sub>e</sub>)",
                "复温目标终温 *T*<sub>end</sub>\n(K)",
                "比耗气量 σ\n(kg GHe/kg)",
                "物理特征与对比说明",
            ],
            rows=[
                ["300", "*T*<sub>O</sub> = *T*<sub>e</sub>（α = 1）", "50", "0.00068", "深冷段蓄冷极小，耗气可忽略"],
                ["300", "*T*<sub>O</sub> = *T*<sub>e</sub>（α = 1）", "200", "0.04373", "接近常出口 4.224 K 下限 0.04513"],
                ["300", "*T*<sub>O</sub> = *T*<sub>e</sub>（α = 1）", "290", "**0.19995**", "200→290 K 温段耗气骤增 3.57 倍"],
                ["300", "*T*<sub>O</sub> = *T*<sub>e</sub>（α = 1）", "295", "**0.24842**", "逼近夹点，仅最后 5 K 增耗 0.0485"],
                ["300", "*T*<sub>O</sub> = *T*<sub>e</sub>（α = 1）", "298", "**0.31260**", "对数发散加剧，*T*<sub>end</sub> → 300 K 时 σ → ∞"],
                ["300", "*T*<sub>O</sub> = max(50, *T*<sub>e</sub>)", "295", "0.24845", "与 max(4.224, *T*<sub>e</sub>) 几乎重合（差 0.01%）"],
                ["300", "*T*<sub>O</sub> = max(200, *T*<sub>e</sub>)", "295", "0.27181", "仅提高 200 K 以下出口，总量增加 9.4%"],
                ["**305**", "*T*<sub>O</sub> = *T*<sub>e</sub>（α = 1）", "**300**", "**0.25094**", "进气微加热 5 K，300 K 积分收敛"],
                ["**310**", "*T*<sub>O</sub> = *T*<sub>e</sub>（α = 1）", "**300**", "**0.20465**", "进气加热 10 K，耗气较 305 K 降 18.4%"],
                ["**320**", "*T*<sub>O</sub> = *T*<sub>e</sub>（α = 1）", "**300**", "**0.16029**", "进气加热 20 K，耗气较 305 K 降 36.1%"],
            ],
            col_widths=[1100, 1850, 1250, 1300, 2806],
            alignments=["center", "center", "center", "center", "left"],
            cell_sz=18,
            divider_before_rows={5, 7},
        )
    )
    elems.extend(
        make_figure_elements(
            "2-6",
            "无因子常出口基准比消耗量对比（a）与 QCS-L 在变出口极限 *T*<sub>O</sub>(*T*<sub>e</sub>) = *T*<sub>e</sub> 下的高温夹点发散及提温进气收敛特性（b）",
            "rId16",
            FIG_PATHS["fig2_6"],
        )
    )
    elems.append(
        make_rich_paragraph(
            "由 [tab:2-8] 与 [fig:2-6]（b）可知：在 *T*<sub>in</sub> = 300 K 与变出口极限 *T*<sub>O</sub>(*T*<sub>e</sub>) = *T*<sub>e</sub> 下，将 QCS-L 从 4.224 K 复温至 200 K 仅需 0.04373 kg/kg，而复温至 290 K、295 K 与 298 K 时耗气量分别跃升至 **0.19995**、**0.24842** 和 **0.31260 kg/kg**（远超常出口 4.224 K 数学下限 0.04513 kg/kg）；同时，*T*<sub>O</sub> = max(50, *T*<sub>e</sub>) 与 max(4.224, *T*<sub>e</sub>) 在 295 K 处相差仅 0.01%，再次印证 50 K 以下低温区换热效率对总耗氦影响微弱。"
            "若工程上要求将磁体彻底复温至 300 K，则必须适度加热进气（*T*<sub>in</sub> > 300 K）或在接近常温后辅以电加热/破真空收尾：当 *T*<sub>in</sub> 提高至 305 K、310 K 与 320 K 时，理想可逆积分均稳定收敛至有限值，分别为 **0.25094**、**0.20465** 和 **0.16029 kg/kg**（仅提高 15–20 K 进气温度即可较 305 K 基准节氦 18.4%–36.1%）。"
        )
    )

    # -------------------------------------------------------------------------
    # 2.6
    # -------------------------------------------------------------------------
    elems.append(make_heading("3", " 本章小结", bookmark_sec="2.6", sec_num_label="2.6"))
    elems.append(
        make_rich_paragraph(
            "本章建立了面向超导磁体热氦气强制吹扫复温的“残余液氦汽化 + 复合冷质量升温”两阶段控制体热力学理论体系，依托真实低温流体与固体物性库完成了从单材、三类代表性磁体到第二定律高温夹点边界的系统定量计算，取得以下四项核心认识："
        )
    )
    elems.append(
        make_rich_paragraph(
            "（1）**两阶段消耗结构高度非对称**：阶段一残余液氦汽化理论最小耗氦仅为 0.013325 kg GHe/kg LHe（在 22.5 t 级 FRIB 磁体尺度上占比不足 0.3%），全过程耗氦量由阶段二多材料冷质量的显热复温占绝对主导（>99.7%）。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "（2）**冷质量显热高温端高度集中与材料分异显著**：三类代表性超导磁体在 50 K 以下仅蓄冷 1.06%–1.69%，98.31%–98.94% 的负荷位于 50–300 K（200–300 K 单段占约 50%）；8 种常用工程材料单位质量基准耗氦跨度超过 6 倍，重金属钨（0.01809 kg/kg）显著拉低单位质量复温负荷，而轻质铝材（0.11504 kg/kg）及 G10 负荷最高。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "（3）**高温夹点发散与提温进气节气机制**：受第二定律 *T*<sub>O</sub> ≥ *T*<sub>e</sub> 约束，常温 *T*<sub>in</sub> = 300 K 吹扫在 300 K 热端因金属比热峰值引发对数奇异发散；适度提升供气温度至 305–320 K（或末端辅以受控破真空/电加热）不仅可彻底消除热端发散，还能带来 18.4%–36.1% 的显著节氦收益。"
        )
    )
    elems.append(
        make_rich_paragraph(
            "（4）**面向精细工程应用的接口预留**：本章确立的无因子基准标尺与 α=1 可逆极限已直接锚定式 [eq:2-10] 显热利用系数与式 [eq:2-11] 温差爬坡约束 *T*<sub>in</sub>(*T*<sub>e</sub>) 的嵌入接口，后续可直接接入实测出口温度曲线 *T*<sub>O</sub>(*T*<sub>e</sub>)、瞬态漏热修正及具体装置的 Δ*T*<sub>max</sub> 控制律开展全工况精细模拟。"
        )
    )

    return elems


def build_bibliography() -> list[ET.Element]:
    elems: list[ET.Element] = []
    elems.append(make_heading("48", "参考文献", no_num=True, page_break=True, center=True))
    for idx, key in enumerate(_CIT_ORDER, start=1):
        elems.append(make_bib_paragraph(idx, BIB_CATALOG[key]))
    return elems


# =============================================================================
# Post-build OOXML Integrity & Text Audit
# =============================================================================
def audit_docx(docx_path: Path) -> None:
    with zipfile.ZipFile(docx_path, "r") as z:
        names = set(z.namelist())
        doc_root = ET.fromstring(z.read("word/document.xml"))
        rels_root = ET.fromstring(z.read("word/_rels/document.xml.rels"))

        bms = {b.get(wtag("name")) for b in doc_root.findall(f".//{wtag('bookmarkStart')}")}
        instrs = [i.text.strip() for i in doc_root.findall(f".//{wtag('instrText')}") if i.text]

        broken_refs = []
        for ins in instrs:
            parts = ins.split()
            if len(parts) >= 2 and parts[0] == "REF":
                if parts[1] not in bms:
                    broken_refs.append(parts[1])
        assert not broken_refs, f"Broken REF bookmarks: {broken_refs}"

        # Check all <w:t> for leaked markdown or ref tags
        bad_tokens = []
        for p in doc_root.findall(f".//{wtag('p')}"):
            txt = "".join(t.text for t in p.findall(f".//{wtag('t')}") if t.text)
            for pat in ("*", "<sub>", "</sub>", "<sup>", "</sup>", "[ref:", "[eq:", "[tab:", "[fig:", "[sec:", "[imath:"):
                if pat in txt:
                    bad_tokens.append((pat, txt[:100]))
        assert not bad_tokens, f"Leaked markup tokens in body: {bad_tokens}"

        # Check images registered in rels and present in zip
        img_rels = [el.get("Target") for el in rels_root if el.get("Type", "").endswith("/image")]
        for tgt in img_rels:
            assert f"word/{tgt}" in names, f"Missing image file in zip: word/{tgt}"

        sect_prs = doc_root.findall(f".//{wtag('sectPr')}")
        assert len(sect_prs) == 3, f"Expected 3 sections (Cover, Frontmatter, Body), got {len(sect_prs)}"

        print(
            f"AUDIT PASSED: bookmarks={len(bms)}, refs={sum(1 for i in instrs if i.startswith('REF'))}, "
            f"bibs={len(_CIT_ORDER)}, images={len(img_rels)}, sections={len(sect_prs)}, leaked_tokens=0"
        )


def main() -> None:
    assert BASE_TEMPLATE_DOCX.exists(), f"Missing backup base template: {BASE_TEMPLATE_DOCX}"
    for k, p_check in FIG_PATHS.items():
        assert p_check.exists(), f"Missing figure asset {k}: {p_check}"

    _CIT_ORDER.clear()
    _CIT_INDEX.clear()
    _SEC_NUM_LABELS.clear()

    # Build sections (order determines automatic GB/T 7714 sequential citation order!)
    cover_and_front = build_cover_and_frontmatter()
    ch1_elems = build_chapter1()
    ch2_elems = build_chapter2()
    bib_elems = build_bibliography()

    with zipfile.ZipFile(BASE_TEMPLATE_DOCX, "r") as zin:
        doc_root = ET.fromstring(zin.read("word/document.xml"))
        styles_bytes = update_styles_xml(zin.read("word/styles.xml"))
        num_bytes = update_numbering_xml(zin.read("word/numbering.xml"))
        settings_bytes = update_settings_xml(zin.read("word/settings.xml"))
        ct_bytes = zin.read("[Content_Types].xml")
        rels_bytes = zin.read("word/_rels/document.xml.rels")

        body = doc_root.find(wtag("body"))
        assert body is not None
        for ch in list(body):
            body.remove(ch)

        for el in cover_and_front + ch1_elems + ch2_elems + bib_elems:
            body.append(el)

        # Final Section 3 sectPr: dynamic chapter header + Arabic page numbers starting at 1
        body.append(build_sect_pr(header_rid="rId22", footer_rid="rId23", pg_num_fmt="decimal", pg_num_start="1"))

        new_doc_bytes = ET.tostring(doc_root, encoding="utf-8", xml_declaration=True)

        header2_bytes = make_header_xml(dynamic_chapter=False)
        footer2_bytes = make_footer_xml("i")
        header3_bytes = make_header_xml(dynamic_chapter=True)
        footer3_bytes = make_footer_xml("1")

        img_type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
        hdr_type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"
        ftr_type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer"

        rel_entries = [
            ("rId10", img_type, "media/fig1_1_critical_phase_diagram.png"),
            ("rId11", img_type, "media/fig_2_1_ce_enthalpy.png"),
            ("rId12", img_type, "media/fig1_stage1_lhe_vaporization.png"),
            ("rId13", img_type, "media/fig2_stage2_scm_vs_TO.png"),
            ("rId14", img_type, "media/fig4_stage2_vs_Tc_zong_dual.png"),
            ("rId15", img_type, "media/fig3_both_stages_vs_Tin.png"),
            ("rId16", img_type, "media/fig_2_2_sigma_pinch.png"),
            ("rId17", img_type, "media/fig1_1_warmup_schematic.png"),
            ("rId20", hdr_type, "header2.xml"),
            ("rId21", ftr_type, "footer2.xml"),
            ("rId22", hdr_type, "header3.xml"),
            ("rId23", ftr_type, "footer3.xml"),
        ]
        new_rels_bytes = update_doc_rels(rels_bytes, rel_entries)

        extra_ct = [
            ("/word/header2.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"),
            ("/word/footer2.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"),
            ("/word/header3.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"),
            ("/word/footer3.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"),
        ]
        new_ct_bytes = update_content_types(ct_bytes, extra_ct)

        media_files = {
            f"word/media/{p.name}": p.read_bytes()
            for p in FIG_PATHS.values()
        }
        hf_files = {
            "word/header2.xml": header2_bytes,
            "word/footer2.xml": footer2_bytes,
            "word/header3.xml": header3_bytes,
            "word/footer3.xml": footer3_bytes,
        }

        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tf:
            tmp_out = Path(tf.name)

        with zipfile.ZipFile(tmp_out, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            written = set()
            for item in zin.infolist():
                fn = item.filename
                if fn.startswith("word/media/") or fn in hf_files or fn == "word/footer1.xml":
                    continue
                if fn == "word/document.xml":
                    zout.writestr(item, new_doc_bytes)
                elif fn == "word/styles.xml":
                    zout.writestr(item, styles_bytes)
                elif fn == "word/numbering.xml":
                    zout.writestr(item, num_bytes)
                elif fn == "word/settings.xml":
                    zout.writestr(item, settings_bytes)
                elif fn == "[Content_Types].xml":
                    zout.writestr(item, new_ct_bytes)
                elif fn == "word/_rels/document.xml.rels":
                    zout.writestr(item, new_rels_bytes)
                else:
                    zout.writestr(item, zin.read(fn))
                written.add(fn)
            for fn, data in {**media_files, **hf_files}.items():
                if fn not in written:
                    zout.writestr(fn, data)

    shutil.move(str(tmp_out), str(DOCX_PATH))
    os.chmod(DOCX_PATH, 0o644)
    print("Successfully built:", DOCX_PATH)
    audit_docx(DOCX_PATH)


if __name__ == "__main__":
    main()
