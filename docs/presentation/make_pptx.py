#!/usr/bin/env python3
"""Build an editable 16:9 PowerPoint version of the 12-slide thesis deck.

The deck mirrors the IEEE-style Beamer sequence and VU palette. All titles,
text, cards, pills, the 12-qubit grid, the policy table, the 10 references,
and the closing panel are native PowerPoint text/shapes; only the four data
figures and the university logo are embedded images.
"""

from __future__ import annotations

import re
import subprocess
import tempfile
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent.parent
LOGO = HERE.parent / "thesis" / "figs" / "vu_logo.jpg"
FIGS = HERE / "figs"
OUT = HERE / "main.pptx"

# ---------------------------------------------------------------------------
# VU palette
# ---------------------------------------------------------------------------
VUBLUE = RGBColor(16, 21, 116)
VUDARK = RGBColor(27, 33, 64)
VUGOLD = RGBColor(192, 122, 18)
VUGRAY = RGBColor(95, 103, 122)
VULIGHT = RGBColor(238, 241, 250)
VULINE = RGBColor(208, 214, 233)
VUGREEN = RGBColor(30, 110, 88)
VURED = RGBColor(160, 48, 42)
WHITE = RGBColor(255, 255, 255)
VURED_LIGHT = RGBColor(241, 224, 223)
VUBLUE_EDGE = RGBColor(171, 173, 206)
CIRCLE_TOP = RGBColor(240, 243, 250)
CIRCLE_BOTTOM = RGBColor(244, 246, 252)

FONT = "Times New Roman"
MONO = "Consolas"

# 16 x 9 design cm -> 13.333 x 7.5 in.  One design cm = 60 PowerPoint points.
CM = 13.333333 / 16.0
SCALE = 13.333333 / (16.0 / 2.54)  # design pt -> PowerPoint pt (2.1167)
BODY_TOP = 2.39


def D(cm: float) -> Inches:
    """Design cm -> slide inches (identical scale on both axes)."""
    return Inches(cm * CM)


def F(pt: float) -> Pt:
    """Design pt -> PowerPoint pt."""
    return Pt(pt * SCALE)


# ---------------------------------------------------------------------------
# Low-level text helpers
# ---------------------------------------------------------------------------
SCRIPT_RE = re.compile(r"([_^])\{([^{}]*)\}")


def R(text: str, **kw):
    """A run of text. Optional: bold, italic, color, size, font, baseline."""
    return {"t": text, **kw}


def P(*runs, **kw):
    """A paragraph. runs may be strings or R(...) dicts."""
    return {"runs": list(runs), **kw}


def _set_typeface(run, name: str) -> None:
    run.font.name = name
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {})
            rPr.append(el)
        el.set("typeface", name)


def _add_run(p, text: str, *, size: float, font: str, color: RGBColor,
             bold: bool, italic: bool, baseline: int | None = None) -> None:
    run = p.add_run()
    run.text = text
    run.font.size = F(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    _set_typeface(run, font)
    if baseline is not None:
        run._r.get_or_add_rPr().set("baseline", str(baseline))


def _add_text_with_scripts(p, text: str, *, size: float, font: str,
                           color: RGBColor, bold: bool, italic: bool) -> None:
    pos = 0
    for m in SCRIPT_RE.finditer(text):
        if m.start() > pos:
            _add_run(p, text[pos:m.start()], size=size, font=font, color=color,
                     bold=bold, italic=italic)
        kind, body = m.group(1), m.group(2)
        _add_run(p, body, size=size * 0.68, font=font, color=color,
                 bold=bold, italic=italic,
                 baseline=30000 if kind == "^" else -25000)
        pos = m.end()
    if pos < len(text):
        _add_run(p, text[pos:], size=size, font=font, color=color,
                 bold=bold, italic=italic)


def _apply_bullet(p, color: RGBColor, marL_in: float = 0.30,
                  indent_in: float = -0.18) -> None:
    pPr = p._p.get_or_add_pPr()
    pPr.set("marL", str(int(Inches(marL_in))))
    pPr.set("indent", str(int(Inches(indent_in))))
    buClr = pPr.makeelement(qn("a:buClr"), {})
    srgb = buClr.makeelement(qn("a:srgbClr"), {"val": str(color)})
    buClr.append(srgb)
    buFont = pPr.makeelement(qn("a:buFont"), {"typeface": "Arial"})
    buChar = pPr.makeelement(qn("a:buChar"), {"char": "•"})
    pPr.append(buClr)
    pPr.append(buFont)
    pPr.append(buChar)


def _fill_paragraph(p, para: dict, defaults: dict) -> None:
    size = para.get("size", defaults.get("size", 8.6))
    font = para.get("font", defaults.get("font", FONT))
    color = para.get("color", defaults.get("color", VUDARK))
    bold = para.get("bold", defaults.get("bold", False))
    italic = para.get("italic", defaults.get("italic", False))
    align = para.get("align", defaults.get("align", PP_ALIGN.LEFT))
    line_spacing = para.get("line_spacing", defaults.get("line_spacing", 1.0))
    p.alignment = align
    p.line_spacing = line_spacing
    if "space_after" in para or "space_after" in defaults:
        p.space_after = F(para.get("space_after", defaults.get("space_after", 0)))
    if "space_before" in para or "space_before" in defaults:
        p.space_before = F(para.get("space_before", defaults.get("space_before", 0)))
    if para.get("bullet", defaults.get("bullet", False)):
        bcolor = para.get("bullet_color", defaults.get("bullet_color", VUGOLD))
        _apply_bullet(
            p, bcolor,
            para.get("marL_in", defaults.get("marL_in", 0.30)),
            para.get("indent_in", defaults.get("indent_in", -0.18)),
        )
    for item in para.get("runs", []):
        if isinstance(item, str):
            item = {"t": item}
        _add_text_with_scripts(
            p,
            item["t"],
            size=item.get("size", size),
            font=item.get("font", font),
            color=item.get("color", color),
            bold=item.get("bold", bold),
            italic=item.get("italic", italic),
        )


def add_text(slide, x, y, w, h, paras, *, size=8.6, color=VUDARK,
             font=FONT, bold=False, italic=False, align=PP_ALIGN.LEFT,
             anchor=MSO_ANCHOR.TOP, line_spacing=1.0,
             margins=(0.0, 0.0, 0.0, 0.0), wrap=True):
    tb = slide.shapes.add_textbox(D(x), D(y), D(w), D(h))
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = anchor
    ml, mt, mr, mb = margins
    tf.margin_left = Inches(ml)
    tf.margin_top = Inches(mt)
    tf.margin_right = Inches(mr)
    tf.margin_bottom = Inches(mb)
    defaults = dict(size=size, color=color, font=font, bold=bold,
                    italic=italic, align=align, line_spacing=line_spacing)
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        _fill_paragraph(p, para, defaults)
    return tb


def add_box(slide, x, y, w, h, fill=VULIGHT, *, line=None, line_width=1.0,
            rounded=False, radius=0.12):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shape_type, D(x), D(y), D(w), D(h))
    if rounded:
        try:
            shp.adjustments[0] = radius
        except Exception:
            pass
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line
        shp.line.width = Pt(line_width)
    shp.shadow.inherit = False
    return shp


def add_pill(slide, x, y, w, h, text, fill, *, size=7.2, color=WHITE,
             font=FONT):
    shp = add_box(slide, x, y, w, h, fill, rounded=True, radius=0.28)
    tf = shp.text_frame
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.02)
    tf.margin_top = tf.margin_bottom = Inches(0.0)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    _add_run(p, text, size=size, font=font, color=color, bold=True, italic=False)
    return shp


def add_picture(slide, path, x, y, w=None, h=None):
    if w is not None and h is not None:
        return slide.shapes.add_picture(str(path), D(x), D(y), D(w), D(h))
    if w is not None:
        return slide.shapes.add_picture(str(path), D(x), D(y), width=D(w))
    return slide.shapes.add_picture(str(path), D(x), D(y), height=D(h))


# ---------------------------------------------------------------------------
# Slide chrome
# ---------------------------------------------------------------------------
def add_title_only(prs, title: str):
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    ph = slide.shapes.title
    ph.left, ph.top = D(0.65), D(0.03)
    ph.width, ph.height = D(14.7), D(0.64)
    tf = ph.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = tf.margin_right = 0
    tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    _add_run(p, title, size=13.2, font=FONT, color=VUBLUE, bold=True,
             italic=False)
    return slide


def add_chrome(slide, title: str, subtitle: str, number: int,
               subtitle_size: float = 8.7) -> None:
    if slide.shapes.title is None:
        add_text(slide, 0.65, 0.03, 14.7, 0.64,
                 [P(R(title), size=13.2, color=VUBLUE, bold=True, line_spacing=1.0)])
    add_text(slide, 0.65, 0.72, 14.7, 0.42,
             [P(R(subtitle), size=subtitle_size, color=VUGRAY,
                line_spacing=1.0)])
    add_box(slide, 0.65, 1.42, 1.25, 0.063, VUGOLD)
    add_box(slide, 0.65, 1.88, 13.60, 0.022, VULINE)
    # footline
    add_text(slide, 0.65, 8.67, 7.0, 0.30, [P(
        R("Jasmine Sultana", color=VUGRAY),
        R("  |  ", color=VULINE),
        R("Joint Logical Decisions in BB Blocks", color=VUGRAY),
    )], size=7.1, color=VUGRAY)
    add_text(slide, 7.84, 8.67, 4.32, 0.30, [P(
        R("Vidyasagar University", color=VUGRAY), align=PP_ALIGN.CENTER
    )], size=7.1, color=VUGRAY)
    add_text(slide, 11.5, 8.67, 3.85, 0.30, [P(
        R(f"{number} / 12", color=VUGRAY), align=PP_ALIGN.RIGHT
    )], size=7.1, color=VUGRAY)


def card(slide, x, y, w, h, *, fill=VULIGHT):
    return add_box(slide, x, y, w, h, fill)


def plain_table(table) -> None:
    """Remove the default PowerPoint table style (no borders, no banding)."""
    tblPr = table._tbl.tblPr
    tblPr.set("firstRow", "0")
    tblPr.set("bandRow", "0")
    style = tblPr.find(qn("a:tableStyleId"))
    if style is None:
        style = tblPr.makeelement(qn("a:tableStyleId"), {})
        tblPr.append(style)
    style.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"


# ---------------------------------------------------------------------------
# Figure rendering
# ---------------------------------------------------------------------------
def render_figures(tmp: Path) -> dict[str, Path]:
    out = {}
    for stem in ("talk_rq1", "talk_rulec", "talk_calibration", "talk_spacetime"):
        src = FIGS / f"{stem}.pdf"
        dst = tmp / stem
        subprocess.run(
            ["pdftoppm", "-r", "300", "-png", "-singlefile", str(src), str(dst)],
            check=True,
        )
        out[stem] = dst.with_suffix(".png")
    return out


# ---------------------------------------------------------------------------
# Slide 1 -- Title
# ---------------------------------------------------------------------------
def slide_title(prs, fig):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    # Decorative circles (behind everything else)
    top = slide.shapes.add_shape(MSO_SHAPE.OVAL, D(13.25), D(-2.66), D(4.69), D(4.69))
    top.fill.solid(); top.fill.fore_color.rgb = CIRCLE_TOP
    top.line.fill.background(); top.shadow.inherit = False
    bot = slide.shapes.add_shape(MSO_SHAPE.OVAL, D(15.13), D(7.46), D(4.05), D(4.05))
    bot.fill.solid(); bot.fill.fore_color.rgb = CIRCLE_BOTTOM
    bot.line.fill.background(); bot.shadow.inherit = False

    # Left VU bars
    add_box(slide, 0.0, 0.0, 0.17, 9.0, VUBLUE)
    add_box(slide, 0.17, 0.0, 0.045, 9.0, VUGOLD)

    # Header row
    add_picture(slide, LOGO, 0.65, 0.25, h=1.10)
    add_text(slide, 1.88, 0.27, 7.2, 0.45, [P(
        R("VIDYASAGAR UNIVERSITY", color=VUBLUE, bold=True)
    )], size=10.2)
    add_text(slide, 1.88, 0.73, 7.2, 0.35, [P(
        R("Department of Computer Science", color=VUGRAY)
    )], size=8.4)
    add_text(slide, 9.9, 0.27, 5.45, 0.40, [P(
        R("M.TECH DISSERTATION DEFENSE", color=VUGOLD, bold=True),
        align=PP_ALIGN.RIGHT,
    )], size=8.2)
    add_text(slide, 9.9, 0.72, 5.45, 0.35, [P(
        R("December 2026", color=VUGRAY), align=PP_ALIGN.RIGHT,
    )], size=8.4)

    # Centre block
    add_text(slide, 0.65, 2.29, 14.7, 0.32, [P(
        R("QUANTUM ERROR CORRECTION  ·  JOINT LOGICAL DECISIONS  ·  LEAN 4",
          color=VUGOLD, bold=True),
        align=PP_ALIGN.CENTER,
    )], size=8.0)
    add_text(slide, 0.65, 3.08, 14.7, 1.95, [
        P(R("Joint Logical Decisions in"), align=PP_ALIGN.CENTER,
          size=24.5, color=VUBLUE, bold=True, line_spacing=0.82),
        P(R("Bivariate Bicycle Blocks"), align=PP_ALIGN.CENTER,
          size=24.5, color=VUBLUE, bold=True, line_spacing=0.82),
    ], size=24.5, color=VUBLUE, bold=True)
    add_text(slide, 0.65, 5.04, 14.7, 0.95, [
        P(R("Failure Bursts, Decision Rules, Calibration,"),
          align=PP_ALIGN.CENTER, color=VUGRAY, line_spacing=0.95),
        P(R("and a Formally Verified F_{2} Layer"),
          align=PP_ALIGN.CENTER, color=VUGRAY, line_spacing=0.95),
    ], size=11.4, color=VUGRAY)
    add_box(slide, 6.90, 6.42, 2.20, 0.065, VUGOLD)

    # Presenter / supervisor
    add_text(slide, 0.65, 7.26, 6.0, 0.25, [P(
        R("PRESENTED BY", color=VUGRAY)
    )], size=7.2)
    add_text(slide, 0.65, 7.52, 6.0, 0.42, [P(
        R("Jasmine Sultana", color=VUDARK, bold=True)
    )], size=10.2)
    add_text(slide, 0.65, 8.02, 7.0, 0.28, [P(
        R("Roll No. VU/PG/100/25/40/05-IIIS-0010", color=VUGRAY)
    )], size=7.9)
    add_text(slide, 0.65, 8.32, 7.0, 0.28, [P(
        R("Registration No. 0000966 of 2023–2024", color=VUGRAY)
    )], size=7.9)

    add_text(slide, 8.75, 7.26, 6.60, 0.25, [P(
        R("SUPERVISOR", color=VUGRAY), align=PP_ALIGN.RIGHT
    )], size=7.2)
    add_text(slide, 8.75, 7.52, 6.60, 0.42, [P(
        R("Dr. Soamdeep Singha", color=VUDARK, bold=True),
        align=PP_ALIGN.RIGHT,
    )], size=10.2)
    add_text(slide, 8.25, 8.27, 7.10, 0.30, [P(
        R("Assistant Professor, Department of Computer Science", color=VUGRAY),
        align=PP_ALIGN.RIGHT,
    )], size=7.9)
    return slide


# ---------------------------------------------------------------------------
# Slide 2 -- Introduction to the Problem
# ---------------------------------------------------------------------------
def slide_intro(prs):
    slide = add_title_only(prs, "I. Introduction to the Problem")
    add_chrome(
        slide,
        "I. Introduction to the Problem",
        "A block encodes 12 logical qubits, but conventional evaluation reduces each shot to one pass/fail bit.",
        2,
    )
    # Left: label + 12-qubit grid
    add_text(slide, 0.65, 2.79, 5.35, 0.30, [P(
        R("ONE BB BLOCK  ·  12 LOGICAL QUBITS", color=VUGRAY, bold=True),
        align=PP_ALIGN.CENTER,
    )], size=7.8)
    reds = {3, 8, 9, 11}
    x0, y0 = 1.84, 3.25
    for row in range(3):
        for col in range(4):
            n = row * 4 + col + 1
            cx = x0 + col * 0.74
            cy = y0 + row * 0.68
            is_red = n in reds
            fill = VURED_LIGHT if is_red else VULIGHT
            edge = VURED if is_red else VUBLUE_EDGE
            txtc = VURED if is_red else VUBLUE
            shp = add_box(slide, cx, cy, 0.60, 0.60, fill, rounded=True,
                          radius=0.12, line=edge, line_width=1.0)
            tf = shp.text_frame
            tf.word_wrap = False
            tf.auto_size = MSO_AUTO_SIZE.NONE
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = tf.margin_right = 0
            tf.margin_top = tf.margin_bottom = 0
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            _add_run(p, str(n), size=7.2, font=FONT, color=txtc, bold=True,
                     italic=False)
    add_text(slide, 0.65, 5.50, 5.35, 0.28, [P(
        R("Illustrative failed shot: M = 4 wrong logicals", color=VUGRAY),
        align=PP_ALIGN.CENTER,
    )], size=8.0)
    add_text(slide, 0.65, 5.88, 5.35, 0.30, [P(
        R("block failure = [M ≥ 1]    (1 bit)", color=VUDARK),
        align=PP_ALIGN.CENTER,
    )], size=8.6)
    add_text(slide, 0.65, 6.38, 5.35, 0.30, [P(
        R("Joint structure hidden by the bit:", color=VUBLUE),
        align=PP_ALIGN.CENTER,
    )], size=8.8)
    add_text(slide, 0.55, 6.92, 5.55, 0.55, [P(
        R("M,  {F_{j}},  lift_{ij} = Pr(F_{i} = F_{j} = 1) / (p_{i} p_{j})",
          color=VUDARK),
        align=PP_ALIGN.CENTER,
    )], size=8.6)

    # Right: three cards
    rx, rw = 6.45, 8.90
    cards = [
        ("Operational setting",
         [P(
             R("BB72 [[72,12,6]] and BB144 [[144,12,12]] encode k = 12 logical "
               "qubits with weight-6 checks; leading qLDPC memory candidates [1]."),
             line_spacing=0.92,
         )]),
        ("Evaluation blind spot",
         [P(
             R("A shot is recorded only as block pass/fail. One bit cannot reveal "
               "whether failures occur singly, jointly, or in bursts."),
             line_spacing=0.92,
         )]),
        ("Why joint structure matters",
         [P(
             R("Correlated failures alter reliability estimates, posterior trust, "
               "decoder design, and where expensive decoding effort is spent."),
             line_spacing=0.92,
         )]),
    ]
    ys = [2.39, 3.69, 5.00]
    hs = [1.26, 1.26, 1.26]
    for (title, body), yy, hh in zip(cards, ys, hs):
        card(slide, rx, yy, rw, hh)
        add_text(slide, rx + 0.22, yy + 0.11, rw - 0.44, 0.35, [P(
            R(title, color=VUBLUE, bold=True)
        )], size=9.6)
        add_text(slide, rx + 0.22, yy + 0.51, rw - 0.44, hh - 0.58, body,
                 size=8.55)

    # Research problem strip
    add_box(slide, 0.65, 7.62, 14.70, 0.84, VULIGHT)
    add_text(slide, 0.82, 7.62, 14.36, 0.84, [P(
        R("Research problem. ", color=VUGOLD, bold=True),
        R("How do the 12 logical failures of a BB block co-occur, why do they occur, "
          "and how should a decoder turn syndrome evidence into a joint logical decision?"),
    )], size=8.2, anchor=MSO_ANCHOR.MIDDLE)
    return slide


# ---------------------------------------------------------------------------
# Slide 3 -- Literature Review and Research Gap
# ---------------------------------------------------------------------------
def slide_literature(prs):
    slide = add_title_only(prs, "II. Literature Review and Research Gap")
    add_chrome(
        slide,
        "II. Literature Review and Research Gap",
        "Prior work establishes BB codes and practical decoders; joint logical-level evaluation and decision analysis remain open.",
        3,
        subtitle_size=8.4,
    )
    xs = [0.65, 5.65, 10.65]
    hdr_titles = [
        "Quantum LDPC & BB codes",
        "Practical qLDPC decoders",
        "Calibration & verification",
    ]
    bodies = [
        [R("Bravyi "), R("et al.", italic=True),
         R(" [1]: BB72/BB144 with high thresholds and low overhead. "
           "Panteleev–Kalachev [2]: asymptotically good qLDPC constructions.")],
        [R("BP with ordered-statistics decoding [3]; soft-information decoding [4]; "
           "the "), R("ldpc", font=MONO),
         R(" toolkit [5]; localized statistics decoding [6]; Stim simulation [7].")],
        [R("Probabilistic calibration analysis [8]; Lean 4 [9] and Mathlib [10] "
           "for machine-checked algebra.")],
    ]
    footers = [
        "Established: sparse qLDPC codes and BB code parameters.",
        "Established: BP/OSD/LSD scale to qLDPC and exploit soft information.",
        "Established: posteriors require calibration; proof assistants certify finite algebraic layers.",
    ]
    for x, title, runs, foot in zip(xs, hdr_titles, bodies, footers):
        card(slide, x, 2.39, 4.67, 3.00)
        add_text(slide, x + 0.22, 2.53, 4.23, 0.36, [P(
            R(title, color=VUBLUE, bold=True)
        )], size=9.6)
        add_text(slide, x + 0.22, 2.92, 4.23, 1.66, [P(
            *runs, line_spacing=0.92
        )], size=8.5)
        add_text(slide, x + 0.22, 4.72, 4.23, 0.58, [P(
            R(foot, color=VUGRAY), line_spacing=0.92
        )], size=6.5)

    # Gap box
    add_box(slide, 0.65, 5.55, 14.70, 2.04, VULIGHT)
    gap_paras = [
        P(R("Research gap addressed in this dissertation", color=VUGOLD, bold=True),
          size=8.2, space_after=2.0),
        P(R("G1 (RQ1): ", bold=True),
          R("block pass/fail hides joint failure structure."), size=8.2,
          line_spacing=0.95),
        P(R("G2 (RQ2): ", bold=True),
          R("no loss-specific comparison of physical, marginal, and joint-MAP rules."),
          size=8.2, line_spacing=0.95),
        P(R("G3 (RQ3): ", bold=True),
          R("calibration of per-logical posteriors for selective routing is untested."),
          size=8.2, line_spacing=0.95),
        P(R("G4 (RQ4, Lean): ", bold=True),
          R("repeated-round persistence and a machine-checked checker layer are missing."),
          size=8.2, line_spacing=0.95),
    ]
    add_text(slide, 0.92, 5.69, 14.16, 1.80, gap_paras, size=8.2)
    return slide


# ---------------------------------------------------------------------------
# Slide 4 -- Motivation and Research Questions
# ---------------------------------------------------------------------------
def slide_motivation(prs):
    slide = add_title_only(prs, "III. Motivation and Research Questions")
    add_chrome(
        slide,
        "III. Motivation and Research Questions",
        "If logical failures are correlated, independent models are unsafe and the final decision rule must match the loss.",
        4,
    )
    # Left card
    card(slide, 0.65, 2.39, 5.12, 3.98)
    add_text(slide, 0.88, 2.54, 4.66, 0.36, [P(
        R("Why these questions matter", color=VUBLUE, bold=True)
    )], size=9.6)
    bullets = [
        [R("Reliability: ", bold=True),
         R("models assuming independent logical failures may understate block-level risk.")],
        [R("Decision quality: ", bold=True),
         R("block loss and expected wrong logicals demand different rules.")],
        [R("Efficiency: ", bold=True),
         R("calibrated posteriors could route expensive OSD-0 to hard shots.")],
    ]
    add_text(slide, 0.88, 2.94, 4.64, 3.25, [
        P(*runs, bullet=True, line_spacing=0.93, space_after=3.0, size=8.5)
        for runs in bullets
    ], size=8.5)

    # Scope box
    add_box(slide, 0.65, 6.48, 5.12, 1.32, VULIGHT)
    add_text(slide, 0.88, 6.58, 4.66, 1.12, [P(
        R("Scope. ", color=VUGOLD, bold=True),
        R("BB72/BB144; per-sector bit-flip noise p ∈ {0.03, 0.05, 0.07, 0.09}; "
          "fixed-seed reproducible pipeline."),
        line_spacing=0.93,
    )], size=8.0)

    # RQ rows
    rqs = [
        ("RQ1", "Failure bursts",
         "Do the 12 logical failures co-occur beyond independence, and what is the mechanism?"),
        ("RQ2", "Decision rules",
         "Which final rule — physical candidate A, marginal B, or joint class MAP C — is optimal, under which loss?"),
        ("RQ3", "Calibration and routing",
         "Are per-logical posteriors calibrated enough to predict failure and route decoding effort selectively?"),
        ("RQ4", "Repeated rounds",
         "Does the joint failure structure survive repeated syndrome rounds with measurement errors?"),
    ]
    ys = [2.39, 3.89, 5.41, 6.96]
    for (badge, head, text), yy in zip(rqs, ys):
        pill = add_box(slide, 6.35, yy, 0.95, 0.52, VUBLUE, rounded=True,
                       radius=0.18)
        tf = pill.text_frame
        tf.word_wrap = False
        tf.auto_size = MSO_AUTO_SIZE.NONE
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = 0
        tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        _add_run(p, badge, size=8.6, font=FONT, color=WHITE, bold=True,
                 italic=False)
        add_text(slide, 7.55, yy - 0.03, 7.77, 0.38, [P(
            R(head, color=VUBLUE, bold=True)
        )], size=9.7)
        add_text(slide, 7.55, yy + 0.34, 7.77, 0.95, [P(
            R(text), line_spacing=0.94
        )], size=8.6)
    return slide


# ---------------------------------------------------------------------------
# Slide 5 -- Proposed Framework
# ---------------------------------------------------------------------------
def slide_framework(prs):
    slide = add_title_only(prs, "IV. Proposed Framework for Solving the Questions")
    add_chrome(
        slide,
        "IV. Proposed Framework for Solving the Questions",
        "A reproducible BB pipeline separates conventional theorems, exact computation, and empirical findings.",
        5,
    )
    lx, lw = 0.65, 7.14
    rx, rw = 8.22, 7.14

    # Left card 1
    card(slide, lx, 2.39, lw, 2.44)
    add_text(slide, lx + 0.25, 2.53, lw - 0.50, 0.36, [P(
        R("Codes and noise model", color=VUBLUE, bold=True)
    )], size=9.6)
    add_pill(slide, lx + 0.27, 2.91, 2.25, 0.34, "BB72 [[72,12,6]]", VUBLUE)
    add_pill(slide, lx + 2.66, 2.91, 2.55, 0.34, "BB144 [[144,12,12]]", VUGOLD)
    add_text(slide, lx + 0.25, 3.37, lw - 0.50, 1.36, [
        P(R("Twelve logical qubits per block. Phenomenological per-sector "
            "bit-flip noise, p ∈ {0.03, 0.05, 0.07, 0.09}; X and Z sectors "
            "decoded independently."), line_spacing=0.92),
        P(R("(BB codes: Bravyi et al. [1].)", color=VUGRAY), size=7.0,
          space_before=1.0),
    ], size=8.4)

    # Left card 2
    card(slide, lx, 4.89, lw, 2.92)
    add_text(slide, lx + 0.25, 5.03, lw - 0.50, 0.36, [P(
        R("Decoder pipeline", color=VUBLUE, bold=True)
    )], size=9.6)
    dec = [
        [R("Syndrome BP: ", bold=True),
         R("normalised Min-Sum, α = 0.875, 30 iterations.")],
        [R("GE fill: ", bold=True),
         R("always returns a syndrome-consistent ê.")],
        [R("Readout: ", bold=True),
         R("logical class ĉ ∈ F_{2}^{12} via dual supports.")],
        [R("OSD-0 fallback: ", bold=True),
         R("stronger re-solve; always or on non-convergence.")],
    ]
    add_text(slide, lx + 0.25, 5.39, lw - 0.48, 2.28, [
        P(*runs, bullet=True, line_spacing=0.93, space_after=2.5, size=8.3)
        for runs in dec
    ], size=8.3)

    # Right card 1
    card(slide, rx, 2.39, rw, 2.56)
    add_text(slide, rx + 0.25, 2.53, rw - 0.50, 0.36, [P(
        R("Three claim types", color=VUBLUE, bold=True)
    )], size=9.6)
    claims = [
        [R("Theorem: ", bold=True),
         R("full proof in the text for each result.")],
        [R("Exact computation: ", bold=True),
         R("reproducible finite certificates; Lean kernel checks.")],
        [R("Empirical finding: ", bold=True),
         R("fixed seeds, exact rerun verification, scoped to model and operating point.")],
    ]
    add_text(slide, rx + 0.25, 2.93, rw - 0.48, 1.92, [
        P(*runs, bullet=True, line_spacing=0.93, space_after=2.5, size=8.3)
        for runs in claims
    ], size=8.3)

    # Right card 2
    card(slide, rx, 5.05, rw, 1.94)
    add_text(slide, rx + 0.25, 5.19, rw - 0.50, 0.36, [P(
        R("Scale and reproducibility", color=VUBLUE, bold=True)
    )], size=9.6)
    add_text(slide, rx + 0.25, 5.55, rw - 0.48, 1.34, [P(
        R("Main: 3,000 trials/sector/point; decomposition 2,500; converged-only "
          "75,000 shots; Rule C (10×): 6,000 shots/point, 21-candidate OSD. "
          "Seeds 20261224 (main), 777 (holdout); Lean/Mathlib v4.35.0, "),
        R("JasmineQEC", font=MONO),
        R("."),
        line_spacing=0.93,
    )], size=8.0)
    return slide


# ---------------------------------------------------------------------------
# Slide 6 -- Theoretical Results
# ---------------------------------------------------------------------------
def slide_theory(prs):
    slide = add_title_only(prs, "V. Theoretical Results and Analysis: Decision-Rule Optimality")
    add_chrome(
        slide,
        "V. Theoretical Results and Analysis: Decision-Rule Optimality",
        "Optimality is loss-specific: Rule B for expected wrong, Rule C for block loss; Rule A can differ through degeneracy.",
        6,
    )
    xs = [0.65, 5.65, 10.65]
    card_w = 4.67
    top_y, top_h = 2.39, 2.70
    titles = [
        "Rule A · physical candidate",
        "Rule B · marginal",
        "Rule C · joint class MAP",
    ]
    pills = [
        ("Standard BP read-out", VUGRAY, 2.67),
        ("Bayes-optimal · Hamming", VUGREEN, 3.12),
        ("Bayes-optimal · block", VUGREEN, 2.60),
    ]
    bodies = [
        [
            P(R("ê_{A}: GE-filled BP hard decision;"), line_spacing=0.92),
            P(R("ĉ_{A} = logical(ê_{A})."), line_spacing=0.92),
            P(R("Optimises the physical representative loss [ê ≠ e]; ignores "
                "degeneracy of errors in the same logical class."),
              line_spacing=0.92, space_before=1.5),
        ],
        [
            P(R("ĉ_{B,j} = 1 ⇔ Pr(c_{j} = 1 | s) > 1/2."), line_spacing=0.92),
            P(R("Minimises expected wrong logicals, Ew = E Σ_{j} [ĉ_{j} ≠ c_{j}]; "
                "terms decouple coordinatewise."), line_spacing=0.92,
              space_before=1.5),
        ],
        [
            P(R("ĉ_{C} = arg max_{c} Pr(c | s)."), line_spacing=0.92),
            P(R("Minimises block loss [ĉ ≠ c]; implemented by summing candidate "
                "posteriors grouped by logical class (OSD-list)."),
              line_spacing=0.92, space_before=1.5),
        ],
    ]
    for x, ttl, (pill_txt, pill_fill, pill_w), body in zip(xs, titles, pills, bodies):
        card(slide, x, top_y, card_w, top_h)
        add_text(slide, x + 0.22, top_y + 0.13, card_w - 0.44, 0.36, [P(
            R(ttl, color=VUBLUE, bold=True)
        )], size=9.6)
        add_pill(slide, x + 0.22, top_y + 0.50, pill_w, 0.34, pill_txt,
                 pill_fill, size=7.2)
        add_text(slide, x + 0.22, top_y + 1.02, card_w - 0.42, top_h - 1.10,
                 body, size=8.0)

    # Bottom two boxes
    bx = [0.65, 8.23]
    bw = [7.10, 7.08]
    by, bh = 5.18, 2.30
    for x, w in zip(bx, bw):
        card(slide, x, by, w, bh)
    add_text(slide, 0.90, by + 0.14, 6.60, 0.34, [P(
        R("Degeneracy gap: Rule A ≠ Rule C", color=VUGOLD, bold=True)
    )], size=8.2)
    add_text(slide, 0.90, by + 0.52, 6.60, 1.62, [P(
        R("At k = 1, p = 0.3: class 0 has one weight-1 error, class 1 has three "
          "weight-2 errors. Joint class MAP picks 1 (3p/(1 − p) > 1); physical "
          "MAP picks the single weight-1 error, class 0."),
        line_spacing=0.95,
    )], size=8.0)
    add_text(slide, 8.48, by + 0.14, 6.58, 0.34, [P(
        R("Exact theory and verified scope", color=VUGOLD, bold=True)
    )], size=8.2)
    add_text(slide, 8.48, by + 0.52, 6.58, 1.62, [P(
        R("Exact-posterior theorems; empirical rules use BP/OSD approximations. "
          "Lean 4 library "), R("JasmineQEC", font=MONO),
        R(" checks GF(2), Hamming(7,4,3), sound/complete checker, CSS/Steane "
          "and BB orthogonality; no "), R("sorryAx", font=MONO),
        R(". Noise, posteriors, statistics, ranks and distances excluded."),
        line_spacing=0.94,
    )], size=8.0)
    return slide


# ---------------------------------------------------------------------------
# Slides 7 & 8 -- Experimental results I and II
# ---------------------------------------------------------------------------
def stat_box(slide, x, y, w, h, number, label, *, num_size=13.0,
             label_size=7.4):
    card(slide, x, y, w, h)
    add_text(slide, x + 0.12, y + 0.10, w - 0.24, h - 0.20, [
        P(R(number, color=VUBLUE, bold=True), align=PP_ALIGN.CENTER,
          line_spacing=0.92, size=num_size),
        P(R(label, color=VUGRAY), align=PP_ALIGN.CENTER,
          line_spacing=0.92, size=label_size),
    ], anchor=MSO_ANCHOR.MIDDLE)


def slide_bursts(prs, figs):
    slide = add_title_only(prs, "V-A. Experimental Results and Analysis: Failure Bursts")
    add_chrome(
        slide,
        "V-A. Experimental Results and Analysis: Failure Bursts",
        "BB144, p = 0.03: 6× excess joint failures; 96.9% of doubles are unconverged-origin.",
        7,
    )
    xs = [0.65, 5.65, 10.65]
    stats = [
        ("78.6", "mean pairwise lift"),
        ("1.28% vs 0.21%", "Pr(M ≥ 2): observed vs independence null"),
        ("96.9%", "doubles from 1.9% unconverged shots"),
    ]
    for x, (num, lab) in zip(xs, stats):
        stat_box(slide, x, 2.39, 4.67, 1.42, num, lab)
    add_picture(slide, figs["talk_rq1"], 2.50, 3.98, w=11.00, h=2.96)
    add_text(slide, 0.65, 7.03, 14.70, 0.95, [P(
        R("Also robust to GL(12, F) mixing (lift 71.4), held-out seed, and "
          "75,000-shot count (96.7%). OSD rescue 50.7% / 33.8% "
          "(p = 0.03 / 0.05), yet 92–100% of doubles remain unconverged-origin; "
          "overlap predictor failed transfer (R^{2} = −16.6, −70.6).",
          color=VUGRAY),
        align=PP_ALIGN.CENTER, line_spacing=0.95,
    )], size=7.3)
    return slide


def slide_rulec(prs, figs):
    slide = add_title_only(prs, "V-B. Experimental Results and Analysis: Rule C Evaluation")
    add_chrome(
        slide,
        "V-B. Experimental Results and Analysis: Rule C Evaluation",
        "At 10× scale (6,000 shots/point) block failure falls at every point; the 1-candidate point reproduces Rule A exactly.",
        8,
    )
    add_picture(slide, figs["talk_rulec"], 2.10, 2.39, w=11.80, h=3.805)
    xs = [0.65, 5.65, 10.65]
    stats = [
        ("p ≤ 1.5 × 10^{−5}", "McNemar test at every point"),
        ("21 candidates", "budget curve at p = 0.05"),
        ("Small absolute gain", "largest lever remains hard-shot posteriors"),
    ]
    for x, (num, lab) in zip(xs, stats):
        stat_box(slide, x, 6.28, 4.67, 1.14, num, lab, num_size=11.8,
                 label_size=7.2)
    add_text(slide, 0.65, 7.48, 14.70, 0.78, [P(
        R("BB144 block A → C_{joint}: p = 0.03 0.0165 → 0.0137; "
          "p = 0.05 0.0990 → 0.0877; p = 0.07 0.3462 → 0.3332. "
          "Pooled McNemar b = 169, c = 6, p ≈ 1.6 × 10^{−42}; "
          "Rule B’s BP-marginal approximation, not Theorem B, is binding.",
          color=VUGRAY),
        align=PP_ALIGN.CENTER, line_spacing=0.95,
    )], size=7.4)
    return slide


# ---------------------------------------------------------------------------
# Slide 9 -- Calibration and Escalation
# ---------------------------------------------------------------------------
def slide_calibration(prs, figs):
    slide = add_title_only(prs, "V-C. Experimental Results and Analysis: Calibration and Escalation")
    add_chrome(
        slide,
        "V-C. Experimental Results and Analysis: Calibration and Escalation",
        "BB144: ECE ≤ 0.004 and AUC ≥ 0.97; OSD escalation only on 1.8–10.1% of shots.",
        9,
    )
    # Left: calibration figure + notes
    add_text(slide, 0.65, 2.35, 6.90, 0.30, [P(
        R("Rule B per-logical posteriors, BB144", color=VUGRAY)
    )], size=8.0)
    add_picture(slide, figs["talk_calibration"], 1.425, 2.72, w=5.35, h=3.38)
    add_text(slide, 0.65, 6.22, 6.90, 2.10, [P(
        R("ECE / AUC: p = 0.03 0.002/0.993; p = 0.05 0.004/0.966; "
          "p = 0.07 0.009/0.900. In the routing regime a predicted 90% is "
          "wrong ≈10% of the time. BB72 (p = 0.03): 0.011/0.795, reported "
          "as-is."),
        line_spacing=0.94,
    )], size=8.0)

    # Right: native table
    rx, rw = 8.14, 7.21
    add_text(slide, rx, 2.35, rw, 0.30, [P(
        R("BB144 policies: block failure / expected wrong (Ew)", color=VUGRAY)
    )], size=8.0)
    rows = [
        ["p", "P0: GE", "P1 = P2: OSD", "esc. rate"],
        ["0.03", "0.0156 / 0.084", "0.0106 / 0.059", "1.8%"],
        ["0.05", "0.0975 / 0.494", "0.0575 / 0.333", "10.1%"],
        ["0.07", "0.3319 / 1.796", "0.2506 / 1.387", "33.1%"],
    ]
    col_w = [0.72, 2.22, 2.52, 1.75]
    ty, hh, rh = 2.72, 0.40, 0.40
    table_shape = slide.shapes.add_table(
        4, 4, D(rx), D(ty), D(rw), D(hh + 3 * rh)
    )
    tbl = table_shape.table
    plain_table(tbl)
    for i, cw in enumerate(col_w):
        tbl.columns[i].width = D(cw)
    for r in range(4):
        tbl.rows[r].height = D(hh if r == 0 else rh)
        for c in range(4):
            cell = tbl.cell(r, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = WHITE
            cell.margin_left = Inches(0.03)
            cell.margin_right = Inches(0.03)
            cell.margin_top = Inches(0.01)
            cell.margin_bottom = Inches(0.01)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf = cell.text_frame
            tf.word_wrap = False
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if c == 0 else PP_ALIGN.CENTER
            txt = rows[r][c]
            _add_run(p, txt, size=7.5, font=FONT, color=VUDARK,
                     bold=(r == 0), italic=(r == 0 and c == 0))
    # Booktabs-style rules
    add_box(slide, rx, ty - 0.005, rw, 0.025, VUDARK)
    add_box(slide, rx, ty + hh, rw, 0.020, VUDARK)
    add_box(slide, rx, ty + hh + 3 * rh, rw, 0.025, VUDARK)

    # Policy card
    card(slide, rx, 4.49, rw, 2.54)
    add_text(slide, rx + 0.22, 4.63, rw - 0.44, 0.36, [P(
        R("Policy P2: trigger on BP non-convergence", color=VUBLUE, bold=True)
    )], size=9.6)
    pol = [
        [R("Triggered only on BP-unconverged shots; matches always-OSD (P1) "
            "on block failure and Ew at every point.")],
        [R("P3 subset matches Ew at p = 0.05 (0.307 vs 0.333) but averages "
            "~95/144 variables — not yet local.")],
    ]
    add_text(slide, rx + 0.22, 5.02, rw - 0.44, 1.90, [
        P(*runs, bullet=True, line_spacing=0.93, space_after=2.5, size=8.4)
        for runs in pol
    ], size=8.4)

    # Remedy box
    card(slide, rx, 7.07, rw, 1.33)
    add_text(slide, rx + 0.24, 7.17, rw - 0.48, 1.15, [P(
        R("Remedy bound. ", color=VUGOLD, bold=True),
        R("OSD rescues 50.7% / 33.8% of GE failures at p = 0.03 / 0.05, yet "
          "92–100% of doubles remain unconverged-origin: escalation reduces "
          "damage, it does not abolish bursts."),
        line_spacing=0.93,
    )], size=7.4)
    return slide


# ---------------------------------------------------------------------------
# Slide 10 -- Repeated Rounds
# ---------------------------------------------------------------------------
def slide_rounds(prs, figs):
    slide = add_title_only(prs, "V-D. Experimental Results and Analysis: Repeated Rounds")
    add_chrome(
        slide,
        "V-D. Experimental Results and Analysis: Repeated Rounds",
        "Space–time phenomenological proxy (R = 4–6): block failure rises and BP convergence falls; burst structure remains.",
        10,
    )
    stats = [
        (2.39, 1.39, "0.0775 → 0.2683",
         "BB144 (R = 4) accumulated block failure, 0.01 → 0.02"),
        (3.94, 1.42, "0.917 → 0.720",
         "BB144 BP convergence, same two points"),
        (5.51, 1.35, "mean lift 13.8",
         "BB144 at p_{d} = p_{m} = 0.01; BB72 (R = 6) lift 24.0"),
    ]
    for yy, hh, num, lab in stats:
        stat_box(slide, 0.65, yy, 4.55, hh, num, lab, num_size=12.8,
                 label_size=7.4)
    add_picture(slide, figs["talk_spacetime"], 5.65, 2.42, w=9.60, h=4.212)
    add_text(slide, 5.65, 6.78, 9.60, 1.25, [P(
        R("BB72 (R = 6): block failure 0.0437 → 0.1956, BP convergence "
          "0.954 → 0.821. Explicitly a proxy, not a circuit-level result: "
          "Stim DEMs with hook errors/correlated faults are future work.",
          color=VUGRAY),
        align=PP_ALIGN.CENTER, line_spacing=0.95,
    )], size=7.8)
    return slide


# ---------------------------------------------------------------------------
# Slide 11 -- Conclusion and Future Work
# ---------------------------------------------------------------------------
def slide_conclusion(prs):
    slide = add_title_only(prs, "VI. Conclusion and Future Work")
    add_chrome(
        slide,
        "VI. Conclusion and Future Work",
        "Evaluate BB decoders on joint logical statistics, match the rule to the loss, and escalate on BP non-convergence.",
        11,
    )
    add_text(slide, 0.65, 2.35, 8.35, 0.30, [P(
        R("What the thesis establishes", color=VUGRAY)
    )], size=8.0)
    bullets = [
        [R("RQ1 — Bursts are real and decoder-made. ", color=VUBLUE, bold=True),
         R("96.9% of BB144 doubles (p = 0.03) come from the 1.9% unconverged "
           "shots; independent models are unsafe.")],
        [R("RQ2 — Rules are loss-specific. ", color=VUBLUE, bold=True),
         R("B is Bayes-optimal for Ew; C for block loss (pooled "
           "p ≈ 1.6 × 10^{−42} at 10× scale) — gain is small.")],
        [R("RQ3 — Calibration supports cheap routing. ", color=VUBLUE, bold=True),
         R("Shot-level OSD escalation on BP non-convergence matches always-OSD "
           "at 1.8–10.1%.")],
        [R("RQ4 & Lean. ", color=VUBLUE, bold=True),
         R("Bursts persist in the noisy-round proxy; "),
         R("JasmineQEC", font=MONO),
         R(" checks GF(2)/Hamming/checker/CSS/BB algebra with no "),
         R("sorryAx", font=MONO),
         R(" (noise, ranks, distances excluded).")],
    ]
    add_text(slide, 0.65, 2.72, 8.35, 5.25, [
        P(*runs, bullet=True, line_spacing=0.95, space_after=5.0, size=8.6)
        for runs in bullets
    ], size=8.6)

    add_text(slide, 9.18, 2.35, 6.17, 0.30, [P(
        R("Priorities", color=VUGRAY)
    )], size=8.0)
    card(slide, 9.18, 2.77, 6.17, 5.09)
    add_text(slide, 9.43, 2.91, 5.67, 0.36, [P(
        R("Next steps", color=VUBLUE, bold=True)
    )], size=9.6)
    nxt = [
        [R("Circuit-level validation: ", bold=True),
         R("Stim DEMs for BB memory circuits; hook errors, correlated faults.")],
        [R("Canonical basis & reference decoders: ", bold=True),
         R("Bravyi basis; "), R("ldpc", font=MONO),
         R(" BP+OSD/LSD at matched budgets/latency.")],
        [R("Local selective solver: ", bold=True),
         R("region-growing subproblems, ≤40% size at ≥90% of OSD gain — or an honest negative.")],
        [R("Lean extension: ", bold=True),
         R("ranks/k, logical quotient/duals, small-k decoding specification.")],
    ]
    add_text(slide, 9.43, 3.31, 5.67, 4.40, [
        P(*runs, bullet=True, line_spacing=0.94, space_after=3.5, size=8.1)
        for runs in nxt
    ], size=8.1)
    return slide


# ---------------------------------------------------------------------------
# Slide 12 -- References and Acknowledgements
# ---------------------------------------------------------------------------
REFS_LEFT = [
    (1, [R("S. Bravyi, A. W. Cross, J. M. Gambetta, D. Maslov, P. Rall, and "
           "T. J. Yoder, “High-threshold and low-overhead fault-tolerant "
           "quantum memory,” "), R("Nature", italic=True),
         R(", vol. 627, pp. 778–782, 2024.")]),
    (2, [R("P. Panteleev and G. Kalachev, “Asymptotically good quantum and "
           "locally testable classical LDPC codes,” in "),
         R("Proc. 54th ACM SIGACT Symp. Theory Comput. (STOC)", italic=True),
         R(", 2022.")]),
    (3, [R("M. P. C. Fossorier and S. Lin, “Soft-decision decoding of linear "
           "block codes based on ordered statistics,” "),
         R("IEEE Trans. Inf. Theory", italic=True), R(", 1995.")]),
    (4, [R("C. A. Pattison, M. E. Beverland, M. P. da Silva, and N. Delfosse, "
           "“Improved quantum error correction using soft information,” "
           "arXiv:2107.13589, 2021.")]),
    (5, [R("J. Roffe, “LDPC: Python tools for low density parity check codes,” "
           "2022. [Online]. Available: "),
         R("pypi.org/project/ldpc", font=MONO)]),
]
REFS_RIGHT = [
    (6, [R("T. Hillmann, L. Berent, A. O. Quintavalle, J. Eisert, R. Wille, and "
           "J. Roffe, “Localized statistics decoding for quantum low-density "
           "parity-check codes,” "), R("Nature Commun.", italic=True),
         R(", 2025.")]),
    (7, [R("C. Gidney, “Stim: A fast stabilizer circuit simulator,” "),
         R("Quantum", italic=True), R(", vol. 5, p. 497, 2021.")]),
    (8, [R("C. Guo, G. Pleiss, Y. Sun, and K. Q. Weinberger, “On calibration of "
           "modern neural networks,” in "),
         R("Proc. 34th Int. Conf. Mach. Learn. (ICML)", italic=True),
         R(", 2017.")]),
    (9, [R("L. de Moura and S. Ullrich, “The Lean 4 theorem prover and "
           "programming language,” in "),
         R("Automated Deduction — CADE 28", italic=True),
         R(". Springer, 2021.")]),
    (10, [R("The Mathlib Community, “The Lean mathematical library,” 2020.")]),
]


def refs_table(slide, refs, x, y, width, *, label_w=0.45, font_size=6.5):
    """References as a borderless 2-column table: rows auto-grow to fit text."""
    rows = len(refs)
    shape = slide.shapes.add_table(rows, 2, D(x), D(y), D(width),
                                   D(0.24 * rows))
    tbl = shape.table
    plain_table(tbl)
    tbl.columns[0].width = D(label_w)
    tbl.columns[1].width = D(width - label_w)
    for r, (num, runs) in enumerate(refs):
        tbl.rows[r].height = D(0.24)
        for c in range(2):
            cell = tbl.cell(r, c)
            cell.fill.background()
            cell.margin_left = 0
            cell.margin_right = 0
            cell.margin_top = 0
            cell.margin_bottom = Pt(1.5)
            cell.vertical_anchor = MSO_ANCHOR.TOP
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            p.line_spacing = 0.95
            if c == 0:
                _add_run(p, f"[{num}]", size=font_size, font=FONT,
                         color=VUBLUE, bold=False, italic=False)
            else:
                for item in runs:
                    if isinstance(item, str):
                        item = {"t": item}
                    _add_text_with_scripts(
                        p, item["t"],
                        size=item.get("size", font_size),
                        font=item.get("font", FONT),
                        color=item.get("color", VUDARK),
                        bold=item.get("bold", False),
                        italic=item.get("italic", False),
                    )
    return shape


def slide_refs(prs):
    slide = add_title_only(prs, "References and Acknowledgements")
    add_chrome(
        slide,
        "References and Acknowledgements",
        "Selected references; the complete bibliography appears in the dissertation.",
        12,
    )
    refs_table(slide, REFS_LEFT, 0.65, 2.30, 7.14)
    refs_table(slide, REFS_RIGHT, 8.22, 2.30, 7.12)

    # Thank-you panel
    add_box(slide, 0.65, 6.55, 14.70, 1.75, VUBLUE)
    add_text(slide, 1.00, 6.63, 7.0, 1.59, [
        P(R("Thank You", color=WHITE, bold=True), size=14.5,
          line_spacing=0.95),
        P(R("Questions and Discussion", color=WHITE), size=8.2,
          line_spacing=0.95, space_before=1.0),
    ], anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, 7.80, 6.63, 7.25, 1.59, [
        P(R("Jasmine Sultana", color=WHITE, bold=True),
          align=PP_ALIGN.RIGHT, size=8.4, line_spacing=0.93),
        P(R("Department of Computer Science", color=WHITE),
          align=PP_ALIGN.RIGHT, size=6.8, line_spacing=0.93),
        P(R("Vidyasagar University", color=WHITE),
          align=PP_ALIGN.RIGHT, size=6.8, line_spacing=0.93),
        P(R("Supervisor: Dr. Soamdeep Singha", color=WHITE),
          align=PP_ALIGN.RIGHT, size=7.2, line_spacing=0.93,
          space_before=0.8),
    ], anchor=MSO_ANCHOR.MIDDLE)
    return slide


# ---------------------------------------------------------------------------
# Build
# ---------------------------------------------------------------------------
def build():
    prs = Presentation()
    prs.slide_width = Inches(13.333333)
    prs.slide_height = Inches(7.5)
    with tempfile.TemporaryDirectory() as td:
        figs = render_figures(Path(td))
        slide_title(prs, figs)
        slide_intro(prs)
        slide_literature(prs)
        slide_motivation(prs)
        slide_framework(prs)
        slide_theory(prs)
        slide_bursts(prs, figs)
        slide_rulec(prs, figs)
        slide_calibration(prs, figs)
        slide_rounds(prs, figs)
        slide_conclusion(prs)
        slide_refs(prs)

        cp = prs.core_properties
        cp.title = "Joint Logical Decisions in Bivariate Bicycle Blocks"
        cp.author = "Jasmine Sultana"
        cp.subject = "M.Tech dissertation presentation"
        cp.comments = ("Editable 16:9 PowerPoint version of the 12-slide "
                       "IEEE-style Vidyasagar University deck.")
        prs.save(OUT)
    print(f"Wrote {OUT} ({OUT.stat().st_size / 1024:.1f} KiB)")


if __name__ == "__main__":
    build()
