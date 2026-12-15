#!/usr/bin/env python3
"""
Builds agentic-sdlc-deck.pptx from the 28-slide HTML presentation
(Agentic SDLC: Same lifecycle, different focus).
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.xmlchemy import OxmlElement
from lxml import etree

# Color palette matching CSS :root variables in agentic-sdlc-deck.html
BG = RGBColor(0x10, 0x17, 0x22)           # --bg: #101722
BG_GLOW = RGBColor(0x1C, 0x33, 0x49)      # subtle radial top-right glow (#203b54 blended)
PANEL = RGBColor(0x17, 0x22, 0x31)        # --panel: #172231
PANEL_LIGHT = RGBColor(0x1D, 0x2D, 0x40)  # --panel-light: #1d2d40
TEXT = RGBColor(0xEE, 0xF5, 0xFB)         # --text: #eef5fb
MUTED = RGBColor(0xA9, 0xBA, 0xC9)        # --muted: #a9bac9
SUBTLE = RGBColor(0x6D, 0x82, 0x96)       # footer subtle text
ACCENT = RGBColor(0x67, 0xE8, 0xC1)       # --accent: #67e8c1
ACCENT_DARK = RGBColor(0x12, 0x3C, 0x3B)  # --accent-dark: #123c3b
WARNING = RGBColor(0xFF, 0xD2, 0x7D)      # --warning: #ffd27d
WARNING_DARK = RGBColor(0x3D, 0x30, 0x19) # warning callout bg: #3d3019
DANGER = RGBColor(0xFF, 0x9C, 0x9C)       # --danger: #ff9c9c
DANGER_DARK = RGBColor(0x3B, 0x1D, 0x24)  # subtle failed card fill
HUMAN = RGBColor(0x9C, 0xC3, 0xFF)        # --human: #9cc3ff
PURPLE = RGBColor(0xC7, 0xA6, 0xFF)       # .s5: #c7a6ff
SLATE = RGBColor(0x5A, 0x6F, 0x85)        # .s2: #5a6f85
LINE = RGBColor(0x30, 0x43, 0x57)         # --line: #304357
LINE_SUBTLE = RGBColor(0x22, 0x31, 0x42)  # footer divider
CODE_BG = RGBColor(0x0B, 0x11, 0x1A)      # code bg: #0b111a

FONT_SANS = "Inter"
FONT_MONO = "DejaVu Sans Mono"

SLIDE_W = 13.333
SLIDE_H = 7.5
MARGIN_X = 0.67
CONTENT_W = SLIDE_W - 2 * MARGIN_X  # 11.993" (~12.0")
TOTAL_SLIDES = 32


def apply_slide_background(slide):
    """Apply dark navy gradient matching CSS radial-gradient(circle at top right, #203b54, #101722 48%)."""
    bg = slide.background
    # Build linear gradient from top-right (#1b3147) to center/bottom-left (#101722)
    cSld = slide._element.cSld
    bg_xml = etree.fromstring(
        """
        <p:bg xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
              xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <p:bgPr>
            <a:gradFill flip="none" rotWithShape="1">
              <a:gsLst>
                <a:gs pos="0">
                  <a:srgbClr val="1D354C"/>
                </a:gs>
                <a:gs pos="48000">
                  <a:srgbClr val="101722"/>
                </a:gs>
                <a:gs pos="100000">
                  <a:srgbClr val="101722"/>
                </a:gs>
              </a:gsLst>
              <a:lin ang="8100000" scaled="1"/>
            </a:gradFill>
            <a:effectLst/>
          </p:bgPr>
        </p:bg>
        """
    )
    existing_bg = cSld.find("{http://schemas.openxmlformats.org/presentationml/2006/main}bg")
    if existing_bg is not None:
        cSld.remove(existing_bg)
    cSld.insert(0, bg_xml)


def set_notes(slide, text):
    if not text:
        return
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = text.strip()


def set_dash(shape, dash="dash"):
    """Set border dash style ('dash', 'sysDot', etc.) via DrawingML prstDash."""
    ln = shape.line._get_or_add_ln()
    for child in list(ln):
        if child.tag.endswith("prstDash"):
            ln.remove(child)
    prst = OxmlElement("a:prstDash")
    prst.set("val", dash)
    ln.append(prst)


def set_letter_spacing(run, spc_hundredths_pt=120):
    rPr = run._r.get_or_add_rPr()
    rPr.set("spc", str(spc_hundredths_pt))


def apply_theme_colors(prs):
    """Override Office theme hlink/folHlink colors so hyperlinks render in high-contrast mint on dark navy."""
    for master in prs.slide_masters:
        for rel in master.part.rels.values():
            if "theme" in rel.reltype:
                theme_el = etree.fromstring(rel.target_part.blob)
                ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
                for tag, hex_val in [("hlink", "67E8C1"), ("folHlink", "9CC3FF")]:
                    node = theme_el.find(f".//a:clrScheme/a:{tag}", ns)
                    if node is not None:
                        for child in list(node):
                            node.remove(child)
                        srgb = etree.Element("{http://schemas.openxmlformats.org/drawingml/2006/main}srgbClr")
                        srgb.set("val", hex_val)
                        node.append(srgb)
                rel.target_part._blob = etree.tostring(theme_el, xml_declaration=True, encoding="UTF-8", standalone="yes")


def add_p(tf, align=PP_ALIGN.LEFT):
    p = tf.add_paragraph()
    p.alignment = align
    return p


def add_run(p, text, size=12, color=MUTED, bold=False, italic=False, font=FONT_SANS, url=None, spacing=None):
    r = p.add_run()
    r.text = text
    if url:
        r.hyperlink.address = url
        color = ACCENT
    r.font.name = font
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.italic = italic
    r.font.color.rgb = color
    if spacing is not None:
        set_letter_spacing(r, spacing)
    return r


def add_rich_runs(p, segments, size=11.5, default_color=MUTED, bold_color=TEXT):
    """
    Render mixed inline markup segments:
    Each item in segments can be:
      - str: normal text
      - ('code', str): inline monospace mint text
      - ('bold', str): bold light text
      - ('accent', str): bold mint text
      - ('warn', str): bold warning text
      - ('link', label, url): clickable hyperlink
    """
    for seg in segments:
        if isinstance(seg, str):
            add_run(p, seg, size=size, color=default_color)
        elif seg[0] == "code":
            add_run(p, seg[1], size=max(size - 0.5, 9), color=ACCENT, font=FONT_MONO, bold=False)
        elif seg[0] == "bold":
            add_run(p, seg[1], size=size, color=bold_color, bold=True)
        elif seg[0] == "accent":
            add_run(p, seg[1], size=size, color=ACCENT, bold=True)
        elif seg[0] == "warn":
            add_run(p, seg[1], size=size, color=WARNING, bold=True)
        elif seg[0] == "human":
            add_run(p, seg[1], size=size, color=HUMAN, bold=True)
        elif seg[0] == "danger":
            add_run(p, seg[1], size=size, color=DANGER, bold=True)
        elif seg[0] == "link":
            add_run(p, seg[1], size=size, color=ACCENT, url=seg[2])


def add_textbox(slide, x, y, w, h, word_wrap=True, anchor=MSO_ANCHOR.TOP, margin=(0, 0, 0, 0)):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = word_wrap
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(margin[0])
    tf.margin_top = Inches(margin[1])
    tf.margin_right = Inches(margin[2])
    tf.margin_bottom = Inches(margin[3])
    tf.paragraphs[0].alignment = PP_ALIGN.LEFT
    return tb, tf


def add_box(
    slide,
    x,
    y,
    w,
    h,
    fill=PANEL,
    border=LINE,
    border_pt=1.0,
    rounded=0.06,
    dashed=False,
    anchor=MSO_ANCHOR.TOP,
    pad=(0.18, 0.14, 0.18, 0.14),
    align=PP_ALIGN.LEFT,
):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded and rounded > 0 else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded and rounded > 0:
        shp.adjustments[0] = rounded
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill
    if border is None or border_pt <= 0:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = border
        shp.line.width = Pt(border_pt)
        if dashed:
            set_dash(shp, "dash")
    tf = shp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(pad[0])
    tf.margin_top = Inches(pad[1])
    tf.margin_right = Inches(pad[2])
    tf.margin_bottom = Inches(pad[3])
    tf.paragraphs[0].alignment = align
    return shp, tf


def add_pill_badge(slide, x, y, text, bg=ACCENT, fg=BG, w=None, h=0.25, size=9.0, bold=True, border=None, dashed=False):
    if w is None:
        w = max(0.52, len(text) * 0.088 + 0.24)
    shp, tf = add_box(
        slide,
        x,
        y,
        w,
        h,
        fill=bg,
        border=border,
        border_pt=1.25 if border else 0,
        rounded=0.5,
        dashed=dashed,
        anchor=MSO_ANCHOR.MIDDLE,
        pad=(0.08, 0.02, 0.08, 0.02),
    )
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    add_run(p, text, size=size, color=fg, bold=bold)
    return w


def add_chip_row(slide, x, y, chips, max_w=CONTENT_W):
    """
    chips: list of tuples (kind, text), where kind in {'d', 'n', 'h', 'b'}
    Returns bottom y after wrapping if needed.
    """
    cx = x
    cy = y
    h = 0.30
    gap_x = 0.12
    gap_y = 0.10
    for kind, label in chips:
        if kind == "d":
            border, fg, dashed, prefix = ACCENT, ACCENT, False, "● "
        elif kind == "n":
            border, fg, dashed, prefix = WARNING, WARNING, True, "◌ "
        elif kind == "h":
            border, fg, dashed, prefix = HUMAN, HUMAN, False, "◆ "
        else:
            border, fg, dashed, prefix = PURPLE, PURPLE, False, "◈ "
        full_text = prefix + label
        w = min(max_w, len(full_text) * 0.078 + 0.28)
        if cx + w > x + max_w and cx > x:
            cx = x
            cy += h + gap_y
        add_pill_badge(
            slide,
            cx,
            cy,
            full_text,
            bg=PANEL,
            fg=fg,
            w=w,
            h=h,
            size=9.5,
            bold=True,
            border=border,
            dashed=dashed,
        )
        cx += w + gap_x
    return cy + h


def add_header(slide, idx, title_tag, eyebrow, heading, lead=None, eyebrow_badge=None):
    """Standard slide header + bottom slide counter footer."""
    apply_slide_background(slide)

    # Eyebrow
    _, tf_eb = add_textbox(slide, MARGIN_X, 0.38, 9.5, 0.28)
    p_eb = tf_eb.paragraphs[0]
    add_run(p_eb, eyebrow.upper(), size=10, color=ACCENT, bold=True, spacing=130)

    if eyebrow_badge:
        eb_w = len(eyebrow) * 0.105 + 0.22
        add_pill_badge(slide, MARGIN_X + eb_w, 0.37, eyebrow_badge, bg=WARNING, fg=BG, h=0.23, size=8.5)

    # Heading (h2)
    _, tf_h = add_textbox(slide, MARGIN_X, 0.67, CONTENT_W, 0.56)
    p_h = tf_h.paragraphs[0]
    add_run(p_h, heading, size=24, color=TEXT, bold=True)

    next_y = 1.28
    if lead:
        lines_est = 2 if (isinstance(lead, str) and len(lead) > 105) else 1
        h_lead = 0.34 if lines_est == 1 else 0.52
        _, tf_l = add_textbox(slide, MARGIN_X, 1.24, 10.8, h_lead)
        p_l = tf_l.paragraphs[0]
        p_l.line_spacing = 1.18
        if isinstance(lead, list):
            add_rich_runs(p_l, lead, size=12.5, default_color=MUTED)
        else:
            add_run(p_l, lead, size=12.5, color=MUTED)
        next_y = 1.24 + h_lead + 0.10

    # Footer hairline + slide counter
    line_shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(MARGIN_X), Inches(7.04), Inches(CONTENT_W), Inches(0.012))
    line_shp.fill.solid()
    line_shp.fill.fore_color.rgb = LINE_SUBTLE
    line_shp.line.fill.background()

    _, tf_fl = add_textbox(slide, MARGIN_X, 7.10, 6.0, 0.25)
    add_run(tf_fl.paragraphs[0], "Agentic SDLC · Same lifecycle, different focus", size=8.5, color=SUBTLE)

    actual_idx = len(slide.part.package.presentation_part.presentation.slides)
    _, tf_fr = add_textbox(slide, SLIDE_W - MARGIN_X - 5.0, 7.10, 5.0, 0.25)
    p_fr = tf_fr.paragraphs[0]
    p_fr.alignment = PP_ALIGN.RIGHT
    add_run(p_fr, f"{actual_idx} / {TOTAL_SLIDES} · {title_tag}", size=8.5, color=SUBTLE)

    return next_y


def add_quote(slide, x, y, w, h, quote_text, author_prefix, link_label=None, link_url=None, suffix=""):
    """Left-accented quote block matching .quote in HTML."""
    # Main container
    shp, tf = add_box(
        slide,
        x,
        y,
        w,
        h,
        fill=PANEL_LIGHT,
        border=LINE,
        border_pt=0.75,
        rounded=0.05,
        anchor=MSO_ANCHOR.MIDDLE,
        pad=(0.26, 0.10, 0.20, 0.10),
    )
    p1 = tf.paragraphs[0]
    p1.space_after = Pt(4)
    add_run(p1, f"“{quote_text}”", size=13.5, color=TEXT, bold=False, italic=True)

    p2 = tf.add_paragraph()
    add_run(p2, f"— {author_prefix}", size=10, color=MUTED)
    if link_label and link_url:
        add_run(p2, link_label, size=10, color=ACCENT, url=link_url)
    if suffix:
        add_run(p2, suffix, size=10, color=MUTED)

    # Left mint accent bar
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y + 0.04), Inches(0.065), Inches(h - 0.08))
    bar.fill.solid()
    bar.fill.fore_color.rgb = ACCENT
    bar.line.fill.background()


def add_callout(slide, x, y, w, h, segments, warning=False):
    fill = WARNING_DARK if warning else ACCENT_DARK
    border = WARNING if warning else ACCENT
    _, tf = add_box(
        slide,
        x,
        y,
        w,
        h,
        fill=fill,
        border=border,
        border_pt=1.25,
        rounded=0.07,
        anchor=MSO_ANCHOR.MIDDLE,
        pad=(0.20, 0.10, 0.20, 0.10),
    )
    p = tf.paragraphs[0]
    p.line_spacing = 1.15
    add_rich_runs(p, segments, size=11.5, default_color=TEXT, bold_color=WARNING if warning else ACCENT)


def add_arrow_h(slide, x1, x2, y, color=ACCENT):
    """Crisp horizontal right-pointing arrow."""
    w = x2 - x1
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x1), Inches(y - 0.015), Inches(max(0.05, w - 0.10)), Inches(0.03))
    line.fill.solid()
    line.fill.fore_color.rgb = color
    line.line.fill.background()

    head = slide.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(x2 - 0.12), Inches(y - 0.07), Inches(0.14), Inches(0.12))
    head.rotation = 90.0
    head.fill.solid()
    head.fill.fore_color.rgb = color
    head.line.fill.background()


def add_flow_diagram(slide, y, nodes, caption=None, box_h=0.72):
    """
    nodes: list of dicts {'label': str, 'sub': Optional[str], 'highlight': bool, 'w_weight': float}
    Renders evenly spaced horizontal boxes connected by mint arrows.
    """
    n = len(nodes)
    arrow_gap = 0.44
    total_box_w = CONTENT_W - arrow_gap * (n - 1)
    total_weight = sum(nd.get("w_weight", 1.0) for nd in nodes)

    centers = []
    cx = MARGIN_X
    for i, nd in enumerate(nodes):
        bw = total_box_w * (nd.get("w_weight", 1.0) / total_weight)
        centers.append(cx + bw / 2.0)
        hi = nd.get("highlight", False)
        _, tf = add_box(
            slide,
            cx,
            y,
            bw,
            box_h,
            fill=ACCENT_DARK if hi else PANEL,
            border=ACCENT if hi else LINE,
            border_pt=1.75 if hi else 1.25,
            rounded=0.10,
            anchor=MSO_ANCHOR.MIDDLE,
            pad=(0.10, 0.06, 0.10, 0.06),
        )
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        add_run(p, nd["label"], size=11.5, color=TEXT, bold=True)
        if nd.get("sub"):
            p2 = tf.add_paragraph()
            p2.alignment = PP_ALIGN.CENTER
            p2.space_before = Pt(2)
            add_run(p2, nd["sub"], size=9.5, color=ACCENT if hi else MUTED)

        if i < n - 1:
            add_arrow_h(slide, cx + bw + 0.06, cx + bw + arrow_gap - 0.06, y + box_h / 2.0)
        cx += bw + arrow_gap

    add_flow_diagram.last_centers = centers
    if caption:
        _, tf_c = add_textbox(slide, MARGIN_X, y + box_h + 0.10, CONTENT_W, 0.28)
        pc = tf_c.paragraphs[0]
        pc.alignment = PP_ALIGN.CENTER
        add_run(pc, caption, size=10, color=MUTED, italic=True)
        return y + box_h + 0.42
    return y + box_h + 0.15


def add_compare_cards(slide, y, h, left_title, left_bullets, right_title, right_bullets, right_badge=None):
    gap = 0.26
    w = (CONTENT_W - gap) / 2.0

    # Left card ("old" - dashed)
    _, tf_l = add_box(
        slide,
        MARGIN_X,
        y,
        w,
        h,
        fill=PANEL,
        border=LINE,
        border_pt=1.25,
        rounded=0.05,
        dashed=True,
        pad=(0.22, 0.18, 0.20, 0.16),
    )
    pl0 = tf_l.paragraphs[0]
    pl0.space_after = Pt(8)
    add_run(pl0, left_title, size=15, color=MUTED, bold=True)
    for b in left_bullets:
        p = tf_l.add_paragraph()
        p.space_after = Pt(6)
        p.line_spacing = 1.18
        add_run(p, "•  ", size=11.5, color=SLATE, bold=True)
        if isinstance(b, list):
            add_rich_runs(p, b, size=11.5, default_color=MUTED)
        else:
            add_run(p, b, size=11.5, color=MUTED)

    # Right card ("new" - solid mint border)
    rx = MARGIN_X + w + gap
    _, tf_r = add_box(
        slide,
        rx,
        y,
        w,
        h,
        fill=PANEL,
        border=ACCENT,
        border_pt=1.5,
        rounded=0.05,
        dashed=False,
        pad=(0.22, 0.18, 0.20, 0.16),
    )
    pr0 = tf_r.paragraphs[0]
    pr0.space_after = Pt(8)
    add_run(pr0, right_title, size=15, color=TEXT, bold=True)
    for b in right_bullets:
        p = tf_r.add_paragraph()
        p.space_after = Pt(6)
        p.line_spacing = 1.18
        add_run(p, "•  ", size=11.5, color=ACCENT, bold=True)
        if isinstance(b, list):
            add_rich_runs(p, b, size=11.5, default_color=MUTED)
        else:
            add_run(p, b, size=11.5, color=MUTED)

    if right_badge:
        add_pill_badge(slide, rx + w - 1.12, y + 0.16, right_badge, bg=WARNING, fg=BG, w=0.92, h=0.25, size=8.8)


def add_stacked_bars(slide, y, rows, key_items, legend_text):
    """
    rows: list of (row_label, [(pct, label, bg_color, fg_color), ...])
    key_items: list of (swatch_color, label)
    """
    label_w = 1.15
    bar_x = MARGIN_X + label_w
    bar_w = CONTENT_W - label_w
    bar_h = 0.54
    cy = y

    for row_label, segs in rows:
        _, tf_lbl = add_textbox(slide, MARGIN_X, cy, label_w - 0.12, bar_h, anchor=MSO_ANCHOR.MIDDLE)
        add_run(tf_lbl.paragraphs[0], row_label, size=12, color=MUTED, bold=True)

        sx = bar_x
        for pct, seg_label, s_bg, s_fg in segs:
            sw = bar_w * (pct / 100.0)
            _, tf_s = add_box(
                slide,
                sx,
                cy,
                sw,
                bar_h,
                fill=s_bg,
                border=BG,
                border_pt=1.0,
                rounded=0.0,
                anchor=MSO_ANCHOR.MIDDLE,
                pad=(0.04, 0.02, 0.04, 0.02),
            )
            ps = tf_s.paragraphs[0]
            ps.alignment = PP_ALIGN.CENTER
            if seg_label:
                add_run(ps, seg_label, size=10, color=s_fg, bold=True)
            sx += sw
        cy += bar_h + 0.18

    # Key swatches
    kx = MARGIN_X
    ky = cy + 0.06
    for sw_color, k_label in key_items:
        item_w = len(k_label) * 0.075 + 0.42
        if kx + item_w > MARGIN_X + CONTENT_W:
            kx = MARGIN_X
            ky += 0.28
        sw = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(kx), Inches(ky + 0.04), Inches(0.15), Inches(0.15))
        sw.adjustments[0] = 0.2
        sw.fill.solid()
        sw.fill.fore_color.rgb = sw_color
        sw.line.fill.background()

        _, tf_k = add_textbox(slide, kx + 0.21, ky, item_w - 0.21, 0.24)
        add_run(tf_k.paragraphs[0], k_label, size=9.5, color=MUTED)
        kx += item_w

    ky += 0.30
    _, tf_leg = add_textbox(slide, MARGIN_X, ky, CONTENT_W, 0.24)
    add_run(tf_leg.paragraphs[0], legend_text, size=9.5, color=SUBTLE, italic=True)
    return ky + 0.30


def style_table_cell(cell, fill_color, border_bottom=LINE):
    tcPr = cell._tc.get_or_add_tcPr()
    # Solid fill
    for child in list(tcPr):
        if child.tag.endswith(("solidFill", "lnL", "lnR", "lnT", "lnB")):
            tcPr.remove(child)
    hex_fill = f"{fill_color[0]:02X}{fill_color[1]:02X}{fill_color[2]:02X}"
    hex_line = f"{border_bottom[0]:02X}{border_bottom[1]:02X}{border_bottom[2]:02X}"
    xml_fragments = [
        f'<a:lnL xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" w="0"><a:noFill/></a:lnL>',
        f'<a:lnR xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" w="0"><a:noFill/></a:lnR>',
        f'<a:lnT xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" w="0"><a:noFill/></a:lnT>',
        f'<a:lnB xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" w="9525"><a:solidFill><a:srgbClr val="{hex_line}"/></a:solidFill></a:lnB>',
        f'<a:solidFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:srgbClr val="{hex_fill}"/></a:solidFill>',
    ]
    for frag in xml_fragments:
        tcPr.append(etree.fromstring(frag))
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.12)
    cell.margin_right = Inches(0.12)
    cell.margin_top = Inches(0.05)
    cell.margin_bottom = Inches(0.05)


def build_presentation(out_path):
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    apply_theme_colors(prs)
    blank = prs.slide_layouts[6]

    import os

    # =========================================================================
    # SLIDE 1: Cover
    # =========================================================================
    s = prs.slides.add_slide(blank)
    apply_slide_background(s)

    _, tf = add_textbox(s, MARGIN_X, 0.92, 6.2, 0.30)
    add_run(tf.paragraphs[0], "DEVELOPER ENABLEMENT · AGENTIC SDLC", size=10.5, color=ACCENT, bold=True, spacing=140)

    _, tf = add_textbox(s, MARGIN_X, 1.32, 6.3, 1.80)
    p1 = tf.paragraphs[0]
    add_run(p1, "Same lifecycle.", size=44, color=TEXT, bold=True)
    p2 = tf.add_paragraph()
    add_run(p2, "Different focus.", size=44, color=ACCENT, bold=True)

    _, tf = add_textbox(s, MARGIN_X, 3.22, 5.95, 0.85)
    ps = tf.paragraphs[0]
    ps.line_spacing = 1.25
    add_run(
        ps,
        "How our SDLC changes when every step has an agent beside it, and where people still decide.",
        size=14.5,
        color=MUTED,
    )

    # Author attribution card
    _, tf_auth = add_box(
        s,
        MARGIN_X,
        4.35,
        5.15,
        1.08,
        fill=PANEL_LIGHT,
        border=LINE,
        border_pt=0.9,
        rounded=0.07,
        anchor=MSO_ANCHOR.MIDDLE,
        pad=(0.26, 0.12, 0.18, 0.12),
    )
    pa0 = tf_auth.paragraphs[0]
    pa0.space_after = Pt(3)
    add_run(pa0, "Brandon Apol", size=16.5, color=TEXT, bold=True)
    pa1 = tf_auth.add_paragraph()
    add_run(pa1, "SRE Lead for Authorization Tooling", size=11.5, color=ACCENT, bold=True)

    auth_bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(MARGIN_X), Inches(4.39), Inches(0.065), Inches(1.00))
    auth_bar.fill.solid()
    auth_bar.fill.fore_color.rgb = ACCENT
    auth_bar.line.fill.background()

    # Right column: framed @ThePrimeagen tweet screenshot
    tx_card = 6.95
    tw_card = SLIDE_W - MARGIN_X - tx_card  # 5.713"
    cy_card = 1.82
    add_box(s, tx_card, cy_card, tw_card, 2.98, fill=PANEL, border=LINE, border_pt=1.25, rounded=0.06)

    tweet_img = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "assets", "primeagen-tweet.png"))
    img_w = tw_card - 0.44  # 5.273" -> height = 5.273 * (225/601) = 1.974"
    img_h = img_w * (225.0 / 601.0)
    # Thin dark frame behind screenshot
    add_box(s, tx_card + 0.20, cy_card + 0.20, img_w + 0.04, img_h + 0.04, fill=RGBColor(0x00, 0x00, 0x00), border=LINE_SUBTLE, border_pt=1.0, rounded=0.04)
    s.shapes.add_picture(tweet_img, Inches(tx_card + 0.22), Inches(cy_card + 0.22), width=Inches(img_w))

    _, tf_tcap = add_textbox(s, tx_card + 0.22, cy_card + 0.22 + img_h + 0.16, img_w, 0.56)
    ptc = tf_tcap.paragraphs[0]
    ptc.line_spacing = 1.22
    add_run(
        ptc,
        "Assumptions expire every quarter—which is why shared process, clear specs, and deterministic gates matter more than any single tool.",
        size=10.2,
        color=MUTED,
        italic=True,
    )

    # Footer on slide 1
    line_shp1 = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(MARGIN_X), Inches(7.04), Inches(CONTENT_W), Inches(0.012))
    line_shp1.fill.solid()
    line_shp1.fill.fore_color.rgb = LINE_SUBTLE
    line_shp1.line.fill.background()

    _, tf_fl1 = add_textbox(s, MARGIN_X, 7.10, 6.0, 0.25)
    add_run(tf_fl1.paragraphs[0], "Brandon Apol · SRE Lead for Authorization Tooling", size=8.5, color=SUBTLE)

    _, tf_fr = add_textbox(s, SLIDE_W - MARGIN_X - 4.0, 7.10, 4.0, 0.25)
    p_fr = tf_fr.paragraphs[0]
    p_fr.alignment = PP_ALIGN.RIGHT
    add_run(p_fr, f"1 / {TOTAL_SLIDES} · Cover", size=8.5, color=SUBTLE)

    set_notes(
        s,
        "Introduce yourself (Brandon Apol, SRE Lead for Authorization Tooling) and use ThePrimeagen's post to break the ice: the AI tooling landscape resets every three months, so chasing the newest prompt trick is a losing game. What endures is how we specify, verify, and review our work.",
    )

    # =========================================================================
    # SLIDE 2: Welcome / The journey
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(
        s,
        2,
        "Welcome",
        "The journey",
        "Five parts, one unchanged lifecycle",
        "We are not throwing out our process. We are moving our attention to where human judgment counts most.",
    )
    journey = [
        ("01", "Vocabulary", "Prompts, context, skills, MCP, RAG, and deterministic gates."),
        ("02", "Our setup", "codex-setup harnesses vs. centralized software factories."),
        ("03", "Used to vs going to", "All seven phases of our SDLC, side by side."),
        ("04", "Validation", "Proving behavior in CI and in running systems via telemetry."),
        ("05", "Practice", "Daily sprint flow, end-to-end ticket simulation, and Q&A."),
    ]
    jw = (CONTENT_W - 4 * 0.18) / 5.0
    for i, (num, label, jdesc) in enumerate(journey):
        jx = MARGIN_X + i * (jw + 0.18)
        add_box(s, jx, 1.92, jw, 2.55, fill=PANEL, border=LINE, border_pt=1.25, rounded=0.07)
        add_pill_badge(s, jx + 0.16, 2.10, num, bg=ACCENT, fg=BG, w=0.46, h=0.25, size=9.5)
        _, tf_j = add_textbox(s, jx + 0.16, 2.50, jw - 0.32, 1.78)
        pj0 = tf_j.paragraphs[0]
        pj0.space_after = Pt(6)
        add_run(pj0, label, size=13, color=TEXT, bold=True)
        pj1 = tf_j.add_paragraph()
        pj1.line_spacing = 1.18
        add_run(pj1, jdesc, size=10, color=MUTED)

    add_callout(
        s,
        MARGIN_X,
        4.85,
        CONTENT_W,
        0.95,
        [
            ("accent", "Session plan: "),
            "roughly 45–60 minutes, including an interactive ticket run and open discussion on review depth and agent autonomy.",
        ],
    )
    set_notes(
        s,
        "Set the frame in one sentence: we are not throwing out our process. The phases stay the same; what changes is where we spend our attention. Roughly 45 to 60 minutes including the demo and questions.",
    )

    # =========================================================================
    # SLIDE 2: Why shared practice
    # =========================================================================
    s = prs.slides.add_slide(blank)
    ny = add_header(
        s,
        2,
        "Why shared practice",
        "Connect",
        "Software teams have always raised the abstraction level",
        "Shared tools and practices help developers produce consistent, reliable code.",
    )
    cards2 = [
        ("Formatters", "Same shape", "Every file follows the same layout without debating whitespace."),
        ("Linters", "Same checks", "Every change gets the same fast feedback before review."),
        ("Patterns", "Same vocabulary", "Design patterns make structure familiar."),
        ("CI and tests", "Same gates", "Every contribution proves behavior through shared checks."),
    ]
    cw = (CONTENT_W - 3 * 0.20) / 4.0
    for i, (badge, h3, desc) in enumerate(cards2):
        cx = MARGIN_X + i * (cw + 0.20)
        add_box(s, cx, 1.72, cw, 1.72, fill=PANEL, border=LINE, rounded=0.07)
        add_pill_badge(s, cx + 0.18, 1.88, badge, bg=ACCENT, fg=BG, h=0.24, size=8.8)
        _, tf_c = add_textbox(s, cx + 0.18, 2.22, cw - 0.36, 1.12)
        p0 = tf_c.paragraphs[0]
        p0.space_after = Pt(4)
        add_run(p0, h3, size=14, color=TEXT, bold=True)
        p1 = tf_c.add_paragraph()
        p1.line_spacing = 1.15
        add_run(p1, desc, size=10.5, color=MUTED)

    add_flow_diagram(
        s,
        3.72,
        [
            {"label": "Machine code"},
            {"label": "Assembly"},
            {"label": "Source code"},
            {"label": "Agent-directed work", "highlight": True, "w_weight": 1.25},
        ],
        caption="Each layer lets people express intent at a higher level.",
        box_h=0.68,
    )

    add_quote(
        s,
        MARGIN_X,
        5.12,
        8.8,
        1.10,
        "Right now, process has never been more important.",
        "Matt Pocock, ",
        "5 Agent Skills I Use Every Day",
        "https://aihero.dev/s/tbyzF8",
    )
    set_notes(
        s,
        "Agents are the next rung on a ladder we have been climbing forever. The point of formatters, linters and CI was never the tool; it was the shared practice. Same here. Pocock (Total TypeScript, now AI Hero) is a good outside voice because he argues fundamentals matter more with agents, not less.",
    )

    # =========================================================================
    # SLIDE 3: Where attention goes
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(
        s,
        3,
        "Where attention goes",
        "The thesis",
        "We keep the lifecycle. We move our attention.",
        "Implementation is the step agents compress most. The time we get back goes to the ends of the lifecycle: saying precisely what we want, and proving we got it.",
    )
    by = add_stacked_bars(
        s,
        2.05,
        [
            (
                "Used to",
                [
                    (10, "Spec", HUMAN, BG),
                    (50, "Implement", SLATE, TEXT),
                    (20, "Test", ACCENT, BG),
                    (15, "Review", WARNING, BG),
                    (5, "", PURPLE, BG),
                ],
            ),
            (
                "Going to",
                [
                    (28, "Spec + align", HUMAN, BG),
                    (15, "Impl.", SLATE, TEXT),
                    (25, "Verify", ACCENT, BG),
                    (20, "Review", WARNING, BG),
                    (12, "Observe", PURPLE, BG),
                ],
            ),
        ],
        [
            (HUMAN, "Clarify and specify"),
            (SLATE, "Write code"),
            (ACCENT, "Test and verify"),
            (WARNING, "Review"),
            (PURPLE, "Observe in a running system"),
        ],
        "Illustrative proportions, not measured data.",
    )
    add_callout(
        s,
        MARGIN_X,
        5.05,
        CONTENT_W,
        0.95,
        [
            ("accent", "Not changing: "),
            "work items, branches, the ",
            ("code", "TEST_ONLY"),
            " pipeline, coverage, security scans, DB upgrade scripts, test clusters, Git Flow releases.",
        ],
    )
    set_notes(
        s,
        "This is the one slide to remember. If someone leaves early, they should leave with: same phases, more time on spec and verification, less on typing. The bars are illustrative; say so out loud.",
    )

    # =========================================================================
    # SLIDE 4: How we used to
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(
        s,
        4,
        "How we used to",
        "Baseline",
        "How we used to: the flow we all know",
        "Seven phases, human-driven at every step, with CI as the shared gate.",
    )
    phases_old = [
        ("1 · Implement", "Branch from main as ACME-444, code, commit daily, DB update script"),
        ("2 · Test", "Unit tests, 80% coverage, TEST_ONLY pipeline, rebase and repeat"),
        ("3 · Deploy to test", "Override file, kube context, Helm install with branch suffix"),
        ("4 · Pull request", "Assign self, tech lead + 2 reviewers, ACME-1258: summary"),
        ("5 · Review & merge", "Two business days, labels, tech lead squash-merges"),
        ("6 · Done", "Definition of Done checklist, docs, follow-on items"),
        ("7 · Release", "Release branch, tag, bump, dev deploy, notes, cleanup"),
    ]
    pw = (CONTENT_W - 6 * 0.12) / 7.0
    for i, (ptitle, pdesc) in enumerate(phases_old):
        px = MARGIN_X + i * (pw + 0.12)
        _, tf_p = add_box(s, px, 1.85, pw, 2.75, fill=PANEL, border=LINE, rounded=0.07, pad=(0.12, 0.14, 0.12, 0.12))
        p0 = tf_p.paragraphs[0]
        p0.space_after = Pt(8)
        add_run(p0, ptitle, size=11.5, color=TEXT, bold=True)
        p1 = tf_p.add_paragraph()
        p1.line_spacing = 1.18
        add_run(p1, pdesc, size=10, color=MUTED)

    # Subtle bracket highlight under phases 1-3
    b_w = 3 * pw + 2 * 0.12
    bar13 = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(MARGIN_X), Inches(4.72), Inches(b_w), Inches(0.05))
    bar13.fill.solid()
    bar13.fill.fore_color.rgb = WARNING
    bar13.line.fill.background()

    _, tf_obs = add_textbox(s, MARGIN_X, 4.92, 10.5, 0.55)
    add_run(
        tf_obs.paragraphs[0],
        "Most of our hours sat in phases 1 to 3: writing code, writing tests, and wrangling the branch deploy.",
        size=13,
        color=MUTED,
    )
    set_notes(
        s,
        "Walk this quickly; everyone knows it. The key observation is where the hours went: implementation and the mechanical parts of testing and deploying.",
    )

    # =========================================================================
    # SLIDE 5: How we're going to
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(s, 5, "How we're going to", "Target", "How we're going to: same phases, an agent in each")
    phases_new = [
        ("1 · Implement", "Align on the spec first, then the agent drafts code in your Coder workspace", "AI: GrillMe, implement-ticket", "Gate: DB upgrade script tested", True),
        ("2 · Test", "Tests first; every bug ships a regression guardrail", "AI: writes tests, runs them", "Gate: CI, coverage", True),
        ("3 · Deploy to test", "Agent prepares overrides and the dry run; you confirm context", "AI: override + Helm dry run", "Gate: you remove --dry-run", False),
        ("4 · Pull request", "PR description built from evidence", "AI: drafts PR + testing steps", "Gate: title format, checklist", False),
        ("5 · Review & merge", "Agent pre-review; people review intent and risk", "AI: review-mr, Council", "Gate: blast-radius reviewers", True),
        ("6 · Done", "DoD verified with evidence, not vibes", "AI: verification-before-completion", "Gate: security scan", True),
        ("7 · Release", "Notes and cleanup drafted from merged work", "AI: release notes, cleanup list", "Gate: dev deploy verified", False),
    ]
    for i, (ptitle, pdesc, pai, pgate, focus) in enumerate(phases_new):
        px = MARGIN_X + i * (pw + 0.12)
        _, tf_p = add_box(
            s,
            px,
            1.45,
            pw,
            3.85,
            fill=ACCENT_DARK if focus else PANEL,
            border=ACCENT if focus else LINE,
            border_pt=1.75 if focus else 1.1,
            rounded=0.06,
            pad=(0.11, 0.13, 0.11, 0.11),
        )
        p0 = tf_p.paragraphs[0]
        p0.space_after = Pt(6)
        add_run(p0, ptitle, size=11, color=TEXT, bold=True)

        p1 = tf_p.add_paragraph()
        p1.space_after = Pt(8)
        p1.line_spacing = 1.12
        add_run(p1, pdesc, size=9.5, color=MUTED)

        p2 = tf_p.add_paragraph()
        p2.space_after = Pt(5)
        p2.line_spacing = 1.1
        add_run(p2, pai, size=9.2, color=WARNING, bold=True)

        p3 = tf_p.add_paragraph()
        p3.line_spacing = 1.1
        add_run(p3, pgate, size=9.2, color=ACCENT, bold=True)

    add_chip_row(
        s,
        MARGIN_X,
        5.55,
        [
            ("d", "Deterministic gate"),
            ("n", "Non-deterministic assist"),
            ("h", "Human decision"),
        ],
    )
    _, tf_leg = add_textbox(s, MARGIN_X, 6.02, 10.0, 0.30)
    add_run(tf_leg.paragraphs[0], "Highlighted phases (1, 2, 5, 6) are where we deliberately spend more human attention.", size=10, color=MUTED, italic=True)
    set_notes(
        s,
        "Same seven boxes. Each now has an AI helper and a gate. The highlighted ones are where people lean in. We will walk each phase side by side after we get our vocabulary straight.",
    )

    # =========================================================================
    # SLIDE 6: Deterministic vs non-deterministic
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(s, 6, "Deterministic vs non-deterministic", "Two kinds of tools", "Agents propose. Pipelines decide. People own.")

    gap = 0.26
    w2 = (CONTENT_W - gap) / 2.0
    _, tf_d = add_box(s, MARGIN_X, 1.38, w2, 2.55, fill=PANEL, border=ACCENT, border_pt=1.5, rounded=0.05, pad=(0.20, 0.14, 0.18, 0.12))
    pd0 = tf_d.paragraphs[0]
    pd0.space_after = Pt(4)
    add_run(pd0, "Deterministic", size=15, color=ACCENT, bold=True)
    pd1 = tf_d.add_paragraph()
    pd1.space_after = Pt(6)
    add_run(pd1, "Same input, same output, every time. These are our gates. An agent can run them; it cannot waive them.", size=10.5, color=MUTED)
    for item in [
        "Compilers, type checkers, linters",
        "Unit and integration tests",
        "TEST_ONLY pipeline and coverage",
        "Security vulnerability scan",
        "Helm template, --dry-run, Ansible",
    ]:
        p = tf_d.add_paragraph()
        p.space_after = Pt(2)
        add_run(p, "•  " + item, size=10.5, color=TEXT)

    _, tf_n = add_box(s, MARGIN_X + w2 + gap, 1.38, w2, 2.55, fill=PANEL, border=WARNING, border_pt=1.5, rounded=0.05, dashed=True, pad=(0.20, 0.14, 0.18, 0.12))
    pn0 = tf_n.paragraphs[0]
    pn0.space_after = Pt(4)
    add_run(pn0, "Non-deterministic", size=15, color=WARNING, bold=True)
    pn1 = tf_n.add_paragraph()
    pn1.space_after = Pt(6)
    add_run(pn1, "Same prompt, different output. Useful for drafting and judgment calls. Never the final word.", size=10.5, color=MUTED)
    for item in [
        "Codex writing code or tests",
        "Skills (guidance the model interprets)",
        "Agent code review",
        "Generated PR text and release notes",
        "RAG search results",
    ]:
        p = tf_n.add_paragraph()
        p.space_after = Pt(2)
        add_run(p, "•  " + item, size=10.5, color=TEXT)

    # Sorter examples translated clearly
    _, tf_try = add_textbox(s, MARGIN_X, 4.06, CONTENT_W, 0.28)
    add_rich_runs(tf_try.paragraphs[0], [("bold", "How common tools sort out "), "(● Deterministic · ◌ Non-deterministic · ◈ Both):"], size=10.5)

    add_chip_row(
        s,
        MARGIN_X,
        4.40,
        [
            ("d", "Security scan"),
            ("n", "Codex DB script draft"),
            ("d", "helm template --dry-run"),
            ("n", "review-mr skill"),
            ("d", "80% coverage in TEST_ONLY"),
            ("n", "RAG doc search"),
            ("b", "Agent-written unit test (non-det to write → det once committed)"),
        ],
    )

    add_quote(
        s,
        MARGIN_X,
        5.42,
        9.2,
        1.02,
        "How do I make the easy thing the right thing?",
        "Lauren Tan, Cursor, on steering agents (",
        "interview transcript",
        "https://sozai.app/transcript/lauren-tan-30-ai-agents-ship-prs/",
        ")",
    )
    set_notes(
        s,
        "The core design rule of our SDLC: put non-deterministic tools inside a frame of deterministic ones. Tan's point is that agents take the easy path, so you turn the guardrails into the easy path: a failing CI check is more reliable than a reminder in a prompt. Note the trick item in the sorter: a test written by an agent is non-deterministic to produce, but deterministic once committed.\n\nSorter key:\n- Security vulnerability scan: Deterministic. Same code, same findings. A hard gate.\n- Codex drafting a DB upgrade script: Non-deterministic. Run it against current supported version.\n- helm template --dry-run: Deterministic. Renders the same manifests every time.\n- review-mr skill: Non-deterministic. Useful first pass, never the approval.\n- A unit test the agent wrote: Both. Writing it was non-deterministic; once committed it runs deterministically.\n- Coverage threshold in TEST_ONLY: Deterministic. 80% or the pipeline fails.\n- RAG search over team docs: Non-deterministic. Results depend on phrasing and ranking.",
    )

    # =========================================================================
    # SLIDE 7: Vocabulary
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(
        s,
        7,
        "Vocabulary",
        "Vocabulary",
        "Prompt, context, skill, MCP, RAG",
        "These get used interchangeably. They are not the same thing.",
    )
    terms = [
        ("Prompt", "Prompt engineering", "Non-deterministic", "Wording a single request well: role, goal, format. Short when skills & tickets are strong."),
        ("Context", "Context engineering", "You curate it", "Everything the model sees before acting: ticket, ADR, AGENTS.md, code. Our biggest lever."),
        ("Skill", "Skill", "Written once, reused", "Folder with SKILL.md loaded on demand. Shipped via codex-setup; run /skill-name or auto-picked."),
        ("MCP", "MCP", "Security boundary", "Standard plug giving defined tools (Jira, MRs, docs). Deterministic tools, non-deterministic caller."),
        ("RAG", "RAG", "Results vary by query", "Search over docs pasting relevant passages into context. Finds facts; skills teach how to work."),
    ]
    tw = (CONTENT_W - 4 * 0.16) / 5.0
    for i, (badge, title, nature, desc) in enumerate(terms):
        tx = MARGIN_X + i * (tw + 0.16)
        add_box(s, tx, 1.68, tw, 2.55, fill=PANEL, border=ACCENT if i == 1 else LINE, border_pt=1.5 if i == 1 else 1.1, rounded=0.06)
        bw = add_pill_badge(s, tx + 0.14, 1.82, badge, bg=ACCENT, fg=BG, h=0.22, size=8.5)
        _, tf_t = add_textbox(s, tx + 0.14, 2.12, tw - 0.28, 2.02)
        p0 = tf_t.paragraphs[0]
        p0.space_after = Pt(2)
        add_run(p0, title, size=12, color=TEXT, bold=True)
        p_nat = tf_t.add_paragraph()
        p_nat.space_after = Pt(5)
        add_run(p_nat, nature, size=8.8, color=WARNING, bold=True)
        p1 = tf_t.add_paragraph()
        p1.line_spacing = 1.13
        add_run(p1, desc, size=9.4, color=MUTED)

    # Summary table matching HTML
    tbl_rows = [
        ["Term", "What it is", "Who writes it", "Lives in"],
        ["Prompt", "One request", "You, each time", "The chat"],
        ["Skill", "Markdown playbook loaded on demand", "The team, once", "Git, via codex-setup"],
        ["MCP server", "Tool connection with defined actions", "Vendors or us", "Workspace config"],
        ["RAG", "Search that injects relevant text", "Indexed from docs", "A retrieval service"],
    ]
    tbl_shp = s.shapes.add_table(len(tbl_rows), 4, Inches(MARGIN_X), Inches(4.42), Inches(CONTENT_W), Inches(2.25))
    tbl = tbl_shp.table
    col_ws = [1.8, 4.6, 2.7, 2.893]
    for ci, cw_val in enumerate(col_ws):
        tbl.columns[ci].width = Inches(cw_val)

    for ri, row_data in enumerate(tbl_rows):
        for ci, val in enumerate(row_data):
            cell = tbl.cell(ri, ci)
            style_table_cell(cell, PANEL_LIGHT if ri == 0 else PANEL)
            p = cell.text_frame.paragraphs[0]
            if ri == 0:
                add_run(p, val, size=10, color=ACCENT, bold=True)
            else:
                add_run(p, val, size=10.5, color=TEXT if ci == 0 else MUTED, bold=(ci == 0))

    set_notes(
        s,
        "Shortest version: prompt is the ask, context is everything the model sees, a skill is a reusable how-to written once by the team, MCP is a plug for tools like Jira, RAG is search that drops relevant text into the context. Prompt engineering mattered most when context was poor; with good skills and context, prompts can be short.",
    )

    # =========================================================================
    # SLIDE 8: Context engineering
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(
        s,
        8,
        "Context engineering",
        "Why context matters",
        "Agents have no memory. Context is how we give them one.",
        "Every session starts blank. Whatever we fail to supply, the agent has to guess or go looking for.",
    )
    add_stacked_bars(
        s,
        1.85,
        [
            (
                "Without",
                [
                    (50, "Exploring, guessing", SLATE, TEXT),
                    (28, "Rework", DANGER, BG),
                    (22, "Useful", ACCENT, BG),
                ],
            ),
            (
                "With",
                [
                    (18, "Loaded", HUMAN, BG),
                    (72, "Useful work", ACCENT, BG),
                    (10, "", DANGER, BG),
                ],
            ),
        ],
        [
            (HUMAN, "Curated context: ticket, AGENTS.md, skill"),
            (SLATE, "Searching the repo blind"),
            (ACCENT, "Work toward the spec"),
            (DANGER, "Rework after wrong guesses"),
        ],
        "Illustrative, not measured.",
    )
    add_quote(
        s,
        MARGIN_X,
        4.35,
        8.8,
        1.02,
        "These engineers have a critical flaw: they have no memory.",
        "Matt Pocock, ",
        "5 Agent Skills I Use Every Day",
        "https://aihero.dev/s/tbyzF8",
    )
    add_callout(
        s,
        MARGIN_X,
        5.58,
        CONTENT_W,
        0.90,
        [
            ("warn", "More context is not better context. "),
            "Pocock keeps sessions small and fresh because quality drops as the context window fills up.",
        ],
        warning=True,
    )
    set_notes(
        s,
        "This replaces the two cost charts from the original deck. Pocock describes agents as a fleet of decent engineers who forget everything between tasks. AGENTS.md, skills and a well-written ticket are how we hand them the memory. He also warns about long sessions degrading, so prefer a fresh session per ticket over one giant chat.",
    )

    # =========================================================================
    # SLIDE 9: Spec-driven
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(s, 9, "Spec-driven", "Specify", "Prompts start work. Specifications guide it.")

    cards9 = [
        ("Prompt", "Request", "Fine when the task is clear and low risk."),
        ("TDD", "Test-driven", "A failing test states the behavior. Code makes it pass."),
        ("SDD", "Spec-driven", "Behavior and constraints are written down before code. Tests prove the spec."),
    ]
    cw9 = (CONTENT_W - 2 * 0.22) / 3.0
    for i, (b, h3, d) in enumerate(cards9):
        cx = MARGIN_X + i * (cw9 + 0.22)
        add_box(s, cx, 1.38, cw9, 1.48, fill=PANEL, border=ACCENT if i == 2 else LINE, rounded=0.07)
        add_pill_badge(s, cx + 0.18, 1.52, b, bg=ACCENT, fg=BG, h=0.23, size=8.8)
        _, tf_c = add_textbox(s, cx + 0.18, 1.84, cw9 - 0.36, 0.92)
        p0 = tf_c.paragraphs[0]
        p0.space_after = Pt(3)
        add_run(p0, h3, size=14, color=TEXT, bold=True)
        p1 = tf_c.add_paragraph()
        p1.line_spacing = 1.15
        add_run(p1, d, size=10.5, color=MUTED)

    add_flow_diagram(
        s,
        3.08,
        [
            {"label": "Align (GrillMe)"},
            {"label": "Spec in the ticket", "highlight": True, "w_weight": 1.15},
            {"label": "Failing tests"},
            {"label": "Verified behavior"},
        ],
        caption="ADR + Jira ticket make intent reviewable before any code exists",
        box_h=0.66,
    )

    add_quote(
        s,
        MARGIN_X,
        4.32,
        9.4,
        1.02,
        "Doing really good TDD has been the most consistent way to improve agent outputs.",
        "Matt Pocock, ",
        "5 Agent Skills I Use Every Day",
        "https://aihero.dev/s/tbyzF8",
    )
    add_callout(
        s,
        MARGIN_X,
        5.54,
        CONTENT_W,
        0.95,
        [
            ("warn", "Caveat worth hearing: "),
            "Pocock argues against “edit the spec, regenerate the code.” Align with a person first, write the spec as the destination, then keep caring about the code itself.",
        ],
        warning=True,
    )
    set_notes(
        s,
        "Spec-driven does not mean the spec is magic. Pocock's workflow starts with a grilling session where the agent questions you until you both agree, and only then writes the spec. He explicitly warns that regenerating code from an edited spec while ignoring the implementation lets quality slide. We keep owning the code.",
    )

    # =========================================================================
    # SLIDE 10: Our environment
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(s, 10, "Our environment", "Our setup", "codex-setup: one reproducible agent environment")

    # Left harness box
    add_box(s, MARGIN_X, 1.42, 3.45, 3.15, fill=PANEL, border=LINE, rounded=0.06)
    add_pill_badge(s, MARGIN_X + 0.20, 1.62, "codex-setup", bg=ACCENT, fg=BG, h=0.25, size=9.0)
    _, tf_h10 = add_textbox(s, MARGIN_X + 0.20, 2.02, 3.05, 2.25)
    p0 = tf_h10.paragraphs[0]
    p0.space_after = Pt(8)
    add_run(p0, "Harness wrapper", size=16, color=TEXT, bold=True)
    p1 = tf_h10.add_paragraph()
    p1.line_spacing = 1.2
    add_run(p1, "Ansible playbooks, versioned in Git, run against your Coder workspace.", size=11.5, color=MUTED)

    # Arrow between harness and workspace
    add_arrow_h(s, MARGIN_X + 3.60, MARGIN_X + 4.18, 1.42 + 3.15 / 2.0)

    # Right workspace box
    ws_x = MARGIN_X + 4.32
    ws_w = CONTENT_W - 4.32
    add_box(s, ws_x, 1.42, ws_w, 3.15, fill=PANEL, border=ACCENT, border_pt=2.0, rounded=0.05)
    add_pill_badge(s, ws_x + 0.20, 1.58, "Your Coder workspace", bg=ACCENT, fg=BG, h=0.24, size=8.8)
    _, tf_ws = add_textbox(s, ws_x + 0.20, 1.90, ws_w - 0.40, 0.36)
    add_run(tf_ws.paragraphs[0], "Codex, configured the same for everyone", size=14.5, color=TEXT, bold=True)

    ws_items = [
        ("Dependencies", "CLIs, toolchains, kubectl, Helm"),
        ("Skills", "Our workflow skills, versioned"),
        ("AGENTS.md", "Shared team rules and context"),
        ("MCP servers", "Wired for work tracking, Git hosting, docs"),
    ]
    sub_w = (ws_w - 0.40 - 0.18) / 2.0
    sub_h = 0.92
    for idx_sub, (st, sd) in enumerate(ws_items):
        r, c = divmod(idx_sub, 2)
        sx = ws_x + 0.20 + c * (sub_w + 0.18)
        sy = 2.38 + r * (sub_h + 0.16)
        _, tf_sub = add_box(s, sx, sy, sub_w, sub_h, fill=PANEL_LIGHT, border=LINE, rounded=0.08, pad=(0.14, 0.10, 0.14, 0.08))
        ps0 = tf_sub.paragraphs[0]
        ps0.space_after = Pt(3)
        add_run(ps0, st, size=11.5, color=ACCENT if st == "AGENTS.md" else TEXT, bold=True, font=FONT_MONO if st == "AGENTS.md" else FONT_SANS)
        ps1 = tf_sub.add_paragraph()
        add_run(ps1, sd, size=10, color=MUTED)

    # Bottom two cards
    bw10 = (CONTENT_W - 0.26) / 2.0
    _, tf_b1 = add_box(s, MARGIN_X, 4.82, bw10, 1.75, fill=PANEL, border=LINE, rounded=0.06, pad=(0.20, 0.16, 0.20, 0.14))
    pb1 = tf_b1.paragraphs[0]
    pb1.space_after = Pt(8)
    add_run(pb1, "Repo files the agent reads first", size=14, color=TEXT, bold=True)
    pb1_body = tf_b1.add_paragraph()
    pb1_body.line_spacing = 1.25
    add_rich_runs(
        pb1_body,
        [
            ("code", "AGENTS.md"),
            " — how to work here.\n",
            ("code", "DESIGN.md"),
            " — why it is built this way.\n",
            ("code", "README.md"),
            " — how to run it.",
        ],
        size=11,
    )

    _, tf_b2 = add_box(s, MARGIN_X + bw10 + 0.26, 4.82, bw10, 1.75, fill=PANEL, border=LINE, rounded=0.06, pad=(0.20, 0.16, 0.20, 0.14))
    pb2 = tf_b2.paragraphs[0]
    pb2.space_after = Pt(8)
    add_run(pb2, "No persistent agents", size=14, color=TEXT, bold=True)
    pb2_body = tf_b2.add_paragraph()
    pb2_body.line_spacing = 1.22
    add_run(
        pb2_body,
        "Agents run only inside your session, with your credentials. Close the laptop and the work stops. Every action is attributable to a person.",
        size=11,
        color=MUTED,
    )
    set_notes(
        s,
        "A harness is the frame around the model: tools, workspace, rules, verification. codex-setup is ours. Because it is Ansible, every workspace gets the same skills and MCP wiring, and changes to them go through review like any other code. Be explicit that we do not run background or cloud agents today. That is a feature for accountability, and a limit worth discussing at the end.",
    )

    # =========================================================================
    # SLIDE 11: Harness vs factory
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(
        s,
        11,
        "Harness vs factory",
        "Operating models",
        "From local harnesses to a software factory",
        "The LLM is one swappable step. What scales agentic work is the deterministic plumbing wrapped around it.",
    )
    add_flow_diagram(
        s,
        1.74,
        [
            {"label": "1 · Agent loop", "sub": "model calls tools until done"},
            {"label": "2 · Harness (codex-setup)", "sub": "workspace · context · rules · gates", "highlight": True, "w_weight": 1.15},
            {"label": "3 · Software factory", "sub": "shared queue · swarm · review gate"},
        ],
        caption="Terminal-Bench 2.0 jumped 52.8% → 66.5% from harness improvements alone—same model, better walls.",
        box_h=0.76,
    )

    gap_hf = 0.26
    w_hf = (CONTENT_W - gap_hf) / 2.0
    # Left card: Decentralized Harness engineering
    _, tf_hf_l = add_box(s, MARGIN_X, 3.04, w_hf, 3.62, fill=PANEL, border=ACCENT, border_pt=1.5, rounded=0.05, pad=(0.22, 0.18, 0.20, 0.16))
    phfl0 = tf_hf_l.paragraphs[0]
    phfl0.space_after = Pt(10)
    add_run(phfl0, "Harness engineering", size=15.5, color=TEXT, bold=True)
    add_pill_badge(s, MARGIN_X + w_hf - 1.88, 3.19, "Decentralized · Today", bg=HUMAN, fg=BG, w=1.68, h=0.25, size=8.5)
    for b_item in [
        "Runs on each developer's machine or Coder workspace; state is per operator",
        "A person initiates and steers the loop interactively in real time",
        "Uses your session and credentials—close the laptop and work stops",
        [("bold", "Optimizes individual leverage"), " on complex, judgment-heavy work"],
    ]:
        p = tf_hf_l.add_paragraph()
        p.space_after = Pt(8)
        p.line_spacing = 1.18
        add_run(p, "•  ", size=11.2, color=ACCENT, bold=True)
        if isinstance(b_item, list):
            add_rich_runs(p, b_item, size=11.2, default_color=MUTED)
        else:
            add_run(p, b_item, size=11.2, color=MUTED)

    # Right card: Centralized Software factory
    rx_hf = MARGIN_X + w_hf + gap_hf
    _, tf_hf_r = add_box(s, rx_hf, 3.04, w_hf, 3.62, fill=PANEL, border=WARNING, border_pt=1.5, rounded=0.05, dashed=True, pad=(0.22, 0.18, 0.20, 0.16))
    phfr0 = tf_hf_r.paragraphs[0]
    phfr0.space_after = Pt(10)
    add_run(phfr0, "Software factory", size=15.5, color=WARNING, bold=True)
    add_pill_badge(s, rx_hf + w_hf - 1.80, 3.19, "Centralized · Swarm", bg=WARNING, fg=BG, w=1.60, h=0.25, size=8.5)
    for b_item in [
        "Shared control plane pulls approved tasking (ready tickets, CVEs, migrations, alerts)",
        "Fleet of ephemeral cloud sandboxes runs parallel agent loops asynchronously",
        "Mints short-lived, scoped app tokens per job; opens PRs as a service identity",
        [("bold", "Optimizes org-wide throughput"), ", turning telemetry back into queued work"],
    ]:
        p = tf_hf_r.add_paragraph()
        p.space_after = Pt(8)
        p.line_spacing = 1.18
        add_run(p, "•  ", size=11.2, color=WARNING, bold=True)
        if isinstance(b_item, list):
            add_rich_runs(p, b_item, size=11.2, default_color=MUTED)
        else:
            add_run(p, b_item, size=11.2, color=MUTED)

    set_notes(
        s,
        "Use Addy Osmani's three-layer framing: a loop is one model calling tools until a job is done; a harness is the walls around that loop—workspace, AGENTS.md, skills and checks, which is what codex-setup gives each of us in a decentralized way; a software factory runs a fleet of harnessed loops off a central queue of approved work. Notice the architectural boundary: state, identity and credentials move off developer laptops onto a shared server that mints short-lived tokens per job and drains every PR through hard CI and review gates.",
    )

    # =========================================================================
    # SLIDE 12: Software factories in practice
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(
        s,
        12,
        "Software factories",
        "Industry patterns",
        "Inside a software factory: Uber, Port.io, and the tradeoffs",
        "Teams running centralized swarms treat agent infrastructure like a production line—and quickly hit new bottlenecks.",
    )
    sf_cards = [
        (
            "Uber",
            ACCENT,
            "Managed swarm at monorepo scale",
            [
                "Central Model and Omni-MCP Gateways, a unified ",
                ("bold", "AI Context Graph"),
                ", and pre-warmed Mega Devpods. Managed agents (",
                ("code", "uReview"),
                ", ",
                ("code", "AutoCover"),
                ") and Sunday maintenance swarms pull approved backlog—throttled so Monday review queues stay sane.",
            ],
        ),
        (
            "Port.io",
            ACCENT,
            "Portal-governed “Factory Lines”",
            [
                "Unifies SDLC metadata in a central ",
                ("bold", "Context Lake"),
                " (services, owners, incidents, deploys) and routes approved tickets or alerts through declarative ",
                ("bold", "Factory Lines"),
                " with token budgets, retry caps, audit logs and a kill switch.",
            ],
        ),
        (
            "Light vs. dark",
            HUMAN,
            "Where people sit on the line",
            [
                ("bold", "Light factories"),
                " (Addy Osmani) push human judgment upstream into specs and keep engineers at the review gate. ",
                ("bold", "Dark factories"),
                " ship unread code verified only by machines—viable only where blast radius is tiny.",
            ],
        ),
    ]
    cw_sf = (CONTENT_W - 2 * 0.22) / 3.0
    for i, (sf_badge, sf_bcol, sf_title, sf_segs) in enumerate(sf_cards):
        cx = MARGIN_X + i * (cw_sf + 0.22)
        add_box(s, cx, 1.72, cw_sf, 2.90, fill=PANEL, border=LINE, rounded=0.06)
        add_pill_badge(s, cx + 0.18, 1.88, sf_badge, bg=sf_bcol, fg=BG, h=0.24, size=8.8)
        _, tf_sfc = add_textbox(s, cx + 0.18, 2.22, cw_sf - 0.36, 2.28)
        p0 = tf_sfc.paragraphs[0]
        p0.space_after = Pt(6)
        add_run(p0, sf_title, size=13.5, color=TEXT, bold=True)
        p1 = tf_sfc.add_paragraph()
        p1.line_spacing = 1.18
        add_rich_runs(p1, sf_segs, size=10.2, default_color=MUTED)

    add_callout(
        s,
        MARGIN_X,
        4.80,
        CONTENT_W,
        1.16,
        [
            ("warn", "The skeptical case (Dex Horthy): "),
            "models are RL-trained to pass tests, not preserve maintainability—and Uber saw first-review waits jump from 3h to 9h as agent PRs scaled. Without sharp human specs and design review, a factory just manufactures review and architecture debt faster.",
        ],
        warning=True,
    )
    add_chip_row(
        s,
        MARGIN_X,
        6.16,
        [
            ("d", "Deterministic plumbing: queues, sandboxes, hard gates, scoped tokens"),
            ("n", "Swappable LLM step"),
            ("h", "Humans own the outer loop"),
        ],
    )
    set_notes(
        s,
        "Contrast real-world software factories with the skeptical view so we stay grounded. Uber built central Model and MCP gateways, a 24M-node Context Graph, and scheduled maintenance swarms—and publicly shared that first-review wait times grew from 3 hours to 9 hours once 70%+ of PRs involved agents, proving human review becomes the bottleneck. Port.io turns the internal developer portal into an AI software factory with a Context Lake and governed Factory Lines (budgets, retry limits, kill switches). Close with Addy Osmani's light vs dark factory framing—we want a light approach—and Dex Horthy's AI Engineer talk answering OpenAI's harness engineering post: harnesses and factories never replace human software design, because passing tests is not the same as maintainable architecture.",
    )

    # =========================================================================
    # SLIDE 13: Workflow
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(s, 13, "Workflow", "The flow", "From decision to merge")

    add_flow_diagram(
        s,
        1.36,
        [
            {"label": "Accepted ADR", "sub": "decision", "highlight": True},
            {"label": "Stories", "sub": "value slices"},
            {"label": "Jira tickets", "sub": "spec + DoD", "w_weight": 1.15},
            {"label": "Build", "sub": "tests"},
            {"label": "MR", "sub": "review", "w_weight": 0.85},
        ],
        caption="Architecture flows down into work. Discoveries flow back up.",
        box_h=0.76,
    )

    # All 6 interactive workflow tabs rendered in a 3x2 grid
    flow_steps = [
        ("1 · Accepted ADR", "Start with an accepted decision. Extract use cases, constraints and traceability before creating work.", "create-tickets-from-adr"),
        ("2 · Reviewed ticket", "One actionable ticket with acceptance criteria, testing, docs and ADR traceability. GrillMe resolves open questions.", "review-jira-ticket"),
        ("3 · Isolated implementation", "Read AGENTS.md, write the failing test, implement the smallest change on ACME-### in your Coder workspace.", "implement-ticket"),
        ("4 · Fresh evidence", "Run focused and full checks, then the TEST_ONLY pipeline. Report failures instead of claiming success.", "verification-before-completion"),
        ("5 · Risk-based review", "Agent first pass, then humans by blast radius. Council for security, data and production changes.", "review-mr"),
        ("6 · Living architecture", "Record discoveries and propose ADR updates when implementation changes the architecture.", "architecture-change"),
    ]
    fw = (CONTENT_W - 2 * 0.20) / 3.0
    fh = 1.92
    for idx_f, (ftitle, ftext, fskill) in enumerate(flow_steps):
        r, c = divmod(idx_f, 3)
        fx = MARGIN_X + c * (fw + 0.20)
        fy = 2.82 + r * (fh + 0.18)
        _, tf_f = add_box(s, fx, fy, fw, fh, fill=PANEL, border=ACCENT if idx_f == 0 else LINE, rounded=0.07, pad=(0.16, 0.13, 0.16, 0.12))
        pf0 = tf_f.paragraphs[0]
        pf0.space_after = Pt(4)
        add_run(pf0, ftitle, size=12.5, color=TEXT, bold=True)
        pf1 = tf_f.add_paragraph()
        pf1.space_after = Pt(6)
        pf1.line_spacing = 1.13
        add_run(pf1, ftext, size=10, color=MUTED)
        pf2 = tf_f.add_paragraph()
        add_run(pf2, "Skill: ", size=9.5, color=TEXT, bold=True)
        add_run(pf2, fskill, size=9.5, color=ACCENT, font=FONT_MONO)

    set_notes(
        s,
        "This is the spine. Walk through the six steps; each maps to a skill shipped by codex-setup. The arrow back up matters: when implementation changes the architecture, we update the ADR rather than letting code and docs drift.",
    )

    # =========================================================================
    # SLIDE 12: Skills map
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(s, 12, "Skills map", "Skills", "Skills enable each phase")

    skill_cols = [
        ("Architecture", ["create-tickets-from-adr", "architecture-change"], "ADR in, tickets out"),
        ("Planning", ["review-jira-ticket", "GrillMe"], "Clarify before code"),
        ("Implementation", ["implement-ticket"], "Branch, tests first, small diff"),
        ("Verification", ["verification-before-completion"], "Fresh evidence or it did not happen"),
        ("Review", ["review-mr", "Council"], "Depth scales with risk"),
    ]
    skw = (CONTENT_W - 4 * 0.16) / 5.0
    for i, (col_title, codes, mode) in enumerate(skill_cols):
        sx = MARGIN_X + i * (skw + 0.16)
        add_box(s, sx, 1.45, skw, 2.75, fill=PANEL, border=LINE, rounded=0.06)
        _, tf_sk = add_textbox(s, sx + 0.14, 1.58, skw - 0.28, 0.36)
        add_run(tf_sk.paragraphs[0], col_title, size=13.5, color=ACCENT, bold=True)

        cy_code = 2.02
        for cd in codes:
            _, tf_cd = add_box(s, sx + 0.12, cy_code, skw - 0.24, 0.42, fill=CODE_BG, border=LINE_SUBTLE, rounded=0.08, anchor=MSO_ANCHOR.MIDDLE, pad=(0.08, 0.04, 0.08, 0.04))
            add_run(tf_cd.paragraphs[0], cd, size=9.0, color=ACCENT, font=FONT_MONO)
            cy_code += 0.50

        _, tf_md = add_textbox(s, sx + 0.14, 3.60, skw - 0.28, 0.48)
        add_run(tf_md.paragraphs[0], mode, size=9.8, color=MUTED, italic=True)

    add_callout(
        s,
        MARGIN_X,
        4.42,
        CONTENT_W,
        0.88,
        [
            ("accent", "Manual trigger: "),
            "run any skill with ",
            ("code", "/skill-name"),
            ". The agent can also pick one up automatically when the task matches its description.",
        ],
    )
    add_quote(
        s,
        MARGIN_X,
        5.50,
        8.8,
        1.05,
        "Skills don't have to be long to be impactful.",
        "Matt Pocock, ",
        "5 Agent Skills I Use Every Day",
        "https://aihero.dev/s/tbyzF8",
    )
    set_notes(
        s,
        "A skill is just a folder with a SKILL.md: when to use it and the steps. Many are under a page. GrillMe makes the agent interview you; Council gets independent reviews for high-risk changes. Encourage people to propose new skills through a normal MR to codex-setup.",
    )

    # =========================================================================
    # SLIDE 13: Phase 1 · Implement
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(s, 13, "Phase 1 · Implement", "Phase 1 of 7 · Implement", "Implement: align first, then let the agent draft")
    add_compare_cards(
        s,
        1.45,
        4.20,
        "How we used to",
        [
            "Receive the work item",
            ["Branch from main, named ", ("code", "ACME-444")],
            "Write the feature or fix by hand",
            "Commit at least once a day",
            "Write and test a DB update script for every DB change",
        ],
        "How we're going to",
        [
            [("code", "review-jira-ticket"), " checks acceptance criteria and DoD are testable"],
            [("code", "GrillMe"), " questions you until intent is unambiguous"],
            [("code", "implement-ticket"), " creates the ", ("code", "ACME-444"), " branch and drafts code in your workspace"],
            "Agent commits small, reviewable steps; you still commit daily",
            "Agent drafts the DB upgrade script; you run it against the current supported version",
        ],
    )
    add_chip_row(
        s,
        MARGIN_X,
        5.92,
        [
            ("d", "DB upgrade script tested from current supported version"),
            ("n", "Ticket review, GrillMe, draft code"),
            ("h", "You approve the spec before code"),
        ],
    )
    set_notes(
        s,
        "Biggest shift in the whole deck. We used to start by typing. Now we start by making the ticket good enough that an agent cannot misread it. If GrillMe surfaces a question nobody can answer, that is a finding: go back to the PO or architect, not forward to code.",
    )

    # =========================================================================
    # SLIDE 14: Phase 2 · Test
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(s, 14, "Phase 2 · Test", "Phase 2 of 7 · Test", "Test: tests come first, and CI stays the judge")
    add_compare_cards(
        s,
        1.40,
        3.28,
        "How we used to",
        [
            "Add or update unit tests after the code",
            "Run all unit tests, keep 80% coverage",
            "Test with dependent services",
            ["Run the branch pipeline with ", ("code", "TEST_ONLY=true")],
            "Rebase onto main, repeat testing",
        ],
        "How we're going to",
        [
            "Red, green, refactor: agent writes the failing test before the code",
            [("bold", "Every bug ticket ships a regression test"), " so it cannot come back"],
            "Agent runs the suite locally and reports real output",
            [("code", "TEST_ONLY"), " pipeline and coverage unchanged, and authoritative"],
            "Agent handles the rebase; you resolve anything semantic",
        ],
    )
    add_chip_row(
        s,
        MARGIN_X,
        4.88,
        [
            ("d", "TEST_ONLY pipeline"),
            ("d", "Coverage >= 80%"),
            ("d", "Regression test per bug"),
            ("n", "Agent-written tests"),
            ("h", "You check tests assert behavior"),
        ],
    )
    add_quote(
        s,
        MARGIN_X,
        5.55,
        8.8,
        1.05,
        "Red-green-refactor with agents is incredible.",
        "Matt Pocock, ",
        "5 Agent Skills I Use Every Day",
        "https://aihero.dev/s/tbyzF8",
    )
    set_notes(
        s,
        "We have a lot of CI and that does not change. What changes is ordering: tests first, because a test written after the code tends to describe the code rather than the requirement. New rule worth stating plainly: every bug ticket includes a guardrail test. Watch for agents gaming coverage with assertion-free tests; that is a review item.",
    )

    # =========================================================================
    # SLIDE 15: Phase 3 · Deploy to test
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(s, 15, "Phase 3 · Deploy to test", "Phase 3 of 7 · Deploy to a test cluster", "Deploy: the agent preps, you pull the trigger")
    add_compare_cards(
        s,
        1.40,
        3.48,
        "How we used to",
        [
            "Run the test-override generation script, review the file",
            [("code", "kubectl config use-context"), ", check namespace and auth"],
            "Confirm the test image exists in the registry",
            "Helm install with branch-suffixed release name",
            ["Remove ", ("code", "--dry-run"), " when ready"],
            "Record testing steps in the work item",
        ],
        "How we're going to",
        [
            "Agent runs the override script and explains the diff",
            ["Agent checks the image tag and runs Helm with ", ("code", "--dry-run")],
            [("bold", "You"), " confirm context, namespace and login"],
            [("bold", "You"), " remove ", ("code", "--dry-run")],
            "Agent runs Go integration tests and updates host config",
            "Agent drafts tester steps into the work item; you edit",
        ],
    )
    add_chip_row(
        s,
        MARGIN_X,
        5.08,
        [
            ("d", "helm --dry-run, image exists"),
            ("n", "Override review, testing-step draft"),
            ("h", "Cluster context and the real install"),
        ],
    )
    add_callout(
        s,
        MARGIN_X,
        5.68,
        CONTENT_W,
        0.90,
        [
            ("warn", "Credential boundary: "),
            "Agents run in your workspace with your kube credentials. Treat anything that mutates a cluster as a human-approved step.",
        ],
        warning=True,
    )
    set_notes(
        s,
        'Override example from the old doc still applies: branchName "-444", host service-444, dbaddr database-service-444. The agent is good at this mechanical work. The context switch is the dangerous part: a wrong kube context is how test changes end up somewhere they shouldn\'t.',
    )

    # =========================================================================
    # SLIDE 16: Phase 4 · Pull request
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(s, 16, "Phase 4 · Pull request", "Phase 4 of 7 · Pull request", "Pull request: the description is the evidence")
    add_compare_cards(
        s,
        1.45,
        4.10,
        "How we used to",
        [
            "Create the PR, assign yourself",
            "Add the tech lead and at least two more reviewers",
            ["Title: ", ("code", "ACME-1258: Fix entitled-user sorting")],
            "Description written from memory",
        ],
        "How we're going to",
        [
            "Agent drafts the description from what actually ran: tests, coverage, dry run, integration results",
            "Links back to the ticket and ADR for traceability",
            "Title format checked automatically",
            "Reviewers picked by blast radius (next slide)",
            "You read and own every word before opening it",
        ],
    )
    add_chip_row(
        s,
        MARGIN_X,
        5.88,
        [
            ("d", "Title format, checklist items"),
            ("n", "Drafted description"),
            ("h", "You sign off on the claims"),
        ],
    )
    set_notes(
        s,
        'A PR description that says "tests pass" is a claim. One that pastes the pipeline link and coverage number is evidence. The agent has the transcript of what it ran, so make it produce evidence. Then read it: an agent\'s confidence is not evidence.',
    )

    # =========================================================================
    # SLIDE 17: Phase 5 · Review & merge
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(s, 17, "Phase 5 · Review & merge", "Phase 5 of 7 · Review and merge", "Review: people review intent and risk, not whitespace")
    add_compare_cards(
        s,
        1.40,
        3.28,
        "How we used to",
        [
            "Review within two business days",
            "Test using the work item's steps",
            "Fixed reviewer count: tech lead + two",
            "Author addresses comments, retests",
            "Tech lead squash-merges into main",
        ],
        "How we're going to",
        [
            [("code", "review-mr"), " runs a first pass in a fresh context before humans look"],
            "Reviewer count and depth scale with blast radius",
            [("code", "Council"), " for security, data and production-impacting changes"],
            "Humans focus on intent, design and missing cases",
            "Squash merge with a clean message, unchanged",
        ],
        right_badge="Proposed",
    )
    add_chip_row(
        s,
        MARGIN_X,
        4.88,
        [
            ("d", "All checklist items and tasks resolved"),
            ("n", "Agent pre-review"),
            ("h", "Approval and merge"),
        ],
    )
    add_quote(
        s,
        MARGIN_X,
        5.55,
        8.8,
        1.05,
        "You as the human are still responsible.",
        "Lauren Tan, Cursor (",
        "interview transcript",
        "https://sozai.app/transcript/lauren-tan-30-ai-agents-ship-prs/",
        ")",
    )
    set_notes(
        s,
        "This is the one phase where policy is actually changing, so it is marked proposed. The idea: a docs typo should not need three humans, and a change to auth or data should get more than three. Agent review catches the mechanical stuff so human review time goes to what agents miss: is this the right change at all.",
    )

    # =========================================================================
    # SLIDE 18: Blast radius
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(s, 18, "Blast radius", "Review depth", "Review the change, not just the diff")

    # Ascending blast-radius diagram matching SVG
    axis_y = 2.82
    add_arrow_h(s, MARGIN_X + 0.30, MARGIN_X + CONTENT_W - 0.30, axis_y)

    br_boxes = [
        ("Low", None, 0.56, False),
        ("Medium", None, 0.84, False),
        ("High", "security · data · production", 1.15, True),
    ]
    br_w = 2.60
    br_xs = [MARGIN_X + 0.70, MARGIN_X + (CONTENT_W - br_w) / 2.0, MARGIN_X + CONTENT_W - 0.70 - br_w]
    for (bl, bsub, bh, bhi), bx in zip(br_boxes, br_xs):
        _, tf_br = add_box(
            s,
            bx,
            axis_y - bh - 0.12,
            br_w,
            bh,
            fill=ACCENT_DARK if bhi else PANEL,
            border=ACCENT if bhi else LINE,
            border_pt=1.75 if bhi else 1.25,
            rounded=0.09,
            anchor=MSO_ANCHOR.MIDDLE,
        )
        p = tf_br.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        add_run(p, bl, size=14, color=TEXT, bold=True)
        if bsub:
            p2 = tf_br.add_paragraph()
            p2.alignment = PP_ALIGN.CENTER
            add_run(p2, bsub, size=9.5, color=ACCENT)

    br_cards = [
        ("Low", "Docs, config text, isolated tests.\nAgent review plus one human."),
        ("Medium", "Feature code. Trace callers, check compatibility.\nTech lead plus one."),
        ("High", "Auth, data, migrations, Helm values for prod.\nTech lead plus two, and Council."),
    ]
    cw18 = (CONTENT_W - 2 * 0.22) / 3.0
    for i, (bt, bd) in enumerate(br_cards):
        cx = MARGIN_X + i * (cw18 + 0.22)
        _, tf_c = add_box(s, cx, 3.12, cw18, 1.85, fill=PANEL, border=ACCENT if i == 2 else LINE, rounded=0.07, pad=(0.20, 0.16, 0.20, 0.14))
        p0 = tf_c.paragraphs[0]
        p0.space_after = Pt(6)
        add_run(p0, bt, size=15, color=ACCENT if i == 2 else TEXT, bold=True)
        p1 = tf_c.add_paragraph()
        p1.line_spacing = 1.2
        add_run(p1, bd, size=11, color=MUTED)

    _, tf_leg18 = add_textbox(s, MARGIN_X, 5.15, CONTENT_W, 0.28)
    add_run(tf_leg18.paragraphs[0], "Reviewer counts are a starting proposal for discussion.", size=10, color=SUBTLE, italic=True)

    add_callout(
        s,
        MARGIN_X,
        5.62,
        CONTENT_W,
        0.92,
        [
            ("warn", "Avoid cognitive surrender: "),
            "read the implementation and check the claims yourself.",
        ],
        warning=True,
    )
    set_notes(
        s,
        "Put the counts up as a strawman and invite pushback in Q&A. Authorization tooling means a lot of our changes are high blast radius by default; that is fine, it just means those keep the full treatment.",
    )

    # =========================================================================
    # SLIDE 19: Phase 6 · Definition of Done
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(s, 19, "Phase 6 · Definition of Done", "Phase 6 of 7 · Definition of Done", "Done means evidence for every line")

    dod_rows = [
        ("DoD item", [("accent", "Checked by")]),
        ("Acceptance criteria met", [("human", "◆ Human"), "  with agent evidence"]),
        ("Coding standards", [("accent", "● Linters"), "   ", ("warn", "◌ review-mr")]),
        ("Committed, peer reviewed, comments resolved", [("accent", "● Git host rules"), "   ", ("human", "◆ Reviewers")]),
        ("Coverage at least 80%, unit tests pass locally and in TEST_ONLY", [("accent", "● CI")]),
        ("DB repos use their pipeline variable", [("accent", "● CI")]),
        ("Deployed and tested in a cluster", [("human", "◆ You"), "   ", ("warn", "◌ agent runs tests")]),
        ("Security vulnerability scan passes", [("accent", "● Scanner, hard gate")]),
        ("Docs, user docs, follow-on items", [("warn", "◌ Agent drafts"), "   ", ("human", "◆ You confirm")]),
    ]
    tbl_shp19 = s.shapes.add_table(len(dod_rows), 2, Inches(MARGIN_X), Inches(1.36), Inches(CONTENT_W), Inches(4.02))
    tbl19 = tbl_shp19.table
    tbl19.columns[0].width = Inches(7.1)
    tbl19.columns[1].width = Inches(CONTENT_W - 7.1)

    for ri, (col0, col1_segs) in enumerate(dod_rows):
        c0 = tbl19.cell(ri, 0)
        c1 = tbl19.cell(ri, 1)
        bg_row = PANEL_LIGHT if ri == 0 else PANEL
        style_table_cell(c0, bg_row)
        style_table_cell(c1, bg_row)
        add_run(c0.text_frame.paragraphs[0], col0, size=10.5 if ri > 0 else 10, color=TEXT if ri > 0 else ACCENT, bold=(ri == 0))
        add_rich_runs(c1.text_frame.paragraphs[0], col1_segs, size=10.5 if ri > 0 else 10)

    add_quote(
        s,
        MARGIN_X,
        5.58,
        9.4,
        1.05,
        "The single most important skill that should be in your toolkit is verification.",
        "Lauren Tan, Cursor (",
        "interview transcript",
        "https://sozai.app/transcript/lauren-tan-30-ai-agents-ship-prs/",
        ")",
    )
    set_notes(
        s,
        "Same DoD, now with an owner type per line. verification-before-completion makes the agent produce fresh evidence for each item instead of claiming it. Notice how much of the DoD was already deterministic. That is why agents slot in safely here.",
    )

    # =========================================================================
    # SLIDE 20: Phase 7 · Release & cleanup
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(s, 20, "Phase 7 · Release & cleanup", "Phase 7 of 7 · Release and cleanup", "Release: Git Flow unchanged, paperwork drafted")
    add_compare_cards(
        s,
        1.45,
        4.10,
        "How we used to",
        [
            "Release branch, sprint-end tag via release tool",
            "Bump versions for next sprint",
            "Deploy latest main to dev, run DB update scripts",
            "Verify features, write release notes",
            "Clean up test images, feature deployments, gateway config",
        ],
        "How we're going to",
        [
            "Branching, tagging and semver stay tool-driven",
            "Agent drafts release notes from squashed commits and linked tickets",
            "Agent produces the cleanup list for merged branches: images, Helm releases, gateway config",
            "You verify features on dev and approve deletions",
        ],
    )
    add_chip_row(
        s,
        MARGIN_X,
        5.88,
        [
            ("d", "Release tool, semver, DB scripts"),
            ("n", "Release notes, cleanup list"),
            ("h", "Dev verification, deletions"),
        ],
    )
    set_notes(
        s,
        "Low drama. Release mechanics were already deterministic. The agent saves time on the writing and on remembering every *-444 resource to clean up. Deletion stays a human approval.",
    )

    # =========================================================================
    # SLIDE 24: Continuous validation (CI / CD / CV)
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(
        s,
        24,
        "Continuous validation",
        "Beyond CI/CD",
        "Continuous Validation: the third phase of CI/CD",
        "When agents handle implementation details, building and deploying cleanly are no longer the finish line—ongoing proof in live telemetry is.",
    )
    add_flow_diagram(
        s,
        1.88,
        [
            {"label": "1 · Continuous Integration", "sub": "does it build & pass tests?"},
            {"label": "2 · Continuous Delivery", "sub": "can we ship it safely?"},
            {"label": "3 · Continuous Validation", "sub": "does OTel prove real behavior?", "highlight": True, "w_weight": 1.12},
        ],
        caption="CI checks the code. CD ships the artifact. CV verifies the living system.",
        box_h=0.72,
    )

    cv_left_w = 5.95
    cv_gap = 0.24
    _, tf_cvl = add_box(
        s,
        MARGIN_X,
        3.12,
        cv_left_w,
        3.52,
        fill=PANEL,
        border=ACCENT,
        border_pt=1.5,
        rounded=0.05,
        pad=(0.22, 0.18, 0.20, 0.16),
    )
    pcv0 = tf_cvl.paragraphs[0]
    pcv0.space_after = Pt(10)
    add_run(pcv0, "CI/CD becomes CI/CD/CV", size=15.5, color=TEXT, bold=True)
    for b_cv in [
        [("bold", "Why agents demand it: "), "generated diffs can satisfy unit tests while quietly shifting latency, error spans, or auth edge cases"],
        [("bold", "OTel as executable truth: "), "traces, metrics, and structured logs turn runtime expectations into deterministic checks"],
        [("bold", "Closing the outer loop: "), "continuous validation (verification) feeds live drift straight back into specs, guardrails, or rollback"],
    ]:
        p = tf_cvl.add_paragraph()
        p.space_after = Pt(9)
        p.line_spacing = 1.18
        add_run(p, "•  ", size=11.0, color=ACCENT, bold=True)
        add_rich_runs(p, b_cv, size=11.0, default_color=MUTED)

    cv_rx = MARGIN_X + cv_left_w + cv_gap
    cv_rw = CONTENT_W - cv_left_w - cv_gap  # 5.803"
    add_box(s, cv_rx, 3.12, cv_rw, 3.52, fill=PANEL, border=LINE, border_pt=1.25, rounded=0.05)

    cv_img = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "assets", "continuous-validation-tweet.png"))
    cv_img_w = cv_rw - 0.42  # 5.383" -> height = 5.383 * (331/870) = 2.048"
    cv_img_h = cv_img_w * (331.0 / 870.0)
    add_box(s, cv_rx + 0.19, 3.36, cv_img_w + 0.04, cv_img_h + 0.04, fill=RGBColor(0x00, 0x00, 0x00), border=LINE_SUBTLE, border_pt=1.0, rounded=0.04)
    s.shapes.add_picture(cv_img, Inches(cv_rx + 0.21), Inches(3.38), width=Inches(cv_img_w))

    _, tf_cvcap = add_textbox(s, cv_rx + 0.21, 3.38 + cv_img_h + 0.16, cv_img_w, 0.85)
    pcvc = tf_cvcap.paragraphs[0]
    pcvc.line_spacing = 1.2
    add_rich_runs(
        pcvc,
        [
            "Continuous Validation / Verification (",
            ("code", "CV"),
            "): ongoing telemetry-backed confidence that agent-touched services still do what we think they do.",
        ],
        size=10.0,
        default_color=MUTED,
    )

    set_notes(
        s,
        "Bridge from Phase 7 (Release) into our observability roadmap. Classic CI/CD assumed a human author understood every subtle runtime implication of the code they typed. As agents take over more implementation details, a third pillar emerges—Continuous Validation (or Continuous Verification): using OpenTelemetry traces, metrics, and logs to continuously prove that running services actually behave the way we think they do. The next slide shows how we wire that directly into our branch deploys and MRs.",
    )

    # =========================================================================
    # SLIDE 25: Validation roadmap
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(
        s,
        25,
        "Validation roadmap",
        "Where we're heading",
        "Validate behavior in a running system, not just in CI",
        'Our SRE tooling already sees how services behave. The next step is letting the spec say what "working" looks like in telemetry, then checking it automatically.',
        eyebrow_badge="Roadmap",
    )
    add_flow_diagram(
        s,
        1.98,
        [
            {"label": "Spec", "sub": "expected signals", "highlight": True},
            {"label": "Branch deploy", "sub": "emits OTel data"},
            {"label": "Automated check", "sub": "traces, metrics, logs"},
            {"label": "Evidence on MR", "sub": "pass or fail"},
        ],
        caption="Deterministic checks on real behavior close the loop on non-deterministic code.",
        box_h=0.78,
    )

    cards21 = [
        ("Example expectation", "“Sorting entitled users adds no new error spans and keeps p95 latency near baseline.”"),
        ("Why it fits agents", "An agent can write the code; telemetry tells us whether the service still behaves."),
        ("Not yet", "Today this is manual observation. This is direction, not current practice."),
    ]
    cw21 = (CONTENT_W - 2 * 0.22) / 3.0
    for i, (ct, cd) in enumerate(cards21):
        cx = MARGIN_X + i * (cw21 + 0.22)
        _, tf_c = add_box(s, cx, 3.65, cw21, 2.55, fill=PANEL, border=LINE, rounded=0.06, pad=(0.20, 0.18, 0.20, 0.16))
        p0 = tf_c.paragraphs[0]
        p0.space_after = Pt(8)
        add_run(p0, ct, size=14.5, color=TEXT, bold=True)
        p1 = tf_c.add_paragraph()
        p1.line_spacing = 1.22
        add_run(p1, cd, size=11.5, color=MUTED)

    set_notes(
        s,
        "Mark clearly as roadmap. The pitch: as code gets cheaper to produce, validation becomes the bottleneck, and we are an SRE-heavy org that already has good observability. The example is hypothetical; do not promise dates.",
    )

    # =========================================================================
    # SLIDE 22: Daily sprint
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(s, 22, "Daily sprint", "Day to day", "Use the workflow during the sprint")

    sprint_steps = [
        ("1", "Start with intent", "Confirm the ADR, ticket, acceptance criteria and DoD.", "Plan"),
        ("2", "Make progress visible", "Keep the agent's plan, changes, checks and blockers reviewable.", "Build"),
        ("3", "Review before handoff", "Use evidence and blast radius to choose review depth.", "Review"),
        ("4", "Feed discoveries back", "Update the ticket, or propose an ADR change when architecture moves.", "Learn"),
    ]
    for i, (num, stitle, sdesc, stag) in enumerate(sprint_steps):
        sy = 1.38 + i * 0.78
        add_box(s, MARGIN_X, sy, CONTENT_W, 0.68, fill=PANEL, border=LINE, rounded=0.10)
        # Mint circle
        circ = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(MARGIN_X + 0.18), Inches(sy + 0.14), Inches(0.40), Inches(0.40))
        circ.fill.solid()
        circ.fill.fore_color.rgb = ACCENT
        circ.line.fill.background()
        tf_c = circ.text_frame
        tf_c.vertical_anchor = MSO_ANCHOR.MIDDLE
        pc = tf_c.paragraphs[0]
        pc.alignment = PP_ALIGN.CENTER
        add_run(pc, num, size=11, color=BG, bold=True)

        _, tf_st = add_textbox(s, MARGIN_X + 0.74, sy + 0.08, 9.4, 0.52, anchor=MSO_ANCHOR.MIDDLE)
        ps0 = tf_st.paragraphs[0]
        add_run(ps0, stitle + "  —  ", size=12, color=TEXT, bold=True)
        add_run(ps0, sdesc, size=11.5, color=MUTED)

        add_pill_badge(s, MARGIN_X + CONTENT_W - 1.15, sy + 0.20, stag, bg=ACCENT_DARK, fg=ACCENT, w=0.95, h=0.28, size=9.5, border=ACCENT)

    # Rework loop diagram
    loop_y = 4.78
    loop_nodes = [
        {"label": "Review finds a gap", "sub": "missing behavior"},
        {"label": "Rework code or tests", "sub": "resolve the finding", "highlight": True},
        {"label": "Verify again", "sub": "fresh evidence"},
        {"label": "Ready?", "sub": "yes → handoff", "w_weight": 0.78},
    ]
    add_flow_diagram(s, loop_y, loop_nodes, caption=None, box_h=0.76)

    # Return arrow underneath from "Ready?" (node 4) back to "Rework code or tests" (node 2)
    x_rework_center = add_flow_diagram.last_centers[1]
    x_ready_center = add_flow_diagram.last_centers[3]
    y_bot = loop_y + 0.76
    y_loop = y_bot + 0.42

    for lx, ly, lw, lh in [
        (x_ready_center - 0.015, y_bot, 0.03, 0.42),
        (x_rework_center, y_loop - 0.015, x_ready_center - x_rework_center, 0.03),
        (x_rework_center - 0.015, y_bot + 0.08, 0.03, 0.34),
    ]:
        seg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(lx), Inches(ly), Inches(lw), Inches(lh))
        seg.fill.solid()
        seg.fill.fore_color.rgb = ACCENT
        seg.line.fill.background()

    up_head = s.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(x_rework_center - 0.07), Inches(y_bot + 0.01), Inches(0.14), Inches(0.11))
    up_head.fill.solid()
    up_head.fill.fore_color.rgb = ACCENT
    up_head.line.fill.background()

    _, tf_lp = add_textbox(s, x_rework_center, y_loop + 0.06, x_ready_center - x_rework_center, 0.26)
    plp = tf_lp.paragraphs[0]
    plp.alignment = PP_ALIGN.CENTER
    add_run(plp, "no → update intent and repeat", size=10, color=MUTED, italic=True)

    set_notes(
        s,
        "From the original deck. Emphasize step 4: when review finds a gap, fix the ticket or skill too, so the next agent run doesn't repeat the miss.",
    )

    # =========================================================================
    # SLIDE 23: Simulation
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(
        s,
        23,
        "Simulation",
        "Demonstrate",
        "Run one ticket end to end",
        ["Example ticket: ", ("code", "ACME-1258: Fix entitled-user sorting")],
    )
    sim_steps = [
        ("1", "Review the ticket", "review-jira-ticket confirms acceptance criteria and DoD.", "Complete", ACCENT),
        ("2", "Align on intent", "GrillMe asks: sort by display name or username? Ties?", "Complete", ACCENT),
        ("3", "Implement with a regression test", "implement-ticket writes the failing test, then the fix.", "Complete", ACCENT),
        ("4", "TEST_ONLY pipeline", "Deterministic gate: unit tests and coverage.", "Gate catch → Rerun", WARNING),
        ("5", "Deploy to test cluster", "Agent runs Helm --dry-run; you confirm context and install.", "Complete", ACCENT),
        ("6", "Pre-review and open PR", "review-mr first pass; PR description built from evidence.", "Complete", ACCENT),
    ]
    left_w = 7.45
    for i, (num, stitle, sdesc, st_text, st_col) in enumerate(sim_steps):
        sy = 1.72 + i * 0.78
        add_box(s, MARGIN_X, sy, left_w, 0.68, fill=PANEL, border=WARNING if i == 3 else LINE, border_pt=1.5 if i == 3 else 1.1, rounded=0.10)
        circ = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(MARGIN_X + 0.14), Inches(sy + 0.15), Inches(0.38), Inches(0.38))
        circ.fill.solid()
        circ.fill.fore_color.rgb = WARNING if i == 3 else ACCENT
        circ.line.fill.background()
        tf_c = circ.text_frame
        tf_c.vertical_anchor = MSO_ANCHOR.MIDDLE
        pc = tf_c.paragraphs[0]
        pc.alignment = PP_ALIGN.CENTER
        add_run(pc, num, size=10.5, color=BG, bold=True)

        _, tf_st = add_textbox(s, MARGIN_X + 0.64, sy + 0.06, 5.10, 0.56, anchor=MSO_ANCHOR.MIDDLE)
        p0 = tf_st.paragraphs[0]
        add_run(p0, stitle, size=11, color=TEXT, bold=True)
        p1 = tf_st.add_paragraph()
        add_run(p1, sdesc, size=9.5, color=MUTED)

        _, tf_stat = add_textbox(s, MARGIN_X + left_w - 1.65, sy + 0.18, 1.50, 0.32, anchor=MSO_ANCHOR.MIDDLE)
        p_stat = tf_stat.paragraphs[0]
        p_stat.alignment = PP_ALIGN.RIGHT
        add_run(p_stat, st_text, size=9.2, color=st_col, bold=True)

    # Right-side Walkthrough cards capturing the 2-stage interactive simulation
    rx = MARGIN_X + left_w + 0.24
    rw = CONTENT_W - left_w - 0.24
    _, tf_r1 = add_box(s, rx, 1.72, rw, 2.10, fill=DANGER_DARK, border=DANGER, border_pt=1.5, rounded=0.07, pad=(0.18, 0.14, 0.18, 0.14))
    pr1_0 = tf_r1.paragraphs[0]
    pr1_0.space_after = Pt(6)
    add_run(pr1_0, "1 · Deterministic Gate Blocks (Step 4)", size=12, color=DANGER, bold=True)
    pr1_1 = tf_r1.add_paragraph()
    pr1_1.line_spacing = 1.18
    add_rich_runs(
        pr1_1,
        [
            ("bold", "Coverage 78.4%"),
            ", below the 80% threshold.\n\nThe pipeline blocks the change. The agent's ",
            ("warn", "“all tests pass”"),
            " claim was true, but not enough.",
        ],
        size=10.5,
    )

    _, tf_arr = add_textbox(s, rx, 3.88, rw, 0.34, anchor=MSO_ANCHOR.MIDDLE)
    pa = tf_arr.paragraphs[0]
    pa.alignment = PP_ALIGN.CENTER
    add_run(pa, "↓  Agent adds missing test & reruns", size=10.5, color=ACCENT, bold=True)

    _, tf_r2 = add_box(s, rx, 4.26, rw, 2.06, fill=ACCENT_DARK, border=ACCENT, border_pt=1.5, rounded=0.07, pad=(0.18, 0.14, 0.18, 0.14))
    pr2_0 = tf_r2.paragraphs[0]
    pr2_0.space_after = Pt(6)
    add_run(pr2_0, "2 · Loop Closes (Steps 4–6 Pass)", size=12, color=ACCENT, bold=True)
    pr2_1 = tf_r2.add_paragraph()
    pr2_1.line_spacing = 1.18
    add_rich_runs(
        pr2_1,
        [
            "Agent adds a test for tied display names. ",
            ("accent", "Coverage reaches 82.1%."),
            "\n\nReady for human review. Every claim in the PR links directly to fresh evidence.",
        ],
        size=10.5,
        default_color=TEXT,
    )

    _, tf_leg23 = add_textbox(s, MARGIN_X, 6.48, 8.0, 0.25)
    add_run(tf_leg23.paragraphs[0], "Sample run; numbers are illustrative.", size=9.5, color=SUBTLE, italic=True)
    set_notes(
        s,
        "Walk through the run. The pipeline step fails on coverage; that is the deterministic gate catching non-deterministic output. Adding the missing test closes the loop. If you have time, follow with the live Coder demo.",
    )

    # =========================================================================
    # SLIDE 24: Expectations
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(s, 24, "Expectations", "Set expectations", "What changes, and what does not")

    w24 = (CONTENT_W - 0.28) / 2.0
    _, tf_ex = add_box(s, MARGIN_X, 1.48, w24, 4.85, fill=PANEL, border=ACCENT, border_pt=1.5, rounded=0.05, pad=(0.24, 0.22, 0.22, 0.18))
    pe0 = tf_ex.paragraphs[0]
    pe0.space_after = Pt(12)
    add_run(pe0, "Expect", size=18, color=ACCENT, bold=True)
    for item in [
        "Sharper tickets and DoD",
        "Tests first; a regression test with every bug",
        "PRs that carry evidence",
        "Review depth that tracks risk",
        "Agents only in your Coder session",
    ]:
        p = tf_ex.add_paragraph()
        p.space_after = Pt(10)
        p.line_spacing = 1.2
        add_run(p, "✓  ", size=12.5, color=ACCENT, bold=True)
        add_run(p, item, size=12.5, color=TEXT)

    _, tf_no = add_box(s, MARGIN_X + w24 + 0.28, 1.48, w24, 4.85, fill=PANEL, border=WARNING, border_pt=1.25, rounded=0.05, dashed=True, pad=(0.24, 0.22, 0.22, 0.18))
    pn0 = tf_no.paragraphs[0]
    pn0.space_after = Pt(12)
    add_run(pn0, "Do not expect", size=18, color=WARNING, bold=True)
    for item in [
        "Agents to resolve unclear intent",
        "Passing tests to replace review",
        "CI, coverage or security scans to loosen",
        "Background agents doing work overnight",
        "Automation to remove accountability",
    ]:
        p = tf_no.add_paragraph()
        p.space_after = Pt(10)
        p.line_spacing = 1.2
        add_run(p, "✕  ", size=12.5, color=DANGER, bold=True)
        add_run(p, item, size=12.5, color=MUTED)

    set_notes(
        s,
        "Pause here for a beat. People worry about two things: quality slipping and their job changing. Answer both: gates are unchanged or stricter, and the job shifts toward the parts that need judgment.",
    )

    # =========================================================================
    # SLIDE 25: Knowledge check
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(s, 25, "Knowledge check", "Check understanding", "Choose the next action")

    quizzes = [
        (
            "Scenario 1",
            "The ticket has unclear acceptance criteria. What happens next?",
            [
                ("Ask the agent to make reasonable assumptions.", False),
                ("Run review-jira-ticket or GrillMe, then clarify with the PO.", True),
                ("Start coding and fix it in review.", False),
            ],
            "Clarify intent with a person before implementation.",
        ),
        (
            "Scenario 2",
            "The agent says all tests pass, but TEST_ONLY shows 78% coverage. Which wins?",
            [
                ("The pipeline. Add tests until it passes.", True),
                ("The agent. It ran the tests itself.", False),
            ],
            "Deterministic gates decide. An agent's report is a claim, not evidence.",
        ),
        (
            "Scenario 3",
            "You fixed a bug in token refresh. What must the PR include?",
            [
                ("Only the fix, since coverage is above 80%.", False),
                ("The fix plus a regression test that fails without it.", True),
            ],
            "Every bug ships a regression guardrail test.",
        ),
    ]
    qw = (CONTENT_W - 2 * 0.22) / 3.0
    for i, (qbadge, qprompt, qopts, qwhy) in enumerate(quizzes):
        qx = MARGIN_X + i * (qw + 0.22)
        add_box(s, qx, 1.42, qw, 5.25, fill=PANEL, border=LINE, rounded=0.05)
        add_pill_badge(s, qx + 0.18, 1.58, qbadge, bg=HUMAN, fg=BG, h=0.24, size=8.8)

        _, tf_qp = add_textbox(s, qx + 0.18, 1.92, qw - 0.36, 0.90)
        pqp = tf_qp.paragraphs[0]
        pqp.line_spacing = 1.15
        add_run(pqp, qprompt, size=11.5, color=TEXT, bold=True)

        oy = 2.90
        for opt_text, is_right in qopts:
            _, tf_o = add_box(
                s,
                qx + 0.16,
                oy,
                qw - 0.32,
                0.76,
                fill=ACCENT_DARK if is_right else PANEL_LIGHT,
                border=ACCENT if is_right else LINE,
                border_pt=1.5 if is_right else 1.0,
                rounded=0.09,
                anchor=MSO_ANCHOR.MIDDLE,
                pad=(0.12, 0.06, 0.12, 0.06),
            )
            po = tf_o.paragraphs[0]
            po.line_spacing = 1.12
            prefix = "✓  " if is_right else "○  "
            add_run(po, prefix, size=10, color=ACCENT if is_right else SLATE, bold=True)
            add_run(po, opt_text, size=10, color=TEXT if is_right else MUTED, bold=is_right)
            oy += 0.86

        # Takeaway footer inside card
        _, tf_w = add_textbox(s, qx + 0.18, 5.82, qw - 0.36, 0.72)
        pw_p = tf_w.paragraphs[0]
        pw_p.line_spacing = 1.15
        add_run(pw_p, "Takeaway: ", size=9.8, color=ACCENT, bold=True)
        add_run(pw_p, qwhy, size=9.8, color=MUTED)

    set_notes(
        s,
        "Three quick ones. Have the room shout answers. The second one is the deterministic vs non-deterministic point in a single sentence.",
    )

    # =========================================================================
    # SLIDE 26: Podcast clips
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(
        s,
        26,
        "Podcast clips",
        "Listen",
        "Hear the ideas in practice",
        "Matt Pocock explains related ideas in his own words.",
    )
    clips = [
        ("▶  Play 14:55–25:35", "Context and agentic development", "Clip: 14:55–25:35 · ", "Open on YouTube at 14:55", "https://youtu.be/Z8lf5oWKfj0?t=895"),
        ("▶  Play 35:27–39:27", "Working with agents", "Clip: 35:27–39:27 · ", "Open on YouTube at 35:27", "https://youtu.be/Z8lf5oWKfj0?t=2127"),
    ]
    vw = (CONTENT_W - 0.28) / 2.0
    for i, (play_lbl, vtitle, vclip, vlink_lbl, vurl) in enumerate(clips):
        vx = MARGIN_X + i * (vw + 0.28)
        add_box(s, vx, 1.82, vw, 4.25, fill=PANEL, border=LINE, rounded=0.05)

        # 16:9 thumbnail banner area
        banner, tf_ban = add_box(s, vx + 0.16, 1.98, vw - 0.32, 2.75, fill=ACCENT_DARK, border=ACCENT, border_pt=1.25, rounded=0.06, anchor=MSO_ANCHOR.MIDDLE)
        banner.click_action.hyperlink.address = vurl
        pb = tf_ban.paragraphs[0]
        pb.alignment = PP_ALIGN.CENTER
        add_run(pb, play_lbl, size=18, color=ACCENT, bold=True, url=vurl)

        _, tf_vt = add_textbox(s, vx + 0.20, 4.92, vw - 0.40, 1.00)
        pv0 = tf_vt.paragraphs[0]
        pv0.space_after = Pt(6)
        add_run(pv0, vtitle, size=15, color=TEXT, bold=True)
        pv1 = tf_vt.add_paragraph()
        add_run(pv1, vclip, size=11, color=MUTED)
        add_run(pv1, vlink_lbl, size=11, color=ACCENT, url=vurl)

    _, tf_leg26 = add_textbox(s, MARGIN_X, 6.28, 8.0, 0.28)
    add_run(tf_leg26.paragraphs[0], "Clips open on YouTube.", size=10, color=SUBTLE, italic=True)
    set_notes(s, "Optional depending on time. Ten minutes for the first clip, four for the second.")

    # =========================================================================
    # SLIDE 27: Resources
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(s, 27, "Resources", "Continue learning", "Starting points")

    res_cols = [
        (
            "Matt Pocock",
            [
                ("5 Agent Skills I Use Every Day", "https://aihero.dev/s/tbyzF8"),
                ("Software Fundamentals Matter More", "https://www.ai.engineer/talks/v4F1gFy-hqg-software-fundamentals-for-ai-coding"),
                ("Walkthrough: AI Coding Workflow", "https://www.ai.engineer/talks/-QFHIoCo-Ko-ai-coding-workflow"),
                ("Pragmatic Engineer: AI Skills", "https://newsletter.pragmaticengineer.com/p/ai-skills-with-matt-pocock"),
                ("Podcast interview, full video", "https://www.youtube.com/watch?v=Z8lf5oWKfj0"),
            ],
        ),
        (
            "Lauren Tan",
            [
                ("Running 30+ Agents (transcript)", "https://sozai.app/transcript/lauren-tan-30-ai-agents-ship-prs/"),
                ("Trust before parallelism (post)", "https://x.com/poteto/status/2102050467505430555"),
                ("Turning AI Agents Into Engineers", "https://maven.com/p/e23d9c"),
            ],
        ),
        (
            "Foundations",
            [
                ("Anthropic: Building Effective Agents", "https://www.anthropic.com/research/building-effective-agents"),
                ("OpenAI: Practical Guide to Agents", "https://cdn.openai.com/business-guides-and-resources/a-practical-guide-to-building-agents.pdf"),
                ("Martin Fowler: Test-Driven Dev", "https://martinfowler.com/bliki/TestDrivenDevelopment.html"),
                ("Model Context Protocol docs", "https://modelcontextprotocol.io/introduction"),
                ("Google Cloud: RAG", "https://cloud.google.com/use-cases/retrieval-augmented-generation"),
            ],
        ),
        (
            "Harnesses & Factories",
            [
                ("Osmani: Factories, Light and Dark", "https://addyosmani.com/blog/software-factories/"),
                ("OpenAI: Harness Engineering", "https://openai.com/index/harness-engineering/"),
                ("Dex Horthy: Why Factories Fail", "https://ai.engineer/talks/harness-engineering-is-not-enough-why-software-factories-fail"),
                ("Uber: Software Factory at Scale", "https://www.uber.com/us/en/blog/efficient-software-factory/"),
                ("Port.io: AI Software Factory", "https://www.port.io/blog/ai-software-factory"),
                ("LangChain: Art of Loop Engineering", "https://langchain.com/blog/the-art-of-loop-engineering"),
            ],
        ),
    ]
    gap27 = 0.18
    rw27 = (CONTENT_W - 3 * gap27) / 4.0
    for i, (rtitle, rlinks) in enumerate(res_cols):
        rx27 = MARGIN_X + i * (rw27 + gap27)
        _, tf_rc = add_box(s, rx27, 1.40, rw27, 4.10, fill=PANEL, border=ACCENT if i == 3 else LINE, rounded=0.05, pad=(0.16, 0.18, 0.14, 0.14))
        pr0 = tf_rc.paragraphs[0]
        pr0.space_after = Pt(10)
        add_run(pr0, rtitle, size=14, color=ACCENT if i == 3 else TEXT, bold=True)
        for lbl, url in rlinks:
            p = tf_rc.add_paragraph()
            p.space_after = Pt(8)
            p.line_spacing = 1.18
            add_run(p, "•  ", size=9.2, color=ACCENT, bold=True)
            add_run(p, lbl, size=9.2, color=ACCENT, url=url)

    add_callout(
        s,
        MARGIN_X,
        5.72,
        CONTENT_W,
        0.92,
        [
            ("accent", "Close: "),
            "agents accelerate the flow. Developers remain responsible for the outcome.",
        ],
    )
    set_notes(
        s,
        "Lauren Tan was on the React team at Meta and is now at Cursor; she's a good counterweight to Pocock because she's running agents at much larger scale and still lands on verification and human responsibility.",
    )

    # =========================================================================
    # SLIDE 28: Questions
    # =========================================================================
    s = prs.slides.add_slide(blank)
    add_header(s, 28, "Questions", "Discuss", "Questions and discussion")

    qw_left = 5.65
    qw_right = CONTENT_W - qw_left - 0.28
    _, tf_ql = add_box(s, MARGIN_X, 1.48, qw_left, 5.10, fill=PANEL, border=LINE, rounded=0.05, pad=(0.24, 0.22, 0.22, 0.18))
    pql0 = tf_ql.paragraphs[0]
    pql0.space_after = Pt(12)
    add_run(pql0, "Discussion starters", size=17, color=TEXT, bold=True)
    for q_item in [
        "Where should reviewer counts land for each blast radius?",
        "What makes a ticket a good enough spec for an agent?",
        "Which skills should codex-setup ship next?",
        "Which telemetry checks would we trust as a gate?",
        "When, if ever, do we want agents that run without us?",
    ]:
        p = tf_ql.add_paragraph()
        p.space_after = Pt(12)
        p.line_spacing = 1.22
        add_run(p, "•  ", size=12, color=ACCENT, bold=True)
        add_run(p, q_item, size=12, color=MUTED)

    _, tf_qr = add_box(
        s,
        MARGIN_X + qw_left + 0.28,
        1.48,
        qw_right,
        5.10,
        fill=PANEL,
        border=ACCENT,
        border_pt=2.0,
        rounded=0.05,
        dashed=True,
        anchor=MSO_ANCHOR.MIDDLE,
    )
    pqr = tf_qr.paragraphs[0]
    pqr.alignment = PP_ALIGN.CENTER
    add_run(pqr, "Your questions", size=20, color=TEXT, bold=True)

    set_notes(
        s,
        "Lead with the reviewer-count question; it's the one with real decisions behind it. Capture answers as follow-on work items.",
    )

    for slide_obj in prs.slides:
        for shp in slide_obj.shapes:
            if shp.has_text_frame:
                for p in shp.text_frame.paragraphs:
                    if p.alignment is None:
                        p.alignment = PP_ALIGN.LEFT

    prs.save(out_path)
    print(f"Saved {len(prs.slides)} slides to {out_path}")


if __name__ == "__main__":
    import os
    import sys

    default_out = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "agentic-sdlc-deck.pptx"))
    out = sys.argv[1] if len(sys.argv) > 1 else default_out
    build_presentation(out)
