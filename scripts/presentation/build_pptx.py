"""Generate the Termite 6-minute final presentation (.pptx) from README assets."""

from __future__ import annotations

from pathlib import Path
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt


ROOT = Path(__file__).resolve().parents[2]
OUT_PATH = ROOT / "docs" / "presentation" / "Termite_Presentation.pptx"

# 16:9 widescreen dimensions
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

# Dark architectural theme + Termite heatmap palette
BG_DARK = RGBColor(0x11, 0x14, 0x18)
CARD_BG = RGBColor(0x1A, 0x1F, 0x26)
CARD_ALT = RGBColor(0x20, 0x26, 0x30)
BORDER = RGBColor(0x2E, 0x36, 0x44)
TEXT_MAIN = RGBColor(0xF4, 0xF6, 0xF8)
TEXT_MUTED = RGBColor(0x9A, 0xA5, 0xB4)
TEXT_DIM = RGBColor(0x6E, 0x7A, 0x8A)
BADGE_LIGHT = RGBColor(0xF0, 0xF2, 0xF5)

HM_BLUE = RGBColor(0x2B, 0x7A, 0xC9)
HM_GREEN = RGBColor(0x3E, 0xA8, 0x54)
HM_YELLOW = RGBColor(0xF2, 0xC1, 0x2E)
HM_RED = RGBColor(0xE0, 0x3C, 0x31)
HM_PURPLE = RGBColor(0xA3, 0x49, 0xE5)
HEATMAP_COLORS = [HM_BLUE, HM_GREEN, HM_YELLOW, HM_RED, HM_PURPLE]

FONT_NAME = "Segoe UI"


def set_bg(slide, color: RGBColor = BG_DARK) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_heatmap_bar(slide, top=Inches(0), height=Inches(0.07)) -> None:
    seg_w = SLIDE_W / len(HEATMAP_COLORS)
    for idx, col in enumerate(HEATMAP_COLORS):
        bar = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, seg_w * idx, top, seg_w + Inches(0.01), height
        )
        bar.fill.solid()
        bar.fill.fore_color.rgb = col
        bar.line.fill.background()


def add_rect(
    slide,
    left,
    top,
    width,
    height,
    fill_color: RGBColor = CARD_BG,
    border_color: RGBColor | None = BORDER,
    rounded: bool = True,
):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(shape_type, left, top, width, height)
    if rounded:
        shape.adjustments[0] = 0.04
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if border_color is not None:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(1.0)
    else:
        shape.line.fill.background()
    return shape


def add_text(
    slide,
    left,
    top,
    width,
    height,
    text: str,
    size: int = 14,
    color: RGBColor = TEXT_MAIN,
    bold: bool = False,
    italic: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = FONT_NAME
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.font.bold = bold
    run.font.italic = italic
    return box


def add_bullets(
    slide,
    left,
    top,
    width,
    height,
    items: list[tuple[str, str]],
    size: int = 13,
    space_after: int = 8,
):
    """Add bold-lead + muted-body bullet lines without raw bullet glyphs."""
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    for idx, (lead, body) in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        r1 = p.add_run()
        r1.text = lead + (" " if body else "")
        r1.font.name = FONT_NAME
        r1.font.size = Pt(size)
        r1.font.bold = True
        r1.font.color.rgb = TEXT_MAIN
        if body:
            r2 = p.add_run()
            r2.text = body
            r2.font.name = FONT_NAME
            r2.font.size = Pt(size)
            r2.font.color.rgb = TEXT_MUTED
    return box


def add_header(
    slide,
    kicker: str,
    title: str,
    slide_num: int,
    accent: RGBColor = HM_YELLOW,
) -> None:
    set_bg(slide)
    add_heatmap_bar(slide, top=Inches(0), height=Inches(0.05))
    add_text(
        slide,
        Inches(0.65),
        Inches(0.24),
        Inches(6.0),
        Inches(0.28),
        kicker.upper(),
        size=10,
        color=accent,
        bold=True,
    )
    add_text(
        slide,
        Inches(0.65),
        Inches(0.46),
        Inches(11.4),
        Inches(0.55),
        title,
        size=24,
        color=TEXT_MAIN,
        bold=True,
    )
    # Footer
    add_text(
        slide,
        Inches(0.65),
        Inches(7.12),
        Inches(6.0),
        Inches(0.26),
        "Termite · IAAC Computational Design 2026",
        size=9,
        color=TEXT_DIM,
    )
    add_text(
        slide,
        Inches(12.0),
        Inches(7.12),
        Inches(0.7),
        Inches(0.26),
        f"{slide_num} / 11",
        size=9,
        color=TEXT_DIM,
        align=PP_ALIGN.RIGHT,
    )


def add_image_fit(slide, rel_path: str, left, top, max_w, max_h):
    """Place an image/GIF centered inside (left, top, max_w, max_h) preserving aspect ratio."""
    full_path = ROOT / rel_path
    with Image.open(full_path) as im:
        iw, ih = im.size
    box_ratio = max_w / max_h
    img_ratio = iw / ih
    if img_ratio > box_ratio:
        w = max_w
        h = w / img_ratio
        x = left
        y = top + (max_h - h) / 2
    else:
        h = max_h
        w = h * img_ratio
        x = left + (max_w - w) / 2
        y = top
    return slide.shapes.add_picture(str(full_path), x, y, width=w, height=h)


def build_slide_1_title(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide)
    add_heatmap_bar(slide, top=Inches(0), height=Inches(0.08))

    # Subtle right-side hero panel for live_sync.gif
    hero_card = add_rect(
        slide, Inches(6.25), Inches(0.85), Inches(6.5), Inches(5.75), CARD_BG, BORDER
    )
    _ = hero_card
    add_text(
        slide,
        Inches(6.5),
        Inches(1.02),
        Inches(6.0),
        Inches(0.32),
        "LIVE RHINO  ↔  BLENDER SYNC",
        size=10,
        color=HM_YELLOW,
        bold=True,
    )
    add_image_fit(
        slide,
        "media/readme/live_sync.gif",
        Inches(6.45),
        Inches(1.42),
        Inches(6.1),
        Inches(2.35),
    )
    add_image_fit(
        slide,
        "media/readme/rhino_heatmap.png",
        Inches(6.45),
        Inches(3.92),
        Inches(6.1),
        Inches(2.35),
    )
    add_text(
        slide,
        Inches(6.5),
        Inches(6.3),
        Inches(6.0),
        Inches(0.25),
        "Real-time utilisation heatmap & rigid-body progressive collapse",
        size=10,
        color=TEXT_MUTED,
        align=PP_ALIGN.CENTER,
    )

    # Light circular badge so the dark-outlined termite logo pops cleanly
    badge = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(0.65), Inches(0.95), Inches(1.55), Inches(1.55)
    )
    badge.fill.solid()
    badge.fill.fore_color.rgb = BADGE_LIGHT
    badge.line.color.rgb = HM_RED
    badge.line.width = Pt(2.5)
    add_image_fit(
        slide,
        "media/logo/termite_512.png",
        Inches(0.77),
        Inches(1.07),
        Inches(1.31),
        Inches(1.31),
    )

    # Pill tag
    pill = add_rect(
        slide, Inches(2.4), Inches(1.42), Inches(3.35), Inches(0.36), CARD_ALT, BORDER
    )
    _ = pill
    add_text(
        slide,
        Inches(2.45),
        Inches(1.46),
        Inches(3.25),
        Inches(0.28),
        "GRASSHOPPER  ·  RHINO 8  ·  BLENDER",
        size=10,
        color=HM_BLUE,
        bold=True,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
    )

    # Main title
    add_text(
        slide,
        Inches(0.65),
        Inches(2.75),
        Inches(5.3),
        Inches(1.1),
        "Termite",
        size=58,
        color=TEXT_MAIN,
        bold=True,
    )
    add_text(
        slide,
        Inches(0.65),
        Inches(3.85),
        Inches(5.3),
        Inches(0.95),
        "See where your structure is stressed,\nand watch it fail.",
        size=22,
        color=HM_YELLOW,
        bold=True,
    )
    add_text(
        slide,
        Inches(0.65),
        Inches(4.85),
        Inches(5.25),
        Inches(0.95),
        "Early-stage concrete structural analysis & progressive collapse simulation for architects — directly on Grasshopper solids.",
        size=13,
        color=TEXT_MUTED,
    )

    # Metadata bar at bottom left
    add_rect(
        slide, Inches(0.65), Inches(6.05), Inches(5.25), Inches(0.55), CARD_BG, BORDER
    )
    add_text(
        slide,
        Inches(0.82),
        Inches(6.14),
        Inches(4.9),
        Inches(0.38),
        "Jerome Eid  &  Soumyajyoti Datta   ·   IAAC Computational Design   ·   9 Dec 2026",
        size=11,
        color=TEXT_MAIN,
        valign=MSO_ANCHOR.MIDDLE,
    )
    add_heatmap_bar(slide, top=Inches(7.43), height=Inches(0.07))


def build_slide_2_objectives(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(
        slide,
        "01 · Problem, Objectives & Goals",
        "Fast structural intuition before engineering sign-off",
        2,
        HM_BLUE,
    )

    # Left: Problem
    add_rect(slide, Inches(0.65), Inches(1.2), Inches(5.0), Inches(5.6), CARD_BG, BORDER)
    add_text(
        slide,
        Inches(0.9),
        Inches(1.4),
        Inches(4.5),
        Inches(0.35),
        "THE PROBLEM",
        size=12,
        color=HM_RED,
        bold=True,
    )
    add_bullets(
        slide,
        Inches(0.9),
        Inches(1.85),
        Inches(4.5),
        Inches(4.6),
        [
            ("Sized by eye early on:", "Architects pick slab thicknesses, column sizes, and spans without immediate structural feedback."),
            ("Feedback comes too late:", "Full finite-element workflows require clean analytical meshes, boundary conditions, and specialist setup."),
            ("Numbers don't show failure:", "A percentage table rarely conveys how removing one column triggers a progressive collapse."),
        ],
        size=14,
        space_after=14,
    )

    # Right: 4 Objectives cards
    goals = [
        (HM_BLUE, "1 · Instant Heatmap (~0.2 s)", "Drag Grasshopper sliders for storeys, spans, or slab thickness and watch element utilisation update live."),
        (HM_GREEN, "2 · Any Raw Solids", "Feed Breps, boxes, extrusions, or SubDs straight into Termite Building — no analytical meshing needed."),
        (HM_YELLOW, "3 · Progressive Collapse", "Remove a column or under-size a slab to see exactly what fails, in what order, and how it falls."),
        (HM_PURPLE, "4 · Live Rhino ↔ Blender Link", "Grasshopper runs the Eurocode 2 checks; hidden Blender simulates rigid-body physics without freezing Rhino."),
    ]
    card_h = Inches(1.28)
    gap = Inches(0.16)
    for idx, (col, heading, body) in enumerate(goals):
        y = Inches(1.2) + idx * (card_h + gap)
        add_rect(slide, Inches(5.95), y, Inches(6.73), card_h, CARD_BG, BORDER)
        bar = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(5.95), y, Inches(0.1), card_h
        )
        bar.fill.solid()
        bar.fill.fore_color.rgb = col
        bar.line.fill.background()
        add_text(
            slide,
            Inches(6.22),
            y + Inches(0.14),
            Inches(6.25),
            Inches(0.34),
            heading,
            size=15,
            color=TEXT_MAIN,
            bold=True,
        )
        add_text(
            slide,
            Inches(6.22),
            y + Inches(0.5),
            Inches(6.25),
            Inches(0.68),
            body,
            size=12,
            color=TEXT_MUTED,
        )


def build_slide_3_video(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(
        slide,
        "02 · Tool in Use (Explainer Video)",
        "Heatmap, column removal, collapse, and Blender sync (69 s)",
        3,
        HM_RED,
    )

    add_rect(slide, Inches(1.15), Inches(1.15), Inches(11.03), Inches(5.45), CARD_BG, BORDER)
    video_path = ROOT / "media" / "video" / "termite_explainer.mp4"
    poster_path = ROOT / "media" / "readme" / "rhino_heatmap.png"
    slide.shapes.add_movie(
        str(video_path),
        Inches(1.3),
        Inches(1.25),
        Inches(10.73),
        Inches(5.25),
        poster_frame_image=str(poster_path),
        mime_type="video/mp4",
    )
    add_text(
        slide,
        Inches(1.15),
        Inches(6.68),
        Inches(11.03),
        Inches(0.32),
        "Rendered directly by Blender from Termite's own structural analysis and rigid-body physics",
        size=11,
        color=TEXT_MUTED,
        align=PP_ALIGN.CENTER,
    )


def build_slide_4_workflow(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(
        slide,
        "03 · Interactive Workflow",
        "Design with sliders, remove an element, watch it fall",
        4,
        HM_GREEN,
    )

    cols = [
        (HM_BLUE, "1 · Design with sliders", "media/readme/rhino_design.gif", "Termite Frame builds the concrete frame; Termite Building analyses & colours it in ~0.2 s."),
        (HM_YELLOW, "2 · Remove an element", "media/readme/rhino_remove.gif", "Put an element ID into Remove. The slab above turns red/purple and Verdict lists the failure order."),
        (HM_RED, "3 · Let it fall", "media/readme/rhino_collapse.gif", "Switch Collapse on and drag Scrub (or Play). Blender physics runs in the background; Rhino stays responsive."),
    ]
    w = Inches(3.85)
    gap = Inches(0.24)
    for idx, (col, title, gif, desc) in enumerate(cols):
        x = Inches(0.65) + idx * (w + gap)
        add_rect(slide, x, Inches(1.2), w, Inches(5.6), CARD_BG, BORDER)
        add_text(
            slide,
            x + Inches(0.18),
            Inches(1.35),
            w - Inches(0.36),
            Inches(0.36),
            title,
            size=15,
            color=col,
            bold=True,
        )
        add_image_fit(
            slide,
            gif,
            x + Inches(0.16),
            Inches(1.8),
            w - Inches(0.32),
            Inches(3.45),
        )
        add_text(
            slide,
            x + Inches(0.18),
            Inches(5.38),
            w - Inches(0.36),
            Inches(1.25),
            desc,
            size=12,
            color=TEXT_MUTED,
        )


def build_slide_5_components(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(
        slide,
        "04 · Grasshopper Plugin & Blender Output",
        "Two components in the Termite tab + Live / Saved Blender",
        5,
        HM_YELLOW,
    )

    # Top: full GH definition
    add_rect(slide, Inches(0.65), Inches(1.15), Inches(12.03), Inches(2.5), CARD_BG, BORDER)
    add_image_fit(
        slide,
        "media/readme/gh_building_definition.png",
        Inches(0.8),
        Inches(1.25),
        Inches(11.73),
        Inches(2.3),
    )

    # Bottom left: 2 component cards
    comps = [
        ("Termite Frame", "media/readme/gh_frame_component.png", "Parametric concrete building:\nbays, spans, storeys, core walls"),
        ("Termite Building", "media/readme/gh_building_component.png", "Any solids -> load path ->\nheatmap -> progressive collapse"),
    ]
    cw = Inches(3.42)
    for idx, (cname, img, sub) in enumerate(comps):
        x = Inches(0.65) + idx * (cw + Inches(0.18))
        add_rect(slide, x, Inches(3.82), cw, Inches(3.05), CARD_BG, BORDER)
        add_image_fit(slide, img, x + Inches(0.16), Inches(3.92), Inches(1.45), Inches(2.85))
        add_text(
            slide,
            x + Inches(1.68),
            Inches(4.35),
            cw - Inches(1.82),
            Inches(0.4),
            cname,
            size=14,
            color=TEXT_MAIN,
            bold=True,
        )
        add_text(
            slide,
            x + Inches(1.68),
            Inches(4.82),
            cw - Inches(1.82),
            Inches(1.3),
            sub,
            size=11,
            color=TEXT_MUTED,
        )

    # Bottom right: Blender Open File GIF
    add_rect(slide, Inches(7.82), Inches(3.82), Inches(4.86), Inches(3.05), CARD_BG, BORDER)
    add_text(
        slide,
        Inches(8.0),
        Inches(3.92),
        Inches(4.5),
        Inches(0.3),
        "OPEN IN BLENDER  ·  READY TO RENDER",
        size=10,
        color=HM_PURPLE,
        bold=True,
    )
    add_image_fit(
        slide,
        "media/readme/blender_open_file.gif",
        Inches(7.96),
        Inches(4.25),
        Inches(4.58),
        Inches(2.18),
    )
    add_text(
        slide,
        Inches(8.0),
        Inches(6.46),
        Inches(4.5),
        Inches(0.35),
        "Saves .blend with keyframes, heatmap colours, camera & sun",
        size=10,
        color=TEXT_MUTED,
        align=PP_ALIGN.CENTER,
    )


def build_slide_6_architecture(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(
        slide,
        "05 · System Architecture",
        "Grasshopper decides what fails; Blender decides how it falls",
        6,
        HM_BLUE,
    )

    # Three architectural columns
    # 1. Rhino + GH
    add_rect(slide, Inches(0.65), Inches(1.2), Inches(4.2), Inches(4.5), CARD_BG, HM_BLUE)
    add_text(
        slide,
        Inches(0.85),
        Inches(1.35),
        Inches(3.8),
        Inches(0.35),
        "RHINO 8 + GRASSHOPPER (C#)",
        size=12,
        color=HM_BLUE,
        bold=True,
    )
    gh_boxes = [
        ("Termite Frame / Your Solids", "One solid per element"),
        ("Termite Building", "Recognise · Load path · EC2 checks"),
        ("Heatmap + Verdict (~0.2 s)", "Never needs Blender"),
        ("Collapse Plan + Scrub / Play", "Pieces, joints, break times"),
    ]
    for idx, (t, s) in enumerate(gh_boxes):
        y = Inches(1.82) + idx * Inches(0.92)
        add_rect(slide, Inches(0.85), y, Inches(3.8), Inches(0.78), CARD_ALT, BORDER)
        add_text(slide, Inches(1.0), y + Inches(0.1), Inches(3.5), Inches(0.3), t, size=12, bold=True)
        add_text(slide, Inches(1.0), y + Inches(0.4), Inches(3.5), Inches(0.3), s, size=10, color=TEXT_MUTED)

    # Arrow 1 -> 2
    add_text(
        slide,
        Inches(4.88),
        Inches(2.5),
        Inches(1.05),
        Inches(0.75),
        "JSON\nTCP :28770\n────────▶\n◀────────\nmotion/frame",
        size=9,
        color=HM_YELLOW,
        bold=True,
        align=PP_ALIGN.CENTER,
    )

    # 2. Hidden Blender
    add_rect(slide, Inches(5.96), Inches(1.2), Inches(3.15), Inches(4.5), CARD_BG, HM_RED)
    add_text(
        slide,
        Inches(6.14),
        Inches(1.35),
        Inches(2.8),
        Inches(0.35),
        "BLENDER, HIDDEN",
        size=12,
        color=HM_RED,
        bold=True,
    )
    add_text(
        slide,
        Inches(6.14),
        Inches(1.68),
        Inches(2.8),
        Inches(0.28),
        "Python + Bullet Physics",
        size=10,
        color=TEXT_MUTED,
    )
    bl_boxes = [
        ("Rigid Bodies", "~200 fractured pieces"),
        ("Breakable Joints", "Break at failure times;\nothers hold 3× load"),
        ("Gravity & Collisions", "Returns motion per piece\n(cached, not meshes)"),
    ]
    for idx, (t, s) in enumerate(bl_boxes):
        y = Inches(2.12) + idx * Inches(1.12)
        add_rect(slide, Inches(6.14), y, Inches(2.8), Inches(0.96), CARD_ALT, BORDER)
        add_text(slide, Inches(6.28), y + Inches(0.1), Inches(2.52), Inches(0.28), t, size=12, bold=True)
        add_text(slide, Inches(6.28), y + Inches(0.38), Inches(2.52), Inches(0.5), s, size=10, color=TEXT_MUTED)

    # Arrow 2 -> 3
    add_text(
        slide,
        Inches(9.14),
        Inches(2.55),
        Inches(0.95),
        Inches(0.8),
        "scene+frame\nTCP :28780\n────────▶",
        size=9,
        color=HM_GREEN,
        bold=True,
        align=PP_ALIGN.CENTER,
    )

    # 3. Blender Windows
    add_rect(slide, Inches(10.12), Inches(1.2), Inches(2.56), Inches(4.5), CARD_BG, HM_PURPLE)
    add_text(
        slide,
        Inches(10.28),
        Inches(1.35),
        Inches(2.24),
        Inches(0.35),
        "BLENDER WINDOWS",
        size=12,
        color=HM_PURPLE,
        bold=True,
    )
    add_rect(slide, Inches(10.28), Inches(1.85), Inches(2.24), Inches(1.45), CARD_ALT, BORDER)
    add_text(slide, Inches(10.4), Inches(1.96), Inches(2.0), Inches(0.3), "Live Blender", size=12, bold=True)
    add_text(slide, Inches(10.4), Inches(2.28), Inches(2.0), Inches(0.9), "Visible window that mirrors Rhino in sync on every Scrub/Play step.", size=10, color=TEXT_MUTED)

    add_rect(slide, Inches(10.28), Inches(3.52), Inches(2.24), Inches(1.45), CARD_ALT, BORDER)
    add_text(slide, Inches(10.4), Inches(3.63), Inches(2.0), Inches(0.3), "Open in Blender", size=12, bold=True)
    add_text(slide, Inches(10.4), Inches(3.95), Inches(2.0), Inches(0.9), "Exports .blend animation with keyframes, sun & camera.", size=10, color=TEXT_MUTED)

    # Bottom 3 key takeaways
    takeaways = [
        (HM_BLUE, "Zero Rhino Freeze", "Physics runs in a background Blender process; Scrub & Play read cached transforms."),
        (HM_GREEN, "Heatmap Always Instant", "Blender only starts when Collapse is switched on, then stays warm for the session."),
        (HM_YELLOW, "Motions, Not Meshes", "Only piece transforms travel back over TCP, keeping live scrubbing smooth."),
    ]
    tw = Inches(3.85)
    for idx, (col, head, body) in enumerate(takeaways):
        x = Inches(0.65) + idx * (tw + Inches(0.24))
        add_rect(slide, x, Inches(5.9), tw, Inches(1.0), CARD_BG, BORDER)
        add_text(slide, x + Inches(0.16), Inches(5.98), tw - Inches(0.32), Inches(0.28), head, size=12, color=col, bold=True)
        add_text(slide, x + Inches(0.16), Inches(6.28), tw - Inches(0.32), Inches(0.55), body, size=10, color=TEXT_MUTED)


def build_slide_7_method_validation(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(
        slide,
        "06 · Structural Method & Validation",
        "Top-down load path, Eurocode 2 checks, and benchmark accuracy",
        7,
        HM_GREEN,
    )

    # Left: 5-step analysis pipeline
    add_rect(slide, Inches(0.65), Inches(1.2), Inches(6.05), Inches(5.65), CARD_BG, BORDER)
    add_text(
        slide,
        Inches(0.88),
        Inches(1.36),
        Inches(5.6),
        Inches(0.32),
        "INSIDE THE ANALYSIS (TOP-DOWN PROGRESSIVE LOOP)",
        size=11,
        color=HM_BLUE,
        bold=True,
    )
    steps = [
        ("1 · Recognise", "Upright bounding box proportions classify posts (columns/walls) vs. plates (slabs/beams/blocks)."),
        ("2 · Contacts (3 cm)", "Elements within 3 cm touch; lower posts carry upper plates and columns passing slab undersides."),
        ("3 · Load Path & EC2", "Slabs solved as grillages on real supports; checked for bending, punching, crushing & buckling."),
        ("4 · Progressive Rounds", "Failed columns/walls are removed; broken slab zones are cut; re-analysed until nothing new fails."),
        ("5 · Collapse Plan", "Building cut into ~200 pieces; joints break at failure times while sound joints hold 3× load."),
    ]
    for idx, (s_title, s_body) in enumerate(steps):
        y = Inches(1.8) + idx * Inches(0.98)
        add_rect(slide, Inches(0.88), y, Inches(5.6), Inches(0.86), CARD_ALT, BORDER)
        add_text(slide, Inches(1.04), y + Inches(0.08), Inches(5.28), Inches(0.28), s_title, size=12, color=HM_YELLOW, bold=True)
        add_text(slide, Inches(1.04), y + Inches(0.36), Inches(5.28), Inches(0.44), s_body, size=11, color=TEXT_MUTED)

    # Right: Validation summary
    add_rect(slide, Inches(6.95), Inches(1.2), Inches(5.73), Inches(5.65), CARD_BG, BORDER)
    add_text(
        slide,
        Inches(7.18),
        Inches(1.36),
        Inches(5.3),
        Inches(0.32),
        "VALIDATION AGAINST HAND CALCS & PHYSICS",
        size=11,
        color=HM_GREEN,
        bold=True,
    )
    checks = [
        ("Beam strip vs. 5qL⁴/384EI & qL²/8", "0.00 % off"),
        ("Square plate vs. Navier solution", "2.2 % off"),
        ("3-storey equilibrium (reactions = loads)", "Exact"),
        ("Punching shear vs. EC2 6.4 hand calc", "129 % vs 130 %"),
        ("Same frame rotated 30°", "Identical"),
        ("Sound 4-storey building in physics", "Stands (16 mm sag)"),
        ("Column removed / soft storey", "Roof drops 11 m"),
    ]
    for idx, (chk, res) in enumerate(checks):
        y = Inches(1.82) + idx * Inches(0.7)
        row_bg = CARD_ALT if idx % 2 == 0 else CARD_BG
        add_rect(slide, Inches(7.18), y, Inches(5.28), Inches(0.58), row_bg, BORDER)
        add_text(slide, Inches(7.32), y + Inches(0.13), Inches(3.55), Inches(0.32), chk, size=11, color=TEXT_MAIN)
        add_text(slide, Inches(10.85), y + Inches(0.13), Inches(1.48), Inches(0.32), res, size=11, color=HM_GREEN, bold=True, align=PP_ALIGN.RIGHT)


def build_slide_8_gallery(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(
        slide,
        "07 · Failure Gallery",
        "Four ways to bring the same 4-storey building down",
        8,
        HM_PURPLE,
    )

    items = [
        ("Corner column removed", "Slab #12 bending 335 %  ·  31/51 fail in 7 rounds", "media/readme/gallery_corner_column.gif", HM_RED),
        ("Core wall removed", "Slab #12 bending 380 %  ·  36/51 fail in 8 rounds", "media/readme/gallery_core_wall.gif", HM_PURPLE),
        ("Slabs too thin (18 cm)", "Roof punches at column 159 %  ·  36/52 fail in 2 rounds", "media/readme/gallery_thin_slabs.gif", HM_YELLOW),
        ("Columns too slender (22 cm)", "Column #4 crushed 301 %  ·  41/52 fail in 8 rounds", "media/readme/gallery_slender_columns.gif", HM_BLUE),
    ]
    cw = Inches(5.85)
    ch = Inches(2.75)
    for idx, (title, sub, gif, col) in enumerate(items):
        r = idx // 2
        c = idx % 2
        x = Inches(0.65) + c * (cw + Inches(0.33))
        y = Inches(1.18) + r * (ch + Inches(0.2))
        add_rect(slide, x, y, cw, ch, CARD_BG, BORDER)
        add_image_fit(slide, gif, x + Inches(0.16), y + Inches(0.16), Inches(3.55), ch - Inches(0.32))
        add_text(slide, x + Inches(3.82), y + Inches(0.45), Inches(1.88), Inches(0.65), title, size=14, color=col, bold=True)
        add_text(slide, x + Inches(3.82), y + Inches(1.2), Inches(1.88), Inches(1.2), sub, size=12, color=TEXT_MUTED)


def build_slide_9_heatmap(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(
        slide,
        "08 · The Heatmap",
        "Grillage solver reveals punching shear around columns",
        9,
        HM_YELLOW,
    )

    # Heatmap legend strip
    legend = [
        (HM_BLUE, "< 50 %"),
        (HM_GREEN, "< 80 %"),
        (HM_YELLOW, "< 100 %"),
        (HM_RED, "At capacity"),
        (HM_PURPLE, "Fails"),
    ]
    lw = Inches(2.28)
    for idx, (col, lbl) in enumerate(legend):
        x = Inches(0.65) + idx * (lw + Inches(0.15))
        box = add_rect(slide, x, Inches(1.15), lw, Inches(0.42), CARD_BG, col)
        _ = box
        add_text(slide, x, Inches(1.21), lw, Inches(0.3), lbl, size=11, color=col, bold=True, align=PP_ALIGN.CENTER)

    # Left: 4-storey building heatmap
    add_rect(slide, Inches(0.65), Inches(1.75), Inches(7.1), Inches(5.1), CARD_BG, BORDER)
    add_text(slide, Inches(0.85), Inches(1.9), Inches(6.7), Inches(0.32), "4-storey demo building: punching around columns, stands at 91 %", size=12, color=TEXT_MAIN, bold=True)
    add_image_fit(slide, "media/readme/rhino_heatmap.png", Inches(0.82), Inches(2.3), Inches(6.76), Inches(4.05))
    add_text(slide, Inches(0.85), Inches(6.42), Inches(6.7), Inches(0.32), "Each slab is solved as a grillage on its real supports", size=11, color=TEXT_MUTED, align=PP_ALIGN.CENTER)

    # Right: 3 slab heatmap examples stacked
    examples = [
        ("Sound slab, 28 cm", "media/screenshots/heatmap_sound_8x6_t28_6col.png"),
        ("Punching at columns, 25 cm", "media/screenshots/heatmap_9x6_t25_6col_punching.png"),
        ("Slab too thin, 15 cm", "media/screenshots/heatmap_thin_slab_12x10_t15_4col.png"),
    ]
    eh = Inches(1.6)
    for idx, (lbl, img) in enumerate(examples):
        y = Inches(1.75) + idx * (eh + Inches(0.15))
        add_rect(slide, Inches(7.95), y, Inches(4.73), eh, CARD_BG, BORDER)
        add_image_fit(slide, img, Inches(8.08), y + Inches(0.12), Inches(2.25), eh - Inches(0.24))
        add_text(slide, Inches(10.45), y + Inches(0.45), Inches(2.1), Inches(0.75), lbl, size=12, color=TEXT_MAIN, bold=True)


def build_slide_10_limits_next(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(
        slide,
        "09 · Limits & Next Steps",
        "Clear engineering boundaries and where Termite goes next",
        10,
        HM_RED,
    )

    # Left: Limits
    add_rect(slide, Inches(0.65), Inches(1.2), Inches(6.25), Inches(5.65), CARD_BG, BORDER)
    add_text(slide, Inches(0.88), Inches(1.36), Inches(5.8), Inches(0.32), "TOOL LIMITS", size=12, color=HM_RED, bold=True)
    limits = [
        ("Pre-design tool only:", "Linear-elastic grillage with uncracked stiffness; a structural engineer must verify the design."),
        ("Boxes & 3 cm contacts:", "Elements are analysed as upright bounding boxes and must touch within 3 cm to transfer load."),
        ("Gravity loads only:", "No wind, earthquake, foundations, or EC1-1-7 robustness ties (so removals trigger dramatic collapse)."),
        ("Simplified checks:", "Covers slab bending/punching & column compression/buckling; omits one-way shear, fire, and cracking."),
        ("Illustrative collapse:", "Shows where it fails and roughly how it falls; Windows Rhino 8 + Blender 4.2+ required."),
    ]
    add_bullets(slide, Inches(0.88), Inches(1.8), Inches(5.8), Inches(4.85), limits, size=12, space_after=12)

    # Right: Next Steps
    add_rect(slide, Inches(7.15), Inches(1.2), Inches(5.53), Inches(5.65), CARD_BG, BORDER)
    add_text(slide, Inches(7.38), Inches(1.36), Inches(5.1), Inches(0.32), "NEXT STEPS", size=12, color=HM_GREEN, bold=True)
    next_steps = [
        ("Robustness ties & lateral loads:", "Add EC1-1-7 tie forces plus wind and seismic load cases."),
        ("Openings & arbitrary shapes:", "Support slab openings and oriented/non-orthogonal bounding boxes."),
        ("More material presets:", "Extend beyond concrete (EC2) to steel and timber early-stage checks."),
        ("Package & release:", "Publish to Rhino Package Manager (Yak) and Food4Rhino."),
    ]
    add_bullets(slide, Inches(7.38), Inches(1.8), Inches(5.1), Inches(4.85), next_steps, size=13, space_after=16)


def build_slide_11_closing(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide)
    add_heatmap_bar(slide, top=Inches(0), height=Inches(0.08))

    badge = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(5.84), Inches(0.9), Inches(1.65), Inches(1.65)
    )
    badge.fill.solid()
    badge.fill.fore_color.rgb = BADGE_LIGHT
    badge.line.color.rgb = HM_RED
    badge.line.width = Pt(2.5)
    add_image_fit(slide, "media/logo/termite_512.png", Inches(5.96), Inches(1.02), Inches(1.41), Inches(1.41))

    add_text(slide, Inches(1.0), Inches(2.85), Inches(11.333), Inches(0.9), "Thank you", size=48, color=TEXT_MAIN, bold=True, align=PP_ALIGN.CENTER)
    add_text(slide, Inches(1.5), Inches(3.8), Inches(10.333), Inches(0.55), "Termite — See where your structure is stressed, and watch it fail.", size=18, color=HM_YELLOW, bold=True, align=PP_ALIGN.CENTER)

    add_rect(slide, Inches(2.65), Inches(4.65), Inches(8.03), Inches(1.65), CARD_BG, BORDER)
    add_text(slide, Inches(2.9), Inches(4.82), Inches(7.53), Inches(0.4), "Jerome Eid  &  Soumyajyoti Datta", size=18, color=TEXT_MAIN, bold=True, align=PP_ALIGN.CENTER)
    add_text(slide, Inches(2.9), Inches(5.26), Inches(7.53), Inches(0.35), "IAAC · Master in Advanced Computation for Architecture & Design · 9 December 2026", size=12, color=TEXT_MUTED, align=PP_ALIGN.CENTER)
    add_text(slide, Inches(2.9), Inches(5.68), Inches(7.53), Inches(0.38), "github.com/iaac-maai/Termite", size=14, color=HM_BLUE, bold=True, align=PP_ALIGN.CENTER)

    add_heatmap_bar(slide, top=Inches(7.42), height=Inches(0.08))


def main() -> None:
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    build_slide_1_title(prs)
    build_slide_2_objectives(prs)
    build_slide_3_video(prs)
    build_slide_4_workflow(prs)
    build_slide_5_components(prs)
    build_slide_6_architecture(prs)
    build_slide_7_method_validation(prs)
    build_slide_8_gallery(prs)
    build_slide_9_heatmap(prs)
    build_slide_10_limits_next(prs)
    build_slide_11_closing(prs)

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(OUT_PATH))
    print(f"Saved {OUT_PATH} ({len(prs.slides)} slides)")


if __name__ == "__main__":
    main()
