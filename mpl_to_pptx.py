"""
mpl_to_pptx.py
--------------
Export Matplotlib figures to PowerPoint (.pptx) as a single grouped object containing:
  1. Pure vector SVG plot geometry (axes, ticks, curves, markers, legend symbols).
  2. Unified, multi-character PowerPoint text boxes for all labels that inherit the
     parent presentation's theme font, font size, and text color.

Requirements:
    pip install matplotlib python-pptx numpy
"""

from __future__ import annotations

import io
import os
import re
import types
from typing import Optional, Tuple, Union

import matplotlib.pyplot as plt
from matplotlib.colors import to_rgb
from matplotlib.figure import Figure
import numpy as np
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.oxml import parse_xml
from pptx.util import Inches, Pt

__all__ = ["save_figure_to_pptx"]

_SUPERSCRIPTS = str.maketrans("0123456789+-−=()ni", "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁻⁼⁽⁾ⁿⁱ")
_SUBSCRIPTS = str.maketrans(
    "0123456789+-−=()aehijklmnoprstuvx",
    "₀₁₂₃₄₅₆₇₈₉₊₋₋₌₍₎ₐₑₕᵢⱼₖₗₘₙₒₚᵣₛₜᵤᵥₓ",
)


def _clean_mpl_text(raw: str) -> str:
    """Convert Matplotlib text/mathtext into a clean single-string label."""
    s = re.sub(r"\\mathdefault\{([^}]*)\}", r"\1", raw)
    s = re.sub(r"\^\{([^}]*)\}", lambda m: m.group(1).translate(_SUPERSCRIPTS), s)
    s = re.sub(r"\^([0-9+-−])", lambda m: m.group(1).translate(_SUPERSCRIPTS), s)
    s = re.sub(r"_\{([^}]*)\}", lambda m: m.group(1).translate(_SUBSCRIPTS), s)
    s = re.sub(r"_([0-9+-−])", lambda m: m.group(1).translate(_SUBSCRIPTS), s)
    return s.replace("$", "").strip()


def _mpl_to_rgb(color) -> RGBColor:
    r, g, b = [int(round(c * 255)) for c in to_rgb(color)]
    return RGBColor(r, g, b)


def _add_svg_picture(
    container_shapes,
    slide_part,
    svg_bytes: bytes,
    png_bytes: bytes,
    left,
    top,
    width,
    height,
):
    """Embed a true vector SVG inside a PowerPoint slide/group with a PNG fallback."""
    pic = container_shapes.add_picture(
        io.BytesIO(png_bytes), left, top, width=width, height=height
    )

    existing_names = {p.partname for p in slide_part.package.iter_parts()}
    idx = 1
    while f"/ppt/media/plot_vector_{idx}.svg" in existing_names:
        idx += 1

    svg_part = Part(
        PackURI(f"/ppt/media/plot_vector_{idx}.svg"),
        "image/svg+xml",
        slide_part.package,
        blob=svg_bytes,
    )
    svg_rid = slide_part.relate_to(svg_part, RT.IMAGE)

    blip = pic._element.blipFill.blip
    ext_lst = parse_xml(
        f'<a:extLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        f'  <a:ext uri="{{96DAC541-7B7A-43D3-8B79-37D633B846F1}}">'
        f'    <asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main"'
        f'                  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
        f'                  r:embed="{svg_rid}"/>'
        f'  </a:ext>'
        f'</a:extLst>'
    )
    blip.append(ext_lst)
    return pic


def _collect_rendered_text_artists(fig: Figure):
    """Gather only the Matplotlib Text artists actually rendered inside the figure."""
    artists = [t for t in fig.texts if t.get_visible()]
    for ax in fig.axes:
        xmin, xmax = sorted(ax.get_xlim())
        ymin, ymax = sorted(ax.get_ylim())

        for t in (ax.title, ax._left_title, ax._right_title, ax.xaxis.label, ax.yaxis.label):
            if t.get_visible():
                artists.append(t)

        for tick in list(ax.xaxis.get_major_ticks()) + list(ax.xaxis.get_minor_ticks()):
            if xmin <= tick.get_loc() <= xmax:
                if tick.label1.get_visible():
                    artists.append(tick.label1)
                if tick.label2.get_visible():
                    artists.append(tick.label2)

        for tick in list(ax.yaxis.get_major_ticks()) + list(ax.yaxis.get_minor_ticks()):
            if ymin <= tick.get_loc() <= ymax:
                if tick.label1.get_visible():
                    artists.append(tick.label1)
                if tick.label2.get_visible():
                    artists.append(tick.label2)

        leg = ax.get_legend()
        if leg and leg.get_visible():
            artists.extend(t for t in leg.get_texts() if t.get_visible())

        artists.extend(t for t in ax.texts if t.get_visible())

    unique, seen = [], set()
    for a in artists:
        if id(a) not in seen:
            seen.add(id(a))
            unique.append(a)
    return unique


def save_figure_to_pptx(
    fig: Optional[Union[Figure, types.ModuleType, str, os.PathLike]] = None,
    output_pptx: Union[str, os.PathLike] = "figure.pptx",
    parent_pptx: Optional[Union[str, os.PathLike]] = None,
    inherit_theme: bool = True,
    group_figure: bool = True,
    slide_index: Optional[int] = None,
    position: Optional[Tuple[float, float]] = None,
    font_name: Optional[str] = None,
    font_size_pt: Optional[float] = None,
) -> str:
    """
    Export a Matplotlib figure to PowerPoint (.pptx) with a vector SVG plot layer
    and unified, editable text boxes.
    """
    if isinstance(fig, (str, os.PathLike)):
        output_pptx = fig
        fig = plt.gcf()
    elif isinstance(fig, types.ModuleType) and hasattr(fig, "gcf"):
        fig = fig.gcf()
    elif fig is None:
        fig = plt.gcf()

    if not hasattr(fig, "canvas"):
        raise TypeError(
            f"Expected a matplotlib Figure, file path, or pyplot module, got {type(fig).__name__}."
        )

    if not fig.axes and not fig.texts:
        raise ValueError(
            "The Matplotlib figure is empty. If you used plt.plot(...), make sure to call "
            "save_figure_to_pptx(...) BEFORE plt.show()."
        )

    output_pptx = str(output_pptx)
    out_dir = os.path.dirname(output_pptx)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    fig.canvas.draw()
    renderer = fig.canvas.get_renderer()
    fig_w_in, fig_h_in = fig.get_size_inches()
    dpi = fig.dpi

    # 1. Measure all rendered text elements before hiding them
    text_items = []
    for txt in _collect_rendered_text_artists(fig):
        clean_str = _clean_mpl_text(txt.get_text())
        if not clean_str:
            continue
        bbox = txt.get_window_extent(renderer=renderer)
        if not np.isfinite(bbox.x0) or bbox.width <= 0 or bbox.height <= 0:
            continue

        align = {"left": PP_ALIGN.LEFT, "right": PP_ALIGN.RIGHT}.get(
            txt.get_ha(), PP_ALIGN.CENTER
        )
        text_items.append(
            {
                "text": clean_str,
                "bbox": bbox,
                "align": align,
                "fontsize": txt.get_fontsize(),
                "color": _mpl_to_rgb(txt.get_color()),
                "bold": txt.get_weight() in ("bold", "heavy", "black", 700, 800, 900),
                "rotation": txt.get_rotation(),
            }
        )

    # 2. Hide all text temporarily and export pure vector SVG (+ 300 DPI PNG fallback)
    all_texts = [t for t in fig.findobj(plt.Text) if t.get_visible()]
    try:
        for t in all_texts:
            t.set_visible(False)

        svg_buf = io.BytesIO()
        fig.savefig(svg_buf, format="svg", transparent=True)
        svg_bytes = svg_buf.getvalue()

        png_buf = io.BytesIO()
        fig.savefig(png_buf, format="png", dpi=300, transparent=True)
        png_bytes = png_buf.getvalue()
    finally:
        for t in all_texts:
            t.set_visible(True)

    # 3. Open parent presentation if supplied, otherwise create a standalone .pptx
    if parent_pptx and os.path.exists(parent_pptx):
        prs = Presentation(str(parent_pptx))
        if slide_index is not None:
            slide = prs.slides[slide_index]
        else:
            blank_layout = next(
                (layout for layout in prs.slide_layouts if len(layout.placeholders) == 0),
                prs.slide_layouts[-1],
            )
            slide = prs.slides.add_slide(blank_layout)

        if position is not None:
            offset_x_in, offset_y_in = position
        else:
            offset_x_in = max(0.0, (prs.slide_width.inches - fig_w_in) / 2.0)
            offset_y_in = max(0.0, (prs.slide_height.inches - fig_h_in) / 2.0)
    else:
        prs = Presentation()
        prs.slide_width = Inches(fig_w_in)
        prs.slide_height = Inches(fig_h_in)
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        offset_x_in, offset_y_in = position if position is not None else (0.0, 0.0)

    target_shapes = slide.shapes.add_group_shape().shapes if group_figure else slide.shapes

    # Layer 1: Pure vector SVG plot background
    _add_svg_picture(
        target_shapes,
        slide.part,
        svg_bytes,
        png_bytes,
        Inches(offset_x_in),
        Inches(offset_y_in),
        Inches(fig_w_in),
        Inches(fig_h_in),
    )

    # Layer 2: Unified text boxes
    for item in text_items:
        bbox = item["bbox"]
        pad_x = max(24.0, bbox.width * 0.35)
        pad_y = 6.0

        if item["align"] == PP_ALIGN.RIGHT:
            x1 = min(fig_w_in * dpi, bbox.x1 + 4.0)
            w_px = bbox.width + pad_x
            x0 = max(0, x1 - w_px)
        elif item["align"] == PP_ALIGN.LEFT:
            x0 = max(0, bbox.x0 - 4.0)
            w_px = bbox.width + pad_x
        else:
            w_px = bbox.width + pad_x
            x0 = max(0, (bbox.x0 + bbox.x1) / 2.0 - w_px / 2.0)

        h_px = bbox.height + pad_y
        y1 = min(fig_h_in * dpi, bbox.y1 + pad_y / 2.0)

        tb = target_shapes.add_textbox(
            Inches(offset_x_in + x0 / dpi),
            Inches(offset_y_in + fig_h_in - (y1 / dpi)),
            Inches(w_px / dpi),
            Inches(h_px / dpi),
        )
        tf = tb.text_frame
        tf.word_wrap = False
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE

        p = tf.paragraphs[0]
        p.alignment = item["align"]
        run = p.add_run()
        run.text = item["text"]

        if not inherit_theme:
            run.font.size = Pt(font_size_pt if font_size_pt is not None else item["fontsize"])
            run.font.color.rgb = item["color"]
            if font_name:
                run.font.name = font_name
            if item["bold"]:
                run.font.bold = True

        if item["rotation"]:
            tb.rotation = -item["rotation"]

    prs.save(output_pptx)
    return output_pptx