"""
Live native shape, textbox, line, table, chart, slide-cloning, and batch-builder tools
using PowerPoint COM automation (Windows only).

Every element created by these tools is a 100% native, clickable, editable PowerPoint
COM object (Shape, TextBox, Table, Connector/Line, Chart) — never a flattened image.
"""
import json
import sys
import time
from typing import Any, Dict, List, Optional

from core import ppt_com
from .live_format_tools import apply_shape_arrange, apply_shape_effects


# MsoAutoShapeType mapping
AUTO_SHAPE_MAP: Dict[str, int] = {
    "rectangle": 1,            # msoShapeRectangle
    "rect": 1,
    "parallelogram": 2,        # msoShapeParallelogram
    "trapezoid": 3,            # msoShapeTrapezoid
    "diamond": 4,              # msoShapeDiamond
    "rounded_rectangle": 5,    # msoShapeRoundedRectangle
    "round_rect": 5,
    "pill": 5,                 # msoShapeRoundedRectangle + adjustment 0.5
    "octagon": 6,              # msoShapeOctagon
    "triangle": 7,             # msoShapeIsoscelesTriangle
    "right_triangle": 8,       # msoShapeRightTriangle
    "oval": 9,                 # msoShapeOval
    "circle": 9,
    "ellipse": 9,
    "hexagon": 10,             # msoShapeHexagon
    "cross": 11,               # msoShapeCross
    "pentagon": 51,            # msoShapeRegularPentagon
    "block_pentagon": 56,      # msoShapePentagon (home-plate arrow)
    "chevron": 52,             # msoShapeChevron
    "donut": 18,               # msoShapeDonut
    "arc": 25,                 # msoShapeArc
    "right_arrow": 33,         # msoShapeRightArrow
    "left_arrow": 34,          # msoShapeLeftArrow
    "up_arrow": 35,            # msoShapeUpArrow
    "down_arrow": 36,          # msoShapeDownArrow
    "left_right_arrow": 37,    # msoShapeLeftRightArrow
    "uturn_arrow": 42,         # msoShapeUTurnArrow
    "bent_arrow": 41,          # msoShapeBentArrow
    "callout": 105,            # msoShapeRectangularCallout
    "rounded_callout": 106,    # msoShapeRoundedRectangularCallout
    "oval_callout": 107,       # msoShapeOvalCallout
    "star": 12,                # msoShape5pointStar
    "snip_round_rect": 155,    # msoShapeSnip1Rectangle / modern card
    "top_rounded_rect": 152,   # msoShapeRound2SameRectangle (top corners rounded)
}

ALIGN_MAP: Dict[str, int] = {
    "left": 1,       # ppAlignLeft
    "center": 2,     # ppAlignCenter
    "right": 3,      # ppAlignRight
    "justify": 4,    # ppAlignJustify
}

VALIGN_MAP: Dict[str, int] = {
    "top": 1,        # msoAnchorTop
    "middle": 3,     # msoAnchorMiddle
    "center": 3,
    "bottom": 4,     # msoAnchorBottom
}

DASH_MAP: Dict[str, int] = {
    "solid": 1,
    "square_dot": 2,
    "dot": 3,
    "dash": 4,
    "dash_dot": 5,
    "long_dash": 7,
    "long_dash_dot": 8,
}

ARROW_STYLE_MAP: Dict[str, int] = {
    "none": 1,       # msoArrowheadNone
    "triangle": 2,   # msoArrowheadTriangle
    "open": 3,       # msoArrowheadOpen
    "stealth": 4,    # msoArrowheadStealth
    "diamond": 5,    # msoArrowheadDiamond
    "oval": 6,       # msoArrowheadOval
}

ARROW_SIZE_MAP: Dict[str, int] = {
    "narrow": 1,
    "short": 1,
    "small": 1,
    "medium": 2,
    "wide": 3,
    "long": 3,
    "large": 3,
}

CHART_TYPE_MAP: Dict[str, int] = {
    "column": 51,              # xlColumnClustered
    "clustered_column": 51,
    "stacked_column": 52,      # xlColumnStacked
    "stacked_column_100": 53,  # xlColumnStacked100
    "bar": 57,                 # xlBarClustered
    "clustered_bar": 57,
    "stacked_bar": 58,         # xlBarStacked
    "stacked_bar_100": 59,     # xlBarStacked100
    "line": 4,                 # xlLine
    "line_markers": 65,        # xlLineMarkers
    "pie": 5,                  # xlPie
    "doughnut": -4120,         # xlDoughnut
    "area": 1,                 # xlArea
    "stacked_area": 76,        # xlAreaStacked
}


def _hex_to_rgb_int(hex_color: str) -> int:
    """Convert '#RRGGBB' to COM BGR integer (r + g<<8 + b<<16)."""
    h = hex_color.strip().lstrip("#")
    if len(h) == 3:
        h = "".join(c * 2 for c in h)
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return r + (g << 8) + (b << 16)


def _rgb_int_to_hex(rgb_val: int) -> str:
    """Convert COM BGR integer back to '#RRGGBB'."""
    val = int(rgb_val) & 0xFFFFFF
    r = val & 0xFF
    g = (val >> 8) & 0xFF
    b = (val >> 16) & 0xFF
    return f"#{r:02X}{g:02X}{b:02X}"


def _norm_text(s: str) -> str:
    """Normalize newlines to PowerPoint paragraph breaks (\\r), preserving soft breaks (\\v)."""
    return s.replace("\r\n", "\r").replace("\n", "\r")


def _utf16_len(s: str) -> int:
    """Return UTF-16 code unit count for VBA/COM TextRange.Characters(start, length)."""
    return len(s.encode("utf-16-le")) // 2


def _find_shape(slide, shape_index: Optional[int] = None, shape_name: Optional[str] = None):
    """Resolve shape on slide by name or 1-based index."""
    if shape_name:
        for i in range(1, slide.Shapes.Count + 1):
            sh = slide.Shapes(i)
            if sh.Name == shape_name:
                return sh
        avail = [slide.Shapes(i).Name for i in range(1, slide.Shapes.Count + 1)]
        raise ValueError(f"Shape '{shape_name}' not found. Available: {avail}")
    if shape_index is not None:
        if shape_index < 1 or shape_index > slide.Shapes.Count:
            raise ValueError(f"shape_index {shape_index} out of range (1-{slide.Shapes.Count})")
        return slide.Shapes(shape_index)
    raise ValueError("Provide either shape_index or shape_name")


def _apply_fill_and_line(
    shape,
    fill_color: Optional[str] = None,
    fill_transparency: Optional[float] = None,
    gradient: Optional[Dict[str, Any]] = None,
    line_color: Optional[str] = None,
    line_weight: Optional[float] = None,
    line_dash: Optional[str] = None,
    shadow: Optional[Any] = None,
):
    """Apply fill, gradient, outline, and shadow cleanly to a COM Shape."""
    if gradient:
        c1 = gradient.get("color1", "#0D2B4E")
        c2 = gradient.get("color2", "#0B5EA8")
        direction = str(gradient.get("direction", "horizontal")).lower()
        # In Office MsoGradientStyle: 1 = Horizontal bands (top->bottom), 2 = Vertical bands (left->right), 3 = DiagonalUp
        style_map = {
            "vertical": 1,
            "top_to_bottom": 1,
            "horizontal": 2,
            "left_to_right": 2,
            "diagonal_up": 3,
            "diagonal_down": 4,
        }
        g_style = style_map.get(direction, 2)
        shape.Fill.Visible = -1
        shape.Fill.TwoColorGradient(g_style, 1)
        shape.Fill.ForeColor.RGB = _hex_to_rgb_int(c1)
        shape.Fill.BackColor.RGB = _hex_to_rgb_int(c2)
        if fill_transparency is not None:
            shape.Fill.Transparency = float(fill_transparency)
    elif fill_color is not None:
        if fill_color.lower() in ("none", "transparent", ""):
            shape.Fill.Visible = 0
        else:
            shape.Fill.Visible = -1
            shape.Fill.Solid()
            shape.Fill.ForeColor.RGB = _hex_to_rgb_int(fill_color)
            if fill_transparency is not None:
                shape.Fill.Transparency = float(fill_transparency)

    if line_color is not None:
        if line_color.lower() in ("none", "transparent", ""):
            shape.Line.Visible = 0
        else:
            shape.Line.Visible = -1
            shape.Line.ForeColor.RGB = _hex_to_rgb_int(line_color)
            if line_weight is not None:
                shape.Line.Weight = float(line_weight)
            if line_dash is not None:
                shape.Line.DashStyle = DASH_MAP.get(line_dash.lower(), 1)
    elif line_weight is not None:
        if float(line_weight) <= 0:
            shape.Line.Visible = 0
        else:
            shape.Line.Visible = -1
            shape.Line.Weight = float(line_weight)
            if line_dash is not None:
                shape.Line.DashStyle = DASH_MAP.get(line_dash.lower(), 1)

    if shadow:
        s = shape.Shadow
        if isinstance(shadow, bool):
            s.Visible = -1
            s.Blur = 6.0
            s.OffsetX = 0.0
            s.OffsetY = 2.0
            s.ForeColor.RGB = _hex_to_rgb_int("#0D2B4E")
            s.Transparency = 0.88
        elif isinstance(shadow, dict):
            s.Visible = -1 if shadow.get("visible", True) else 0
            if "blur" in shadow:
                s.Blur = float(shadow["blur"])
            if "offset_x" in shadow:
                s.OffsetX = float(shadow["offset_x"])
            if "offset_y" in shadow:
                s.OffsetY = float(shadow["offset_y"])
            if "color" in shadow:
                s.ForeColor.RGB = _hex_to_rgb_int(shadow["color"])
            if "transparency" in shadow:
                s.Transparency = float(shadow["transparency"])


def _apply_text_and_style(
    shape,
    text: Optional[str] = None,
    runs: Optional[List[Dict[str, Any]]] = None,
    font_name: Optional[str] = "Segoe UI",
    font_size: Optional[float] = None,
    font_color: Optional[str] = None,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
    underline: Optional[bool] = None,
    align: Optional[str] = None,
    valign: Optional[str] = None,
    margins: Optional[List[float]] = None,
    word_wrap: Optional[bool] = True,
    auto_size: Optional[str] = "none",
    line_spacing: Optional[float] = None,
    space_before: Optional[float] = None,
    space_after: Optional[float] = None,
):
    """Apply rich multi-run or plain text and paragraph/frame settings to a COM Shape."""
    if not shape.HasTextFrame:
        return

    tf = shape.TextFrame
    if word_wrap is not None:
        tf.WordWrap = -1 if word_wrap else 0

    if auto_size is not None:
        amap = {"none": 0, "fit_shape": 1}
        if auto_size.lower() in amap:
            tf.AutoSize = amap[auto_size.lower()]
        elif auto_size.lower() == "fit_text":
            try:
                shape.TextFrame2.AutoSize = 2  # msoAutoSizeTextToFitShape
            except Exception:
                tf.AutoSize = 0

    if margins is not None:
        if isinstance(margins, (int, float)):
            m = float(margins)
            tf.MarginLeft = tf.MarginTop = tf.MarginRight = tf.MarginBottom = m
        elif len(margins) == 4:
            tf.MarginLeft = float(margins[0])
            tf.MarginTop = float(margins[1])
            tf.MarginRight = float(margins[2])
            tf.MarginBottom = float(margins[3])
        elif len(margins) == 2:
            tf.MarginLeft = tf.MarginRight = float(margins[0])
            tf.MarginTop = tf.MarginBottom = float(margins[1])

    if valign is not None:
        va = VALIGN_MAP.get(valign.lower(), 3)
        tf.VerticalAnchor = va
        try:
            shape.TextFrame2.VerticalAnchor = va
        except Exception:
            pass

    tr = tf.TextRange

    # Populate text content first
    norm_runs: List[Dict[str, Any]] = []
    if runs:
        pieces = []
        for r in runs:
            seg = _norm_text(str(r.get("text", "")))
            pieces.append(seg)
            norm_runs.append({**r, "_seg": seg})
        tr.Text = "".join(pieces)
    elif text is not None:
        tr.Text = _norm_text(text)

    # Apply base font & paragraph formatting
    if font_name:
        tr.Font.Name = font_name
    if font_size is not None:
        tr.Font.Size = float(font_size)
    if font_color is not None:
        tr.Font.Color.RGB = _hex_to_rgb_int(font_color)
    if bold is not None:
        tr.Font.Bold = -1 if bold else 0
    if italic is not None:
        tr.Font.Italic = -1 if italic else 0
    if underline is not None:
        tr.Font.Underline = -1 if underline else 0

    pf = tr.ParagraphFormat
    if align is not None:
        pf.Alignment = ALIGN_MAP.get(align.lower(), 1)
    if line_spacing is not None:
        pf.LineRuleWithin = -1  # msoTrue (multiples of lines)
        pf.SpaceWithin = float(line_spacing)
    if space_before is not None:
        pf.LineRuleBefore = 0   # points
        pf.SpaceBefore = float(space_before)
    if space_after is not None:
        pf.LineRuleAfter = 0    # points
        pf.SpaceAfter = float(space_after)

    # Apply per-run overrides via UTF-16 1-based character ranges
    if norm_runs:
        pos = 1
        for r in norm_runs:
            seg = r["_seg"]
            ulen = _utf16_len(seg)
            if ulen > 0:
                ch = tr.Characters(pos, ulen)
                if r.get("font") or r.get("font_name"):
                    ch.Font.Name = r.get("font") or r.get("font_name")
                if r.get("size") is not None or r.get("font_size") is not None:
                    sz = r.get("size") if r.get("size") is not None else r.get("font_size")
                    ch.Font.Size = float(sz)
                if r.get("color") or r.get("font_color"):
                    col = r.get("color") or r.get("font_color")
                    ch.Font.Color.RGB = _hex_to_rgb_int(col)
                if r.get("bold") is not None:
                    ch.Font.Bold = -1 if r["bold"] else 0
                if r.get("italic") is not None:
                    ch.Font.Italic = -1 if r["italic"] else 0
                if r.get("underline") is not None:
                    ch.Font.Underline = -1 if r["underline"] else 0
                if r.get("align"):
                    ch.ParagraphFormat.Alignment = ALIGN_MAP.get(str(r["align"]).lower(), 1)
                pos += ulen


def _apply_corner_radius(
    shape,
    shape_type_key: str,
    width: float,
    height: float,
    corner_radius: Optional[float] = None,
    corner_radius_pt: Optional[float] = None,
):
    """Adjust rounded corner radius safely via shape.Adjustments(1)."""
    try:
        if shape.Adjustments.Count < 1:
            return
        if corner_radius_pt is not None:
            min_dim = max(1.0, min(float(width), float(height)))
            ratio = min(0.5, max(0.0, float(corner_radius_pt) / min_dim))
            shape.Adjustments.Item(1)  # test access
            shape.Adjustments[1] = ratio
        elif corner_radius is not None:
            ratio = min(0.5, max(0.0, float(corner_radius)))
            shape.Adjustments[1] = ratio
        elif shape_type_key == "pill":
            shape.Adjustments[1] = 0.5
    except Exception:
        try:
            # pywin32 sometimes uses SetItem or callable setter via _oleobj_
            if corner_radius_pt is not None:
                min_dim = max(1.0, min(float(width), float(height)))
                ratio = min(0.5, max(0.0, float(corner_radius_pt) / min_dim))
            elif corner_radius is not None:
                ratio = min(0.5, max(0.0, float(corner_radius)))
            elif shape_type_key == "pill":
                ratio = 0.5
            else:
                return
            import pythoncom
            shape.Adjustments._oleobj_.InvokeTypes(
                0, 0, pythoncom.DISPATCH_PROPERTYPUT, (24, 0), ((3, 1), (4, 1)), 1, ratio
            )
        except Exception:
            pass


def _create_shape_on_slide(slide, spec: Dict[str, Any]) -> Dict[str, Any]:
    """Internal helper to add a native AutoShape from a dict spec."""
    st_raw = spec.get("shape_type", "rounded_rectangle")
    if isinstance(st_raw, int):
        mso_type = st_raw
        st_key = str(st_raw)
    else:
        st_key = str(st_raw).lower().strip()
        if st_key not in AUTO_SHAPE_MAP:
            raise ValueError(f"Unknown shape_type '{st_raw}'. Supported: {list(AUTO_SHAPE_MAP.keys())}")
        mso_type = AUTO_SHAPE_MAP[st_key]

    left = float(spec["left"])
    top = float(spec["top"])
    width = float(spec["width"])
    height = float(spec["height"])

    sh = slide.Shapes.AddShape(mso_type, left, top, width, height)
    if spec.get("name"):
        sh.Name = str(spec["name"])
    if spec.get("rotation") is not None:
        sh.Rotation = float(spec["rotation"])

    # Default clean borderless fill if neither line_color nor line_weight given
    line_color = spec.get("line_color", "none")
    fill_color = spec.get("fill_color", "#F3F6FA" if not spec.get("gradient") else None)

    _apply_corner_radius(
        sh,
        st_key,
        width,
        height,
        corner_radius=spec.get("corner_radius"),
        corner_radius_pt=spec.get("corner_radius_pt"),
    )

    _apply_fill_and_line(
        sh,
        fill_color=fill_color,
        fill_transparency=spec.get("fill_transparency"),
        gradient=spec.get("gradient"),
        line_color=line_color,
        line_weight=spec.get("line_weight"),
        line_dash=spec.get("line_dash"),
        shadow=spec.get("shadow"),
    )

    has_text = spec.get("text") is not None or spec.get("runs") is not None
    if has_text or sh.HasTextFrame:
        default_margins = spec.get("margins", [6, 3, 6, 3] if height >= 24 else [4, 1, 4, 1])
        _apply_text_and_style(
            sh,
            text=spec.get("text"),
            runs=spec.get("runs"),
            font_name=spec.get("font_name", "Segoe UI"),
            font_size=spec.get("font_size", 11),
            font_color=spec.get("font_color", "#0D2B4E"),
            bold=spec.get("bold"),
            italic=spec.get("italic"),
            underline=spec.get("underline"),
            align=spec.get("align", "center"),
            valign=spec.get("valign", "middle"),
            margins=default_margins,
            word_wrap=spec.get("word_wrap", True),
            auto_size=spec.get("auto_size", "none"),
            line_spacing=spec.get("line_spacing"),
            space_before=spec.get("space_before"),
            space_after=spec.get("space_after"),
        )

    return {
        "shape_index": sh.ZOrderPosition,
        "shape_name": sh.Name,
        "left": float(sh.Left),
        "top": float(sh.Top),
        "width": float(sh.Width),
        "height": float(sh.Height),
    }


def _create_textbox_on_slide(slide, spec: Dict[str, Any]) -> Dict[str, Any]:
    """Internal helper to add a native TextBox from a dict spec."""
    left = float(spec["left"])
    top = float(spec["top"])
    width = float(spec["width"])
    height = float(spec["height"])

    # msoTextOrientationHorizontal = 1
    sh = slide.Shapes.AddTextbox(1, left, top, width, height)
    if spec.get("name"):
        sh.Name = str(spec["name"])
    if spec.get("rotation") is not None:
        sh.Rotation = float(spec["rotation"])

    _apply_fill_and_line(
        sh,
        fill_color=spec.get("fill_color", "none"),
        fill_transparency=spec.get("fill_transparency"),
        gradient=spec.get("gradient"),
        line_color=spec.get("line_color", "none"),
        line_weight=spec.get("line_weight"),
        line_dash=spec.get("line_dash"),
        shadow=spec.get("shadow"),
    )

    _apply_text_and_style(
        sh,
        text=spec.get("text", ""),
        runs=spec.get("runs"),
        font_name=spec.get("font_name", "Segoe UI"),
        font_size=spec.get("font_size", 11),
        font_color=spec.get("font_color", "#162B44"),
        bold=spec.get("bold"),
        italic=spec.get("italic"),
        underline=spec.get("underline"),
        align=spec.get("align", "left"),
        valign=spec.get("valign", "top"),
        margins=spec.get("margins", [0, 0, 0, 0]),
        word_wrap=spec.get("word_wrap", True),
        auto_size=spec.get("auto_size", "none"),
        line_spacing=spec.get("line_spacing"),
        space_before=spec.get("space_before"),
        space_after=spec.get("space_after"),
    )
    # Re-enforce height/width after disabling AutoSize
    if spec.get("auto_size", "none") == "none":
        sh.Width = width
        sh.Height = height

    return {
        "shape_index": sh.ZOrderPosition,
        "shape_name": sh.Name,
        "left": float(sh.Left),
        "top": float(sh.Top),
        "width": float(sh.Width),
        "height": float(sh.Height),
    }


def _create_line_on_slide(slide, spec: Dict[str, Any]) -> Dict[str, Any]:
    """Internal helper to add a native Line / Arrow from a dict spec."""
    bx = float(spec["begin_x"])
    by = float(spec["begin_y"])
    ex = float(spec["end_x"])
    ey = float(spec["end_y"])

    sh = slide.Shapes.AddLine(bx, by, ex, ey)
    if spec.get("name"):
        sh.Name = str(spec["name"])

    ln = sh.Line
    ln.Visible = -1
    ln.ForeColor.RGB = _hex_to_rgb_int(spec.get("color", "#64748B"))
    ln.Weight = float(spec.get("weight", 1.5))
    if spec.get("dash_style"):
        ln.DashStyle = DASH_MAP.get(str(spec["dash_style"]).lower(), 1)
    if spec.get("transparency") is not None:
        ln.Transparency = float(spec["transparency"])

    if spec.get("start_arrow"):
        ln.BeginArrowheadStyle = ARROW_STYLE_MAP.get(str(spec["start_arrow"]).lower(), 1)
        sz = ARROW_SIZE_MAP.get(str(spec.get("arrow_size", "medium")).lower(), 2)
        ln.BeginArrowheadLength = sz
        ln.BeginArrowheadWidth = sz

    if spec.get("end_arrow"):
        ln.EndArrowheadStyle = ARROW_STYLE_MAP.get(str(spec["end_arrow"]).lower(), 1)
        sz = ARROW_SIZE_MAP.get(str(spec.get("arrow_size", "medium")).lower(), 2)
        ln.EndArrowheadLength = sz
        ln.EndArrowheadWidth = sz

    return {
        "shape_index": sh.ZOrderPosition,
        "shape_name": sh.Name,
    }


def _create_table_on_slide(slide, spec: Dict[str, Any]) -> Dict[str, Any]:
    """Internal helper to add & style a native PowerPoint Table."""
    data = spec.get("data") or []
    rows = int(spec.get("rows") or len(data) or 2)
    cols = int(spec.get("cols") or (len(data[0]) if data and data[0] else 2))
    left = float(spec["left"])
    top = float(spec["top"])
    width = float(spec["width"])
    height = float(spec["height"])

    sh = slide.Shapes.AddTable(rows, cols, left, top, width, height)
    if spec.get("name"):
        sh.Name = str(spec["name"])

    tbl = sh.Table

    col_widths = spec.get("col_widths")
    if col_widths:
        for ci, cw in enumerate(col_widths, start=1):
            if ci <= cols and cw is not None:
                tbl.Columns(ci).Width = float(cw)

    row_heights = spec.get("row_heights")
    if row_heights:
        for ri, rh in enumerate(row_heights, start=1):
            if ri <= rows and rh is not None:
                tbl.Rows(ri).Height = float(rh)

    font_name = spec.get("font_name", "Segoe UI")
    font_size = float(spec.get("font_size", 9.5))
    header_font_size = float(spec.get("header_font_size", font_size))
    font_color = spec.get("font_color", "#162B44")
    header_fill = spec.get("header_fill", "#0D2B4E")
    header_font_color = spec.get("header_font_color", "#FFFFFF")
    row_fill = spec.get("row_fill", "#FFFFFF")
    alt_row_fill = spec.get("alt_row_fill", "#F3F6FA")
    border_color = spec.get("border_color", "#DCE5F0")
    border_weight = float(spec.get("border_weight", 0.5))
    default_align = ALIGN_MAP.get(str(spec.get("align", "center")).lower(), 2)
    default_valign = VALIGN_MAP.get(str(spec.get("valign", "middle")).lower(), 3)
    cm = spec.get("cell_margins", [4, 2, 4, 2])

    for r in range(1, rows + 1):
        is_hdr = (r == 1 and spec.get("has_header", True))
        bg = header_fill if is_hdr else (row_fill if r % 2 == 0 else alt_row_fill)
        fg = header_font_color if is_hdr else font_color
        fsz = header_font_size if is_hdr else font_size

        for c in range(1, cols + 1):
            cell = tbl.Cell(r, c)
            csh = cell.Shape
            if bg and bg.lower() != "none":
                csh.Fill.Visible = -1
                csh.Fill.Solid()
                csh.Fill.ForeColor.RGB = _hex_to_rgb_int(bg)
            # Borders (1=top, 2=left, 3=bottom, 4=right)
            if border_color:
                for b_idx in (1, 2, 3, 4):
                    try:
                        bdr = cell.Borders(b_idx)
                        if border_color.lower() == "none" or border_weight <= 0:
                            bdr.Visible = 0
                        else:
                            bdr.Visible = -1
                            bdr.ForeColor.RGB = _hex_to_rgb_int(border_color)
                            bdr.Weight = border_weight
                    except Exception:
                        pass

            tf = csh.TextFrame
            tf.MarginLeft, tf.MarginTop, tf.MarginRight, tf.MarginBottom = (
                float(cm[0]), float(cm[1]), float(cm[2]), float(cm[3])
            )
            tf.VerticalAnchor = default_valign
            try:
                csh.TextFrame2.VerticalAnchor = default_valign
            except Exception:
                pass

            val_str = ""
            if r - 1 < len(data) and c - 1 < len(data[r - 1]) and data[r - 1][c - 1] is not None:
                val_str = _norm_text(str(data[r - 1][c - 1]))
            tr = tf.TextRange
            tr.Text = val_str
            tr.Font.Name = font_name
            tr.Font.Size = fsz
            tr.Font.Color.RGB = _hex_to_rgb_int(fg)
            tr.Font.Bold = -1 if is_hdr else 0
            tr.ParagraphFormat.Alignment = default_align

    # Apply per-cell custom styles (e.g., colored status badges inside table cells)
    for cs in spec.get("cell_styles") or []:
        r = int(cs["row"])
        c = int(cs["col"])
        if 1 <= r <= rows and 1 <= c <= cols:
            cell = tbl.Cell(r, c)
            csh = cell.Shape
            if cs.get("fill_color"):
                csh.Fill.Visible = -1
                csh.Fill.Solid()
                csh.Fill.ForeColor.RGB = _hex_to_rgb_int(cs["fill_color"])
            tr = csh.TextFrame.TextRange
            if cs.get("text") is not None:
                tr.Text = _norm_text(str(cs["text"]))
            if cs.get("font_color"):
                tr.Font.Color.RGB = _hex_to_rgb_int(cs["font_color"])
            if cs.get("font_size") is not None:
                tr.Font.Size = float(cs["font_size"])
            if cs.get("bold") is not None:
                tr.Font.Bold = -1 if cs["bold"] else 0
            if cs.get("italic") is not None:
                tr.Font.Italic = -1 if cs["italic"] else 0
            if cs.get("align"):
                tr.ParagraphFormat.Alignment = ALIGN_MAP.get(str(cs["align"]).lower(), 2)

    return {
        "shape_index": sh.ZOrderPosition,
        "shape_name": sh.Name,
        "rows": rows,
        "cols": cols,
    }


def _excel_col_letter(n: int) -> str:
    """Convert 1-based column index to Excel column letters (e.g. 1 -> 'A', 27 -> 'AA')."""
    letters = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def _copy_shapes_to_slide(
    pres,
    source_slide_index: int,
    target_slide,
    shape_names: Optional[List[str]] = None,
    shape_indices: Optional[List[int]] = None,
    attempts: int = 3,
    delay: float = 0.05,
) -> List[str]:
    """Copy shapes from *source_slide_index* onto *target_slide*, retrying transient paste errors."""
    if source_slide_index < 1 or source_slide_index > pres.Slides.Count:
        raise ValueError(f"source_slide_index {source_slide_index} out of range (1-{pres.Slides.Count})")
    src = pres.Slides(source_slide_index)

    picked = []
    if shape_names:
        name_set = set(shape_names)
        for i in range(1, src.Shapes.Count + 1):
            if src.Shapes(i).Name in name_set:
                picked.append(src.Shapes(i))
    elif shape_indices:
        for idx in shape_indices:
            if 1 <= int(idx) <= src.Shapes.Count:
                picked.append(src.Shapes(int(idx)))
    else:
        raise ValueError("Provide shape_names or shape_indices")

    pasted_names: List[str] = []
    for sh in picked:
        orig_left, orig_top, orig_name = float(sh.Left), float(sh.Top), sh.Name
        pasted_range = None
        last_err = None
        for attempt in range(attempts):
            try:
                sh.Copy()
                pasted_range = target_slide.Shapes.Paste()
                break
            except Exception as err:
                last_err = err
                if attempt < attempts - 1:
                    time.sleep(delay)
        if pasted_range is None:
            raise last_err
        psh = pasted_range.Item(1)
        psh.Left = orig_left
        psh.Top = orig_top
        try:
            psh.Name = orig_name
        except Exception:
            pass
        pasted_names.append(psh.Name)
    return pasted_names


def _create_chart_on_slide(slide, spec: Dict[str, Any]) -> Dict[str, Any]:
    """Internal helper to add a native editable PowerPoint Chart with embedded Excel data."""
    left = float(spec["left"])
    top = float(spec["top"])
    width = float(spec["width"])
    height = float(spec["height"])
    categories = spec.get("categories") or []
    series = spec.get("series") or []
    chart_type = str(spec.get("chart_type", "column"))
    title = spec.get("title")
    has_legend = bool(spec.get("has_legend", True))
    show_data_labels = bool(spec.get("show_data_labels", True))
    name = spec.get("name")

    xl_type = CHART_TYPE_MAP.get(chart_type.lower(), 51)
    sh = slide.Shapes.AddChart2(-1, xl_type, left, top, width, height)
    if name:
        sh.Name = str(name)

    chart = sh.Chart
    cd = chart.ChartData
    cd.Activate()
    wb = cd.Workbook
    try:
        try:
            wb.Application.Visible = False
        except Exception:
            pass
        ws = wb.Worksheets(1)
        ws.Cells.Clear()

        # Header row
        ws.Cells(1, 1).Value = "Kategori"
        for s_idx, s in enumerate(series, start=2):
            ws.Cells(1, s_idx).Value = str(s.get("name", f"Series {s_idx - 1}"))

        # Data rows
        for r_idx, cat in enumerate(categories, start=2):
            ws.Cells(r_idx, 1).Value = str(cat)
            for s_idx, s in enumerate(series, start=2):
                vals = s.get("values") or []
                v = vals[r_idx - 2] if (r_idx - 2) < len(vals) else 0
                ws.Cells(r_idx, s_idx).Value = v

        last_row = len(categories) + 1
        last_col = max(1, len(series) + 1)
        col_letter = _excel_col_letter(last_col)
        chart.SetSourceData(f"='{ws.Name}'!$A$1:${col_letter}${last_row}")
    finally:
        try:
            wb.Close(True)
        except Exception:
            pass

    if title:
        chart.HasTitle = True
        chart.ChartTitle.Text = str(title)
    else:
        chart.HasTitle = False

    chart.HasLegend = has_legend

    for idx, s in enumerate(series, start=1):
        try:
            ser = chart.SeriesCollection(idx)
            if show_data_labels:
                ser.HasDataLabels = True
            if s.get("color"):
                ser.Format.Fill.ForeColor.RGB = _hex_to_rgb_int(s["color"])
        except Exception:
            pass

    return {
        "shape_index": int(sh.ZOrderPosition),
        "shape_name": sh.Name,
        "chart_type": chart_type,
        "series_count": len(series),
        "categories_count": len(categories),
    }


def register_live_builder_tools(app):
    """Register 13 native editable COM slide-building tools with FastMCP."""

    # ------------------------------------------------------------------
    # 1. ppt_live_get_shape_details
    # ------------------------------------------------------------------
    @app.tool()
    @ppt_com.offload_com
    async def ppt_live_get_shape_details(
        slide_index: int,
        shape_index: Optional[int] = None,
        shape_name: Optional[str] = None,
        filename: Optional[str] = None,
    ) -> str:
        """[Windows only] Inspect full visual styling DNA of a shape (or all shapes) on a slide:
        auto_shape_type, corner adjustments, fill RGB, line RGB/weight, font name/size/color/bold,
        alignment, margins, and per-run text styling. Use this to replicate existing slide styles accurately.

        Args:
            slide_index: 1-based slide index.
            shape_index: 1-based shape index. If both shape_index and shape_name are None, inspects all shapes.
            shape_name: Exact shape name.
            filename: Presentation filename (basename). None = active presentation.
        """
        if sys.platform != "win32":
            return json.dumps({"error": "Live tools are only available on Windows"})
        try:
            ppt = ppt_com.get_ppt_app()
            pres = ppt_com.find_presentation(ppt, filename)
            if slide_index < 1 or slide_index > pres.Slides.Count:
                return json.dumps({"error": f"slide_index {slide_index} out of range (1-{pres.Slides.Count})"})

            slide = pres.Slides(slide_index)
            targets = []
            if shape_index is None and shape_name is None:
                targets = [slide.Shapes(i) for i in range(1, slide.Shapes.Count + 1)]
            else:
                targets = [_find_shape(slide, shape_index=shape_index, shape_name=shape_name)]

            out = []
            for sh in targets:
                item: Dict[str, Any] = {
                    "index": int(sh.ZOrderPosition),
                    "name": sh.Name,
                    "type": int(sh.Type),
                    "left": round(float(sh.Left), 2),
                    "top": round(float(sh.Top), 2),
                    "width": round(float(sh.Width), 2),
                    "height": round(float(sh.Height), 2),
                    "rotation": round(float(sh.Rotation), 2),
                }
                try:
                    item["auto_shape_type"] = int(sh.AutoShapeType)
                except Exception:
                    pass
                try:
                    if sh.Adjustments.Count > 0:
                        item["adjustments"] = [round(float(sh.Adjustments.Item(k)), 4)
                                               for k in range(1, sh.Adjustments.Count + 1)]
                except Exception:
                    pass
                try:
                    item["fill"] = {
                        "visible": bool(sh.Fill.Visible),
                        "type": int(sh.Fill.Type),
                        "fore_color": _rgb_int_to_hex(sh.Fill.ForeColor.RGB) if sh.Fill.Visible else None,
                        "transparency": round(float(sh.Fill.Transparency), 3) if sh.Fill.Visible else None,
                    }
                except Exception:
                    pass
                try:
                    item["line"] = {
                        "visible": bool(sh.Line.Visible),
                        "color": _rgb_int_to_hex(sh.Line.ForeColor.RGB) if sh.Line.Visible else None,
                        "weight": round(float(sh.Line.Weight), 2) if sh.Line.Visible else 0,
                    }
                except Exception:
                    pass
                if sh.HasTextFrame:
                    try:
                        tf = sh.TextFrame
                        tr = tf.TextRange
                        item["text_style"] = {
                            "text": tr.Text,
                            "font_name": tr.Font.Name,
                            "font_size": float(tr.Font.Size) if tr.Font.Size else None,
                            "font_color": _rgb_int_to_hex(tr.Font.Color.RGB),
                            "bold": bool(tr.Font.Bold),
                            "italic": bool(tr.Font.Italic),
                            "alignment": int(tr.ParagraphFormat.Alignment),
                            "vertical_anchor": int(tf.VerticalAnchor),
                            "margins": [
                                round(float(tf.MarginLeft), 2),
                                round(float(tf.MarginTop), 2),
                                round(float(tf.MarginRight), 2),
                                round(float(tf.MarginBottom), 2),
                            ],
                        }
                    except Exception:
                        pass
                out.append(item)

            return json.dumps({
                "slide_index": slide_index,
                "count": len(out),
                "shapes": out[0] if len(out) == 1 else out,
            }, ensure_ascii=False)
        except Exception as e:
            return json.dumps({"error": ppt_com.describe_error(e)})

    # ------------------------------------------------------------------
    # 2. ppt_live_duplicate_slide
    # ------------------------------------------------------------------
    @app.tool()
    @ppt_com.offload_com
    async def ppt_live_duplicate_slide(
        slide_index: int,
        target_position: Optional[int] = None,
        filename: Optional[str] = None,
    ) -> str:
        """[Windows only] Duplicate an existing slide in-place or move the clone to target_position.
        Preserves 100% of the slide's CustomLayout, theme background, BI logos, decorative vectors,
        and editable shapes — ideal as a starting canvas before clearing old content with ppt_live_delete_shapes.

        Args:
            slide_index: 1-based index of the source slide to duplicate.
            target_position: 1-based position to move the new slide to (e.g., 1 for opening slide).
            filename: Presentation filename (basename). None = active presentation.
        """
        if sys.platform != "win32":
            return json.dumps({"error": "Live tools are only available on Windows"})
        try:
            ppt = ppt_com.get_ppt_app()
            pres = ppt_com.find_presentation(ppt, filename)
            if slide_index < 1 or slide_index > pres.Slides.Count:
                return json.dumps({"error": f"slide_index {slide_index} out of range (1-{pres.Slides.Count})"})

            dup_range = pres.Slides(slide_index).Duplicate()
            new_slide = dup_range.Item(1)
            if target_position is not None:
                pos = max(1, min(pres.Slides.Count, int(target_position)))
                new_slide.MoveTo(pos)

            return json.dumps({
                "new_slide_index": int(new_slide.SlideIndex),
                "shape_count": int(new_slide.Shapes.Count),
                "total_slides": int(pres.Slides.Count),
            }, ensure_ascii=False)
        except Exception as e:
            return json.dumps({"error": ppt_com.describe_error(e)})

    # ------------------------------------------------------------------
    # 3. ppt_live_delete_shapes
    # ------------------------------------------------------------------
    @app.tool()
    @ppt_com.offload_com
    async def ppt_live_delete_shapes(
        slide_index: int,
        shape_names: Optional[List[str]] = None,
        shape_indices: Optional[List[int]] = None,
        keep_names: Optional[List[str]] = None,
        filename: Optional[str] = None,
    ) -> str:
        """[Windows only] Delete specific shapes on a slide, or clear all shapes EXCEPT keep_names.
        Deletes safely in reverse index order.

        Args:
            slide_index: 1-based slide index.
            shape_names: List of exact shape names to delete.
            shape_indices: List of 1-based shape indices to delete.
            keep_names: If provided, deletes ALL shapes on the slide EXCEPT those whose Name is in keep_names.
            filename: Presentation filename (basename). None = active presentation.
        """
        if sys.platform != "win32":
            return json.dumps({"error": "Live tools are only available on Windows"})
        try:
            ppt = ppt_com.get_ppt_app()
            pres = ppt_com.find_presentation(ppt, filename)
            if slide_index < 1 or slide_index > pres.Slides.Count:
                return json.dumps({"error": f"slide_index {slide_index} out of range (1-{pres.Slides.Count})"})

            slide = pres.Slides(slide_index)
            to_delete_indices = set()

            if keep_names is not None:
                keep_set = set(keep_names)
                for i in range(1, slide.Shapes.Count + 1):
                    if slide.Shapes(i).Name not in keep_set:
                        to_delete_indices.add(i)
            else:
                if shape_indices:
                    for idx in shape_indices:
                        if 1 <= int(idx) <= slide.Shapes.Count:
                            to_delete_indices.add(int(idx))
                if shape_names:
                    target_names = set(shape_names)
                    for i in range(1, slide.Shapes.Count + 1):
                        if slide.Shapes(i).Name in target_names:
                            to_delete_indices.add(i)

            deleted = []
            for idx in sorted(to_delete_indices, reverse=True):
                nm = slide.Shapes(idx).Name
                slide.Shapes(idx).Delete()
                deleted.append(nm)

            return json.dumps({
                "slide_index": slide_index,
                "deleted_count": len(deleted),
                "deleted_shapes": list(reversed(deleted)),
                "remaining_shapes": int(slide.Shapes.Count),
            }, ensure_ascii=False)
        except Exception as e:
            return json.dumps({"error": ppt_com.describe_error(e)})

    # ------------------------------------------------------------------
    # 4. ppt_live_copy_shapes
    # ------------------------------------------------------------------
    @app.tool()
    @ppt_com.offload_com
    async def ppt_live_copy_shapes(
        source_slide_index: int,
        target_slide_index: int,
        shape_names: Optional[List[str]] = None,
        shape_indices: Optional[List[int]] = None,
        filename: Optional[str] = None,
    ) -> str:
        """[Windows only] Copy native editable shapes (e.g. logos, decorative accents, styled headers)
        from source_slide_index onto target_slide_index while preserving exact Left/Top coordinates.

        Args:
            source_slide_index: 1-based source slide index.
            target_slide_index: 1-based target slide index.
            shape_names: List of shape names on source slide to copy.
            shape_indices: List of 1-based shape indices on source slide to copy.
            filename: Presentation filename (basename). None = active presentation.
        """
        if sys.platform != "win32":
            return json.dumps({"error": "Live tools are only available on Windows"})
        try:
            ppt = ppt_com.get_ppt_app()
            pres = ppt_com.find_presentation(ppt, filename)
            if target_slide_index < 1 or target_slide_index > pres.Slides.Count:
                return json.dumps({"error": f"target_slide_index {target_slide_index} out of range (1-{pres.Slides.Count})"})
            dst = pres.Slides(target_slide_index)
            pasted_names = _copy_shapes_to_slide(
                pres,
                source_slide_index,
                dst,
                shape_names=shape_names,
                shape_indices=shape_indices,
            )

            return json.dumps({
                "source_slide_index": source_slide_index,
                "target_slide_index": target_slide_index,
                "copied_count": len(pasted_names),
                "copied_shapes": pasted_names,
            }, ensure_ascii=False)
        except Exception as e:
            return json.dumps({"error": ppt_com.describe_error(e)})

    # ------------------------------------------------------------------
    # 5. ppt_live_add_shape
    # ------------------------------------------------------------------
    @app.tool()
    @ppt_com.offload_com
    async def ppt_live_add_shape(
        slide_index: int,
        left: float,
        top: float,
        width: float,
        height: float,
        shape_type: str = "rounded_rectangle",
        text: Optional[str] = None,
        runs: Optional[List[Dict[str, Any]]] = None,
        fill_color: Optional[str] = "#F3F6FA",
        fill_transparency: Optional[float] = None,
        gradient: Optional[Dict[str, Any]] = None,
        line_color: Optional[str] = "none",
        line_weight: Optional[float] = 1.0,
        line_dash: Optional[str] = None,
        corner_radius_pt: Optional[float] = None,
        corner_radius: Optional[float] = None,
        font_name: str = "Segoe UI",
        font_size: float = 11.0,
        font_color: str = "#0D2B4E",
        bold: Optional[bool] = None,
        italic: Optional[bool] = None,
        align: str = "center",
        valign: str = "middle",
        margins: Optional[List[float]] = None,
        word_wrap: bool = True,
        line_spacing: Optional[float] = None,
        shadow: Optional[Any] = None,
        rotation: Optional[float] = None,
        name: Optional[str] = None,
        filename: Optional[str] = None,
    ) -> str:
        """[Windows only] Add a 100% native, editable PowerPoint AutoShape to a live slide.

        Args:
            slide_index: 1-based slide index.
            left: Left position in points (slide is typically 960x540 pt).
            top: Top position in points.
            width: Width in points.
            height: Height in points.
            shape_type: rectangle, rounded_rectangle, pill, oval, diamond, chevron, pentagon,
                        block_pentagon, right_arrow, left_arrow, up_arrow, down_arrow, triangle,
                        parallelogram, trapezoid, hexagon, octagon, callout, rounded_callout, star.
            text: Plain text inside the shape (use \\n for paragraph breaks).
            runs: Optional rich-text segments: [{"text": "...", "bold": True, "color": "#0B5EA8", "size": 12}].
            fill_color: "#RRGGBB" or "none".
            fill_transparency: 0.0 (opaque) to 1.0 (transparent).
            gradient: Optional {"color1": "#163A63", "color2": "#1F558C", "direction": "horizontal"|"vertical"}.
            line_color: "#RRGGBB" or "none".
            line_weight: Outline thickness in points.
            line_dash: solid, dash, dot, dash_dot.
            corner_radius_pt: Exact corner radius in points (e.g. 8.0 for cards, auto-normalized to shape size!).
            corner_radius: Raw PowerPoint adjustment ratio 0.0 to 0.5 (0.5 = full pill).
            font_name: Font family (default "Segoe UI").
            font_size: Font size in points.
            font_color: "#RRGGBB".
            bold: Bold text.
            italic: Italic text.
            align: left, center, right, justify.
            valign: top, middle, bottom.
            margins: [left, top, right, bottom] padding in points.
            word_wrap: Enable text wrapping inside shape.
            line_spacing: Line spacing multiplier (e.g. 1.15).
            shadow: True for subtle card shadow, or dict {blur, offset_x, offset_y, color, transparency}.
            rotation: Rotation in degrees.
            name: Optional shape name for easy reference.
            filename: Presentation filename (basename). None = active presentation.
        """
        if sys.platform != "win32":
            return json.dumps({"error": "Live tools are only available on Windows"})
        try:
            ppt = ppt_com.get_ppt_app()
            pres = ppt_com.find_presentation(ppt, filename)
            slide = pres.Slides(slide_index)
            res = _create_shape_on_slide(slide, {
                "shape_type": shape_type,
                "left": left, "top": top, "width": width, "height": height,
                "text": text, "runs": runs,
                "fill_color": fill_color, "fill_transparency": fill_transparency, "gradient": gradient,
                "line_color": line_color, "line_weight": line_weight, "line_dash": line_dash,
                "corner_radius_pt": corner_radius_pt, "corner_radius": corner_radius,
                "font_name": font_name, "font_size": font_size, "font_color": font_color,
                "bold": bold, "italic": italic, "align": align, "valign": valign,
                "margins": margins, "word_wrap": word_wrap, "line_spacing": line_spacing,
                "shadow": shadow, "rotation": rotation, "name": name,
            })
            res["slide_index"] = slide_index
            return json.dumps(res, ensure_ascii=False)
        except Exception as e:
            return json.dumps({"error": ppt_com.describe_error(e)})

    # ------------------------------------------------------------------
    # 6. ppt_live_add_textbox
    # ------------------------------------------------------------------
    @app.tool()
    @ppt_com.offload_com
    async def ppt_live_add_textbox(
        slide_index: int,
        left: float,
        top: float,
        width: float,
        height: float,
        text: Optional[str] = None,
        runs: Optional[List[Dict[str, Any]]] = None,
        font_name: str = "Segoe UI",
        font_size: float = 11.0,
        font_color: str = "#162B44",
        bold: Optional[bool] = None,
        italic: Optional[bool] = None,
        align: str = "left",
        valign: str = "top",
        margins: Optional[List[float]] = None,
        word_wrap: bool = True,
        auto_size: str = "none",
        line_spacing: Optional[float] = None,
        space_after: Optional[float] = None,
        fill_color: str = "none",
        line_color: str = "none",
        line_weight: Optional[float] = None,
        name: Optional[str] = None,
        filename: Optional[str] = None,
    ) -> str:
        """[Windows only] Add a 100% native, editable PowerPoint TextBox with plain or multi-run rich text.

        Args:
            slide_index: 1-based slide index.
            left: Left position in points.
            top: Top position in points.
            width: Width in points.
            height: Height in points.
            text: Plain text string (use \\n for new paragraphs).
            runs: Rich-text segments: [{"text": "Title\\n", "bold": True, "size": 12, "color": "#0D2B4E"}, ...].
            font_name: Font family.
            font_size: Base font size in points.
            font_color: Base text color "#RRGGBB".
            bold: Base bold flag.
            italic: Base italic flag.
            align: left, center, right, justify.
            valign: top, middle, bottom.
            margins: [left, top, right, bottom] in points (default [0, 0, 0, 0]).
            word_wrap: Wrap text to width.
            auto_size: "none" (preserve exact box dimensions), "fit_shape", or "fit_text".
            line_spacing: Line spacing multiplier (e.g. 1.15).
            space_after: Paragraph space after in points.
            fill_color: Background fill "#RRGGBB" or "none".
            line_color: Border "#RRGGBB" or "none".
            line_weight: Border thickness in points.
            name: Optional shape name.
            filename: Presentation filename (basename). None = active presentation.
        """
        if sys.platform != "win32":
            return json.dumps({"error": "Live tools are only available on Windows"})
        try:
            ppt = ppt_com.get_ppt_app()
            pres = ppt_com.find_presentation(ppt, filename)
            slide = pres.Slides(slide_index)
            res = _create_textbox_on_slide(slide, {
                "left": left, "top": top, "width": width, "height": height,
                "text": text, "runs": runs,
                "font_name": font_name, "font_size": font_size, "font_color": font_color,
                "bold": bold, "italic": italic, "align": align, "valign": valign,
                "margins": margins if margins is not None else [0, 0, 0, 0],
                "word_wrap": word_wrap, "auto_size": auto_size,
                "line_spacing": line_spacing, "space_after": space_after,
                "fill_color": fill_color, "line_color": line_color, "line_weight": line_weight,
                "name": name,
            })
            res["slide_index"] = slide_index
            return json.dumps(res, ensure_ascii=False)
        except Exception as e:
            return json.dumps({"error": ppt_com.describe_error(e)})

    # ------------------------------------------------------------------
    # 7. ppt_live_add_line
    # ------------------------------------------------------------------
    @app.tool()
    @ppt_com.offload_com
    async def ppt_live_add_line(
        slide_index: int,
        begin_x: float,
        begin_y: float,
        end_x: float,
        end_y: float,
        color: str = "#64748B",
        weight: float = 1.5,
        dash_style: str = "solid",
        start_arrow: Optional[str] = None,
        end_arrow: Optional[str] = None,
        arrow_size: str = "medium",
        transparency: Optional[float] = None,
        name: Optional[str] = None,
        filename: Optional[str] = None,
    ) -> str:
        """[Windows only] Add a native editable Line or Arrow on a live slide.

        Args:
            slide_index: 1-based slide index.
            begin_x: Start X in points.
            begin_y: Start Y in points.
            end_x: End X in points.
            end_y: End Y in points.
            color: "#RRGGBB".
            weight: Line thickness in points.
            dash_style: solid, dash, dot, dash_dot, square_dot.
            start_arrow: none, triangle, stealth, open, diamond, oval.
            end_arrow: none, triangle, stealth, open, diamond, oval.
            arrow_size: small, medium, large.
            transparency: 0.0 to 1.0.
            name: Optional shape name.
            filename: Presentation filename (basename). None = active presentation.
        """
        if sys.platform != "win32":
            return json.dumps({"error": "Live tools are only available on Windows"})
        try:
            ppt = ppt_com.get_ppt_app()
            pres = ppt_com.find_presentation(ppt, filename)
            slide = pres.Slides(slide_index)
            res = _create_line_on_slide(slide, {
                "begin_x": begin_x, "begin_y": begin_y,
                "end_x": end_x, "end_y": end_y,
                "color": color, "weight": weight, "dash_style": dash_style,
                "start_arrow": start_arrow, "end_arrow": end_arrow,
                "arrow_size": arrow_size, "transparency": transparency, "name": name,
            })
            res["slide_index"] = slide_index
            return json.dumps(res, ensure_ascii=False)
        except Exception as e:
            return json.dumps({"error": ppt_com.describe_error(e)})

    # ------------------------------------------------------------------
    # 8. ppt_live_add_table
    # ------------------------------------------------------------------
    @app.tool()
    @ppt_com.offload_com
    async def ppt_live_add_table(
        slide_index: int,
        left: float,
        top: float,
        width: float,
        height: float,
        data: List[List[Any]],
        col_widths: Optional[List[float]] = None,
        row_heights: Optional[List[float]] = None,
        has_header: bool = True,
        header_fill: str = "#0D2B4E",
        header_font_color: str = "#FFFFFF",
        row_fill: str = "#FFFFFF",
        alt_row_fill: str = "#F3F6FA",
        border_color: str = "#DCE5F0",
        border_weight: float = 0.5,
        font_name: str = "Segoe UI",
        font_size: float = 9.0,
        header_font_size: Optional[float] = None,
        font_color: str = "#162B44",
        align: str = "center",
        valign: str = "middle",
        cell_margins: Optional[List[float]] = None,
        cell_styles: Optional[List[Dict[str, Any]]] = None,
        name: Optional[str] = None,
        filename: Optional[str] = None,
    ) -> str:
        """[Windows only] Add a 100% native, editable PowerPoint Table populated and styled in one call.

        Args:
            slide_index: 1-based slide index.
            left: Left position in points.
            top: Top position in points.
            width: Table width in points.
            height: Table height in points.
            data: 2D array of cell strings (row 0 is header if has_header=True).
            col_widths: Optional list of column widths in points.
            row_heights: Optional list of row heights in points.
            has_header: Style row 1 as table header.
            header_fill: Header fill "#RRGGBB".
            header_font_color: Header text "#RRGGBB".
            row_fill: Even row fill "#RRGGBB".
            alt_row_fill: Odd row fill "#RRGGBB".
            border_color: Cell border "#RRGGBB" or "none".
            border_weight: Cell border thickness in points.
            font_name: Font family.
            font_size: Body font size in points.
            header_font_size: Header font size in points.
            font_color: Body font color "#RRGGBB".
            align: Default cell horizontal alignment (left, center, right).
            valign: Default cell vertical alignment (top, middle, bottom).
            cell_margins: [left, top, right, bottom] in points.
            cell_styles: List of per-cell overrides (1-based row/col):
                         [{"row": 2, "col": 3, "fill_color": "#1E8E5A", "font_color": "#FFFFFF", "bold": True}].
            name: Optional shape name.
            filename: Presentation filename (basename). None = active presentation.
        """
        if sys.platform != "win32":
            return json.dumps({"error": "Live tools are only available on Windows"})
        try:
            ppt = ppt_com.get_ppt_app()
            pres = ppt_com.find_presentation(ppt, filename)
            slide = pres.Slides(slide_index)
            res = _create_table_on_slide(slide, {
                "left": left, "top": top, "width": width, "height": height,
                "data": data, "col_widths": col_widths, "row_heights": row_heights,
                "has_header": has_header, "header_fill": header_fill,
                "header_font_color": header_font_color,
                "row_fill": row_fill, "alt_row_fill": alt_row_fill,
                "border_color": border_color, "border_weight": border_weight,
                "font_name": font_name, "font_size": font_size,
                "header_font_size": header_font_size if header_font_size else font_size,
                "font_color": font_color, "align": align, "valign": valign,
                "cell_margins": cell_margins if cell_margins else [4, 2, 4, 2],
                "cell_styles": cell_styles, "name": name,
            })
            res["slide_index"] = slide_index
            return json.dumps(res, ensure_ascii=False)
        except Exception as e:
            return json.dumps({"error": ppt_com.describe_error(e)})

    # ------------------------------------------------------------------
    # 9. ppt_live_format_text
    # ------------------------------------------------------------------
    @app.tool()
    @ppt_com.offload_com
    async def ppt_live_format_text(
        slide_index: int,
        shape_index: Optional[int] = None,
        shape_name: Optional[str] = None,
        text: Optional[str] = None,
        runs: Optional[List[Dict[str, Any]]] = None,
        substring: Optional[str] = None,
        paragraph_index: Optional[int] = None,
        font_name: Optional[str] = None,
        font_size: Optional[float] = None,
        font_color: Optional[str] = None,
        bold: Optional[bool] = None,
        italic: Optional[bool] = None,
        underline: Optional[bool] = None,
        align: Optional[str] = None,
        valign: Optional[str] = None,
        margins: Optional[List[float]] = None,
        word_wrap: Optional[bool] = None,
        line_spacing: Optional[float] = None,
        space_after: Optional[float] = None,
        filename: Optional[str] = None,
    ) -> str:
        """[Windows only] Format text inside an existing native shape: whole text, specific substring
        (e.g. color/bold one keyword), specific 1-based paragraph, or replace with rich multi-run text.

        Args:
            slide_index: 1-based slide index.
            shape_index: 1-based shape index (or provide shape_name).
            shape_name: Shape name (or provide shape_index).
            text: Optional new plain text to set before formatting.
            runs: Optional rich-text segments to replace shape text with.
            substring: If set, applies font styling ONLY to occurrences of this substring in the shape!
            paragraph_index: If set (1-based), applies styling ONLY to that paragraph.
            font_name: Font family.
            font_size: Font size in points.
            font_color: "#RRGGBB".
            bold: Bold flag.
            italic: Italic flag.
            underline: Underline flag.
            align: left, center, right, justify.
            valign: top, middle, bottom.
            margins: [left, top, right, bottom] in points.
            word_wrap: Wrap text inside shape.
            line_spacing: Line spacing multiplier.
            space_after: Paragraph space after in points.
            filename: Presentation filename (basename). None = active presentation.
        """
        if sys.platform != "win32":
            return json.dumps({"error": "Live tools are only available on Windows"})
        try:
            ppt = ppt_com.get_ppt_app()
            pres = ppt_com.find_presentation(ppt, filename)
            slide = pres.Slides(slide_index)
            sh = _find_shape(slide, shape_index=shape_index, shape_name=shape_name)

            if not sh.HasTextFrame:
                return json.dumps({"error": f"Shape '{sh.Name}' has no TextFrame"})

            if substring:
                full = sh.TextFrame.TextRange.Text
                matches = 0
                search_start = 0
                while True:
                    idx = full.find(substring, search_start)
                    if idx == -1:
                        break
                    start_u16 = _utf16_len(full[:idx]) + 1
                    len_u16 = _utf16_len(substring)
                    ch = sh.TextFrame.TextRange.Characters(start_u16, len_u16)
                    if font_name:
                        ch.Font.Name = font_name
                    if font_size is not None:
                        ch.Font.Size = float(font_size)
                    if font_color:
                        ch.Font.Color.RGB = _hex_to_rgb_int(font_color)
                    if bold is not None:
                        ch.Font.Bold = -1 if bold else 0
                    if italic is not None:
                        ch.Font.Italic = -1 if italic else 0
                    if underline is not None:
                        ch.Font.Underline = -1 if underline else 0
                    matches += 1
                    search_start = idx + len(substring)
                return json.dumps({
                    "slide_index": slide_index,
                    "shape_name": sh.Name,
                    "substring": substring,
                    "matches_formatted": matches,
                }, ensure_ascii=False)

            if paragraph_index is not None:
                tr = sh.TextFrame.TextRange
                p = tr.Paragraphs(int(paragraph_index))
                if font_name:
                    p.Font.Name = font_name
                if font_size is not None:
                    p.Font.Size = float(font_size)
                if font_color:
                    p.Font.Color.RGB = _hex_to_rgb_int(font_color)
                if bold is not None:
                    p.Font.Bold = -1 if bold else 0
                if italic is not None:
                    p.Font.Italic = -1 if italic else 0
                if align:
                    p.ParagraphFormat.Alignment = ALIGN_MAP.get(align.lower(), 1)
                return json.dumps({
                    "slide_index": slide_index,
                    "shape_name": sh.Name,
                    "paragraph_index": paragraph_index,
                }, ensure_ascii=False)

            _apply_text_and_style(
                sh,
                text=text,
                runs=runs,
                font_name=font_name,
                font_size=font_size,
                font_color=font_color,
                bold=bold,
                italic=italic,
                underline=underline,
                align=align,
                valign=valign,
                margins=margins,
                word_wrap=word_wrap,
                auto_size=None,
                line_spacing=line_spacing,
                space_after=space_after,
            )
            return json.dumps({
                "slide_index": slide_index,
                "shape_name": sh.Name,
                "formatted": True,
            }, ensure_ascii=False)
        except Exception as e:
            return json.dumps({"error": ppt_com.describe_error(e)})

    # ------------------------------------------------------------------
    # 10. ppt_live_move_resize_shape
    # ------------------------------------------------------------------
    @app.tool()
    @ppt_com.offload_com
    async def ppt_live_move_resize_shape(
        slide_index: int,
        shape_index: Optional[int] = None,
        shape_name: Optional[str] = None,
        left: Optional[float] = None,
        top: Optional[float] = None,
        width: Optional[float] = None,
        height: Optional[float] = None,
        rotation: Optional[float] = None,
        corner_radius_pt: Optional[float] = None,
        corner_radius: Optional[float] = None,
        new_name: Optional[str] = None,
        filename: Optional[str] = None,
    ) -> str:
        """[Windows only] Move, resize, rotate, rename, or adjust corner radius of an existing shape.

        Args:
            slide_index: 1-based slide index.
            shape_index: 1-based shape index (or provide shape_name).
            shape_name: Shape name (or provide shape_index).
            left: New Left in points.
            top: New Top in points.
            width: New Width in points.
            height: New Height in points.
            rotation: New Rotation in degrees.
            corner_radius_pt: Exact corner radius in points.
            corner_radius: Corner adjustment ratio 0.0 to 0.5.
            new_name: Rename shape.
            filename: Presentation filename (basename). None = active presentation.
        """
        if sys.platform != "win32":
            return json.dumps({"error": "Live tools are only available on Windows"})
        try:
            ppt = ppt_com.get_ppt_app()
            pres = ppt_com.find_presentation(ppt, filename)
            slide = pres.Slides(slide_index)
            sh = _find_shape(slide, shape_index=shape_index, shape_name=shape_name)

            if left is not None:
                sh.Left = float(left)
            if top is not None:
                sh.Top = float(top)
            if width is not None:
                sh.Width = float(width)
            if height is not None:
                sh.Height = float(height)
            if rotation is not None:
                sh.Rotation = float(rotation)
            if new_name:
                sh.Name = str(new_name)
            if corner_radius_pt is not None or corner_radius is not None:
                _apply_corner_radius(
                    sh, "", float(sh.Width), float(sh.Height),
                    corner_radius=corner_radius, corner_radius_pt=corner_radius_pt
                )

            return json.dumps({
                "slide_index": slide_index,
                "shape_name": sh.Name,
                "left": float(sh.Left),
                "top": float(sh.Top),
                "width": float(sh.Width),
                "height": float(sh.Height),
            }, ensure_ascii=False)
        except Exception as e:
            return json.dumps({"error": ppt_com.describe_error(e)})

    # ------------------------------------------------------------------
    # 11. ppt_live_add_chart
    # ------------------------------------------------------------------
    @app.tool()
    @ppt_com.offload_com
    async def ppt_live_add_chart(
        slide_index: int,
        left: float,
        top: float,
        width: float,
        height: float,
        categories: List[str],
        series: List[Dict[str, Any]],
        chart_type: str = "column",
        title: Optional[str] = None,
        has_legend: bool = True,
        show_data_labels: bool = True,
        name: Optional[str] = None,
        filename: Optional[str] = None,
    ) -> str:
        """[Windows only] Add a 100% native, editable PowerPoint Chart (with embedded Excel data).

        Args:
            slide_index: 1-based slide index.
            left: Left in points.
            top: Top in points.
            width: Width in points.
            height: Height in points.
            categories: List of category labels (e.g. ["Q1", "Q2", "Q3"]).
            series: List of series dicts: [{"name": "2026", "values": [10, 20, 30], "color": "#0B5EA8"}].
            chart_type: column, stacked_column, stacked_column_100, bar, stacked_bar, stacked_bar_100,
                        line, line_markers, pie, doughnut, area, stacked_area.
            title: Optional chart title (None = hide title).
            has_legend: Show chart legend.
            show_data_labels: Show value labels on series.
            name: Optional shape name.
            filename: Presentation filename (basename). None = active presentation.
        """
        if sys.platform != "win32":
            return json.dumps({"error": "Live tools are only available on Windows"})
        try:
            ppt = ppt_com.get_ppt_app()
            pres = ppt_com.find_presentation(ppt, filename)
            if slide_index < 1 or slide_index > pres.Slides.Count:
                return json.dumps({"error": f"slide_index {slide_index} out of range (1-{pres.Slides.Count})"})
            slide = pres.Slides(slide_index)
            res = _create_chart_on_slide(slide, {
                "left": left,
                "top": top,
                "width": width,
                "height": height,
                "categories": categories,
                "series": series,
                "chart_type": chart_type,
                "title": title,
                "has_legend": has_legend,
                "show_data_labels": show_data_labels,
                "name": name,
            })
            res["slide_index"] = slide_index
            return json.dumps(res, ensure_ascii=False)
        except Exception as e:
            return json.dumps({"error": ppt_com.describe_error(e)})

    # ------------------------------------------------------------------
    # 12. ppt_live_batch_build
    # ------------------------------------------------------------------
    @app.tool()
    @ppt_com.offload_com
    async def ppt_live_batch_build(
        slide_index: int,
        operations: List[Dict[str, Any]],
        stop_on_error: bool = False,
        filename: Optional[str] = None,
    ) -> str:
        """[Windows only] Build or redesign an entire native editable slide in ONE fast atomic COM call!
        Executes a list of operations sequentially on slide_index.

        Supported operation dicts (set "op" key in each item):
          - {"op": "delete_shapes", "keep_names": [...]} or {"op": "delete_shapes", "shape_names": [...]}
          - {"op": "copy_shapes", "source_slide_index": 2, "shape_names": [...]}
          - {"op": "add_shape", "shape_type": "rounded_rectangle", "left": 36, "top": 100, "width": 200, "height": 60, ...}
          - {"op": "add_textbox", "left": 40, "top": 110, "width": 180, "height": 40, "runs": [...], ...}
          - {"op": "add_line", "begin_x": 100, "begin_y": 200, "end_x": 140, "end_y": 200, "end_arrow": "triangle", ...}
          - {"op": "add_table", "left": 460, "top": 150, "width": 450, "height": 200, "data": [[...]], ...}
          - {"op": "add_chart", "left": 460, "top": 150, "width": 450, "height": 260, "categories": [...], "series": [...], ...}
          - {"op": "format_text", "shape_name": "Judul", "text": "...", "font_size": 24, ...}
          - {"op": "format_shape", "shape_name": "Card1", "fill": {...}, "line": {...}, "shadow": {...}, "glow": {...}, "reflection": {...}, "soft_edge": {...}, "three_d": {...}}
          - {"op": "arrange", "operation": "group"|"align_*"|"distribute_*"|"bring_front"|"send_back", "shape_names": [...]}
          - {"op": "move_resize", "shape_name": "Judul", "left": 43, "top": 26, "width": 780, ...}

        Args:
            slide_index: 1-based target slide index.
            operations: Ordered list of operation dictionaries.
            stop_on_error: Stop immediately if an operation errors (default False collects errors).
            filename: Presentation filename (basename). None = active presentation.
        """
        if sys.platform != "win32":
            return json.dumps({"error": "Live tools are only available on Windows"})
        try:
            ppt = ppt_com.get_ppt_app()
            pres = ppt_com.find_presentation(ppt, filename)
            if slide_index < 1 or slide_index > pres.Slides.Count:
                return json.dumps({"error": f"slide_index {slide_index} out of range (1-{pres.Slides.Count})"})

            slide = pres.Slides(slide_index)
            results = []
            errors = []

            for step_i, spec in enumerate(operations, start=1):
                op = str(spec.get("op", "")).lower().strip()
                try:
                    if op == "add_shape":
                        r = _create_shape_on_slide(slide, spec)
                        results.append({"step": step_i, "op": op, **r})

                    elif op == "add_textbox":
                        r = _create_textbox_on_slide(slide, spec)
                        results.append({"step": step_i, "op": op, **r})

                    elif op == "add_line":
                        r = _create_line_on_slide(slide, spec)
                        results.append({"step": step_i, "op": op, **r})

                    elif op == "add_table":
                        r = _create_table_on_slide(slide, spec)
                        results.append({"step": step_i, "op": op, **r})

                    elif op == "add_chart":
                        r = _create_chart_on_slide(slide, spec)
                        results.append({"step": step_i, "op": op, **r})

                    elif op == "delete_shapes":
                        to_del = set()
                        if spec.get("keep_names") is not None:
                            keep_set = set(spec["keep_names"])
                            for i in range(1, slide.Shapes.Count + 1):
                                if slide.Shapes(i).Name not in keep_set:
                                    to_del.add(i)
                        else:
                            for idx in spec.get("shape_indices") or []:
                                if 1 <= int(idx) <= slide.Shapes.Count:
                                    to_del.add(int(idx))
                            if spec.get("shape_names"):
                                nset = set(spec["shape_names"])
                                for i in range(1, slide.Shapes.Count + 1):
                                    if slide.Shapes(i).Name in nset:
                                        to_del.add(i)
                        for idx in sorted(to_del, reverse=True):
                            slide.Shapes(idx).Delete()
                        results.append({"step": step_i, "op": op, "deleted_count": len(to_del)})

                    elif op == "copy_shapes":
                        copied = _copy_shapes_to_slide(
                            pres,
                            int(spec["source_slide_index"]),
                            slide,
                            shape_names=spec.get("shape_names"),
                            shape_indices=spec.get("shape_indices"),
                        )
                        results.append({"step": step_i, "op": op, "copied_shapes": copied})

                    elif op == "format_text":
                        sh = _find_shape(slide, spec.get("shape_index"), spec.get("shape_name"))
                        _apply_text_and_style(
                            sh,
                            text=spec.get("text"),
                            runs=spec.get("runs"),
                            font_name=spec.get("font_name"),
                            font_size=spec.get("font_size"),
                            font_color=spec.get("font_color"),
                            bold=spec.get("bold"),
                            italic=spec.get("italic"),
                            underline=spec.get("underline"),
                            align=spec.get("align"),
                            valign=spec.get("valign"),
                            margins=spec.get("margins"),
                            word_wrap=spec.get("word_wrap"),
                            auto_size=None,
                            line_spacing=spec.get("line_spacing"),
                            space_after=spec.get("space_after"),
                        )
                        results.append({"step": step_i, "op": op, "shape_name": sh.Name})

                    elif op == "format_shape":
                        sh = _find_shape(slide, spec.get("shape_index"), spec.get("shape_name"))
                        applied = apply_shape_effects(
                            sh,
                            shadow=spec.get("shadow"),
                            glow=spec.get("glow"),
                            reflection=spec.get("reflection"),
                            soft_edge=spec.get("soft_edge"),
                            fill=spec.get("fill"),
                            line=spec.get("line"),
                            three_d=spec.get("three_d"),
                        )
                        results.append({"step": step_i, "op": op, "shape_name": sh.Name, "effects_applied": applied})

                    elif op == "arrange":
                        arrange_op = spec.get("operation") or spec.get("arrange_op") or spec.get("action") or ""
                        shape_indices = spec.get("shape_indices") or (
                            [spec["shape_index"]] if spec.get("shape_index") is not None else None
                        )
                        shape_names = spec.get("shape_names") or (
                            [spec["shape_name"]] if spec.get("shape_name") else None
                        )
                        r = apply_shape_arrange(
                            slide,
                            operation=arrange_op,
                            shape_indices=shape_indices,
                            shape_names=shape_names,
                            relative_to_slide=spec.get("relative_to_slide", True),
                            group_name=spec.get("name"),
                        )
                        results.append({"step": step_i, "op": op, **r})

                    elif op == "move_resize":
                        sh = _find_shape(slide, spec.get("shape_index"), spec.get("shape_name"))
                        if spec.get("left") is not None:
                            sh.Left = float(spec["left"])
                        if spec.get("top") is not None:
                            sh.Top = float(spec["top"])
                        if spec.get("width") is not None:
                            sh.Width = float(spec["width"])
                        if spec.get("height") is not None:
                            sh.Height = float(spec["height"])
                        if spec.get("rotation") is not None:
                            sh.Rotation = float(spec["rotation"])
                        if spec.get("new_name"):
                            sh.Name = str(spec["new_name"])
                        results.append({"step": step_i, "op": op, "shape_name": sh.Name})

                    else:
                        raise ValueError(f"Unknown batch op '{op}'")

                except Exception as step_err:
                    err_entry = {"step": step_i, "op": op, "error": ppt_com.describe_error(step_err)}
                    errors.append(err_entry)
                    if stop_on_error:
                        break

            return json.dumps({
                "slide_index": slide_index,
                "completed_ops": len(results),
                "error_count": len(errors),
                "errors": errors,
                "final_shape_count": int(slide.Shapes.Count),
                "results": results,
            }, ensure_ascii=False)
        except Exception as e:
            return json.dumps({"error": ppt_com.describe_error(e)})

    # ------------------------------------------------------------------
    # 13. ppt_live_list_layouts
    # ------------------------------------------------------------------
    @app.tool()
    @ppt_com.offload_com
    async def ppt_live_list_layouts(filename: Optional[str] = None) -> str:
        """[Windows only] List all CustomLayout indices and names in SlideMaster (and Designs if multiple).

        Args:
            filename: Presentation filename (basename). None = active presentation.
        """
        if sys.platform != "win32":
            return json.dumps({"error": "Live tools are only available on Windows"})
        try:
            ppt = ppt_com.get_ppt_app()
            pres = ppt_com.find_presentation(ppt, filename)

            primary_cls = pres.SlideMaster.CustomLayouts
            primary_layouts = [
                {"index": li, "name": primary_cls(li).Name}
                for li in range(1, primary_cls.Count + 1)
            ]

            designs = []
            try:
                design_count = int(pres.Designs.Count)
            except Exception:
                design_count = 0

            if design_count > 1:
                for di in range(1, design_count + 1):
                    design = pres.Designs(di)
                    cls = design.SlideMaster.CustomLayouts
                    d_layouts = [
                        {"index": li, "name": cls(li).Name}
                        for li in range(1, cls.Count + 1)
                    ]
                    designs.append({
                        "design_index": di,
                        "design_name": design.Name,
                        "layout_count": len(d_layouts),
                        "layouts": d_layouts,
                    })

            payload: Dict[str, Any] = {
                "presentation": pres.Name,
                "layout_count": len(primary_layouts),
                "layouts": primary_layouts,
                "design_count": max(1, design_count),
            }
            if designs:
                payload["designs"] = designs

            return json.dumps(payload, ensure_ascii=False)
        except Exception as e:
            return json.dumps({"error": ppt_com.describe_error(e)})
