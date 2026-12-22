"""
Generate PowerPoint slides from hierarchy Excel data: an overview of every L1
group, then a detail slide for each one (placed by detail.py).

Drawing strategy: all connectors are drawn first, then all circles, so that
connectors always appear behind circles regardless of layout mode. Once the
circles exist, each connector is glued to its two, so it follows in PowerPoint.
"""

import argparse
import math
import sys
import zipfile
from typing import NamedTuple, Optional
import yaml
import openpyxl
from openpyxl.utils.exceptions import InvalidFileException
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pathlib import Path

import detail
import validate
from validate import SLIDE_WIDTH, SLIDE_HEIGHT, WorkbookError


ROOT_DIR = Path(__file__).resolve().parent.parent
DEFAULT_CONFIG = ROOT_DIR / "config" / "config.yaml"


def load_config(config_path=DEFAULT_CONFIG):
    """Load the YAML config. Relative paths inside it are resolved against
    ROOT_DIR wherever they are used, so they mean the same from any directory."""
    with open(config_path, "r") as f:
        return yaml.safe_load(f)


def hex_to_rgb(hex_str):
    return RGBColor(
        int(hex_str[0:2], 16),
        int(hex_str[2:4], 16),
        int(hex_str[4:6], 16),
    )


def read_components(wb, config, warnings=None):
    """Read the Components sheet and return a dict of (type, name) -> progress.

    Type and name are trimmed; type must be 'L1', 'Agent' or 'Tool'. Progress
    that isn't a whole number from 0 to 4 is kept as 0 (an empty ball) with a
    warning instead of stopping the run.
    """
    comp_cfg = config["sheets"]["Components"]
    progress, _ = validate.read_component_rows(
        wb["Components"], comp_cfg["header_row"], comp_cfg["type_column"],
        comp_cfg["name_column"], comp_cfg["progress_column"],
        warnings if warnings is not None else [])
    return progress


def _open_workbook(path, config):
    """Open the workbook, or raise WorkbookError naming what is wrong with it."""
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
    except (InvalidFileException, zipfile.BadZipFile, KeyError, OSError) as exc:
        raise WorkbookError(f"can't read {path} as an Excel workbook ({exc})") from exc
    needed = ["L12A", "A2T"] + (["Components"] if "Components" in config["sheets"] else [])
    missing = [name for name in needed if name not in wb.sheetnames]
    if missing:
        wb.close()
        names = ", ".join(missing)
        sheet = "sheet" if len(missing) == 1 else "sheets"
        raise WorkbookError(f"{path} has no {names} {sheet} (it has: "
                            f"{', '.join(wb.sheetnames)})")
    return wb


def read_all_data(config, warnings=None):
    """Read L12A, A2T, and Components sheets.

    Raises WorkbookError when there is nothing to draw; appends anything smaller
    to warnings.
    """
    if warnings is None:
        warnings = []
    path = ROOT_DIR / config["input_file"]
    wb = _open_workbook(path, config)

    l12a_cfg = config["sheets"]["L12A"]
    l1_to_agents, _ = validate.read_pairs(
        wb["L12A"], "L12A", l12a_cfg["header_row"],
        l12a_cfg["l1_column"], l12a_cfg["agents_column"], warnings, "L1", "agent")

    a2t_cfg = config["sheets"]["A2T"]
    agent_to_tools, agent_rows = validate.read_pairs(
        wb["A2T"], "A2T", a2t_cfg["header_row"],
        a2t_cfg["agents_column"], a2t_cfg["tools_column"], warnings, "agent", "tool")

    if "Components" in config["sheets"]:
        component_progress = read_components(wb, config, warnings)
    else:
        component_progress = {}

    wb.close()

    if not l1_to_agents:
        raise WorkbookError(f"L12A in {path} has no rows with both an L1 and an agent "
                            f"below header row {l12a_cfg['header_row']}, so there is "
                            f"nothing to draw")

    # Only keep agents in A2T that also appear in L12A
    known_agents = {a for agents in l1_to_agents.values() for a in agents}
    agent_to_tools = validate.warn_unknown_agents(
        agent_to_tools, agent_rows, known_agents, warnings)

    return l1_to_agents, agent_to_tools, component_progress


# ---------------------------------------------------------------------------
# Low-level drawing primitives
# ---------------------------------------------------------------------------

def draw_line(slide, x1, y1, x2, y2, color, weight):
    """Add a straight connector line between two points and return it."""
    connector = slide.shapes.add_connector(1, x1, y1, x2, y2)
    connector.line.color.rgb = color
    connector.line.width = weight
    return connector


def glue_line(connector, begin_shape, begin_site, end_shape, end_site):
    """Attach a connector's ends to connection points on two circles, so it
    follows when either is moved in PowerPoint.

    python-pptx's begin_connect() only knows the four points of a rectangle and
    would move the ends to the wrong place on an oval, so write the same two
    elements directly. The ends must already be drawn at those points.
    """
    props = connector._element.nvCxnSpPr.cNvCxnSpPr
    for tag, shape, site in (("a:stCxn", begin_shape, begin_site),
                             ("a:endCxn", end_shape, end_site)):
        cxn = OxmlElement(tag)
        cxn.set("id", str(shape.shape_id))
        cxn.set("idx", str(site))
        props.append(cxn)


def draw_circle(slide, center_x, center_y, size_emu, fill_color, font_size,
                font_color, text, abbrev_chars=0, label_font_size=None,
                label_font_color=None, label_gap=validate.LABEL_GAP, scale=None):
    """Add a circle centred at (center_x, center_y) with optional label below.

    scale is set on detail slides: the label's text box is scaled with the circle,
    and the text inside the circle gets the whole width, without PowerPoint's
    0.1 inch margins. Returns the circle.
    """
    half = size_emu // 2
    shape = slide.shapes.add_shape(
        9, center_x - half, center_y - half, size_emu, size_emu,
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color

    needs_label = abbrev_chars > 0 and len(text) > abbrev_chars
    inside_text = text[:abbrev_chars] if needs_label else text

    tf = shape.text_frame
    tf.word_wrap = True
    if scale is not None:
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.text = inside_text
    p.alignment = PP_ALIGN.CENTER
    p.font.size = font_size
    p.font.color.rgb = font_color

    if needs_label:
        label_width = int(validate.LABEL_BOX_WIDTH * (scale or 1))
        label_height = int(validate.LABEL_BOX_HEIGHT * (scale or 1))
        label_left = center_x - label_width // 2
        label_top = center_y + half + label_gap
        tb = slide.shapes.add_textbox(label_left, label_top, label_width, label_height)
        tf_label = tb.text_frame
        tf_label.word_wrap = True
        if scale is not None:
            tf_label.margin_left = tf_label.margin_right = int(
                validate.LABEL_SIDE_INSET * scale)
            tf_label.margin_top = tf_label.margin_bottom = int(
                validate.LABEL_TOP_INSET * scale)
        p_label = tf_label.paragraphs[0]
        p_label.text = text
        p_label.alignment = PP_ALIGN.CENTER
        p_label.font.size = label_font_size or font_size
        p_label.font.color.rgb = label_font_color or font_color
    return shape


# Pie angles for each progress step, in degrees clockwise from 3 o'clock (the
# convention of both PowerPoint's pie shape and Pillow's pieslice). A Harvey ball
# fills clockwise from 12 o'clock, which is 270 degrees.
HARVEY_START_DEG = 270
HARVEY_STEPS = 4  # progress 0..4: empty, quarter, half, three-quarter, full

# PowerPoint stores pie angles in 60000ths of a degree; python-pptx exposes an
# adjustment value of 100000 as 1.0, so one degree is 0.6.
_PPTX_DEG = 60000 / 100000


def _harvey_progress(progress):
    """Clamp a Components progress value to 0..4; anything else is drawn empty."""
    return progress if isinstance(progress, int) and 0 <= progress <= HARVEY_STEPS else 0


def _harvey_end_deg(progress):
    """End angle of the filled pie for progress 1..3."""
    return (HARVEY_START_DEG + 360 * progress // HARVEY_STEPS) % 360


def _add_harvey_layer(shapes, shape_type, left, top, size):
    """Add one layer of a Harvey ball. The default theme gives every autoshape a
    drop shadow; on three stacked layers that reads as a smudge, so turn it off."""
    shape = shapes.add_shape(shape_type, left, top, size, size)
    shape.shadow.inherit = False
    return shape


def draw_harvey_ball(slide, center_x, center_y, size_emu, progress,
                     outline_color, outline_weight, fill_color, bg_color):
    """Draw a Harvey ball at (center_x, center_y) as a group of native shapes.

    progress: 0=empty, 1=quarter, 2=half, 3=three-quarter, 4=full.
    Layers, bottom to top: background circle, filled part, outline circle.
    The outline sits on top so the filled part never covers it.
    """
    progress = _harvey_progress(progress)
    left = center_x - size_emu // 2
    top = center_y - size_emu // 2
    group = slide.shapes.add_group_shape()
    shapes = group.shapes

    bg = _add_harvey_layer(shapes, MSO_SHAPE.OVAL, left, top, size_emu)
    bg.fill.solid()
    bg.fill.fore_color.rgb = bg_color
    bg.line.fill.background()

    if progress == HARVEY_STEPS:
        filled = _add_harvey_layer(shapes, MSO_SHAPE.OVAL, left, top, size_emu)
    elif progress > 0:
        filled = _add_harvey_layer(shapes, MSO_SHAPE.PIE, left, top, size_emu)
        filled.adjustments[0] = HARVEY_START_DEG * _PPTX_DEG
        filled.adjustments[1] = _harvey_end_deg(progress) * _PPTX_DEG
    else:
        filled = None
    if filled is not None:
        filled.fill.solid()
        filled.fill.fore_color.rgb = fill_color
        filled.line.fill.background()

    outline = _add_harvey_layer(shapes, MSO_SHAPE.OVAL, left, top, size_emu)
    outline.fill.background()
    outline.line.color.rgb = outline_color
    outline.line.width = outline_weight
    return group


def _make_circle_style(cfg, kind=None):
    """Build a style dict from a circle config section. kind ('L1', 'Agent',
    'Tool') names the circle type in warnings."""
    style = {
        "kind": kind,
        "size": Inches(cfg["size_inches"]),
        "fill_color": hex_to_rgb(cfg["fill_color"]),
        "font_size": Pt(cfg["font_size"]),
        "font_color": hex_to_rgb(cfg.get("font_color", "000000")),
        "abbrev_chars": cfg.get("abbrev_chars", 0),
    }
    if cfg.get("label_font_size"):
        style["label_font_size"] = Pt(cfg["label_font_size"])
    if cfg.get("label_font_color"):
        style["label_font_color"] = hex_to_rgb(cfg["label_font_color"])
    return style


def _circle_styles(config):
    """The three circle styles, by kind."""
    return {
        "L1": _make_circle_style(config["sheets"]["L12A"]["l1_circle"], "L1"),
        "Agent": _make_circle_style(config["sheets"]["L12A"]["agent_circle"], "Agent"),
        "Tool": _make_circle_style(config["sheets"]["A2T"]["tool_circle"], "Tool"),
    }


def _scaled_style(style, scale):
    """A detail slide's copy of a style. Fonts stop at 1 pt, PowerPoint's smallest."""
    out = dict(style, scale=scale, size=int(style["size"] * scale))
    for key in ("font_size", "label_font_size"):
        if key in style:
            out[key] = Emu(max(Pt(1), int(style[key] * scale)))
    if "label_gap" in style:
        out["label_gap"] = int(style["label_gap"] * scale)
    return out


# ---------------------------------------------------------------------------
# Batch drawing helpers — work on collected positions
# ---------------------------------------------------------------------------

def _draw_all_connectors(slide, connectors):
    """Draw every Connector as a line. Returns the lines in the same order."""
    return [draw_line(slide, c.x1, c.y1, c.x2, c.y2, c.color, c.weight)
            for c in connectors]


def _glue_all_connectors(connectors, lines, shapes):
    """Attach each drawn line to its two circles. shapes: (kind, name) -> circle."""
    for c, line in zip(connectors, lines):
        glue_line(line, shapes[c.begin], c.begin_site, shapes[c.end], c.end_site)


def _draw_all_circles(slide, circles):
    """Draw all circles. Each entry: (cx, cy, style, text).
    Returns (kind, name) -> circle shape."""
    shapes = {}
    for cx, cy, style, text in circles:
        shapes[(style["kind"], text)] = draw_circle(
            slide, cx, cy, style["size"], style["fill_color"],
            style["font_size"], style["font_color"], text,
            abbrev_chars=style.get("abbrev_chars", 0),
            label_font_size=style.get("label_font_size"),
            label_font_color=style.get("label_font_color"),
            label_gap=style.get("label_gap", validate.LABEL_GAP),
            scale=style.get("scale"))
    return shapes


# ---------------------------------------------------------------------------
# Auto-spacing helpers
# ---------------------------------------------------------------------------

def _min_orbit_radius(n_children, child_radius, padding):
    """Minimum orbit distance so N children of given radius don't overlap.

    Children are placed equidistant on a circle.  Adjacent children are
    separated by angle 2*pi/N.  They touch when:
        2 * orbit * sin(pi/N) = 2 * child_radius + padding
    So:
        orbit = (child_radius + padding/2) / sin(pi/N)
    For N=1, no sibling overlap is possible, return child_radius + padding.
    """
    if n_children <= 1:
        return child_radius + padding
    return (child_radius + padding / 2) / math.sin(math.pi / n_children)


def _safe_orbit_distance(n_children, child_radius, configured_dist, padding):
    """Return the larger of configured distance and the minimum safe distance."""
    min_dist = _min_orbit_radius(n_children, child_radius, padding)
    return max(configured_dist, min_dist)


# ---------------------------------------------------------------------------
# Position calculation — no drawing, just returns positions + draw lists
# ---------------------------------------------------------------------------

def _calc_surrounding_positions(parent_to_children, parent_centers, center_dist,
                                child_radius=0, padding=0):
    """Calculate child positions orbiting around parent centers.
    If child_radius > 0, auto-expands orbit to prevent sibling overlap.
    Returns dict of child_name -> (cx, cy).
    """
    child_centers = {}
    for parent_name, children in parent_to_children.items():
        if parent_name not in parent_centers:
            continue
        px, py = parent_centers[parent_name]
        n = len(children)
        dist = _safe_orbit_distance(n, child_radius, center_dist, padding) if child_radius else center_dist
        for j, child_name in enumerate(children):
            angle = 2 * math.pi * j / n - math.pi / 2
            child_centers[child_name] = (
                px + int(dist * math.cos(angle)),
                py + int(dist * math.sin(angle)),
            )
    return child_centers


def _calc_row_positions(parent_to_children, row_y, child_size, slide_width):
    """Calculate child positions in a centered horizontal row.
    Returns dict of child_name -> (cx, cy) and list of (parent_name, child_name).
    """
    all_children = []
    for parent_name, children in parent_to_children.items():
        for child_name in children:
            all_children.append((parent_name, child_name))

    if not all_children:
        return {}, []

    padding = Inches(0.3)
    total_width = len(all_children) * child_size + (len(all_children) - 1) * padding
    start_x = (slide_width - total_width) // 2 + child_size // 2

    child_centers = {}
    for i, (parent_name, child_name) in enumerate(all_children):
        cx = start_x + i * (child_size + padding)
        child_centers[child_name] = (cx, row_y)

    return child_centers, all_children


def _calc_l1_agents_surrounding(l1_to_agents, sheet_cfg, agent_size, padding=0,
                                top_margin=None):
    """Calculate L1 and agent positions for surrounding layout.
    Auto-expands orbit distances per cluster and spaces clusters apart.
    Returns l1_centers, agent_centers.
    """
    configured_dist = Inches(sheet_cfg["center_distance_inches"])
    agent_radius = agent_size // 2
    cluster_padding = Inches(0.3)
    start_x = Inches(1.0)
    center_y = top_margin + Inches(2.5) if top_margin is not None else Inches(3.0)

    l1_centers = {}
    agent_centers = {}

    # First pass: compute per-cluster orbit radius
    cluster_radii = []
    for l1_name, agents in l1_to_agents.items():
        n = len(agents)
        dist = _safe_orbit_distance(n, agent_radius, configured_dist, padding)
        cluster_radii.append(dist + agent_radius)

    # Place clusters so they don't overlap
    cx = start_x + cluster_radii[0]
    for i, (l1_name, agents) in enumerate(l1_to_agents.items()):
        if i > 0:
            cx += cluster_radii[i] + cluster_padding

        cy = center_y
        l1_centers[l1_name] = (int(cx), cy)

        n = len(agents)
        dist = _safe_orbit_distance(n, agent_radius, configured_dist, padding)
        for j, agent_name in enumerate(agents):
            angle = 2 * math.pi * j / n - math.pi / 2
            agent_centers[agent_name] = (
                int(cx + dist * math.cos(angle)),
                int(cy + dist * math.sin(angle)),
            )

        if i < len(cluster_radii) - 1:
            cx += cluster_radii[i] + cluster_padding

    return l1_centers, agent_centers


def _calc_l1_agents_bottom(l1_to_agents, l1_size, agent_size, top_margin=None):
    """Calculate L1 and agent positions for bottom layout.
    Returns l1_centers, agent_centers, agent_parent_list.
    """
    slide_width = SLIDE_WIDTH
    margin = top_margin if top_margin is not None else Inches(0.5)

    # L1 row
    l1_names = list(l1_to_agents.keys())
    l1_padding = Inches(0.5)
    total_l1_width = len(l1_names) * l1_size + (len(l1_names) - 1) * l1_padding
    l1_start_x = (slide_width - total_l1_width) // 2 + l1_size // 2
    l1_y = margin + Inches(1.0)

    l1_centers = {}
    for i, name in enumerate(l1_names):
        l1_centers[name] = (l1_start_x + i * (l1_size + l1_padding), l1_y)

    # Agent row
    all_agents = []
    for l1_name, agents in l1_to_agents.items():
        for agent_name in agents:
            all_agents.append((l1_name, agent_name))

    agent_padding = Inches(0.3)
    total_agent_width = len(all_agents) * agent_size + (len(all_agents) - 1) * agent_padding
    agent_start_x = (slide_width - total_agent_width) // 2 + agent_size // 2
    agent_y = margin + Inches(4.0)

    agent_centers = {}
    for i, (l1_name, agent_name) in enumerate(all_agents):
        agent_centers[agent_name] = (
            agent_start_x + i * (agent_size + agent_padding), agent_y,
        )

    return l1_centers, agent_centers, all_agents


# ---------------------------------------------------------------------------
# Connector collection helpers
# ---------------------------------------------------------------------------

class Connector(NamedTuple):
    """A line between two circles. begin and end are (kind, name) of the circles;
    the sites are the connection points on them that (x1, y1) and (x2, y2) sit on."""
    x1: int
    y1: int
    x2: int
    y2: int
    color: RGBColor
    weight: int
    begin: tuple
    begin_site: int
    end: tuple
    end_site: int


# PowerPoint's oval has eight connection points, 45 degrees apart, numbered
# anticlockwise from the top: 0 top, 1 top-left, 2 left, ... 7 top-right.
OVAL_SITES = 8


def _site_towards(from_center, to_center):
    """The oval connection point nearest the direction from one centre to another."""
    angle = math.atan2(to_center[1] - from_center[1], to_center[0] - from_center[0])
    clockwise_from_right = math.floor(angle / (math.pi / 4) + 0.5)
    return (6 - clockwise_from_right) % OVAL_SITES


def _site_position(center, size, site):
    """Where a connection point is on a circle of the given diameter."""
    angle = (6 - site) * math.pi / 4  # clockwise from 3 o'clock, as y points down
    r = size / 2
    return (round(center[0] + r * math.cos(angle)),
            round(center[1] + r * math.sin(angle)))


def _collect_connectors(parent_centers, child_centers, parent_to_children,
                        parent_style, child_style, conn_color, conn_weight):
    """Build a Connector for each parent->child pair, from the parent's connection
    point nearest the child to the opposite point on the child."""
    connectors = []
    for parent_name, children in parent_to_children.items():
        if parent_name not in parent_centers:
            continue
        parent = parent_centers[parent_name]
        for child_name in children:
            if child_name in child_centers:
                child = child_centers[child_name]
                begin_site = _site_towards(parent, child)
                end_site = (begin_site + OVAL_SITES // 2) % OVAL_SITES
                connectors.append(Connector(
                    *_site_position(parent, parent_style["size"], begin_site),
                    *_site_position(child, child_style["size"], end_site),
                    conn_color, conn_weight,
                    (parent_style["kind"], parent_name), begin_site,
                    (child_style["kind"], child_name), end_site))
    return connectors


# ---------------------------------------------------------------------------
# Main build
# ---------------------------------------------------------------------------

def _calc_harvey_position(circle_cx, circle_cy, circle_size, hb_size, offset, position):
    """Calculate Harvey ball center given the parent circle center and config."""
    r = circle_size // 2
    hb_r = hb_size // 2
    dist = r + offset + hb_r  # from circle center to harvey ball center

    positions = {
        "bottom-right": (math.pi / 4),       # 45 degrees
        "bottom-left":  (3 * math.pi / 4),   # 135 degrees
        "top-left":     (5 * math.pi / 4),   # 225 degrees
        "top-right":    (7 * math.pi / 4),   # 315 degrees
        "right":        (0,),
        "bottom":       (math.pi / 2,),
        "left":         (math.pi,),
        "top":          (3 * math.pi / 2,),
    }

    angle = positions.get(position, math.pi / 4)  # default bottom-right
    if isinstance(angle, tuple):
        angle = angle[0]

    hx = circle_cx + int(dist * math.cos(angle))
    hy = circle_cy + int(dist * math.sin(angle))
    return hx, hy


def _draw_all_harvey_balls(slide, harvey_balls):
    """Draw all Harvey balls. Each entry: (cx, cy, size, progress, outline_color,
    outline_weight, fill_color, bg_color)."""
    for cx, cy, size, progress, oc, ow, fc, bg in harvey_balls:
        draw_harvey_ball(slide, cx, cy, size, progress, oc, ow, fc, bg)


class Layout(NamedTuple):
    """Everything layout_slide placed, ready to check and draw.
    harvey_owners[i] is the circle ("Agent A1") harvey_balls[i] belongs to.
    Detail slides have a title; the overview has none."""
    connectors: list
    circles: list
    harvey_balls: list
    harvey_owners: list
    title: Optional[str] = None


class HarveySettings(NamedTuple):
    size: int
    offset: int
    position: str
    outline_color: RGBColor
    outline_weight: int
    fill_color: RGBColor
    background_color: RGBColor


def _harvey_settings(config):
    """The harvey_ball section of the config, or None when balls are off."""
    cfg = config["sheets"].get("Components", {}).get("harvey_ball", {})
    if not cfg or not cfg.get("enabled", True):
        return None
    return HarveySettings(
        Inches(cfg.get("size_inches", 0.15)), Inches(cfg.get("offset_inches", 0.08)),
        cfg.get("position", "bottom-right"),
        hex_to_rgb(cfg.get("outline_color", "000000")),
        Pt(cfg.get("outline_weight_pt", 0.75)),
        hex_to_rgb(cfg.get("fill_color", "2E75B6")),
        hex_to_rgb(cfg.get("background_color", "FFFFFF")))


def layout_slide(config, l1_to_agents, agent_to_tools, component_progress,
                 warnings=None):
    """Work out where every connector, circle and Harvey ball goes. Writes no file.

    Components names with no circle on the slide are appended to warnings.
    """
    l12a_cfg = config["sheets"]["L12A"]
    a2t_cfg = config["sheets"]["A2T"]
    styles = _circle_styles(config)
    l1_style, agent_style, tool_style = styles["L1"], styles["Agent"], styles["Tool"]

    # Auto-spacing config
    auto_cfg = config.get("auto_spacing", {})
    auto_enabled = auto_cfg.get("enabled", False)
    auto_padding = Inches(auto_cfg.get("padding_inches", 0.05)) if auto_enabled else 0

    # Slide layout config
    slide_cfg = config.get("slide", {})
    top_margin = Inches(slide_cfg.get("top_margin_inches", 0.5))

    agent_layout = l12a_cfg.get("agent_layout", "bottom")
    if agent_layout == "surrounding":
        l1_centers, agent_centers = _calc_l1_agents_surrounding(
            l1_to_agents, l12a_cfg, agent_style["size"],
            padding=auto_padding, top_margin=top_margin)
    else:
        l1_centers, agent_centers, _ = _calc_l1_agents_bottom(
            l1_to_agents, l1_style["size"], agent_style["size"],
            top_margin=top_margin)

    tool_layout = a2t_cfg.get("tool_layout", "top")
    if tool_layout == "surrounding":
        center_dist = Inches(a2t_cfg["center_distance_inches"])
        tool_centers = _calc_surrounding_positions(
            agent_to_tools, agent_centers, center_dist,
            child_radius=tool_style["size"] // 2, padding=auto_padding)
    else:
        tool_centers, _ = _calc_row_positions(
            agent_to_tools, row_y=top_margin,
            child_size=tool_style["size"], slide_width=SLIDE_WIDTH)

    centers = {"L1": l1_centers, "Agent": agent_centers, "Tool": tool_centers}
    if warnings is not None and _harvey_settings(config):
        missing = {}
        for ctype, cname in component_progress:
            if ctype in centers and cname not in centers[ctype]:
                missing.setdefault(ctype, []).append(cname)
        validate.warn_components_off_slide(missing, warnings)

    return _assemble(config, l1_to_agents, agent_to_tools, component_progress,
                     centers, styles, _harvey_settings(config))


def _assemble(config, l1_to_agents, agent_to_tools, component_progress, centers,
              styles, harvey, title=None):
    """Turn circle centers (kind -> name -> (x, y)) into a Layout: the lines
    between them, the circles, and a Harvey ball for each one with progress."""
    connectors = []
    for sheet, parent, child, pairs in (("L12A", "L1", "Agent", l1_to_agents),
                                        ("A2T", "Agent", "Tool", agent_to_tools)):
        conn_cfg = config["sheets"][sheet]["connector"]
        if conn_cfg.get("enabled", True):
            connectors += _collect_connectors(
                centers[parent], centers[child], pairs, styles[parent], styles[child],
                hex_to_rgb(conn_cfg["color"]), Pt(conn_cfg["weight_pt"]))

    circles = [(cx, cy, styles[kind], name)
               for kind in ("L1", "Agent", "Tool")
               for name, (cx, cy) in centers[kind].items()]

    harvey_balls = []
    harvey_owners = []
    if harvey:
        for (ctype, cname), progress in component_progress.items():
            if cname not in centers.get(ctype, {}):
                continue
            hx, hy = _calc_harvey_position(*centers[ctype][cname], styles[ctype]["size"],
                                           harvey.size, harvey.offset, harvey.position)
            harvey_balls.append((hx, hy, harvey.size, progress, harvey.outline_color,
                                 harvey.outline_weight, harvey.fill_color,
                                 harvey.background_color))
            harvey_owners.append(f"{ctype} {cname}")

    return Layout(connectors, circles, harvey_balls, harvey_owners, title)


# Where things go on a detail slide: a title across the top, the group below it.
DETAIL_MARGIN = Inches(0.4)
TITLE_TOP = Inches(0.3)
TITLE_HEIGHT = Inches(0.6)
DETAIL_AREA = (DETAIL_MARGIN, TITLE_TOP + TITLE_HEIGHT + Inches(0.1),
               SLIDE_WIDTH - DETAIL_MARGIN, SLIDE_HEIGHT - DETAIL_MARGIN)


def layout_detail_slides(config, l1_to_agents, agent_to_tools, component_progress):
    """One Layout per L1 group, scaled to fill its slide, or [] when the config
    has no detail_slides section or it is switched off."""
    cfg = config.get("detail_slides") or {}
    if not cfg.get("enabled", False):
        return []
    styles = _circle_styles(config)
    harvey = _harvey_settings(config)
    padding = Inches(config.get("auto_spacing", {}).get("padding_inches", 0.05))

    def ball_for(kind, name):
        if not harvey or (kind, name) not in component_progress:
            return None
        return (*_calc_harvey_position(0, 0, styles[kind]["size"], harvey.size,
                                       harvey.offset, harvey.position), harvey.size)

    if harvey:
        # A ball at the bottom right can sit on a long label. There is room here to
        # start the labels just below it.
        for style in styles.values():
            _, y = _calc_harvey_position(0, 0, style["size"], harvey.size,
                                         harvey.offset, harvey.position)
            below_ball = y + harvey.size // 2 - style["size"] // 2
            style["label_gap"] = max(validate.LABEL_GAP,
                                     below_ball - validate.LABEL_TOP_INSET)

    layouts = []
    for l1_name, agents in l1_to_agents.items():
        tools = {a: agent_to_tools[a] for a in agents if a in agent_to_tools}
        pairs = []
        if config["sheets"]["L12A"]["connector"].get("enabled", True):
            pairs += [(("L1", l1_name), ("Agent", a)) for a in agents]
        if config["sheets"]["A2T"]["connector"].get("enabled", True):
            pairs += [(("Agent", a), ("Tool", t)) for a in tools for t in tools[a]]
        centers, scale = detail.best_group(
            l1_name, agents, tools,
            lambda kind, name: detail.circle_parts(styles[kind], name, ball_for(kind, name)),
            Inches(config["sheets"]["L12A"]["center_distance_inches"]),
            Inches(config["sheets"]["A2T"]["center_distance_inches"]), padding,
            DETAIL_AREA, cfg.get("max_scale", 2.5), pairs)
        layouts.append(_assemble(
            config, {l1_name: agents}, tools, component_progress, centers,
            {kind: _scaled_style(style, scale) for kind, style in styles.items()},
            harvey and harvey._replace(size=int(harvey.size * scale),
                                       offset=int(harvey.offset * scale)),
            title=l1_name))
    return layouts


def check_layout(layout):
    """Warnings for anything in the layout that crosses a slide edge."""
    return validate.check_off_slide(layout.circles, layout.harvey_balls,
                                    layout.harvey_owners, SLIDE_WIDTH, SLIDE_HEIGHT)


def _draw_layout(slide, layout):
    """Connectors first, then circles, then Harvey balls, so connectors are behind."""
    lines = _draw_all_connectors(slide, layout.connectors)
    shapes = _draw_all_circles(slide, layout.circles)
    _glue_all_connectors(layout.connectors, lines, shapes)
    _draw_all_harvey_balls(slide, layout.harvey_balls)


def _set_title(slide, text, font_size):
    """Fill the slide's title placeholder, shrinking a long title to one line."""
    title = slide.shapes.title
    title.left, title.top = DETAIL_MARGIN, TITLE_TOP
    title.width, title.height = SLIDE_WIDTH - 2 * DETAIL_MARGIN, TITLE_HEIGHT
    title.text_frame.text = text
    room = title.width - 2 * validate.LABEL_SIDE_INSET
    one_line = int(room / (len(text) * validate.CHAR_WIDTH_PER_FONT))
    title.text_frame.paragraphs[0].font.size = Emu(max(Pt(8), min(Pt(font_size), one_line)))


def save_slides(config, layout, details=()):
    """Draw the overview, then a slide per detail layout, and save the deck to
    config["output_file"]."""
    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT
    _draw_layout(prs.slides.add_slide(prs.slide_layouts[6]), layout)  # 6 = Blank

    title_size = (config.get("detail_slides") or {}).get("title_font_size", 24)
    for one in details:
        slide = prs.slides.add_slide(prs.slide_layouts[5])  # 5 = Title Only
        _set_title(slide, one.title, title_size)
        _draw_layout(slide, one)

    output_path = ROOT_DIR / config["output_file"]
    output_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output_path))
    return output_path


def build_slide(config, l1_to_agents, agent_to_tools, component_progress):
    """Lay out and save the overview slide on its own in one step (no checks).
    Returns the output path and the connectors, circles and Harvey balls drawn."""
    layout = layout_slide(config, l1_to_agents, agent_to_tools, component_progress)
    output_path = save_slides(config, layout)
    return output_path, layout.connectors, layout.circles, layout.harvey_balls


def _emu_to_px(emu, dpi):
    """Convert EMU to pixels at the given DPI. 1 inch = 914400 EMU."""
    return int(emu * dpi / 914400)


def _rgb_to_tuple(rgb_color):
    """Convert an RGBColor to an (R, G, B) tuple for Pillow."""
    return (rgb_color[0], rgb_color[1], rgb_color[2])


def render_png(config, all_connectors, all_circles, all_harvey_balls):
    """Render the overview slide to a PNG image using Pillow."""
    screenshot_cfg = config.get("screenshot", {})
    if not screenshot_cfg.get("enabled", False):
        return None

    dpi = screenshot_cfg.get("dpi", 150)

    width_px = _emu_to_px(SLIDE_WIDTH, dpi)
    height_px = _emu_to_px(SLIDE_HEIGHT, dpi)

    img = Image.new("RGB", (width_px, height_px), "white")
    draw = ImageDraw.Draw(img)

    # Draw connectors
    for c in all_connectors:
        ends = [(_emu_to_px(c.x1, dpi), _emu_to_px(c.y1, dpi)),
                (_emu_to_px(c.x2, dpi), _emu_to_px(c.y2, dpi))]
        draw.line(ends, fill=_rgb_to_tuple(c.color),
                  width=max(1, _emu_to_px(c.weight, dpi)))

    # Draw circles
    for cx, cy, style, text in all_circles:
        size = style["size"]
        r_px = _emu_to_px(size // 2, dpi)
        cx_px = _emu_to_px(cx, dpi)
        cy_px = _emu_to_px(cy, dpi)

        fill = _rgb_to_tuple(style["fill_color"])
        draw.ellipse(
            [(cx_px - r_px, cy_px - r_px), (cx_px + r_px, cy_px + r_px)],
            fill=fill, outline=(0, 0, 0), width=1,
        )

        # Text inside circle
        abbrev = style.get("abbrev_chars", 0)
        display_text = text[:abbrev] if abbrev > 0 and len(text) > abbrev else text
        font_color = _rgb_to_tuple(style["font_color"])
        font_size_px = max(8, _emu_to_px(style["font_size"], dpi))

        try:
            font = ImageFont.truetype("arial.ttf", font_size_px)
        except (OSError, IOError):
            try:
                font = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", font_size_px)
            except (OSError, IOError):
                font = ImageFont.load_default()

        bbox = draw.textbbox((0, 0), display_text, font=font)
        tw = bbox[2] - bbox[0]
        th = bbox[3] - bbox[1]
        draw.text((cx_px - tw // 2, cy_px - th // 2), display_text,
                  fill=font_color, font=font)

        # Label below circle if abbreviated
        if abbrev > 0 and len(text) > abbrev:
            label_size_px = max(6, font_size_px * 2 // 3)
            try:
                label_font = ImageFont.truetype("arial.ttf", label_size_px)
            except (OSError, IOError):
                try:
                    label_font = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", label_size_px)
                except (OSError, IOError):
                    label_font = ImageFont.load_default()
            lbbox = draw.textbbox((0, 0), text, font=label_font)
            lw = lbbox[2] - lbbox[0]
            draw.text((cx_px - lw // 2, cy_px + r_px + 2), text,
                      fill=font_color, font=label_font)

    # Draw Harvey balls: background, filled part, then outline on top
    for cx, cy, size, progress, oc, ow, fc, bg in all_harvey_balls:
        progress = _harvey_progress(progress)
        r_px = _emu_to_px(size // 2, dpi)
        cx_px = _emu_to_px(cx, dpi)
        cy_px = _emu_to_px(cy, dpi)
        box = [(cx_px - r_px, cy_px - r_px), (cx_px + r_px, cy_px + r_px)]

        draw.ellipse(box, fill=_rgb_to_tuple(bg))
        if progress == HARVEY_STEPS:
            draw.ellipse(box, fill=_rgb_to_tuple(fc))
        elif progress > 0:
            # Pillow wants end > start, so unwrap past 360 instead of using % 360
            end = HARVEY_START_DEG + 360 * progress // HARVEY_STEPS
            draw.pieslice(box, HARVEY_START_DEG, end, fill=_rgb_to_tuple(fc))
        draw.ellipse(box, outline=_rgb_to_tuple(oc),
                     width=max(1, _emu_to_px(ow, dpi)))

    output_path = ROOT_DIR / screenshot_cfg["output_file"]
    output_path.parent.mkdir(parents=True, exist_ok=True)
    img.save(str(output_path), "PNG")
    return output_path


def parse_args(argv=None):
    parser = argparse.ArgumentParser(
        description="Build PowerPoint hierarchy slides (and a PNG preview) "
                    "from an Excel workbook.")
    parser.add_argument("--config", type=Path, default=DEFAULT_CONFIG,
                        help="YAML config (default: config/config.yaml in the repo)")
    parser.add_argument("--input", type=Path,
                        help="Excel workbook to read (overrides input_file)")
    parser.add_argument("--output", type=Path,
                        help=".pptx file to write (overrides output_file)")
    parser.add_argument("--png", type=Path,
                        help="PNG preview to write (overrides screenshot.output_file; "
                             "still only written when screenshot.enabled is true)")
    parser.add_argument("--strict", action="store_true",
                        help="treat warnings as errors: print them, write nothing, "
                             "exit with code 1")
    args = parser.parse_args(argv)

    # Command-line paths are relative to where the user is, so make them absolute
    # here; ROOT_DIR / an absolute path is that path, so the rest of the code is unchanged.
    for name in ("config", "input", "output", "png"):
        value = getattr(args, name)
        if value is not None:
            setattr(args, name, value.expanduser().resolve())

    if not args.config.is_file():
        parser.error(f"config file not found: {args.config}")
    if args.input is not None and not args.input.is_file():
        parser.error(f"input file not found: {args.input}")
    return args, parser


def main(argv=None):
    args, parser = parse_args(argv)
    config = load_config(args.config)
    if args.input is not None:
        config["input_file"] = str(args.input)
    if args.output is not None:
        config["output_file"] = str(args.output)
    if args.png is not None:
        config.setdefault("screenshot", {})["output_file"] = str(args.png)

    input_path = ROOT_DIR / config["input_file"]
    if not input_path.is_file():
        parser.error(f"input file not found: {input_path} (from input_file in {args.config})")

    warnings = []
    try:
        l1_to_agents, agent_to_tools, component_progress = read_all_data(config, warnings)
    except WorkbookError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 1

    print("L1 -> Agents:")
    for l1, agents in l1_to_agents.items():
        print(f"  {l1}: {agents}")

    print("Agent -> Tools:")
    for agent, tools in agent_to_tools.items():
        print(f"  {agent}: {tools}")

    print("Component Progress:")
    for (ctype, cname), prog in component_progress.items():
        print(f"  {ctype}/{cname}: {prog}")

    layout = layout_slide(config, l1_to_agents, agent_to_tools, component_progress,
                          warnings)
    warnings += check_layout(layout)

    for message in warnings:
        print(f"warning: {message}", file=sys.stderr)
    if warnings:
        count = len(warnings)
        print(f"{count} warning{'s' if count != 1 else ''}", file=sys.stderr)
        if args.strict:
            print("error: --strict is set, so nothing was written", file=sys.stderr)
            return 1

    details = layout_detail_slides(config, l1_to_agents, agent_to_tools,
                                   component_progress)
    output = save_slides(config, layout, details)
    print(f"Saved to {output} ({1 + len(details)} slide{'s' if details else ''})")

    png_path = render_png(config, layout.connectors, layout.circles, layout.harvey_balls)
    if png_path:
        print(f"Screenshot saved to {png_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
