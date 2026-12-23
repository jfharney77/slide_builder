"""
Checks on the workbook and on the finished layout.

Reading the workbook can turn up two kinds of problem. A WorkbookError means
there is nothing sensible to draw (a sheet is missing, L12A is empty) and the
run stops before writing anything. Everything else is a warning: the row is
skipped or drawn the safe way, and the message says which sheet and row to fix.

The off-slide check runs on the laid-out circles and Harvey balls, before the
.pptx is written, so --strict can refuse to write a slide that overflows.
"""

import math

from pptx.util import Inches


# python-pptx's default slide, which is what build_slide draws on.
SLIDE_WIDTH = Inches(10)
SLIDE_HEIGHT = Inches(7.5)

HARVEY_MAX = 4
COMPONENT_TYPES = ("L1", "Agent", "Tool")

# Labels under abbreviated circles are 1.5 x 0.3 inch text boxes. Most names are
# much narrower than the box, so the check uses an estimate of the text itself:
# 0.6 x font size per character is about right for the default Calibri, and
# text wider than the box wraps onto more lines.
LABEL_BOX_WIDTH = Inches(1.5)
LABEL_BOX_HEIGHT = Inches(0.3)
LABEL_GAP = Inches(0.02)          # between circle and label box, as drawn
LABEL_TOP_INSET = Inches(0.05)    # PowerPoint's default text box insets
LABEL_SIDE_INSET = Inches(0.1)
CHAR_WIDTH_PER_FONT = 0.6
LINE_HEIGHT_PER_FONT = 1.2

# Overflow smaller than this is rounding, not a shape off the slide.
TOLERANCE = Inches(0.01)


class WorkbookError(Exception):
    """The workbook can't produce a slide; stop before writing anything."""


def cell_text(value):
    """A cell as trimmed text, or None when empty. Numbers become text, so a
    name typed as 12 works; whole floats lose their '.0' (12.0 -> '12')."""
    if value is None:
        return None
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    text = str(value).strip()
    return text or None


def parse_progress(value):
    """Progress as a whole number, or None when it isn't one.

    3, 3.0 and "3" are all 3. "50%", "half" and 2.5 are None. Range is checked
    separately so the warning can say which problem it is.
    """
    if isinstance(value, bool):
        return None
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        return int(value) if value.is_integer() else None
    if isinstance(value, str):
        text = value.strip()
        if text.lstrip("-").isdigit():
            return int(text)
    return None


def _rows_text(rows):
    rows = sorted(set(rows))
    word = "row" if len(rows) == 1 else "rows"
    return f"{word} {', '.join(str(r) for r in rows)}"


def read_pairs(ws, sheet_name, header_row, parent_col, child_col, warnings,
               parent_word, child_word):
    """Read parent -> [children] from a two-column sheet.

    Returns the mapping and parent -> [row numbers]. Half-filled rows are skipped
    and exact repeats dropped, each with a warning. A child under two parents is
    kept under both (it is drawn once, with a line from each) but warned about,
    because the circle lands in the last parent's group.
    """
    mapping = {}
    parent_rows = {}
    seen = {}       # (parent, child) -> first row
    child_home = {}  # child -> (first parent, row)
    for row in range(header_row + 1, ws.max_row + 1):
        parent = cell_text(ws[f"{parent_col}{row}"].value)
        child = cell_text(ws[f"{child_col}{row}"].value)
        if parent is None and child is None:
            continue
        if parent is None or child is None:
            missing = parent_word if parent is None else child_word
            have = child if parent is None else parent
            warnings.append(f"{sheet_name} row {row}: {have} has no {missing}; "
                            f"row skipped")
            continue
        if (parent, child) in seen:
            warnings.append(f"{sheet_name} row {row}: {child} under {parent} repeats "
                            f"row {seen[(parent, child)]}; repeat dropped")
            continue
        seen[(parent, child)] = row
        if child in child_home and child_home[child][0] != parent:
            first, first_row = child_home[child]
            warnings.append(f"{sheet_name} row {row}: {child} is also under {first} "
                            f"(row {first_row}); it is drawn once, in the last "
                            f"{parent_word}'s group")
        child_home.setdefault(child, (parent, row))
        mapping.setdefault(parent, []).append(child)
        parent_rows.setdefault(parent, []).append(row)
    return mapping, parent_rows


def warn_unknown_agents(agent_to_tools, agent_rows, known_agents, warnings):
    """A2T agents that aren't in L12A have nowhere to go; say so, then drop them."""
    kept = {}
    for agent, tools in agent_to_tools.items():
        if agent in known_agents:
            kept[agent] = tools
            continue
        count = len(tools)
        noun = "tool" if count == 1 else "tools"
        warnings.append(f"A2T {_rows_text(agent_rows[agent])}: agent {agent} isn't in "
                        f"L12A; its {count} {noun} skipped")
    return kept


def read_component_rows(ws, header_row, type_col, name_col, prog_col, warnings):
    """Read the Components sheet into (type, name) -> progress 0..4.

    Bad progress is drawn as an empty ball (0) with a warning, never a crash.
    Returns the progress dict and (type, name) -> row for later messages.
    """
    progress = {}
    rows = {}
    for row in range(header_row + 1, ws.max_row + 1):
        ctype = cell_text(ws[f"{type_col}{row}"].value)
        cname = cell_text(ws[f"{name_col}{row}"].value)
        raw = ws[f"{prog_col}{row}"].value
        if raw is not None and cell_text(raw) is None:
            raw = None
        if ctype is None and cname is None and raw is None:
            continue
        missing = [word for word, value in
                   (("type", ctype), ("name", cname), ("progress", raw)) if value is None]
        if missing:
            warnings.append(f"Components row {row}: no {' or '.join(missing)}; row skipped")
            continue
        if ctype not in COMPONENT_TYPES:
            warnings.append(f"Components row {row}: type {ctype!r} isn't L1, Agent or "
                            f"Tool; row skipped")
            continue
        value = parse_progress(raw)
        if value is None:
            warnings.append(f"Components row {row}: progress {raw!r} for {ctype} {cname} "
                            f"isn't a whole number from 0 to {HARVEY_MAX}; drawn empty")
            value = 0
        elif not 0 <= value <= HARVEY_MAX:
            warnings.append(f"Components row {row}: progress {value} for {ctype} {cname} "
                            f"is outside 0 to {HARVEY_MAX}; drawn empty")
            value = 0
        key = (ctype, cname)
        if key in rows:
            warnings.append(f"Components row {row}: {ctype} {cname} is also on row "
                            f"{rows[key]}; using row {row}")
        progress[key] = value
        rows[key] = row
    return progress, rows


def warn_components_off_slide(missing, warnings):
    """One line per type for Components names that have no circle on the slide."""
    for ctype in COMPONENT_TYPES:
        names = missing.get(ctype)
        if not names:
            continue
        count = len(names)
        noun = "name has" if count == 1 else "names have"
        warnings.append(f"Components: {count} {ctype} {noun} no circle on the slide: "
                        f"{', '.join(names)}")


# ---------------------------------------------------------------------------
# Off-slide check
# ---------------------------------------------------------------------------

def _overflow(left, top, right, bottom, width, height):
    """List of (edge, amount) for each slide edge the box crosses."""
    out = []
    for edge, amount in (("left", -left), ("top", -top),
                         ("right", right - width), ("bottom", bottom - height)):
        if amount > TOLERANCE:
            out.append((edge, amount))
    return out


def _describe(what, overflow):
    parts = [f"{amount / 914400:.2f} in past the {edge} edge" for edge, amount in overflow]
    return f"off slide: {what} runs " + " and ".join(parts)


def label_box(cx, cy, style, text):
    """Estimated (left, top, right, bottom) of the label under an abbreviated
    circle, or None when the circle has no label. style["scale"] is set on detail
    slides, where the text box is scaled with the circle."""
    abbrev = style.get("abbrev_chars", 0)
    if not (abbrev > 0 and len(text) > abbrev):
        return None
    font = style.get("label_font_size") or style["font_size"]
    text_width = int(len(text) * font * CHAR_WIDTH_PER_FONT)
    # The box wraps words, so a long name becomes several lines of the box's width.
    scale = style.get("scale", 1)
    line_width = int((LABEL_BOX_WIDTH - 2 * LABEL_SIDE_INSET) * scale)
    lines = max(1, math.ceil(text_width / line_width))
    width = min(text_width, line_width)
    top = (cy + style["size"] // 2 + style.get("label_gap", LABEL_GAP)
           + int(LABEL_TOP_INSET * scale))
    return (cx - width // 2, top, cx + width // 2,
            top + int(lines * font * LINE_HEIGHT_PER_FONT))


def check_off_slide(circles, harvey_balls, harvey_owners,
                    width=SLIDE_WIDTH, height=SLIDE_HEIGHT):
    """Warnings for circles, labels and Harvey balls that cross a slide edge.

    circles: (cx, cy, style, text) as build_slide draws them; style["kind"]
    names the circle type. harvey_balls: (cx, cy, size, ...) tuples, with
    harvey_owners giving the "Agent A1" each one belongs to. A label or ball is
    only reported when its own circle fits, so one overflowing circle is one line.
    """
    warnings = []
    off_owners = set()
    for cx, cy, style, text in circles:
        owner = f"{style.get('kind', 'Circle')} {text}"
        r = style["size"] // 2
        over = _overflow(cx - r, cy - r, cx + r, cy + r, width, height)
        if over:
            warnings.append(_describe(owner, over))
            off_owners.add(owner)
            continue
        box = label_box(cx, cy, style, text)
        if box is not None:
            over = _overflow(*box, width, height)
            if over:
                warnings.append(_describe(f"the label under {owner}", over))
    for ball, owner in zip(harvey_balls, harvey_owners):
        if owner in off_owners:
            continue
        cx, cy, size = ball[0], ball[1], ball[2]
        r = size // 2
        over = _overflow(cx - r, cy - r, cx + r, cy + r, width, height)
        if over:
            warnings.append(_describe(f"the Harvey ball for {owner}", over))
    return warnings

