"""One extra slide per L1 group: what is on it, that nothing overlaps, and that it fits."""

import itertools
import math

import pytest
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.util import Inches, Pt

import detail
import main
import validate


def config(**detail_cfg):
    cfg = main.load_config()
    cfg["detail_slides"].update(detail_cfg)
    return cfg


def one(l1, a2t, progress=None, cfg=None):
    (layout,) = main.layout_detail_slides(cfg or config(), l1, a2t, progress or {})
    return layout


def names(layout):
    return [(style["kind"], text) for _, _, style, text in layout.circles]


# ---------------------------------------------------------------------------
# What is on each slide
# ---------------------------------------------------------------------------

def test_each_group_gets_a_slide_with_only_its_own_circles():
    ops, biz = main.layout_detail_slides(
        config(), {"Ops": ["A1", "A2"], "Biz": ["A3"]}, {"A1": ["T1"], "A3": ["T2"]},
        {("Agent", "A1"): 2, ("Agent", "A3"): 1, ("Tool", "T9"): 1})
    assert (ops.title, biz.title) == ("Ops", "Biz")
    assert names(ops) == [("L1", "Ops"), ("Agent", "A1"), ("Agent", "A2"), ("Tool", "T1")]
    assert names(biz) == [("L1", "Biz"), ("Agent", "A3"), ("Tool", "T2")]
    assert ops.harvey_owners == ["Agent A1"] and biz.harvey_owners == ["Agent A3"]
    assert [(c.begin, c.end) for c in ops.connectors] == [(("Agent", "A1"), ("Tool", "T1"))]


def test_an_agent_or_tool_in_two_groups_is_on_both_slides():
    ops, biz = main.layout_detail_slides(
        config(), {"Ops": ["A1", "A2"], "Biz": ["A1", "A3"]},
        {"A1": ["T1"], "A3": ["T1"]}, {})
    for layout in (ops, biz):
        assert ("Agent", "A1") in names(layout)
        assert names(layout).count(("Tool", "T1")) == 1
    assert len(ops.connectors) == 1 and len(biz.connectors) == 2


@pytest.mark.parametrize("section", [None, {"enabled": False}, {}])
def test_off_or_missing_means_no_detail_slides(section):
    cfg = main.load_config()
    del cfg["detail_slides"]
    if section is not None:
        cfg["detail_slides"] = section
    assert main.layout_detail_slides(cfg, {"Ops": ["A1"]}, {}, {}) == []


# ---------------------------------------------------------------------------
# Nothing overlaps and everything fits
# ---------------------------------------------------------------------------

def pieces(layout):
    """(owner, 'disc', x, y, r) and (owner, 'box', l, t, r, b) for the finished slide."""
    out = []
    for cx, cy, style, text in layout.circles:
        owner = f"{style['kind']} {text}"
        out.append((owner, "disc", cx, cy, style["size"] / 2))
        box = validate.label_box(cx, cy, style, text)
        if box:
            out.append((owner, "box", *box))
    for ball, owner in zip(layout.harvey_balls, layout.harvey_owners):
        out.append((owner, "disc", ball[0], ball[1], ball[2] / 2))
    return out


def overlap(a, b):
    """Whether two pieces share more than a rounding error (0.005 in) of space."""
    slack = Inches(0.005)
    if a[1] == b[1] == "disc":
        return math.dist(a[2:4], b[2:4]) < a[4] + b[4] - slack
    if a[1] == b[1]:
        return (min(a[4], b[4]) - max(a[2], b[2]) > slack and
                min(a[5], b[5]) - max(a[3], b[3]) > slack)
    disc, box = (a, b) if a[1] == "disc" else (b, a)
    nearest = (min(max(disc[2], box[2]), box[4]), min(max(disc[3], box[3]), box[5]))
    return math.dist(disc[2:4], nearest) < disc[4] - slack


LONG = {
    "l1": {"Customer care": ["Refund handler", "Order tracker", "Returns desk",
                             "Complaint triage"]},
    "a2t": {"Refund handler": ["Payments API", "CRM", "Email sender"],
            "Order tracker": ["Shipping API", "CRM", "Carrier lookup", "Maps"],
            "Returns desk": ["Label printer", "Warehouse API"]},
}
BIG = {
    "l1": {"Operations": [f"Agent {i}" for i in range(12)]},
    "a2t": {f"Agent {i}": [f"Tool {i}-{j}" for j in range(6)] for i in range(12)},
}
CASES = {
    "long names": LONG,
    "12 agents x 6 tools": BIG,
    "one agent": {"l1": {"Billing": ["Invoice builder"]}, "a2t": {}},
    "one agent, one tool": {"l1": {"Billing": ["Invoice builder"]},
                            "a2t": {"Invoice builder": ["Ledger"]}},
    "two agents, uneven": {"l1": {"Knowledge": ["Doc search", "FAQ writer"]},
                           "a2t": {"Doc search": [f"Source {i}" for i in range(9)]}},
    "very long names": {"l1": {"L" * 80: ["B" * 60, "C" * 60]}, "a2t": {"B" * 60: ["D" * 60] }},
    "40 agents": {"l1": {"Ops": [f"A{i}" for i in range(40)]}, "a2t": {}},
}


@pytest.mark.parametrize("case", CASES)
@pytest.mark.parametrize("position", ["bottom-right", "top-left", "bottom", "right"])
def test_nothing_overlaps_and_it_fits_under_the_title(case, position):
    l1, a2t = CASES[case]["l1"], CASES[case]["a2t"]
    progress = {("L1", name): 1 for name in l1}
    progress.update({("Agent", a): 2 for agents in l1.values() for a in agents})
    progress.update({("Tool", t): 3 for tools in a2t.values() for t in tools})
    cfg = config()
    cfg["sheets"]["Components"]["harvey_ball"]["position"] = position
    layout = one(l1, a2t, progress, cfg)
    everything = pieces(layout)

    clashes = [(a[0], b[0]) for a, b in itertools.combinations(everything, 2)
               if overlap(a, b)]
    assert clashes == []  # includes a label under its own Harvey ball

    left, top, right, bottom = main.DETAIL_AREA
    slack = Inches(0.01)
    for owner, kind, *where in everything:
        if kind == "disc":
            x, y, r = where
            where = (x - r, y - r, x + r, y + r)
        assert where[0] >= left - slack and where[1] >= top - slack, owner
        assert where[2] <= right + slack and where[3] <= bottom + slack, owner
    assert main.check_layout(layout) == []


# ---------------------------------------------------------------------------
# Scale and arrangement
# ---------------------------------------------------------------------------

def test_a_small_group_stops_at_max_scale():
    layout = one({"Ops": ["A1"]}, {}, cfg=config(max_scale=1.5))
    (_, _, l1, _), (_, _, agent, _) = layout.circles
    assert l1["size"] == int(Inches(0.75) * 1.5) and agent["font_size"] == int(Pt(8) * 1.5)


def test_harvey_balls_scale_with_their_circle():
    layout = one({"Ops": ["A1"]}, {}, {("Agent", "A1"): 1}, config(max_scale=2))
    assert layout.harvey_balls[0][2] == Inches(0.12) * 2


def test_two_tools_go_either_side_so_no_line_crosses_a_label():
    layout = one({"Billing": ["Invoice builder"]}, {"Invoice builder": ["Ledger", "PDF maker"]})
    at = {text: (cx, cy) for cx, cy, _, text in layout.circles}
    assert at["Ledger"][1] == at["Invoice builder"][1] == at["PDF maker"][1]


def test_a_shared_tools_line_does_not_run_behind_another_circle():
    layout = one(LONG["l1"], LONG["a2t"])
    centers = {kind: {t: (x, y) for x, y, s, t in layout.circles if s["kind"] == kind}
               for kind in ("L1", "Agent", "Tool")}
    styles = {s["kind"]: s for _, _, s, _ in layout.circles}
    crossings = detail.count_crossings(
        centers, [(c.begin, c.end) for c in layout.connectors],
        lambda kind, name: detail.circle_parts(styles[kind], name))
    assert crossings[0] == 0


def test_count_crossings():
    style = {"size": 20, "font_size": 1, "abbrev_chars": 0}
    centers = {"Agent": {"A": (0, 0)}, "Tool": {"near": (50, 0), "far": (100, 0),
                                                "aside": (50, 40)}}
    parts_of = lambda kind, name: detail.circle_parts(style, name) + (
        [detail.Box(-5, 12, 5, 16)] if name == "A" else [])
    count = lambda tool: detail.count_crossings(
        centers, [(("Agent", "A"), ("Tool", tool))], parts_of)
    assert count("near") == (0, 0)
    assert count("far") == (1, 0)      # runs behind "near"
    centers["Tool"]["below"] = (0, 50)
    assert count("below") == (0, 1)    # runs through A's label


# ---------------------------------------------------------------------------
# The saved deck
# ---------------------------------------------------------------------------

def test_the_sample_deck_has_an_overview_and_three_detail_slides(tmp_path):
    assert main.main(["--output", str(tmp_path / "a.pptx"), "--png", str(tmp_path / "a.png")]) == 0
    overview, *details = Presentation(tmp_path / "a.pptx").slides
    assert overview.shapes.title is None
    assert [s.shapes.title.text for s in details] == ["Personalization", "Knowledge",
                                                      "Escalation"]
    circles = [s for s in details[0].shapes if s.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE
               and s.auto_shape_type == MSO_SHAPE.OVAL]
    assert sorted(c.text_frame.text for c in circles) == [
        "A1", "A2", "A3", "A4", "A5", "Per", "T1", "T2", "T3"]
    assert all(c.text_frame.margin_left == 0 for c in circles)
    ids = {c.shape_id for c in circles}
    lines = [s for s in details[0].shapes if s.shape_type == MSO_SHAPE_TYPE.LINE]
    assert len(lines) == 3
    for line in lines:
        ends = list(line._element.nvCxnSpPr.cNvCxnSpPr)
        assert len(ends) == 2 and {int(e.get("id")) for e in ends} <= ids


def test_a_long_title_shrinks_to_one_line(tmp_path):
    cfg = config()
    cfg["output_file"] = str(tmp_path / "a.pptx")
    l1 = {"Ops": ["A1"], "Customer operations and everything else that goes with it, "
          "worldwide": ["A2"]}
    main.save_slides(cfg, main.layout_slide(cfg, l1, {}, {}),
                     main.layout_detail_slides(cfg, l1, {}, {}))
    sizes = [s.shapes.title.text_frame.paragraphs[0].font.size
             for s in list(Presentation(tmp_path / "a.pptx").slides)[1:]]
    assert sizes[0] == Pt(24) and Pt(8) <= sizes[1] < Pt(24)
