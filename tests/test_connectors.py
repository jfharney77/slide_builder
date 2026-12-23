"""Lines are glued to the circles at both ends, so they follow in PowerPoint."""

import math

import pytest
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.oxml.ns import qn
from pptx.util import Inches

import main

CENTER = (Inches(5), Inches(3))


def around(degrees, distance=Inches(1)):
    """A point at a clockwise angle from 3 o'clock, as y points down."""
    a = math.radians(degrees)
    return (CENTER[0] + int(distance * math.cos(a)), CENTER[1] + int(distance * math.sin(a)))


# PowerPoint's own numbering for an oval, from the preset shape definitions.
@pytest.mark.parametrize("degrees,site", [
    (270, 0), (225, 1), (180, 2), (135, 3), (90, 4), (45, 5), (0, 6), (315, 7),
    (20, 6), (30, 5), (340, 6), (330, 7),  # in between goes to the nearest
])
def test_line_uses_the_point_nearest_the_other_circle(degrees, site):
    assert main._site_towards(CENTER, around(degrees)) == site


@pytest.mark.parametrize("site,dx,dy", [
    (0, 0, -1), (2, -1, 0), (4, 0, 1), (6, 1, 0),
    (1, -math.sqrt(.5), -math.sqrt(.5)), (3, -math.sqrt(.5), math.sqrt(.5)),
    (5, math.sqrt(.5), math.sqrt(.5)), (7, math.sqrt(.5), -math.sqrt(.5)),
])
def test_connection_points_are_on_the_edge(site, dx, dy):
    x, y = main._site_position(CENTER, Inches(2), site)
    assert x == pytest.approx(CENTER[0] + dx * Inches(1), abs=1)
    assert y == pytest.approx(CENTER[1] + dy * Inches(1), abs=1)


def build(tmp_path, l1, a2t, l1_lines=True, agent_layout="surrounding",
          tool_layout="surrounding"):
    """Build a slide and return (slide, its circles by shape id)."""
    config = main.load_config()
    config["output_file"] = str(tmp_path / "out.pptx")
    config["sheets"]["L12A"]["connector"]["enabled"] = l1_lines
    config["sheets"]["L12A"]["agent_layout"] = agent_layout
    config["sheets"]["A2T"]["tool_layout"] = tool_layout
    main.build_slide(config, l1, a2t, {})
    slide = Presentation(tmp_path / "out.pptx").slides[0]
    circles = {s.shape_id: s for s in slide.shapes
               if s.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE
               and s.auto_shape_type == MSO_SHAPE.OVAL}
    return slide, circles


def glued_ends(slide, circles):
    """[(parent text, child text)] for each line, checking that each stored end
    is at the connection point it names."""
    pairs = []
    for line in slide.shapes:
        if line.shape_type != MSO_SHAPE_TYPE.LINE:
            continue
        props = line._element.nvCxnSpPr.cNvCxnSpPr
        assert [e.tag for e in props] == [qn("a:stCxn"), qn("a:endCxn")]  # schema order
        names = []
        for cxn, x, y in zip(props, (line.begin_x, line.end_x), (line.begin_y, line.end_y)):
            circle = circles[int(cxn.get("id"))]
            center = (circle.left + circle.width // 2, circle.top + circle.height // 2)
            want = main._site_position(center, circle.width, int(cxn.get("idx")))
            assert (x, y) == (pytest.approx(want[0], abs=2), pytest.approx(want[1], abs=2))
            names.append(circle.text_frame.text)
        pairs.append(tuple(names))
    return pairs


L1 = {"Ops": ["A1", "A2", "A3"], "Biz": ["A4"]}
A2T = {"A1": ["T1", "T2", "T3"], "A4": ["T4"]}
PAIRS = [("Ops", "A1"), ("Ops", "A2"), ("Ops", "A3"), ("Biz", "A4"),
         ("A1", "T1"), ("A1", "T2"), ("A1", "T3"), ("A4", "T4")]


@pytest.mark.parametrize("agent_layout", ["surrounding", "bottom"])
@pytest.mark.parametrize("tool_layout", ["surrounding", "top"])
def test_every_line_is_glued_to_its_two_circles(tmp_path, agent_layout, tool_layout):
    slide, circles = build(tmp_path, L1, A2T, agent_layout=agent_layout,
                           tool_layout=tool_layout)
    assert glued_ends(slide, circles) == PAIRS


def test_a_shared_tool_has_a_glued_line_from_each_agent(tmp_path):
    slide, circles = build(tmp_path, {"Ops": ["A1", "A2"]}, {"A1": ["T1"], "A2": ["T1"]},
                           l1_lines=False)
    assert glued_ends(slide, circles) == [("A1", "T1"), ("A2", "T1")]


def test_the_same_name_at_two_levels_is_not_mixed_up(tmp_path):
    slide, circles = build(tmp_path, {"Ops": ["Ops"]}, {"Ops": ["Ops"]})
    widths = [[circles[int(c.get("id"))].width for c in s._element.nvCxnSpPr.cNvCxnSpPr]
              for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.LINE]
    assert widths == [[Inches(0.75), Inches(0.4)], [Inches(0.4), Inches(0.3)]]


def test_lines_stay_behind_the_circles(tmp_path):
    slide, _ = build(tmp_path, L1, A2T)
    is_line = [s.shape_type == MSO_SHAPE_TYPE.LINE for s in slide.shapes]
    assert is_line == sorted(is_line, reverse=True) and any(is_line)
