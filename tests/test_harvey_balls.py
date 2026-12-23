"""Harvey balls are drawn as shapes, so every colour in the config reaches the output."""

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.util import Inches, Pt

import main

OUTLINE = RGBColor(0x11, 0x22, 0x33)
FILL = RGBColor(0xC0, 0x10, 0x10)
BG = RGBColor(0x10, 0xC0, 0x10)
WEIGHT = Pt(2)
SIZE = Inches(1.0)
CENTER = (Inches(5), Inches(3))


def _ball(progress):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    main.draw_harvey_ball(slide, *CENTER, SIZE, progress, OUTLINE, WEIGHT, FILL, BG)
    (group,) = slide.shapes
    assert group.shape_type == MSO_SHAPE_TYPE.GROUP
    return list(group.shapes)


def _is_filled(shape, color):
    return shape.fill.type == 1 and shape.fill.fore_color.rgb == color  # 1 = solid


def test_layers_are_sized_and_centred_on_the_point():
    for progress in range(5):
        for shape in _ball(progress):
            assert shape.width == SIZE and shape.height == SIZE
            assert shape.left + SIZE // 2 == CENTER[0]
            assert shape.top + SIZE // 2 == CENTER[1]
            assert not shape.text_frame.text  # no glyphs


def test_empty_ball_is_background_and_outline_only():
    bg, outline = _ball(0)
    assert bg.auto_shape_type == MSO_SHAPE.OVAL and _is_filled(bg, BG)
    assert outline.auto_shape_type == MSO_SHAPE.OVAL
    assert outline.line.color.rgb == OUTLINE and outline.line.width == WEIGHT


def test_partial_balls_fill_clockwise_from_twelve_oclock():
    # PowerPoint pie angles are clockwise from 3 o'clock; python-pptx reports 0.6 per degree.
    expected_end_deg = {1: 0, 2: 90, 3: 180}
    for progress, end_deg in expected_end_deg.items():
        bg, pie, outline = _ball(progress)
        assert pie.auto_shape_type == MSO_SHAPE.PIE
        assert list(pie.adjustments) == [270 * 0.6, end_deg * 0.6]
        assert _is_filled(pie, FILL) and _is_filled(bg, BG)
        assert outline.line.color.rgb == OUTLINE


def test_full_ball_is_a_filled_circle():
    bg, full, outline = _ball(4)
    assert full.auto_shape_type == MSO_SHAPE.OVAL and _is_filled(full, FILL)


def test_outline_is_drawn_last_so_nothing_covers_it():
    for progress in range(5):
        *_, top = _ball(progress)
        assert top.fill.type == 5  # 5 = background (no fill)
        assert top.line.color.rgb == OUTLINE


def test_out_of_range_progress_is_drawn_empty():
    for progress in (-1, 5, 50):
        assert len(_ball(progress)) == 2


def _render(tmp_path, progress):
    config = {"screenshot": {"enabled": True, "dpi": 100,
                             "output_file": str(tmp_path / "ball.png")}}
    ball = (*CENTER, SIZE, progress, OUTLINE, WEIGHT, FILL, BG)
    from PIL import Image
    return Image.open(main.render_png(config, [], [], [ball])).convert("RGB")


def _quadrants(img):
    """Colour at the middle of each quadrant: top-right, bottom-right, bottom-left, top-left."""
    cx, cy = 500, 300  # CENTER at 100 dpi
    d = 20  # well inside the 50 px radius
    return [img.getpixel(p) for p in
            ((cx + d, cy - d), (cx + d, cy + d), (cx - d, cy + d), (cx - d, cy - d))]


def test_png_fills_quadrants_clockwise_from_twelve(tmp_path):
    fill, bg = tuple(FILL), tuple(BG)
    for progress in range(5):
        got = _quadrants(_render(tmp_path, progress))
        assert got == [fill] * progress + [bg] * (4 - progress), progress


def test_png_outline_uses_outline_colour(tmp_path):
    img = _render(tmp_path, 2)
    # Top of the circle, just inside its edge (radius 50 px, outline 2pt ~ 3 px).
    assert img.getpixel((500, 300 - 49)) == tuple(OUTLINE)
