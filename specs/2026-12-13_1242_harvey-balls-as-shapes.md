# Draw Harvey balls as shapes

Idea: slide_builder-1213-2 (daily repo ideas, 2026-12-13). Approved by John on 2026-12-13.

## Critique

`config/config.yaml` gives each Harvey ball five appearance settings: `size_inches`,
`outline_color`, `outline_weight_pt`, `fill_color` and `background_color`. Only `fill_color` and
(roughly) `size_inches` do anything:

- `draw_harvey_ball()` writes a Unicode character (○ ◔ ◑ ◕ ●) into a text box and colours the text
  with `fill_color`. `outline_color`, `outline_weight_pt` and `background_color` are passed in and
  never used. The outline is the glyph's own stroke, so it is always the fill colour, and the empty
  part is whatever is behind the text box.
- The ball's real size depends on the font PowerPoint picks. The code guesses the font size as
  `size_emu * 0.85` in a box twice the ball's size, so the ball is not centred on the point
  `_calc_harvey_position()` computed and `size_inches` is only approximate.
- If the viewer's font lacks those characters, PowerPoint shows boxes or substitutes another font.
- `render_png()` repeats the same approach with Pillow, so the PNG has the same problems, and on a
  machine without Arial or DejaVu Sans `ImageFont.load_default()` may not have the glyphs at all.

## Current state

- Progress values 0 to 4 map to empty, quarter, half, three-quarter and full. Any other value is
  drawn as empty.
- In the sample workbook, progress values are 0, 1 and 2.

## Spec

1. In the slide, draw each Harvey ball as a group of native shapes, exactly `size_inches` across and
   centred on the computed point:
   - a background circle filled with `background_color` and no line;
   - for progress 1 to 3, a pie shape filled with `fill_color` and no line, starting at 12 o'clock
     and running clockwise for a quarter, half or three quarters;
   - for progress 4, a full circle filled with `fill_color`;
   - on top, a circle with no fill and a line of `outline_color` at `outline_weight_pt`, so the
     outline is never covered by the filled part.
   Grouping keeps one Harvey ball one object to move in PowerPoint. Turn off the default theme's
   drop shadow on these layers, since three stacked shadows smear a ball this small.
2. In the PNG, draw the same thing with Pillow: background ellipse, `pieslice` from -90° for the
   filled part, then the outline ellipse at the outline weight (at least 1 pixel). No fonts.
3. Keep the meaning of progress values: 0 to 4 as today, anything else drawn as empty.
4. Remove `HARVEY_BALL_CHARS`; nothing else uses it.
5. Out of scope: the circles' own look (their PNG outline is hard-coded black, and in the slide
   they keep the theme's shadow), and the Harvey ball position rules.

## Acceptance

- In `output/hierarchy.pptx`, every Harvey ball is a group whose shapes are `size_inches` wide and
  centred on the computed point; no Harvey ball contains text.
- Changing `outline_color`, `outline_weight_pt`, `fill_color` or `background_color` in the config
  changes the matching part of the Harvey ball in both the slide and the PNG.
- Progress 0 shows only the background and outline; 1, 2 and 3 show a quarter, half and three
  quarters filled clockwise from 12 o'clock; 4 is fully filled.
- Tests cover the shapes in the slide (shape types, pie angles, colours, line weight) and the
  colours of the PNG's quadrants.
