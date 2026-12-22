# Attach lines to circles so they move together in PowerPoint

Idea: slide_builder-1222-1 (daily repo ideas, 2026-12-22). Approved by John on 2026-12-22.

## Critique

Drag a circle in the finished slide and its line stays where it was. Every line has to be fixed by
hand, so nobody can tidy the layout in PowerPoint, which is the reason to produce a `.pptx` and not
just a picture.

## Current state

- `draw_line()` adds a straight PowerPoint connector between two points. The connector doesn't know
  about the circles at its ends.
- Lines run from circle centre to circle centre and are drawn first, so the circles cover the ends.
- `_collect_connectors()` returns plain `(x1, y1, x2, y2, color, weight)` tuples, used for both the
  slide and the PNG.

## Spec

1. Each line is glued to the circle at each end, the way PowerPoint does it when a line is dragged
   onto a shape: `stCxn` and `endCxn` in the connector, each holding a shape id and the number of a
   connection point on that shape.
2. PowerPoint's oval has eight connection points, 45 degrees apart, numbered anticlockwise from the
   top (0 top, 2 left, 4 bottom, 6 right). It has none at the centre. A line uses the point on the
   parent nearest the direction of the child, and the opposite point on the child.
3. The line is drawn between those two points, not between centres, so what is stored matches the
   glue and the line doesn't jump the first time a circle is moved. A line can therefore sit up to
   22.5 degrees off the line between centres. The PNG draws the same line.
4. Lines stay behind circles.
5. A tool with two agents, or an agent with two L1s, still has one line from each, all glued.
6. `Connector` becomes a named tuple that also says which circle and which point each end uses.

Out of scope: a circle's name label and its Harvey ball are still separate objects, so they stay put
when the circle is dragged on its own.

## Acceptance

- Every connector in the sample slide has a start and end connection, to the right agent and tool.
- Each stored end point is at the connection point it names, to within rounding.
- Circles, labels and Harvey balls on the sample slide are where they were.
- Connectors come before every circle in the slide's drawing order.
