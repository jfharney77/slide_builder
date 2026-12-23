# Validate the workbook and warn when shapes run off the slide

Idea: slide_builder-1220-3 (daily repo ideas, 2026-12-20). Approved by John on 2026-12-21.

## Critique

- **Bad rows fail silently or crash.** A row with an L1 but no agent, an A2T agent that isn't in
  L12A, a Components row whose name isn't on the slide, or a type spelled `Tol` is skipped without a
  word, so a missing circle or Harvey ball looks like a layout bug. A progress cell holding `50%` or
  `half` stops the run with a `ValueError` traceback from `int()`, and a number typed as a component
  name crashes at `.strip()`.
- **A missing sheet is a traceback.** If the workbook has no `A2T` sheet, the run ends in
  `KeyError: 'Worksheet A2T does not exist.'` from deep inside openpyxl.
- **Nothing says when the slide overflows.** Auto-spacing widens orbits and pushes clusters apart,
  so a fourth L1 group, or a big group of agents, pushes circles past the right or bottom edge of
  the 10 x 7.5 inch slide. The `.pptx` is written anyway and the overflow is only seen when someone
  opens it.

## Current state

- `read_sheet_mapping()` keeps a row only when both cells are filled. `read_all_data()` drops A2T
  agents that aren't in L12A. `read_components()` strips type and name and calls `int()` on progress.
- Duplicate rows (the same agent twice under one L1) are kept, so the orbit has a slot for a circle
  that is drawn twice in the same place. An agent listed under two L1s is drawn once, at whichever
  L1 came last, with a connector from both.
- `build_slide()` lays out and saves in one step, on a slide that is 10 x 7.5 inches (python-pptx's
  default, also hard-coded as the layout width and the PNG size). Circle labels are 1.5 x 0.3 inch text boxes
  centred under the circle.

## Spec

1. **Workbook errors stop the run** with one line on stderr and exit code 1, before anything is
   written:
   - the file can't be opened as an Excel workbook;
   - a sheet the run reads (`L12A`, `A2T`, and `Components` when the config has that section) is
     missing from the workbook;
   - L12A has no complete rows, so there is nothing to draw.
2. **Workbook warnings** are printed to stderr as `warning: <sheet> row <n>: <what>` and the run
   carries on:
   - L12A or A2T row with only one of its two cells filled (skipped, as today);
   - the same parent and child twice (the repeat is dropped, so the orbit has no empty slot);
   - an agent under more than one L1, or a tool under more than one agent. It is still drawn as
     today (one circle, in the last parent's group, with a line from each parent), since a shared
     tool may be meant; the warning says where it ends up;
   - A2T agent that isn't in L12A (skipped, as today);
   - Components row with some but not all of type, name and progress (skipped, as today);
   - Components row with a type other than `L1`, `Agent` or `Tool`, after trimming spaces;
   - the same type and name on two Components rows (the later row wins, as today);
   - Components rows whose name has no circle of that type on the slide, grouped into one line per
     type, e.g. `warning: Components: 5 Tool names have no circle on the slide: T4, T5, T6, T7, T8`;
   - progress that isn't a whole number from 0 to 4. `3`, `3.0` and `"3"` are all 3. Anything else
     (`50%`, `half`, `2.5`, `7`) is drawn as an empty Harvey ball, as out-of-range numbers are today,
     instead of crashing.
   Cells are read as trimmed text where text is expected, so a number in a name cell works and
   `A1 ` matches `A1`.
3. **Off-slide check.** After layout and before saving, every circle, every Harvey ball and every
   label under an abbreviated circle is checked against the slide's edges. Each one that crosses an
   edge gets a warning naming it and the edge, with how far past it goes, e.g.
   `warning: off slide: Agent A12 runs 0.42 in past the right edge`. A label's width is estimated
   from its text (0.6 x font size per character, capped at the 1.3 inch text width of the 1.5 inch
   box, which has 0.1 inch insets), because the box is
   wider than most labels and would otherwise warn when the text fits. Text wider than the box wraps,
   so the estimate adds lines for the bottom edge. A label or Harvey ball is only reported when its
   own circle fits, so one circle off the slide is one line. The slide size is one pair of constants,
   used by the layout, the `.pptx`, the PNG and the check.
4. **`--strict`** turns warnings into a failure: they are all printed, nothing is written, and the
   exit code is 1. Without it the slide and PNG are written as today.
5. A run with warnings ends with a count, e.g. `3 warnings`. A clean run prints nothing extra.
6. The checks live in `src/validate.py`; `main.py` keeps reading, layout and drawing. `build_slide()`
   is split into `layout_slide()` (positions, no file) and `save_slide()` so the check can run
   between them; `build_slide()` stays as a wrapper that does both. `read_sheet_mapping()` is
   replaced by `validate.read_pairs()`.
7. Out of scope: reading `50%` or lowercase types as valid values (idea slide_builder-1219-1),
   changing the layout to fit the slide, and checking connector lines (they join circle centres, so
   a connector can only leave the slide if a circle does).

## Acceptance

- The sample workbook writes the same slide and PNG as before. Its only warning is the true one:
  Components gives progress for tools T4 to T8, which aren't in A2T.
- A workbook with a fourth L1 group of five agents warns that its circles run past the right edge,
  and `--strict` exits 1 without writing the `.pptx`.
- A Components progress of `50%` gives a warning and an empty Harvey ball, not a traceback.
- A workbook without an `A2T` sheet stops with one line naming the sheet and exit code 1.
- Each warning in section 2 has a test, as do the off-slide check (each edge, and a label that fits
  inside its box) and `--strict`. The existing 54 tests still pass.
