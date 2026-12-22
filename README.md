# slide_builder

Turns an Excel workbook describing a hierarchy into a PowerPoint deck: an overview slide, then a
detail slide for each top-level group. It also writes a PNG preview of the overview.

The workbook lists top-level groups (L1), the agents under each group, and the tools each agent uses.
On the overview each L1 is a large circle with its agents orbiting it, and each agent's tools orbit the
agent. A small Harvey ball next to a circle shows how far along that component is.

Lines are attached to the circles at both ends, so when you drag a circle in PowerPoint its lines
follow. Its name label and Harvey ball are separate objects: select them too to move all three.

Each detail slide shows one L1 with its agents and their tools, scaled up to fill the slide and
spaced so that no circle, label or Harvey ball covers another. An agent or tool that belongs to two
groups is on both groups' slides. A very large group still fits, but its text gets small.

## Setup and running

Python 3.9 or later. Dependencies are listed in `pyproject.toml`.

Either run script sets everything up and builds the deck from the sample workbook:

```bash
scripts/run_with_python.sh   # makes .venv, pip-installs the project, runs it
scripts/run_with_uv.sh       # same with uv (installs uv first if it's missing)
```

Or install it yourself and run the script directly:

```bash
python3 -m venv .venv
.venv/bin/pip install -e .
.venv/bin/python src/main.py
```

By default this reads `data/hierarchy_sample.xlsx` and writes `output/hierarchy.pptx` and
`output/hierarchy.png`.

## Command-line options

| Option | What it sets | Default |
| --- | --- | --- |
| `--config PATH` | The YAML config | `config/config.yaml` |
| `--input PATH` | The Excel workbook | `input_file` in the config |
| `--output PATH` | The `.pptx` to write | `output_file` in the config |
| `--png PATH` | The PNG preview to write | `screenshot.output_file` in the config |
| `--strict` | Treat warnings as errors: print them, write nothing, exit with code 1 | off |

Paths given on the command line are relative to the directory you run from. Relative paths inside
a config file are relative to the repo root, wherever the config file lives. The PNG is only written
when `screenshot.enabled` is `true`, even if `--png` is given.

```bash
# Build a second slide without touching the sample's output
python src/main.py --input ~/plans/q1.xlsx --output q1/slide.pptx --png q1/slide.png

# Use your own config
python src/main.py --config ~/plans/wide-layout.yaml
```

A missing config or input file stops with a short error and exit code 2.

## Checks and warnings

Before writing anything, the script checks the workbook and the finished layout. Problems are
printed to stderr, with the sheet and row to fix.

- **Errors** stop the run with exit code 1 and write nothing: the file isn't an Excel workbook, a
  sheet is missing, or L12A has no complete rows.
- **Warnings** let the run carry on: a row with a cell missing, a repeated row, an agent under two
  L1s (or a tool under two agents), an A2T agent that isn't in L12A, a Components type that isn't
  `L1`, `Agent` or `Tool`, progress that isn't a whole number from 0 to 4 (drawn as an empty Harvey
  ball), and Components names that have no circle on the slide.
- **Off-slide warnings** name each circle, label or Harvey ball that crosses an edge of the
  10 x 7.5 inch overview slide and say by how much. More L1 groups or agents than fit usually push
  the last group past the right edge. Detail slides are scaled to fit, so they never cross an edge.

```
warning: Components row 27: progress '50%' for Agent B1 isn't a whole number from 0 to 4; drawn empty
warning: off slide: L1 Billing runs 1.57 in past the right edge
2 warnings
```

With `--strict`, any warning means nothing is written and the exit code is 1, which suits a check
before a slide is shared.

## The workbook

Three sheets. Which row holds the headers and which columns hold the data are set per sheet in the
config.

- **L12A:** one row per agent: its L1 group (column B) and the agent's name (column C).
- **A2T:** one row per tool: the agent (column B) and the tool (column C). Agents that aren't in
  L12A are ignored.
- **Components:** one row per component: its type (`L1`, `Agent` or `Tool`), its name, and its
  progress from 0 to 4 (empty, quarter, half, three quarters, full). Other values show as empty,
  with a warning.

## The config

`config/config.yaml` is commented line by line. The main sections:

- `auto_spacing`: when enabled, the configured orbit distances become minimums and are widened so
  no two circles overlap, with `padding_inches` between them.
- `slide.top_margin_inches`: space above the first row of content.
- `detail_slides`: `enabled` turns the slide per L1 group on or off, `max_scale` caps how far a small
  group is enlarged, and `title_font_size` sets the title. A config without this section makes only
  the overview.
- `screenshot`: whether to write the PNG preview of the overview, where, and at what `dpi`.
- `input_file` and `output_file`: the default workbook and `.pptx`.
- `sheets.L12A`: column layout; `agent_layout` (`surrounding` orbits agents around their L1,
  `bottom` puts them in a row); `center_distance_inches`; the look of L1 and agent circles
  (size, colours, font sizes, and `abbrev_chars`, which shortens the name inside the circle and puts
  the full name underneath); and the L1-to-agent connector lines.
- `sheets.A2T`: column layout; `tool_layout` (`surrounding` or `top`); orbit distance; connector
  lines; and the look of tool circles.
- `sheets.Components.harvey_ball`: whether to draw Harvey balls, their size, distance from the
  circle, `position` (`bottom-right`, `top-left`, `right` and so on), outline colour and weight,
  and the colours of the filled and empty parts.

Colours are hex RGB without the `#`, for example `"2E75B6"`.

## Tests

```bash
.venv/bin/pip install -e ".[test]"
.venv/bin/python -m pytest
```

The tests cover the circle spacing maths, the lines and what they're attached to, the Harvey ball
shapes in the slide and the PNG, the command-line options, the workbook and off-slide checks, and the detail slides.

## Layout

- `src/main.py`: reads the workbook, lays out and draws the slide, renders the PNG.
- `src/detail.py`: places one L1 group on its detail slide.
- `src/validate.py`: the workbook checks and the off-slide check.
- `config/config.yaml`: layout and appearance settings.
- `data/hierarchy_sample.xlsx`: sample workbook.
- `scripts/`: the two run scripts. `scripts2/kill_ports.sh` frees ports 8000 to 8010.
- `specs/`: one design note per change.
- `tests/`: pytest tests.
