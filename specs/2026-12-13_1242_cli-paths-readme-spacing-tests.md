# Command-line paths, a README, and tests for the spacing maths

Idea: slide_builder-1213-3 (daily repo ideas, 2026-12-13). Approved by John on 2026-12-13.

## Critique

- **Paths are fixed.** `src/main.py` always reads `config/config.yaml`, and the config fixes the input
  workbook and both outputs. Building a second slide from another workbook means editing the config
  (or copying the repo), and it is easy to overwrite the last slide by accident.
- **The README says nothing.** It is the single line `# Initial readme`: no description, setup,
  run instructions or config reference.
- **The spacing maths has no tests.** `_min_orbit_radius()`, `_safe_orbit_distance()`,
  `_calc_surrounding_positions()` and `_calc_l1_agents_surrounding()` decide whether circles overlap.
  They carry the trigonometry the slide depends on, and the repo has no tests at all.

## Current state

- `ROOT_DIR` is the checkout; `load_config()` opens `ROOT_DIR/config/config.yaml`.
  `input_file`, `output_file` and `screenshot.output_file` are joined to `ROOT_DIR`, so relative
  paths in the config are relative to the repo root, and absolute paths already work.
- `main()` takes no arguments.
- The Harvey ball spec of the same day adds `pytest` as a `test` extra and a `tests/` folder.

## Spec

1. `main(argv=None)` parses arguments with `argparse`:
   - `--config PATH`: the YAML config (default `config/config.yaml` in the repo).
   - `--input PATH`: the Excel workbook, overriding `input_file`.
   - `--output PATH`: the `.pptx` to write, overriding `output_file`.
   - `--png PATH`: the PNG preview, overriding `screenshot.output_file`. Whether a PNG is written at
     all still follows `screenshot.enabled`.
   - Paths given on the command line are relative to the current directory. Relative paths inside a
     config file stay relative to the repo root, as today, so the existing config and run scripts
     behave exactly as before.
   - A missing config or input file stops with a one-line usage error (exit code 2) instead of a
     traceback.
2. With no arguments, the script reads and writes exactly what it does today.
3. Replace the README with: what the tool does, setup (both run scripts and a plain
   `pip install -e .`), the command-line options with examples, the workbook's three sheets, a
   short tour of the config, and how to run the tests.
4. Add tests:
   - `_min_orbit_radius`: one child, two children, six children, and that for any count adjacent
     children sit exactly `2 * radius + padding` apart.
   - `_safe_orbit_distance`: returns the configured distance when it is larger, the minimum when not.
   - `_calc_surrounding_positions`: children never overlap, the first child is straight above its
     parent, and parents with no position are skipped.
   - `_calc_l1_agents_surrounding`: agents in a cluster never overlap, and neighbouring clusters
     never overlap each other.
   - The command line: default paths, overrides relative to the current directory, and the error for
     a missing input.
5. Out of scope: CI, packaging `main.py` as a console command, and changing the layout rules.

## Acceptance

- `python src/main.py` with no arguments writes `output/hierarchy.pptx` and `output/hierarchy.png`
  as before.
- `python src/main.py --input other.xlsx --output out/other.pptx --png out/other.png`, run from any
  directory, reads and writes those paths relative to that directory.
- `python src/main.py --input missing.xlsx` prints a usage error and exits with code 2.
- The README explains setup, running, the options and the config.
- `pytest` passes, with the spacing tests above.
