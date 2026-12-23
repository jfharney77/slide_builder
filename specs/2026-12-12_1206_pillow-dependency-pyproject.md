# Declare Pillow and add a pyproject.toml

Idea: slide_builder-1211-1 (daily repo ideas, 2026-12-11). Approved by John on 2026-12-12.

## Critique

`src/main.py` imports four third-party packages: `openpyxl`, `PIL` (Pillow), `python-pptx` and
`PyYAML`. The project has no dependency file. Each run script installs its own hard-coded list,
and both lists leave Pillow out:

- `scripts/run_with_python.sh`: `pip install openpyxl python-pptx pyyaml`
- `scripts/run_with_uv.sh`: `uv run --with openpyxl --with python-pptx --with pyyaml`

The scripts work today only because `python-pptx` happens to depend on Pillow. That is an accident,
not a contract:

- `render_png()` calls `ImageDraw.textbbox`, which only exists in Pillow 8.0 and later, while
  `python-pptx` accepts Pillow as old as 3.3.2. A venv with an older Pillow builds the slide and then
  crashes on the PNG.
- If `python-pptx` ever drops or loosens its Pillow requirement, the PNG export breaks with
  `ModuleNotFoundError: No module named 'PIL'`.
- The two scripts keep separate copies of the list, so the next new import has to be added twice,
  and nothing else in the repo (no `requirements.txt`, no `pyproject.toml`) says what the project
  needs.

## Current state

- No `pyproject.toml`, `requirements.txt` or lockfile.
- `src/main.py` is run as a script (`python src/main.py`) and finds `config/` and `data/` through
  `ROOT_DIR = Path(__file__).resolve().parent.parent`.
- Verified 2026-12-12 on Python 3.13: both scripts produce `output/hierarchy.pptx` and
  `output/hierarchy.png`, with Pillow 13.0.0 pulled in by python-pptx 1.0.2.

## Spec

1. Add `pyproject.toml` as the single list of dependencies:
   - `openpyxl>=3.0`, `pillow>=8.0` (for `textbbox`), `python-pptx>=0.6.21`, `pyyaml>=5.1`.
   - `requires-python = ">=3.9"`.
   - A setuptools build backend with `src/main.py` as the single module (`py-modules = ["main"]`,
     `package-dir = {"" = "src"}`), so `pip install -e .` and `uv run` can install the project and
     its dependencies. Install editable so `ROOT_DIR` keeps pointing at the checkout.
2. `scripts/run_with_python.sh` installs with `pip install -e "$PROJECT_DIR"` instead of its own list.
3. `scripts/run_with_uv.sh` runs `uv run --directory "$PROJECT_DIR" python src/main.py`, letting uv
   read the dependencies from `pyproject.toml` instead of `--with` flags.
4. Ignore build output from the editable install (`*.egg-info/`, `build/`) and the `uv.lock` that
   `uv run` writes in `.gitignore`, since the pip script would not use a lock.
5. Out of scope: committing a lockfile, packaging `main.py` as a console command, and changes to the slide code.

## Acceptance

- `pyproject.toml` lists all four third-party imports of `src/main.py`, Pillow included, and
  neither run script carries its own package list.
- From a fresh clone with no `.venv`, `scripts/run_with_python.sh` creates the venv, installs from
  `pyproject.toml`, and writes `output/hierarchy.pptx` and `output/hierarchy.png`.
- From a fresh clone, `scripts/run_with_uv.sh` writes the same two files.
- In the venv, `pip show` reports Pillow 8.0 or later and lists `pillow` as a requirement of the
  project itself, not only of python-pptx.
- `git status` is clean after both runs (build output ignored).
