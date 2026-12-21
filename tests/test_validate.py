"""Workbook checks, the off-slide check, and --strict."""

import openpyxl
import pytest
from pptx.util import Inches, Pt

import main
import validate

FINE_L12A = [("Ops", "A1"), ("Ops", "A2")]


def make_workbook(path, l12a=FINE_L12A, a2t=(("A1", "T1"),), components=(),
                  drop=()):
    """Write a workbook laid out like the sample: L12A headers on row 2, A2T and
    Components headers on row 3, data in columns B onwards."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    sheets = {
        "L12A": (2, ("L1", "Agents"), l12a),
        "A2T": (3, ("Agents", "Tools"), a2t),
        "Components": (3, ("Component_Type", "Component_Name", "Progress"), components),
    }
    for name, (header_row, headers, rows) in sheets.items():
        if name in drop:
            continue
        ws = wb.create_sheet(name)
        for col, header in enumerate(headers, start=2):
            ws.cell(header_row, col, header)
        for r, row in enumerate(rows, start=header_row + 1):
            for col, value in enumerate(row, start=2):
                ws.cell(r, col, value)
    wb.save(path)
    return path


def read(tmp_path, **sheets):
    config = main.load_config()
    config["input_file"] = str(make_workbook(tmp_path / "book.xlsx", **sheets))
    warnings = []
    data = main.read_all_data(config, warnings)
    return data, warnings


def run(tmp_path, monkeypatch, *extra, **sheets):
    make_workbook(tmp_path / "book.xlsx", **sheets)
    monkeypatch.chdir(tmp_path)
    return main.main(["--input", "book.xlsx", "--output", "out.pptx", "--png", "out.png",
                      *extra])


# ---------------------------------------------------------------------------
# Cell values
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("value,expected", [
    (None, None), ("  ", None), (" A1 ", "A1"), (12, "12"), (12.0, "12"), (1.5, "1.5"),
])
def test_cell_text(value, expected):
    assert validate.cell_text(value) == expected


@pytest.mark.parametrize("value,expected", [
    (3, 3), (3.0, 3), ("3", 3), (" 4 ", 4), ("-1", -1),
    ("50%", None), ("half", None), (2.5, None), (True, None), ("", None),
])
def test_parse_progress(value, expected):
    assert validate.parse_progress(value) == expected


# ---------------------------------------------------------------------------
# Workbook errors
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("sheet", ["L12A", "A2T", "Components"])
def test_missing_sheet_is_an_error(tmp_path, sheet):
    with pytest.raises(validate.WorkbookError, match=f"no {sheet} sheet"):
        read(tmp_path, drop=(sheet,))


def test_empty_l12a_is_an_error(tmp_path):
    with pytest.raises(validate.WorkbookError, match="nothing to draw"):
        read(tmp_path, l12a=[("Ops", None)])


def test_not_a_workbook_is_an_error(tmp_path):
    config = main.load_config()
    bad = tmp_path / "book.xlsx"
    bad.write_text("not a workbook")
    config["input_file"] = str(bad)
    with pytest.raises(validate.WorkbookError, match="as an Excel workbook"):
        main.read_all_data(config)


def test_workbook_error_stops_the_run_with_one_line(tmp_path, monkeypatch, capsys):
    assert run(tmp_path, monkeypatch, drop=("A2T",)) == 1
    err = capsys.readouterr().err.strip().splitlines()
    assert len(err) == 1 and err[0].startswith("error:") and "A2T" in err[0]
    assert not (tmp_path / "out.pptx").exists()


# ---------------------------------------------------------------------------
# Workbook warnings
# ---------------------------------------------------------------------------

def test_clean_workbook_has_no_warnings(tmp_path):
    (l1, a2t, comps), warnings = read(tmp_path, components=[("Agent", "A1", 2)])
    assert warnings == []
    assert l1 == {"Ops": ["A1", "A2"]} and a2t == {"A1": ["T1"]}
    assert comps == {("Agent", "A1"): 2}


def test_half_filled_rows_are_skipped_with_a_warning(tmp_path):
    (l1, a2t, _), warnings = read(tmp_path, l12a=FINE_L12A + [("Ops", None), (None, "A9")],
                                  a2t=[("A1", None)])
    assert l1 == {"Ops": ["A1", "A2"]} and a2t == {}
    assert warnings == [
        "L12A row 5: Ops has no agent; row skipped",
        "L12A row 6: A9 has no L1; row skipped",
        "A2T row 4: A1 has no tool; row skipped",
    ]


def test_repeated_row_is_dropped(tmp_path):
    (l1, _, _), warnings = read(tmp_path, l12a=FINE_L12A + [("Ops", "A1")])
    assert l1 == {"Ops": ["A1", "A2"]}
    assert warnings == ["L12A row 5: A1 under Ops repeats row 3; repeat dropped"]


def test_agent_under_two_l1s_is_kept_and_warned(tmp_path):
    (l1, _, _), warnings = read(tmp_path, l12a=FINE_L12A + [("Sales", "A1")])
    assert l1 == {"Ops": ["A1", "A2"], "Sales": ["A1"]}
    assert warnings == ["L12A row 5: A1 is also under Ops (row 3); it is drawn once, "
                        "in the last L1's group"]


def test_a2t_agent_not_in_l12a_is_skipped(tmp_path):
    (_, a2t, _), warnings = read(tmp_path, a2t=[("A1", "T1"), ("Zed", "T2"), ("Zed", "T3")])
    assert a2t == {"A1": ["T1"]}
    assert warnings == ["A2T rows 5, 6: agent Zed isn't in L12A; its 2 tools skipped"]


def test_numbers_and_spaces_in_names(tmp_path):
    (l1, a2t, comps), warnings = read(tmp_path, l12a=[(" Ops ", 7)], a2t=[(7.0, "T1 ")],
                                      components=[("Tool ", " T1", 1)])
    assert warnings == []
    assert l1 == {"Ops": ["7"]} and a2t == {"7": ["T1"]} and comps == {("Tool", "T1"): 1}


def test_unknown_component_type(tmp_path):
    (_, _, comps), warnings = read(tmp_path, components=[("Tol", "T1", 1)])
    assert comps == {}
    assert warnings == ["Components row 4: type 'Tol' isn't L1, Agent or Tool; row skipped"]


@pytest.mark.parametrize("raw", ["50%", "half", 2.5])
def test_bad_progress_is_drawn_empty(tmp_path, raw):
    (_, _, comps), warnings = read(tmp_path, components=[("Agent", "A1", raw)])
    assert comps == {("Agent", "A1"): 0}
    assert warnings == [f"Components row 4: progress {raw!r} for Agent A1 isn't a whole "
                        "number from 0 to 4; drawn empty"]


def test_out_of_range_progress_is_drawn_empty(tmp_path):
    (_, _, comps), warnings = read(tmp_path, components=[("Agent", "A1", 7)])
    assert comps == {("Agent", "A1"): 0}
    assert warnings == ["Components row 4: progress 7 for Agent A1 is outside 0 to 4; "
                        "drawn empty"]


def test_progress_as_text_or_float(tmp_path):
    (_, _, comps), warnings = read(tmp_path, components=[("Agent", "A1", "3"),
                                                         ("Agent", "A2", 4.0)])
    assert warnings == [] and comps == {("Agent", "A1"): 3, ("Agent", "A2"): 4}


def test_incomplete_component_row(tmp_path):
    (_, _, comps), warnings = read(tmp_path, components=[("Agent", "A1", None),
                                                         (None, "A2", 1)])
    assert comps == {}
    assert warnings == ["Components row 4: no progress; row skipped",
                        "Components row 5: no type; row skipped"]


def test_component_listed_twice_uses_the_last_row(tmp_path):
    (_, _, comps), warnings = read(tmp_path, components=[("Agent", "A1", 1),
                                                         ("Agent", "A1", 3)])
    assert comps == {("Agent", "A1"): 3}
    assert warnings == ["Components row 5: Agent A1 is also on row 4; using row 5"]


def test_components_with_no_circle_are_grouped_per_type():
    config = main.load_config()
    warnings = []
    main.layout_slide(config, {"Ops": ["A1"]}, {}, {
        ("Agent", "A1"): 1, ("Agent", "A7"): 1, ("Tool", "T4"): 0, ("Tool", "T5"): 2,
    }, warnings)
    assert warnings == [
        "Components: 1 Agent name has no circle on the slide: A7",
        "Components: 2 Tool names have no circle on the slide: T4, T5",
    ]


def test_bad_progress_no_longer_crashes_the_run(tmp_path, monkeypatch, capsys):
    assert run(tmp_path, monkeypatch, components=[("Agent", "A1", "50%")]) == 0
    assert (tmp_path / "out.pptx").is_file()
    err = capsys.readouterr().err
    assert "progress '50%'" in err and err.strip().endswith("1 warning")


# ---------------------------------------------------------------------------
# Off-slide check
# ---------------------------------------------------------------------------

STYLE = {"kind": "Agent", "size": Inches(0.4), "font_size": Pt(8), "abbrev_chars": 0}


def at(x, y, style=STYLE, text="A1"):
    return (Inches(x), Inches(y), style, text)


def test_a_circle_inside_the_slide_is_fine():
    assert validate.check_off_slide([at(5, 3.75)], [], []) == []


@pytest.mark.parametrize("x,y,edge", [
    (0.1, 3, "left"), (5, 0.1, "top"), (9.9, 3, "right"), (5, 7.4, "bottom"),
])
def test_each_edge(x, y, edge):
    assert validate.check_off_slide([at(x, y)], [], []) == [
        f"off slide: Agent A1 runs 0.10 in past the {edge} edge"]


def test_a_corner_names_both_edges():
    assert validate.check_off_slide([at(10.2, 7.7)], [], []) == [
        "off slide: Agent A1 runs 0.40 in past the right edge and 0.40 in past the "
        "bottom edge"]


def test_touching_the_edge_is_not_off_the_slide():
    assert validate.check_off_slide([at(9.8, 7.3)], [], []) == []


LABELLED = dict(STYLE, abbrev_chars=3, label_font_size=Pt(6))


def test_a_short_label_that_fits_is_fine_even_if_its_box_would_not():
    # The 1.5 inch box would reach 0.25 in past the right edge; "Billing" is ~0.4 in wide.
    assert validate.check_off_slide([at(9.5, 3, LABELLED, "Billing")], [], []) == []


def test_a_long_label_past_the_edge_is_reported():
    # 20 characters at 6 pt is about 1 inch wide, so it reaches 0.10 in past 10 in.
    circle = at(9.6, 3, LABELLED, "Billing and refunds!")
    assert validate.check_off_slide([circle], [], []) == [
        "off slide: the label under Agent Billing and refunds! runs 0.10 in past the "
        "right edge"]


def test_a_label_too_long_for_its_box_wraps_onto_more_lines():
    one_line = validate.label_box(Inches(5), Inches(3), LABELLED, "Billing")
    wrapped = validate.label_box(Inches(5), Inches(3), LABELLED, "B" * 60)
    assert wrapped[2] - wrapped[0] == Inches(1.3)      # box width less its insets
    assert wrapped[3] - wrapped[1] == 3 * (one_line[3] - one_line[1])


def test_a_label_below_the_bottom_edge_is_reported():
    warnings = validate.check_off_slide([at(5, 7.25, LABELLED, "Billing")], [], [])
    assert len(warnings) == 1 and "the label under Agent Billing" in warnings[0]
    assert "bottom edge" in warnings[0]


def ball(x, y):
    return (Inches(x), Inches(y), Inches(0.12), 2, None, None, None, None)


def test_harvey_ball_past_the_edge_is_reported():
    assert validate.check_off_slide([at(9.6, 3)], [ball(9.98, 3)], ["Agent A1"]) == [
        "off slide: the Harvey ball for Agent A1 runs 0.04 in past the right edge"]


def test_a_circle_off_the_slide_is_one_line_not_three():
    circle = at(9.9, 3, LABELLED, "Billing")
    warnings = validate.check_off_slide([circle], [ball(10.1, 3)], ["Agent Billing"])
    assert warnings == ["off slide: Agent Billing runs 0.10 in past the right edge"]


def test_a_fourth_l1_group_runs_off_the_right_edge():
    config = main.load_config()
    l1 = {f"G{g}": [f"A{g}{i}" for i in range(5)] for g in range(4)}
    layout = main.layout_slide(config, l1, {}, {})
    warnings = main.check_layout(layout)
    assert warnings and all("right edge" in w for w in warnings)
    assert any(w.startswith("off slide: L1 G3 ") for w in warnings)


def test_the_sample_slide_fits():
    config = main.load_config()
    warnings = []
    layout = main.layout_slide(config, *main.read_all_data(config, warnings), warnings)
    assert main.check_layout(layout) == []
    assert warnings == ["Components: 5 Tool names have no circle on the slide: "
                        "T4, T5, T6, T7, T8"]


# ---------------------------------------------------------------------------
# --strict
# ---------------------------------------------------------------------------

FOUR_GROUPS = [(f"G{g}", f"A{g}{i}") for g in range(4) for i in range(5)]


def test_overflow_still_writes_without_strict(tmp_path, monkeypatch, capsys):
    assert run(tmp_path, monkeypatch, l12a=FOUR_GROUPS, a2t=()) == 0
    assert (tmp_path / "out.pptx").is_file()
    assert "past the right edge" in capsys.readouterr().err


def test_strict_writes_nothing_when_there_are_warnings(tmp_path, monkeypatch, capsys):
    assert run(tmp_path, monkeypatch, "--strict", l12a=FOUR_GROUPS, a2t=()) == 1
    assert not (tmp_path / "out.pptx").exists()
    assert not (tmp_path / "out.png").exists()
    err = capsys.readouterr().err
    assert "past the right edge" in err and "nothing was written" in err


def test_strict_writes_a_clean_workbook(tmp_path, monkeypatch, capsys):
    assert run(tmp_path, monkeypatch, "--strict") == 0
    assert (tmp_path / "out.pptx").is_file()
    assert capsys.readouterr().err == ""
