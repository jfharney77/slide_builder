"""Command-line paths: defaults, overrides relative to the current directory, errors."""

import shutil

import pytest
from pptx import Presentation

import main

SAMPLE = main.ROOT_DIR / "data" / "hierarchy_sample.xlsx"


def test_no_arguments_uses_the_repo_config():
    args, _ = main.parse_args([])
    assert args.config == main.DEFAULT_CONFIG
    assert args.input is args.output is args.png is None


def test_paths_are_relative_to_the_current_directory(tmp_path, monkeypatch):
    shutil.copy(SAMPLE, tmp_path / "book.xlsx")
    monkeypatch.chdir(tmp_path)
    main.main(["--input", "book.xlsx", "--output", "out/slide.pptx", "--png", "out/slide.png"])
    assert (tmp_path / "out" / "slide.png").is_file()
    slide = Presentation(tmp_path / "out" / "slide.pptx").slides[0]
    assert len(slide.shapes) > 0


def test_config_can_live_anywhere(tmp_path, monkeypatch):
    shutil.copy(main.DEFAULT_CONFIG, tmp_path / "my.yaml")
    monkeypatch.chdir(tmp_path)
    main.main(["--config", "my.yaml", "--output", "a.pptx", "--png", "a.png"])
    assert (tmp_path / "a.pptx").is_file()


def test_png_still_follows_screenshot_enabled(tmp_path, monkeypatch):
    config = tmp_path / "noshot.yaml"
    config.write_text(main.DEFAULT_CONFIG.read_text().replace(
        "screenshot:\n  enabled: true", "screenshot:\n  enabled: false"))
    monkeypatch.chdir(tmp_path)
    main.main(["--config", str(config), "--output", "a.pptx", "--png", "a.png"])
    assert (tmp_path / "a.pptx").is_file()
    assert not (tmp_path / "a.png").exists()


@pytest.mark.parametrize("flag", ["--input", "--config"])
def test_missing_file_is_a_usage_error(tmp_path, monkeypatch, capsys, flag):
    monkeypatch.chdir(tmp_path)
    with pytest.raises(SystemExit) as exc:
        main.main([flag, "missing.file", "--output", "a.pptx"])
    assert exc.value.code == 2
    assert "not found" in capsys.readouterr().err
    assert not (tmp_path / "a.pptx").exists()
