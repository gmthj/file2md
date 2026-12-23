import shutil
import sys

import pytest

from file2md.cli import main


def run(monkeypatch, *args):
    monkeypatch.setattr(sys, "argv", ["file2md", *map(str, args)])
    main()


@pytest.fixture
def folder(tmp_path, png):
    path = tmp_path / "in"
    path.mkdir()
    shutil.copy(png, path / "b.png")
    return path


def test_failure_does_not_stop_other_files(monkeypatch, capsys, folder):
    (folder / "a.pdf").write_text("junk")
    with pytest.raises(SystemExit) as exc:
        run(monkeypatch, folder)
    assert exc.value.code == 1
    assert (folder / "b.png.md").exists()
    assert "1 of 2 files failed" in capsys.readouterr().err


def test_office_lock_files_are_skipped(monkeypatch, folder):
    (folder / "~$x.docx").write_text("lock")
    run(monkeypatch, folder)
    assert (folder / "b.png.md").exists()


def test_output_rejects_folder_with_several_files(monkeypatch, tmp_path, folder):
    shutil.copy(folder / "b.png", folder / "c.png")
    with pytest.raises(SystemExit):
        run(monkeypatch, folder, "-o", tmp_path / "out.md")
    assert not (tmp_path / "out.md").exists()


def test_empty_folder_is_an_error(monkeypatch, tmp_path):
    empty = tmp_path / "empty"
    empty.mkdir()
    with pytest.raises(SystemExit):
        run(monkeypatch, empty)
