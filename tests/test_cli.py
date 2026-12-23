import os
import shutil
import subprocess
import sys

import fitz
import pytesseract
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


def test_wildcards_and_duplicates(monkeypatch, capsys, folder):
    run(monkeypatch, folder / "*.png", folder)
    assert capsys.readouterr().out.count("Converted:") == 1


def test_no_ocr(monkeypatch, capsys, folder):
    run(monkeypatch, folder, "--no-ocr", "--stdout")
    out = capsys.readouterr().out
    assert "OCRTEXT" not in out and "OCR disabled" in out


def test_ocr_language_is_passed_on(monkeypatch, folder):
    seen = []
    monkeypatch.setattr(pytesseract, "image_to_string", lambda img, lang=None: seen.append(lang) or "")
    run(monkeypatch, folder, "--ocr-lang", "deu")
    assert seen == ["deu"]


def test_parallel_jobs_keep_order_and_report_failures(monkeypatch, capsys, tmp_path):
    for i in range(4):
        doc = fitz.open()
        doc.new_page().insert_text((50, 50), f"file {i}")
        doc.save(tmp_path / f"{i}.pdf")
    (tmp_path / "2.pdf").write_text("junk")
    with pytest.raises(SystemExit):
        run(monkeypatch, tmp_path, "-j", "2", "--stdout")
    captured = capsys.readouterr()
    assert captured.out.index("file 0") < captured.out.index("file 1") < captured.out.index("file 3")
    assert "1 of 4 files failed" in captured.err


def test_startup_does_not_import_converters():
    code = "import sys, file2md.cli; print([m for m in ('openpyxl', 'fitz', 'docx') if m in sys.modules])"
    result = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True,
                            env={**os.environ, "PYTHONPATH": os.pathsep.join(sys.path)})
    assert result.stdout.strip() == "[]"
