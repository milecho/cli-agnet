"""Unit tests for the project-model layer (no COM required)."""

import pytest

from cli_anything.office.core import document as doc_core
from cli_anything.office.core import excel as excel_core
from cli_anything.office.core import powerpoint as ppt_core
from cli_anything.office.core import word as word_core
from cli_anything.office.core.session import Session


# --- document -------------------------------------------------------------
def test_create_word_document():
    p = doc_core.create_document("word", "report")
    assert p["type"] == "word"
    assert p["content"] == []
    assert p["version"] == doc_core.PROJECT_VERSION


def test_create_excel_document():
    p = doc_core.create_document("excel", "book")
    assert p["sheets"][0]["name"] == "Sheet1"


def test_create_ppt_document():
    p = doc_core.create_document("powerpoint", "deck")
    assert p["slides"] == []


def test_create_invalid_type():
    with pytest.raises(ValueError):
        doc_core.create_document("pdf")


def test_create_with_profile():
    p = doc_core.create_document("word", "r", profile="a4_landscape")
    assert p["settings"]["page_width"] == "29.7cm"


def test_create_invalid_profile():
    with pytest.raises(ValueError):
        doc_core.create_document("word", "r", profile="nope")


def test_document_info_word():
    p = doc_core.create_document("word", "r")
    info = doc_core.document_info(p)
    assert info["count"] == 0
    assert info["count_unit"] == "paragraphs"


def test_open_document(tmp_path):
    import json
    p = doc_core.create_document("word", "r")
    f = tmp_path / "p.json"
    f.write_text(json.dumps(p), encoding="utf-8")
    loaded = doc_core.open_document(str(f))
    assert loaded["name"] == "r"


def test_open_missing_file():
    with pytest.raises(FileNotFoundError):
        doc_core.open_document("no_such_file.json")


# --- word -----------------------------------------------------------------
def test_add_paragraph():
    p = doc_core.create_document("word")
    r = word_core.add_paragraph(p, "hello")
    assert r["index"] == 0
    assert p["content"][0]["text"] == "hello"


def test_add_heading():
    p = doc_core.create_document("word")
    word_core.add_heading(p, "Title", level=2)
    assert p["content"][0]["level"] == 2


def test_add_heading_invalid_level():
    p = doc_core.create_document("word")
    with pytest.raises(ValueError):
        word_core.add_heading(p, "T", level=4)


def test_add_table():
    p = doc_core.create_document("word")
    r = word_core.add_table(p, 2, 3, [["a", "b", "c"], ["d", "e", "f"]])
    assert r["rows"] == 2 and r["cols"] == 3


def test_find_replace():
    p = doc_core.create_document("word")
    word_core.add_paragraph(p, "foo bar foo")
    r = word_core.find_replace(p, "foo", "baz")
    assert r["replaced"] == 1
    assert p["content"][0]["text"] == "baz bar baz"


# --- excel ----------------------------------------------------------------
def test_add_sheet():
    p = doc_core.create_document("excel")
    r = excel_core.add_sheet(p, "Data")
    assert r["count"] == 2


def test_add_duplicate_sheet():
    p = doc_core.create_document("excel")
    with pytest.raises(ValueError):
        excel_core.add_sheet(p, "Sheet1")


def test_set_and_get_cell():
    p = doc_core.create_document("excel")
    excel_core.set_cell(p, "Sheet1", "A1", "hello")
    assert excel_core.get_cell(p, "Sheet1", "A1")["value"] == "hello"


def test_set_formula():
    p = doc_core.create_document("excel")
    excel_core.set_formula(p, "Sheet1", "B1", "SUM(A1:A3)")
    assert excel_core.get_cell(p, "Sheet1", "B1")["value"] == "=SUM(A1:A3)"


def test_get_empty_cell():
    p = doc_core.create_document("excel")
    with pytest.raises(ValueError):
        excel_core.get_cell(p, "Sheet1", "Z9")


def test_remove_last_sheet():
    p = doc_core.create_document("excel")
    with pytest.raises(ValueError):
        excel_core.remove_sheet(p, "Sheet1")


# --- powerpoint -----------------------------------------------------------
def test_add_slide():
    p = doc_core.create_document("powerpoint")
    r = ppt_core.add_slide(p, "blank", "Intro")
    assert r["index"] == 0 and r["title"] == "Intro"


def test_add_slide_invalid_layout():
    p = doc_core.create_document("powerpoint")
    with pytest.raises(ValueError):
        ppt_core.add_slide(p, "invalid")


def test_add_text():
    p = doc_core.create_document("powerpoint")
    ppt_core.add_slide(p)
    r = ppt_core.add_text(p, 0, "hello")
    assert r["type"] == "text"


def test_add_table():
    p = doc_core.create_document("powerpoint")
    ppt_core.add_slide(p)
    r = ppt_core.add_table(p, 0, 2, 2, [["a", "b"], ["c", "d"]])
    assert r["type"] == "table"


def test_add_chart():
    p = doc_core.create_document("powerpoint")
    ppt_core.add_slide(p)
    r = ppt_core.add_chart(p, 0, "column", ["Q1", "Q2"], "Sales", [10, 20])
    assert r["type"] == "chart"


def test_add_chart_length_mismatch():
    p = doc_core.create_document("powerpoint")
    ppt_core.add_slide(p)
    with pytest.raises(ValueError):
        ppt_core.add_chart(p, 0, "column", ["Q1"], "Sales", [1, 2, 3])


def test_remove_slide():
    p = doc_core.create_document("powerpoint")
    ppt_core.add_slide(p)
    r = ppt_core.remove_slide(p, 0)
    assert r["count"] == 0


# --- session --------------------------------------------------------------
def test_session_undo_redo():
    s = Session()
    p = doc_core.create_document("word")
    s.set_project(p)
    word_core.add_paragraph(p, "first")
    s.snapshot("before second")
    word_core.add_paragraph(p, "second")
    assert len(p["content"]) == 2
    s.undo()
    assert len(s.project["content"]) == 1
    s.redo()
    assert len(s.project["content"]) == 2


def test_session_undo_empty():
    s = Session()
    s.set_project(doc_core.create_document("word"))
    with pytest.raises(RuntimeError):
        s.undo()


def test_session_status():
    s = Session()
    s.set_project(doc_core.create_document("word", "r"))
    st = s.status()
    assert st["has_project"] is True
    assert st["document_name"] == "r"
