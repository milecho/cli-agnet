"""CLI entry point for cli-agnet (Microsoft Office COM harness).

Usage:
    cli-agnet --help
    cli-agnet document new --type word --name report
    cli-agnet word add-heading "Title" --level 1
    cli-agnet word render --output report.docx
    cli-agnet excel set-cell Sheet1 A1 "Hello"
    cli-agnet ppt add-slide --layout title_content --title "Overview"
    cli-agnet ppt render --output deck.pptx
"""

import json
import os
import sys
from typing import Any, Dict, Optional

import click

from . import __version__
from .core import document as doc_core
from .core import excel as excel_core
from .core import powerpoint as ppt_core
from .core import word as word_core
from .core.session import Session

SESSION_FILE = os.path.join(
    os.path.expanduser("~"), ".cli-agnet", "session.json"
)


class State:
    """Holds the active session across CLI invocations via a JSON file."""

    def __init__(self) -> None:
        self.session = Session()
        self._load()

    def _load(self) -> None:
        if not os.path.isfile(SESSION_FILE):
            return
        try:
            with open(SESSION_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            if data.get("project"):
                self.session.set_project(data["project"], data.get("project_path"))
        except Exception:
            pass

    def save(self) -> None:
        os.makedirs(os.path.dirname(SESSION_FILE), exist_ok=True)
        data = {
            "project": self.session.project,
            "project_path": self.session.project_path,
        }
        with open(SESSION_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)

    def project(self) -> Dict[str, Any]:
        return self.session.get_project()


def emit(data: Any) -> None:
    click.echo(json.dumps(data, ensure_ascii=False, indent=2))


@click.group()
@click.version_option(version=__version__)
@click.pass_context
def cli(ctx: click.Context) -> None:
    """cli-agnet - agent-native CLI for Microsoft Office (Word/Excel/PowerPoint)."""
    ctx.ensure_object(dict)
    ctx.obj["state"] = State()


# ---------------------------------------------------------------------------
# document group
# ---------------------------------------------------------------------------
@cli.group()
def document() -> None:
    """Create, open and inspect document projects."""


@document.command("new")
@click.option("--type", "doc_type", required=True,
              type=click.Choice(["word", "excel", "powerpoint"]),
              help="Document type.")
@click.option("--name", default="untitled", help="Project name.")
@click.option("--profile", default=None, help="Page profile (e.g. a4_portrait).")
@click.pass_context
def document_new(ctx: click.Context, doc_type: str, name: str, profile: Optional[str]) -> None:
    """Create a new document project."""
    project = doc_core.create_document(doc_type, name, profile)
    state: State = ctx.obj["state"]
    state.session.set_project(project)
    state.save()
    emit({"status": "created", **doc_core.document_info(project)})


@document.command("open")
@click.argument("path")
@click.pass_context
def document_open(ctx: click.Context, path: str) -> None:
    """Open a JSON project file."""
    project = doc_core.open_document(path)
    state: State = ctx.obj["state"]
    state.session.set_project(project, path)
    state.save()
    emit({"status": "opened", **doc_core.document_info(project)})


@document.command("info")
@click.pass_context
def document_info(ctx: click.Context) -> None:
    """Show information about the active document."""
    state: State = ctx.obj["state"]
    emit(doc_core.document_info(state.project()))


@document.command("save")
@click.option("--output", "-o", required=True, help="Output .json path.")
@click.pass_context
def document_save(ctx: click.Context, output: str) -> None:
    """Save the active project to a JSON file."""
    state: State = ctx.obj["state"]
    emit(state.session.save_project(output))


# ---------------------------------------------------------------------------
# session group
# ---------------------------------------------------------------------------
@cli.group()
def session() -> None:
    """Inspect and navigate session state (undo/redo)."""


@session.command("status")
@click.pass_context
def session_status(ctx: click.Context) -> None:
    state: State = ctx.obj["state"]
    emit(state.session.status())


@session.command("undo")
@click.pass_context
def session_undo(ctx: click.Context) -> None:
    state: State = ctx.obj["state"]
    description = state.session.undo()
    state.save()
    emit({"status": "undone", "description": description})


@session.command("redo")
@click.pass_context
def session_redo(ctx: click.Context) -> None:
    state: State = ctx.obj["state"]
    description = state.session.redo()
    state.save()
    emit({"status": "redone", "description": description})


# ---------------------------------------------------------------------------
# word group
# ---------------------------------------------------------------------------
@cli.group()
def word() -> None:
    """Word document operations."""


@word.command("add-paragraph")
@click.argument("text")
@click.option("--style", default="Normal", help="Paragraph style.")
@click.pass_context
def word_add_paragraph(ctx: click.Context, text: str, style: str) -> None:
    state: State = ctx.obj["state"]
    project = state.project()
    state.session.snapshot("add paragraph")
    emit(word_core.add_paragraph(project, text, style))
    state.save()


@word.command("add-heading")
@click.argument("text")
@click.option("--level", default=1, type=click.IntRange(1, 3), help="Heading level 1-3.")
@click.pass_context
def word_add_heading(ctx: click.Context, text: str, level: int) -> None:
    state: State = ctx.obj["state"]
    project = state.project()
    state.session.snapshot("add heading")
    emit(word_core.add_heading(project, text, level))
    state.save()


@word.command("add-table")
@click.option("--rows", required=True, type=int)
@click.option("--cols", required=True, type=int)
@click.option("--data", default=None, help='JSON array of rows, e.g. \'[["a","b"]]\'.')
@click.pass_context
def word_add_table(ctx: click.Context, rows: int, cols: int, data: Optional[str]) -> None:
    state: State = ctx.obj["state"]
    project = state.project()
    parsed = json.loads(data) if data else None
    state.session.snapshot("add table")
    emit(word_core.add_table(project, rows, cols, parsed))
    state.save()


@word.command("find-replace")
@click.argument("find")
@click.argument("replace")
@click.pass_context
def word_find_replace(ctx: click.Context, find: str, replace: str) -> None:
    state: State = ctx.obj["state"]
    project = state.project()
    state.session.snapshot("find replace")
    emit(word_core.find_replace(project, find, replace))
    state.save()


@word.command("render")
@click.option("--output", "-o", required=True, help="Output .docx path.")
@click.option("--visible/--headless", default=False, help="Show Word window.")
@click.pass_context
def word_render(ctx: click.Context, output: str, visible: bool) -> None:
    state: State = ctx.obj["state"]
    emit(word_core.render_to_docx(state.project(), output, visible))


# ---------------------------------------------------------------------------
# excel group
# ---------------------------------------------------------------------------
@cli.group()
def excel() -> None:
    """Excel workbook operations."""


@excel.command("add-sheet")
@click.argument("name")
@click.pass_context
def excel_add_sheet(ctx: click.Context, name: str) -> None:
    state: State = ctx.obj["state"]
    project = state.project()
    state.session.snapshot("add sheet")
    emit(excel_core.add_sheet(project, name))
    state.save()


@excel.command("set-cell")
@click.argument("sheet")
@click.argument("cell")
@click.argument("value")
@click.pass_context
def excel_set_cell(ctx: click.Context, sheet: str, cell: str, value: str) -> None:
    state: State = ctx.obj["state"]
    project = state.project()
    state.session.snapshot("set cell")
    emit(excel_core.set_cell(project, sheet, cell, value))
    state.save()


@excel.command("set-formula")
@click.argument("sheet")
@click.argument("cell")
@click.argument("formula")
@click.pass_context
def excel_set_formula(ctx: click.Context, sheet: str, cell: str, formula: str) -> None:
    state: State = ctx.obj["state"]
    project = state.project()
    state.session.snapshot("set formula")
    emit(excel_core.set_formula(project, sheet, cell, formula))
    state.save()


@excel.command("get-cell")
@click.argument("sheet")
@click.argument("cell")
@click.pass_context
def excel_get_cell(ctx: click.Context, sheet: str, cell: str) -> None:
    state: State = ctx.obj["state"]
    emit(excel_core.get_cell(state.project(), sheet, cell))


@excel.command("render")
@click.option("--output", "-o", required=True, help="Output .xlsx path.")
@click.option("--visible/--headless", default=False, help="Show Excel window.")
@click.pass_context
def excel_render(ctx: click.Context, output: str, visible: bool) -> None:
    state: State = ctx.obj["state"]
    emit(excel_core.render_to_xlsx(state.project(), output, visible))


# ---------------------------------------------------------------------------
# ppt group
# ---------------------------------------------------------------------------
@cli.group("ppt")
def ppt() -> None:
    """PowerPoint presentation operations."""


@ppt.command("add-slide")
@click.option("--layout", default="title_content",
              type=click.Choice(["title", "title_content", "blank", "title_only", "section"]))
@click.option("--title", default="")
@click.pass_context
def ppt_add_slide(ctx: click.Context, layout: str, title: str) -> None:
    state: State = ctx.obj["state"]
    project = state.project()
    state.session.snapshot("add slide")
    emit(ppt_core.add_slide(project, layout, title))
    state.save()


@ppt.command("set-title")
@click.argument("index", type=int)
@click.argument("title")
@click.pass_context
def ppt_set_title(ctx: click.Context, index: int, title: str) -> None:
    state: State = ctx.obj["state"]
    project = state.project()
    state.session.snapshot("set title")
    emit(ppt_core.set_title(project, index, title))
    state.save()


@ppt.command("add-text")
@click.argument("index", type=int)
@click.argument("text")
@click.option("--left", default=36.0, type=float)
@click.option("--top", default=72.0, type=float)
@click.option("--width", default=600.0, type=float)
@click.option("--height", default=72.0, type=float)
@click.pass_context
def ppt_add_text(ctx: click.Context, index: int, text: str,
                 left: float, top: float, width: float, height: float) -> None:
    state: State = ctx.obj["state"]
    project = state.project()
    state.session.snapshot("add text")
    emit(ppt_core.add_text(project, index, text, left, top, width, height))
    state.save()


@ppt.command("add-table")
@click.argument("index", type=int)
@click.option("--rows", required=True, type=int)
@click.option("--cols", required=True, type=int)
@click.option("--data", default=None, help='JSON array of rows.')
@click.pass_context
def ppt_add_table(ctx: click.Context, index: int, rows: int, cols: int,
                  data: Optional[str]) -> None:
    state: State = ctx.obj["state"]
    project = state.project()
    parsed = json.loads(data) if data else None
    state.session.snapshot("add table")
    emit(ppt_core.add_table(project, index, rows, cols, parsed))
    state.save()


@ppt.command("add-chart")
@click.argument("index", type=int)
@click.option("--chart-type", required=True,
              type=click.Choice(["column", "bar", "line", "pie", "area"]))
@click.option("--categories", required=True, help='JSON array of labels.')
@click.option("--series-name", default="Series")
@click.option("--values", required=True, help='JSON array of numbers.')
@click.pass_context
def ppt_add_chart(ctx: click.Context, index: int, chart_type: str,
                  categories: str, series_name: str, values: str) -> None:
    state: State = ctx.obj["state"]
    project = state.project()
    state.session.snapshot("add chart")
    emit(ppt_core.add_chart(project, index, chart_type,
                            json.loads(categories), series_name, json.loads(values)))
    state.save()


@ppt.command("render")
@click.option("--output", "-o", required=True, help="Output .pptx path.")
@click.option("--visible/--headless", default=False, help="Show PowerPoint window.")
@click.pass_context
def ppt_render(ctx: click.Context, output: str, visible: bool) -> None:
    state: State = ctx.obj["state"]
    emit(ppt_core.render_to_pptx(state.project(), output, visible))


def main() -> None:
    cli(obj={})


if __name__ == "__main__":
    main()
