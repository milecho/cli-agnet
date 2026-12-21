"""Excel core operations (project model + live COM rendering)."""

from typing import Any, Dict, List, Optional

from ..utils import com_backend


def _get_sheet(project: Dict[str, Any], name: str) -> Dict[str, Any]:
    for sheet in project.get("sheets", []):
        if sheet.get("name") == name:
            return sheet
    raise ValueError(f"Sheet not found: {name}")


def add_sheet(project: Dict[str, Any], name: str) -> Dict[str, Any]:
    if project.get("type") != "excel":
        raise ValueError("Project type must be 'excel'.")
    sheets = project.setdefault("sheets", [])
    if any(s.get("name") == name for s in sheets):
        raise ValueError(f"Sheet already exists: {name}")
    sheets.append({"name": name, "cells": {}})
    return {"name": name, "count": len(sheets)}


def remove_sheet(project: Dict[str, Any], name: str) -> Dict[str, Any]:
    sheets = project.get("sheets", [])
    if len(sheets) <= 1:
        raise ValueError("Cannot remove the last sheet.")
    before = len(sheets)
    project["sheets"] = [s for s in sheets if s.get("name") != name]
    if len(project["sheets"]) == before:
        raise ValueError(f"Sheet not found: {name}")
    return {"removed": name, "count": len(project["sheets"])}


def set_cell(project: Dict[str, Any], sheet: str, cell: str, value: Any) -> Dict[str, Any]:
    target = _get_sheet(project, sheet)
    target.setdefault("cells", {})[cell] = value
    return {"sheet": sheet, "cell": cell, "value": value}


def set_cells(
    project: Dict[str, Any], sheet: str, cells: Dict[str, Any]
) -> Dict[str, Any]:
    target = _get_sheet(project, sheet)
    target.setdefault("cells", {}).update(cells)
    return {"sheet": sheet, "count": len(cells)}


def get_cell(project: Dict[str, Any], sheet: str, cell: str) -> Dict[str, Any]:
    target = _get_sheet(project, sheet)
    if cell not in target.get("cells", {}):
        raise ValueError(f"Cell {cell} is empty in sheet {sheet}.")
    return {"sheet": sheet, "cell": cell, "value": target["cells"][cell]}


def set_formula(
    project: Dict[str, Any], sheet: str, cell: str, formula: str
) -> Dict[str, Any]:
    if not formula.startswith("="):
        formula = "=" + formula
    return set_cell(project, sheet, cell, formula)


def render_to_xlsx(
    project: Dict[str, Any], path: str, visible: bool = False
) -> Dict[str, Any]:
    """Render the project model into a real .xlsx via Excel COM."""
    if project.get("type") != "excel":
        raise ValueError("Project type must be 'excel'.")
    app = com_backend.get_application("excel", visible=visible)
    workbook = None
    try:
        workbook = app.Workbooks.Add()
        while workbook.Worksheets.Count < len(project.get("sheets", [])):
            workbook.Worksheets.Add()
        for idx, sheet_model in enumerate(project.get("sheets", []), start=1):
            ws = workbook.Worksheets(idx)
            ws.Name = sheet_model.get("name", f"Sheet{idx}")
            for address, value in sheet_model.get("cells", {}).items():
                ws.Range(address).Value = value
        return com_backend.save_as(workbook, "excel", path, "xlsx")
    finally:
        if workbook is not None:
            try:
                workbook.Close(False)
            except Exception:
                pass
        com_backend.close_application(app)
