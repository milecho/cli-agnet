"""Word core operations (project model + live COM rendering)."""

from typing import Any, Dict, List, Optional

from ..utils import com_backend


def add_paragraph(project: Dict[str, Any], text: str, style: str = "Normal") -> Dict[str, Any]:
    items = project.setdefault("content", [])
    items.append({"type": "paragraph", "text": text, "style": style})
    return {"index": len(items) - 1, "text": text, "style": style}


def add_heading(project: Dict[str, Any], text: str, level: int = 1) -> Dict[str, Any]:
    if level not in (1, 2, 3):
        raise ValueError("Heading level must be 1, 2 or 3.")
    items = project.setdefault("content", [])
    items.append({"type": "heading", "text": text, "level": level})
    return {"index": len(items) - 1, "text": text, "level": level}


def add_table(
    project: Dict[str, Any], rows: int, cols: int, data: Optional[List[List[str]]] = None
) -> Dict[str, Any]:
    if rows < 1 or cols < 1:
        raise ValueError("rows and cols must be >= 1")
    items = project.setdefault("content", [])
    items.append({"type": "table", "rows": rows, "cols": cols, "data": data or []})
    return {"index": len(items) - 1, "rows": rows, "cols": cols}


def find_replace(project: Dict[str, Any], find: str, replace: str) -> Dict[str, Any]:
    count = 0
    for item in project.get("content", []):
        if isinstance(item.get("text"), str) and find in item["text"]:
            item["text"] = item["text"].replace(find, replace)
            count += 1
    return {"replaced": count}


def render_to_docx(project: Dict[str, Any], path: str, visible: bool = False) -> Dict[str, Any]:
    """Render the project model into a real .docx via Word COM."""
    if project.get("type") != "word":
        raise ValueError("Project type must be 'word'.")
    app = com_backend.get_application("word", visible=visible)
    document = None
    try:
        document = app.Documents.Add()
        for item in project.get("content", []):
            kind = item.get("type")
            if kind == "paragraph":
                document.Content.InsertAfter(item.get("text", "") + "\r")
            elif kind == "heading":
                document.Content.InsertAfter(item.get("text", "") + "\r")
            elif kind == "table":
                rng = document.Content
                rng.Collapse(0)
                table = document.Tables.Add(rng, item["rows"], item["cols"])
                data = item.get("data") or []
                for r in range(min(len(data), item["rows"])):
                    for c in range(min(len(data[r]), item["cols"])):
                        table.Cell(r + 1, c + 1).Range.Text = str(data[r][c])
                document.Content.InsertAfter("\r")
        return com_backend.save_as(document, "word", path, "docx")
    finally:
        if document is not None:
            try:
                document.Close(False)
            except Exception:
                pass
        com_backend.close_application(app)
