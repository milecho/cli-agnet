"""PowerPoint core operations (project model + live COM rendering)."""

from typing import Any, Dict, List, Optional

from ..utils import com_backend

# PowerPoint PpSlideLayout enumeration (common subset)
LAYOUT_TITLE_SLIDE = 0
LAYOUT_TITLE_AND_CONTENT = 1
LAYOUT_BLANK = 6
LAYOUT_TITLE_ONLY = 5
LAYOUT_SECTION_HEADER = 3

LAYOUT_MAP = {
    "title": LAYOUT_TITLE_SLIDE,
    "title_content": LAYOUT_TITLE_AND_CONTENT,
    "blank": LAYOUT_BLANK,
    "title_only": LAYOUT_TITLE_ONLY,
    "section": LAYOUT_SECTION_HEADER,
}


def _get_slide(project: Dict[str, Any], index: int) -> Dict[str, Any]:
    slides = project.get("slides", [])
    if index < 0 or index >= len(slides):
        raise ValueError(f"Slide index out of range: {index}")
    return slides[index]


def add_slide(
    project: Dict[str, Any], layout: str = "title_content", title: str = ""
) -> Dict[str, Any]:
    if project.get("type") != "powerpoint":
        raise ValueError("Project type must be 'powerpoint'.")
    if layout not in LAYOUT_MAP:
        raise ValueError(f"Unsupported layout: {layout}. Valid: {list(LAYOUT_MAP)}")
    slides = project.setdefault("slides", [])
    slide = {"layout": layout, "title": title, "shapes": []}
    slides.append(slide)
    return {"index": len(slides) - 1, "layout": layout, "title": title}


def remove_slide(project: Dict[str, Any], index: int) -> Dict[str, Any]:
    slides = project.get("slides", [])
    _get_slide(project, index)
    slides.pop(index)
    return {"removed": index, "count": len(slides)}


def set_title(project: Dict[str, Any], index: int, title: str) -> Dict[str, Any]:
    slide = _get_slide(project, index)
    slide["title"] = title
    return {"index": index, "title": title}


def add_text(
    project: Dict[str, Any], index: int, text: str,
    left: float = 36, top: float = 72, width: float = 600, height: float = 72,
) -> Dict[str, Any]:
    slide = _get_slide(project, index)
    shape = {
        "type": "text", "text": text,
        "left": left, "top": top, "width": width, "height": height,
    }
    slide["shapes"].append(shape)
    return {"index": index, "shape": len(slide["shapes"]) - 1, "type": "text"}


def add_table(
    project: Dict[str, Any], index: int, rows: int, cols: int,
    data: Optional[List[List[str]]] = None,
    left: float = 36, top: float = 144, width: float = 600, height: float = 300,
) -> Dict[str, Any]:
    if rows < 1 or cols < 1:
        raise ValueError("rows and cols must be >= 1")
    slide = _get_slide(project, index)
    shape = {
        "type": "table", "rows": rows, "cols": cols, "data": data or [],
        "left": left, "top": top, "width": width, "height": height,
    }
    slide["shapes"].append(shape)
    return {"index": index, "shape": len(slide["shapes"]) - 1, "type": "table"}


def add_chart(
    project: Dict[str, Any], index: int, chart_type: str,
    categories: List[str], series_name: str, values: List[float],
    left: float = 36, top: float = 144, width: float = 600, height: float = 360,
) -> Dict[str, Any]:
    """Add a chart data model. chart_type: column / bar / line / pie / area."""
    type_map = {
        "column": 51, "bar": 57, "line": 4, "pie": 5, "area": 1,
    }
    if chart_type not in type_map:
        raise ValueError(f"Unsupported chart_type: {chart_type}. Valid: {list(type_map)}")
    if len(categories) != len(values):
        raise ValueError("categories and values must have the same length")
    slide = _get_slide(project, index)
    shape = {
        "type": "chart", "chart_type": chart_type, "chart_code": type_map[chart_type],
        "categories": categories, "series_name": series_name, "values": values,
        "left": left, "top": top, "width": width, "height": height,
    }
    slide["shapes"].append(shape)
    return {"index": index, "shape": len(slide["shapes"]) - 1, "type": "chart"}


def render_to_pptx(
    project: Dict[str, Any], path: str, visible: bool = False
) -> Dict[str, Any]:
    """Render the project model into a real .pptx via PowerPoint COM."""
    if project.get("type") != "powerpoint":
        raise ValueError("Project type must be 'powerpoint'.")
    app = com_backend.get_application("powerpoint", visible=visible)
    presentation = None
    try:
        presentation = app.Presentations.Add()
        for slide_model in project.get("slides", []):
            layout_code = LAYOUT_MAP.get(slide_model.get("layout", "title_content"),
                                         LAYOUT_TITLE_AND_CONTENT)
            slide = presentation.Slides.Add(
                presentation.Slides.Count + 1, layout_code
            )
            if slide_model.get("title") and slide.Shapes.HasTitle:
                slide.Shapes.Title.TextFrame.TextRange.Text = slide_model["title"]
            for shape in slide_model.get("shapes", []):
                kind = shape.get("type")
                if kind == "text":
                    tb = slide.Shapes.AddTextbox(
                        1, shape["left"], shape["top"], shape["width"], shape["height"]
                    )
                    tb.TextFrame.TextRange.Text = shape.get("text", "")
                elif kind == "table":
                    tbl = slide.Shapes.AddTable(
                        shape["rows"], shape["cols"],
                        shape["left"], shape["top"], shape["width"], shape["height"],
                    ).Table
                    data = shape.get("data") or []
                    for r in range(min(len(data), shape["rows"])):
                        for c in range(min(len(data[r]), shape["cols"])):
                            tbl.Cell(r + 1, c + 1).Shape.TextFrame.TextRange.Text = str(data[r][c])
                elif kind == "chart":
                    chart = slide.Shapes.AddChart2(
                        -1, shape["chart_code"],
                        shape["left"], shape["top"], shape["width"], shape["height"],
                    ).Chart
                    chart.HasTitle = True
                    chart.ChartTitle.Text = shape.get("series_name", "Series")
                    series = chart.SeriesCollection().NewSeries()
                    series.Name = shape.get("series_name", "Series")
                    series.Values = shape.get("values", [])
                    series.XValues = shape.get("categories", [])
        return com_backend.save_as(presentation, "powerpoint", path, "pptx")
    finally:
        if presentation is not None:
            try:
                presentation.Close()
            except Exception:
                pass
        com_backend.close_application(app)
