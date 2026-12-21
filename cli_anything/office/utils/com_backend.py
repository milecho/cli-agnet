"""Microsoft Office COM backend.

Bridges the CLI to Microsoft Office via Windows COM automation using pywin32.
ProgIDs:
  Word.Application        -> Word
  Excel.Application       -> Excel
  PowerPoint.Application  -> PowerPoint

Requires: Windows + Microsoft Office 2016+ + pywin32.
"""

import os
import shutil
from typing import Any, Dict, Optional

# Word format constants
wdFormatDocumentDefault = 16
wdFormatPDF = 17
wdFormatDOSTextLineBreaks = 5
wdFormatFilteredHTML = 10
wdFormatRTF = 6
wdFormatXMLDocument = 12
wdFormatDocument97 = 0

# Excel format constants
xlOpenXMLWorkbook = 51
xlWorkbookNormal = -4143
xlCSVUTF8 = 62
xlCSV = 6
xlHtml = 44

# PowerPoint format constants
ppSaveAsOpenXMLPresentation = 24
ppSaveAsPowerPoint7 = 2
ppSaveAsPDF = 32
ppSaveAsHTML = 12

PROGID_MAP = {
    "word": "Word.Application",
    "excel": "Excel.Application",
    "powerpoint": "PowerPoint.Application",
}

FORMAT_SAVEAS_MAP = {
    "word": {
        "docx": wdFormatDocumentDefault,
        "doc": wdFormatDocument97,
        "pdf": wdFormatPDF,
        "txt": wdFormatDOSTextLineBreaks,
        "html": wdFormatFilteredHTML,
        "rtf": wdFormatRTF,
        "xml": wdFormatXMLDocument,
    },
    "excel": {
        "xlsx": xlOpenXMLWorkbook,
        "xls": xlWorkbookNormal,
        "csv": xlCSVUTF8,
        "html": xlHtml,
    },
    "powerpoint": {
        "pptx": ppSaveAsOpenXMLPresentation,
        "ppt": ppSaveAsPowerPoint7,
        "pdf": ppSaveAsPDF,
        "html": ppSaveAsHTML,
    },
}

OFFICE_PATHS = [
    os.path.join(os.environ.get("PROGRAMFILES", r"C:\Program Files"),
                 "Microsoft Office", "root", "Office16"),
    os.path.join(os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)"),
                 "Microsoft Office", "root", "Office16"),
]


def require_windows() -> None:
    if os.name != "nt":
        raise RuntimeError("Office COM automation requires Windows.")


def find_office_executable(app: str) -> str:
    """Return best-effort executable name for the given Office app."""
    names = {
        "word": ("WINWORD.EXE", "winword.exe"),
        "excel": ("EXCEL.EXE", "excel.exe"),
        "powerpoint": ("POWERPNT.EXE", "powerpnt.exe"),
    }.get(app, ())
    for name in names:
        path = shutil.which(name)
        if path:
            return path
    for base in OFFICE_PATHS:
        for name in names:
            candidate = os.path.join(base, name)
            if os.path.isfile(candidate):
                return candidate
    return names[0] if names else ""


def get_application(app: str, visible: bool = False) -> Any:
    """Create or connect to an Office COM Application object.

    Args:
        app: word / excel / powerpoint
        visible: whether the Office window is visible
    """
    require_windows()
    if app not in PROGID_MAP:
        raise ValueError(f"Unsupported app: {app}. Valid: {list(PROGID_MAP)}")
    try:
        import win32com.client as win32
    except ImportError as exc:
        raise RuntimeError(
            "pywin32 is required. Install with: pip install pywin32"
        ) from exc
    progid = PROGID_MAP[app]
    try:
        application = win32.DispatchEx(progid)
    except Exception as exc:
        raise RuntimeError(
            f"Failed to start {progid}. Is Microsoft Office installed? {exc}"
        ) from exc
    try:
        application.Visible = visible
        application.DisplayAlerts = False
    except Exception:
        pass
    return application


def save_as(document: Any, app: str, path: str, fmt: str = "docx") -> Dict[str, Any]:
    """Save a document to the requested format and verify output exists."""
    fmt_key = fmt.lower().lstrip(".")
    fmt_map = FORMAT_SAVEAS_MAP.get(app, {})
    is_excel_pdf = app == "excel" and fmt_key == "pdf"
    if not is_excel_pdf and fmt_key not in fmt_map:
        raise ValueError(
            f"Unsupported format '{fmt}' for {app}. Valid: {list(fmt_map)}"
        )
    out_dir = os.path.dirname(os.path.abspath(path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    file_format = fmt_map.get(fmt_key, 0)

    if is_excel_pdf:
        document.ExportAsFixedFormat(0, path)
    else:
        document.SaveAs(path, FileFormat=file_format)

    if not os.path.isfile(path) or os.path.getsize(path) == 0:
        raise RuntimeError(f"Save produced no output: {path}")
    return {
        "path": os.path.abspath(path),
        "format": fmt_key,
        "file_format": file_format,
        "bytes": os.path.getsize(path),
    }


def close_application(application: Any) -> None:
    """Quit the COM application and release the reference."""
    try:
        application.Quit()
    except Exception:
        pass
    del application
