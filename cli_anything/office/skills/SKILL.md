---
name: office-com-harness
description: Control Microsoft Office (Word/Excel/PowerPoint) on Windows via structured COM commands. Use for creating documents, workbooks and presentations, filling data, and exporting to docx/xlsx/pptx/pdf. Prefer this over pixel-based GUI automation when working with real Office files.
---

# Office COM Harness

## When to use
- Creating or editing `.docx`, `.xlsx`, `.pptx` via Microsoft Office on Windows.
- Structured operations (set cell, add heading, build chart) where COM is more reliable than screenshots.
- Batch generation of reports and presentations from data.

## Requirements
- Windows with Microsoft Office 2016+ installed.
- Python 3.9+ and `pywin32`.

## Setup
```
pip install -e .
```

## Workflow
1. Create a project: `cli-agnet document new --type <word|excel|powerpoint> --name NAME`
2. Add content with the app-specific command group (`word`, `excel`, `ppt`).
3. Render to a real Office file: `cli-agnet <group> render --output FILE`.
4. Inspect state anytime: `cli-agnet document info` / `cli-agnet session status`.

## Command groups
- `document`: new / open / info / save
- `session`: status / undo / redo
- `word`: add-paragraph / add-heading / add-table / find-replace / render
- `excel`: add-sheet / set-cell / set-formula / get-cell / render
- `ppt`: add-slide / set-title / add-text / add-table / add-chart / render

## Notes
- All operations mutate an in-memory JSON project persisted under `~/.cli-agnet/`.
- `render` is the only step that launches Office COM; it is Windows-only.
- Use `--visible` during debugging to watch the Office window; default is headless.
- Verify rendered output by opening the file (or rendering to PDF and inspecting pages).
