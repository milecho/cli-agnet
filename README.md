# cli-agnet

Agent-native CLI harness for **Microsoft Office** (Word / Excel / PowerPoint) on Windows via COM automation.

`cli-agnet` follows the `cli-anything` design pattern: a structured, stateless-looking CLI in front of a stateful project model, with a real-software COM renderer at the edge. It is a clean, MS-Office-only implementation — no WPS dependency.

本项目受 [HKUDS/CLI-Anything](https://github.com/HKUDS/CLI-Anything) 与 [yb2460/harness-anything](https://github.com/yb2460/harness-anything) 启发，目标是生成适合 Microsoft Office 用户直接使用的 Office 版本（Word / Excel / PowerPoint）。

## Why

- **Structured, not pixel-based**: commands map to COM objects (cells, paragraphs, slides), not screenshots and clicks.
- **LLM-friendly**: JSON output, explicit commands, undo/redo, persistent session.
- **Real output**: renders genuine `.docx` / `.xlsx` / `.pptx` (and PDF) through installed Microsoft Office.

## Requirements

- Windows 10/11
- Microsoft Office 2016 or newer (Word / Excel / PowerPoint as needed)
- Python 3.9+
- `pywin32`

## Install

```powershell
pip install -e .
```

Verify:

```powershell
cli-agnet --help
```

## Quick start

### Word

```powershell
cli-agnet document new --type word --name report
cli-agnet word add-heading "Quarterly Report" --level 1
cli-agnet word add-paragraph "Summary goes here."
cli-agnet word add-table --rows 2 --cols 2 --data '[["a","b"],["c","d"]]'
cli-agnet word render --output report.docx
```

### Excel

```powershell
cli-agnet document new --type excel --name book
cli-agnet excel set-cell Sheet1 A1 "Region"
cli-agnet excel set-cell Sheet1 B1 "Warnings"
cli-agnet excel set-formula Sheet1 B2 "SUM(A1:A10)"
cli-agnet excel render --output book.xlsx
```

### PowerPoint

```powershell
cli-agnet document new --type powerpoint --name deck
cli-agnet ppt add-slide --layout title --title "Overview"
cli-agnet ppt add-slide --layout title_content --title "Trends"
cli-agnet ppt add-chart 1 --chart-type column --categories '["Q1","Q2","Q3"]' --series-name Warnings --values '[12,25,18]'
cli-agnet ppt render --output deck.pptx
```

## Command reference

| Group | Commands |
|---|---|
| `document` | `new`, `open`, `info`, `save` |
| `session` | `status`, `undo`, `redo` |
| `word` | `add-paragraph`, `add-heading`, `add-table`, `find-replace`, `render` |
| `excel` | `add-sheet`, `set-cell`, `set-formula`, `get-cell`, `render` |
| `ppt` | `add-slide`, `set-title`, `add-text`, `add-table`, `add-chart`, `render` |

Run `cli-agnet <group> --help` for per-command options.

## Architecture

```
cli_anything/office/
├── office_cli.py        # CLI entry (click command groups)
├── skin.py              # REPL skin
├── core/
│   ├── document.py      # project model: create/open/info
│   ├── session.py       # in-memory project + undo/redo
│   ├── word.py          # word model + COM render
│   ├── excel.py         # excel model + COM render
│   └── powerpoint.py    # ppt model + COM render
├── utils/
│   └── com_backend.py   # ProgID map, format map, COM lifecycle
├── tests/
│   ├── test_core.py     # 29 unit tests (no COM)
│   └── TEST.md          # test plan
└── skills/
    └── SKILL.md         # agent usage guide
```

**ProgID mapping** (why this is MS-Office-only):

| App | ProgID |
|---|---|
| Word | `Word.Application` |
| Excel | `Excel.Application` |
| PowerPoint | `PowerPoint.Application` |

## Testing

```powershell
pip install -e ".[test]"
pytest cli_anything/office/tests -v
```

Unit tests require no Office install. COM rendering is verified manually on a Windows machine with Office (see `TEST.md`).

## Scope and limitations

- Windows-only for `render`; the project model and tests are cross-platform.
- Requires a real Microsoft Office installation — it does not use LibreOffice or WPS.
- Early stage (v0.1.0). Chart/table COM calls should be smoke-tested on your Office version before production use.

## 外部资源

项目中资源来自互联网上其他开源项目（具体以不同目录的说明为准），这里主要进行一些整合和备份。对于此类资源，无法对使用过程中出现的任何问题进行解答，您需要联系原作者。

地址：https://github.com/HKUDS/CLI-Anything

## 感谢

以下排名不分先后

- [@HKUDS](https://github.com/HKUDS) — [CLI-Anything](https://github.com/HKUDS/CLI-Anything)
- [@yb2460](https://github.com/yb2460) — [harness-anything](https://github.com/yb2460/harness-anything)

## License

MIT
