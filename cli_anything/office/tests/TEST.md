# Test Plan

## Scope
Unit tests cover the project-model layer only (document / word / excel / ppt / session).
No Microsoft Office installation or COM is required to run them.

## Test levels

### Level 1 — Unit (pytest, no COM)
- `test_core.py`: 29 tests covering
  - document creation / validation / info / open / error paths
  - word paragraph / heading / table / find-replace
  - excel sheet / cell / formula / get / remove validation
  - ppt slide / text / table / chart / remove validation
  - session undo / redo / status / error paths

### Level 2 — COM integration (manual, Windows + Office required)
These are NOT run in CI. To verify manually on a machine with Microsoft Office:
1. `cli-agnet document new --type word --name smoke`
2. `cli-agnet word add-heading "Smoke Test" --level 1`
3. `cli-agnet word render --output smoke.docx`
4. Confirm `smoke.docx` opens in Word and contains "Smoke Test".
5. Repeat for excel (`render --output smoke.xlsx`) and ppt (`render --output smoke.pptx`).

## Running
```
pip install -e ".[test]"
pytest cli_anything/office/tests -v
```

## Known limitations
- COM render functions are not unit-tested because they require a real Office install.
- `pywin32` is Windows-only; on other platforms COM tests are skipped by design.
