"""REPL skin for interactive use of the Office harness.

Provides a thin prompt loop that dispatches commands to the same core
functions used by the CLI, keeping behavior identical between modes.
"""

import shlex
from typing import Any, Dict, Optional

from .core import document as doc_core
from .core.session import Session


class OfficeRepl:
    def __init__(self) -> None:
        self.session = Session()

    def handle(self, line: str) -> Any:
        parts = shlex.split(line)
        if not parts:
            return None
        cmd = parts[0].lower()
        if cmd in ("quit", "exit"):
            return "bye"
        if cmd == "help":
            return {
                "commands": [
                    "new <word|excel|powerpoint> [name]",
                    "info", "status", "undo", "redo", "quit",
                ]
            }
        if cmd == "new":
            doc_type = parts[1] if len(parts) > 1 else "word"
            name = parts[2] if len(parts) > 2 else "untitled"
            project = doc_core.create_document(doc_type, name)
            self.session.set_project(project)
            return doc_core.document_info(project)
        if cmd == "info":
            return doc_core.document_info(self.session.get_project())
        if cmd == "status":
            return self.session.status()
        if cmd == "undo":
            return {"status": "undone", "description": self.session.undo()}
        if cmd == "redo":
            return {"status": "redone", "description": self.session.redo()}
        return {"error": f"Unknown command: {cmd}"}

    def run(self) -> None:
        import json
        print("cli-agnet REPL. Type 'help' for commands, 'quit' to exit.")
        while True:
            try:
                line = input("office> ").strip()
            except (EOFError, KeyboardInterrupt):
                print()
                break
            result = self.handle(line)
            if result == "bye":
                break
            if result is not None:
                print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    OfficeRepl().run()
