"""Session management with undo/redo for Office CLI harness."""

import copy
import json
import os
from datetime import datetime
from typing import Any, Dict, List, Optional


def _locked_save_json(path: str, data: Dict[str, Any], **dump_kwargs: Any) -> None:
    """Atomically write JSON with best-effort file locking."""
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        locked = False
        try:
            import fcntl
            fcntl.flock(f.fileno(), fcntl.LOCK_EX)
            locked = True
        except (ImportError, OSError):
            pass
        try:
            json.dump(data, f, **dump_kwargs)
            f.flush()
        finally:
            if locked:
                import fcntl
                fcntl.flock(f.fileno(), fcntl.LOCK_UN)


class Session:
    """Holds the current in-memory project and undo/redo history."""

    MAX_UNDO = 50

    def __init__(self) -> None:
        self.project: Optional[Dict[str, Any]] = None
        self.project_path: Optional[str] = None
        self._undo_stack: List[Dict[str, Any]] = []
        self._redo_stack: List[Dict[str, Any]] = []
        self._modified = False

    def has_project(self) -> bool:
        return self.project is not None

    def is_modified(self) -> bool:
        return self._modified

    def get_project(self) -> Dict[str, Any]:
        if self.project is None:
            raise RuntimeError(
                "No document loaded. Use 'document new' or 'document open' first."
            )
        return self.project

    def set_project(self, project: Dict[str, Any], path: Optional[str] = None) -> None:
        self.project = project
        self.project_path = path
        self._undo_stack.clear()
        self._redo_stack.clear()
        self._modified = False

    def snapshot(self, description: str = "") -> None:
        if self.project is None:
            return
        self._undo_stack.append({
            "project": copy.deepcopy(self.project),
            "description": description,
            "timestamp": datetime.now().isoformat(),
        })
        if len(self._undo_stack) > self.MAX_UNDO:
            self._undo_stack.pop(0)
        self._redo_stack.clear()
        self._modified = True

    def undo(self) -> str:
        if not self._undo_stack:
            raise RuntimeError("Nothing to undo.")
        if self.project is None:
            raise RuntimeError("No document loaded.")
        self._redo_stack.append({
            "project": copy.deepcopy(self.project),
            "description": "redo point",
            "timestamp": datetime.now().isoformat(),
        })
        state = self._undo_stack.pop()
        self.project = state["project"]
        self._modified = True
        return state.get("description", "")

    def redo(self) -> str:
        if not self._redo_stack:
            raise RuntimeError("Nothing to redo.")
        if self.project is None:
            raise RuntimeError("No document loaded.")
        self._undo_stack.append({
            "project": copy.deepcopy(self.project),
            "description": "undo point",
            "timestamp": datetime.now().isoformat(),
        })
        state = self._redo_stack.pop()
        self.project = state["project"]
        self._modified = True
        return state.get("description", "")

    def status(self) -> Dict[str, Any]:
        return {
            "has_project": self.project is not None,
            "project_path": self.project_path,
            "modified": self._modified,
            "undo_count": len(self._undo_stack),
            "redo_count": len(self._redo_stack),
            "document_name": self.project.get("name") if self.project else None,
            "document_type": self.project.get("type") if self.project else None,
        }

    def save_project(self, path: str) -> Dict[str, Any]:
        project = self.get_project()
        _locked_save_json(path, project, ensure_ascii=False, indent=2)
        self.project_path = path
        self._modified = False
        return {"path": os.path.abspath(path), "bytes": os.path.getsize(path)}
