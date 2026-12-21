"""Document project model: create / open / info for Word, Excel, PowerPoint."""

import json
import os
from datetime import datetime
from typing import Any, Dict, Optional

PROJECT_VERSION = "1.0"
VALID_TYPES = ("word", "excel", "powerpoint")

PAGE_PROFILES = {
    "a4_portrait": {"name": "A4 portrait", "page_width": "21cm", "page_height": "29.7cm"},
    "a4_landscape": {"name": "A4 landscape", "page_width": "29.7cm", "page_height": "21cm"},
    "letter_portrait": {"name": "Letter portrait", "page_width": "21.59cm", "page_height": "27.94cm"},
    "presentation_16_9": {"name": "Widescreen 16:9", "page_width": "25.4cm", "page_height": "14.29cm"},
    "presentation_4_3": {"name": "Standard 4:3", "page_width": "25.4cm", "page_height": "19.05cm"},
}


def create_document(
    doc_type: str = "word",
    name: str = "untitled",
    profile: Optional[str] = None,
    settings: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    if doc_type not in VALID_TYPES:
        raise ValueError(f"Unsupported document type: {doc_type}. Valid: {VALID_TYPES}")
    now = datetime.now().isoformat()
    project: Dict[str, Any] = {
        "version": PROJECT_VERSION,
        "name": name,
        "type": doc_type,
        "settings": {},
        "styles": {},
        "metadata": {
            "title": name,
            "author": "",
            "subject": "",
            "created": now,
            "modified": now,
            "software": "cli-agnet 0.1.0",
        },
    }
    if profile:
        if profile not in PAGE_PROFILES:
            raise ValueError(
                f"Unsupported profile: {profile}. Available: {', '.join(PAGE_PROFILES)}"
            )
        project["settings"] = dict(PAGE_PROFILES[profile])
    if settings:
        project["settings"].update(settings)

    if doc_type == "word":
        project["content"] = []
    elif doc_type == "excel":
        project["sheets"] = [{"name": "Sheet1", "cells": {}}]
    else:
        project["slides"] = []
    return project


def open_document(path: str) -> Dict[str, Any]:
    if not path.lower().endswith(".json"):
        raise ValueError("Only .json project files can be opened in this harness.")
    if not os.path.isfile(path):
        raise FileNotFoundError(f"File not found: {path}")
    with open(path, "r", encoding="utf-8") as f:
        data = json.load(f)
    if "version" not in data or "type" not in data:
        raise ValueError(f"Not a valid cli-agnet project: {path}")
    if data["type"] not in VALID_TYPES:
        raise ValueError(f"Unsupported document type in project: {data['type']}")
    return data


def document_info(project: Dict[str, Any]) -> Dict[str, Any]:
    doc_type = project.get("type")
    if doc_type == "word":
        count = len(project.get("content", []))
        unit = "paragraphs"
    elif doc_type == "excel":
        count = len(project.get("sheets", []))
        unit = "sheets"
    else:
        count = len(project.get("slides", []))
        unit = "slides"
    return {
        "name": project.get("name"),
        "type": doc_type,
        "version": project.get("version"),
        "settings": project.get("settings", {}),
        "metadata": project.get("metadata", {}),
        "count": count,
        "count_unit": unit,
    }
