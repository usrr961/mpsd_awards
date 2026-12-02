"""Settings and helpers for the award-invitation Word templates."""

import json
from pathlib import Path
from typing import Any

from docx import Document

from config import BASE_DIRECTORY


SETTINGS_FILE = BASE_DIRECTORY / "data" / "document_settings.json"
TEMPLATE_DIRECTORY = BASE_DIRECTORY / "data"

DEFAULT_DOCUMENT_SETTINGS = {
    "use_word_templates": True,
    "templates": {
        "grade": str(TEMPLATE_DIRECTORY / "GradeInvite_Template.docx"),
        "senior": str(TEMPLATE_DIRECTORY / "SeniorInvite_Template.docx"),
        "mhs_senior": str(TEMPLATE_DIRECTORY / "MHS Awards Invite_Template.docx"),
        "names": str(TEMPLATE_DIRECTORY / "CSA Pre-Built Text_Template.docx"),
    },
    "subjects": {
        "grade": "Community Service Award for {student_name}",
        "senior": "Senior Service Pin Invitation for {student_name}",
        "mhs_senior": "MHS Awards Night Invitation for {student_name}",
    },
    "params": {
        "letter_date": "",
        "event_date": "",
        "event_year": "",
        "event_time": "",
        "event_location": "",
        "rsvp_url": "",
        "rsvp_instructions": "",
        "pickup_start_date": "",
        "pickup_end_date": "",
        "pickup_location": "",
    },
}
DOCUMENT_PARAMETER_KEYS = tuple(DEFAULT_DOCUMENT_SETTINGS["params"])


def load_document_settings(path: Any = SETTINGS_FILE) -> dict:
    settings = json.loads(json.dumps(DEFAULT_DOCUMENT_SETTINGS))
    try:
        saved = json.loads(Path(path).read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return settings
    if not isinstance(saved, dict):
        return settings
    settings["use_word_templates"] = bool(saved.get("use_word_templates", settings["use_word_templates"]))
    for section in ("templates", "subjects", "params"):
        values = saved.get(section)
        if isinstance(values, dict):
            settings[section].update({key: str(value) for key, value in values.items() if key in settings[section]})
    for key, configured_path in settings["templates"].items():
        path = Path(configured_path).expanduser()
        relocated_path = TEMPLATE_DIRECTORY / path.name
        if not path.is_file() and relocated_path.is_file():
            settings["templates"][key] = str(relocated_path)
    return settings


def save_document_settings(settings: dict, path: Any = SETTINGS_FILE) -> None:
    destination = Path(path)
    destination.parent.mkdir(parents=True, exist_ok=True)
    destination.write_text(json.dumps(settings, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


def document_text(path: Any) -> str:
    document = Document(str(path))
    blocks = [paragraph.text for paragraph in document.paragraphs if paragraph.text.strip()]
    for table in document.tables:
        for row in table.rows:
            blocks.append(" | ".join(cell.text.strip() for cell in row.cells))
    return "\n\n".join(blocks)