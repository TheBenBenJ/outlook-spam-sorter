"""Decisions a person took elsewhere (the Dashboard's sheet of the mails to review), applied by the next pass.

One JSON file per decision in ``$OUTLOOK_SORTER_DATA/decisions/``, written atomically by the requester:
``{"folder", "uid", "sender", "subject", "choice": "delete" | "keep"}``. The pass removes it and writes
``<name>.result.json`` next to it: ``{"result": "done" | "missing" | "changed" | "failed", "reason"}``.
``sender`` and ``subject`` are the mail as the person saw it: they are compared with the mailbox before anything
moves, since a UID alone could name another mail.
"""

import json
import os
import re
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any

FOLDER = "decisions"
RESULT_SUFFIX = ".result.json"
CHOICES = ("delete", "keep")
MAX_AGE_SECONDS = 24 * 3600  # an old click must not move a mail by surprise once the mailbox answers again
NO_SENDER = "(sans adresse)"
NO_SUBJECT = "(sans objet)"
SUBJECT_CHARS = 300  # as the activity journal keeps it, which is what the person was shown


@dataclass(slots=True)
class Decision:
    """What a person decided for one waiting mail."""

    path: Path
    folder: str
    uid: str
    sender: str
    subject: str
    choice: str

    def matches(self, row: dict[str, Any]) -> bool:
        """Return True when the mail found under this UID is the one the person saw."""
        sender = row["from"] or NO_SENDER
        subject = (row["subject"] or NO_SUBJECT)[:SUBJECT_CHARS]
        return (sender, subject) == (self.sender, self.subject)


def parse(path: Path, raw: Any) -> Decision | None:
    """Build a Decision from a request's JSON, or None when a field is missing or unexpected."""
    if not isinstance(raw, dict):
        return None
    folder, uid, sender, subject, choice = (raw.get(key) for key in ("folder", "uid", "sender", "subject", "choice"))
    if not (
        isinstance(folder, str)
        and isinstance(uid, str)
        and isinstance(sender, str)
        and isinstance(subject, str)
        and isinstance(choice, str)
    ):
        return None
    if choice not in CHOICES or not re.fullmatch(r"[0-9]{1,10}", uid):
        return None
    return Decision(path=path, folder=folder, uid=uid, sender=sender, subject=subject, choice=choice)


def pending(data_dir: Path) -> list[Decision]:
    """Read the waiting decisions, oldest first; drop the outdated and unreadable ones, and old results."""
    found: list[tuple[float, Decision]] = []
    for path in sorted((data_dir / FOLDER).glob("*.json")):
        try:
            modified = path.stat().st_mtime
            if time.time() - modified > MAX_AGE_SECONDS:
                path.unlink()
                continue
            if path.name.endswith(RESULT_SUFFIX):
                continue
            decision = parse(path, json.loads(path.read_text(encoding="utf-8")))
        except FileNotFoundError:
            continue
        except ValueError:
            decision = None
        if decision:
            found.append((modified, decision))
        else:
            answer(path, "failed", "demande illisible")
    return [decision for _, decision in sorted(found, key=lambda item: item[0])]


def answer(path: Path, result: str, reason: str = "") -> None:
    """Write the result of a request next to it (mode 600), then remove the request."""
    target = path.with_name(path.name.removesuffix(".json") + RESULT_SUFFIX)
    tmp = path.with_name(f".{target.name}.tmp")
    fd = os.open(tmp, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    with os.fdopen(fd, "w", encoding="utf-8") as handle:
        json.dump({"result": result, "reason": reason}, handle, ensure_ascii=False)
    os.replace(tmp, target)
    path.unlink(missing_ok=True)
