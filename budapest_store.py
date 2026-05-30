"""
budapest_store.py — tiny thread-safe JSON store for the Budapest trip
availability poll.

This is deliberately minimal: a single JSON file holding everyone's
"days I can't fly" selections, keyed by a per-device id. No database,
no dependencies. One uvicorn worker reads/writes it under a lock.

Data shape on disk:
{
  "trip": "Budapest — June 2026",
  "participants": {
    "<device-id>": {
      "name": "Eden",
      "unavailable": ["2026-06-03", "2026-06-04"],
      "updated": "2026-05-30T17:48:00Z"
    },
    ...
  }
}

NOTE on persistence: the file lives at $BUDAPEST_DATA_FILE (default
./budapest_data.json). On an ephemeral host (e.g. Render free tier) this
file is wiped on every redeploy/restart — fine for a short-lived family
poll, but mount a persistent disk if you need it to survive deploys.
"""

from __future__ import annotations

import json
import os
import re
import threading
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List

DATA_FILE = Path(os.environ.get("BUDAPEST_DATA_FILE", "budapest_data.json"))
TRIP_NAME = "Budapest — June 2026"

# Only dates within June 2026 are accepted, so a bad/oversized payload
# can't bloat the file.
_DATE_RE = re.compile(r"^2026-06-(0[1-9]|[12]\d|30)$")

_lock = threading.Lock()


def _now() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _empty() -> Dict[str, Any]:
    return {"trip": TRIP_NAME, "participants": {}}


def _read() -> Dict[str, Any]:
    if not DATA_FILE.exists():
        return _empty()
    try:
        data = json.loads(DATA_FILE.read_text(encoding="utf-8"))
        if not isinstance(data, dict) or "participants" not in data:
            return _empty()
        return data
    except (json.JSONDecodeError, OSError):
        return _empty()


def _write(data: Dict[str, Any]) -> None:
    # Atomic write: dump to a temp file, then replace.
    tmp = DATA_FILE.with_suffix(DATA_FILE.suffix + ".tmp")
    tmp.write_text(json.dumps(data, indent=2), encoding="utf-8")
    tmp.replace(DATA_FILE)


def get_state() -> Dict[str, Any]:
    """Return the full poll state (trip name + all participants)."""
    with _lock:
        return _read()


def upsert_participant(
    device_id: str, name: str, unavailable: List[str]
) -> Dict[str, Any]:
    """
    Insert or update one person's selections, then return the full state.

    - device_id:   stable id generated client-side and kept in localStorage.
    - name:        display name (trimmed, capped at 40 chars).
    - unavailable: list of "2026-06-DD" strings; anything outside June 2026
                   is silently dropped.
    """
    device_id = (device_id or "").strip()[:64]
    if not device_id:
        raise ValueError("Missing device id.")

    name = (name or "").strip()[:40] or "Someone"

    # De-dupe, validate, and sort the dates.
    clean = sorted({d for d in (unavailable or []) if isinstance(d, str) and _DATE_RE.match(d)})

    with _lock:
        data = _read()
        data["trip"] = TRIP_NAME
        data["participants"][device_id] = {
            "name": name,
            "unavailable": clean,
            "updated": _now(),
        }
        _write(data)
        return data


def remove_participant(device_id: str) -> Dict[str, Any]:
    """Delete a participant's entry (used when someone clears themselves)."""
    with _lock:
        data = _read()
        data["participants"].pop((device_id or "").strip()[:64], None)
        _write(data)
        return data
