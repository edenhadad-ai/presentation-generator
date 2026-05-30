"""
app.py — FastAPI web server for the AI Presentation Generator.

Endpoints:
  GET  /            → Serve the single-page UI
  POST /api/generate → Accept form data, generate .pptx, return as download
"""

from __future__ import annotations

import os
import tempfile
from pathlib import Path
from typing import Optional

from fastapi import BackgroundTasks, FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field
from starlette.background import BackgroundTask

app = FastAPI(title="AI Presentation Generator", docs_url=None, redoc_url=None)

# Serve everything in /static (index.html, any future assets)
app.mount("/static", StaticFiles(directory="static"), name="static")


# ─────────────────────────────────────────────────────────────────────────────
# Helpers
# ─────────────────────────────────────────────────────────────────────────────

def _cleanup(*paths: str) -> None:
    """Delete temp files after the response has been streamed."""
    for p in paths:
        if p and Path(p).exists():
            try:
                os.unlink(p)
            except OSError:
                pass


def _safe_filename(topic: str) -> str:
    """Turn a topic string into a safe file base name."""
    return (
        topic[:40]
        .strip()
        .lower()
        .replace(" ", "_")
        .replace("/", "-")
        .replace("\\", "-")
    )


# ─────────────────────────────────────────────────────────────────────────────
# Routes
# ─────────────────────────────────────────────────────────────────────────────

@app.get("/", response_class=HTMLResponse)
async def index():
    return FileResponse("static/index.html")


# ─────────────────────────────────────────────────────────────────────────────
# Budapest trip availability poll
#
# A tiny shared calendar — one link the whole family opens to mark the June 2026
# days they CAN'T fly, so the days everyone is free become obvious.
# State lives in a small JSON file (see budapest_store.py).
# ─────────────────────────────────────────────────────────────────────────────

class AvailabilityUpdate(BaseModel):
    device_id: str = Field(..., min_length=1, max_length=64)
    name: str = Field("", max_length=40)
    unavailable: list[str] = Field(default_factory=list, max_length=40)


@app.get("/budapest", response_class=HTMLResponse)
async def budapest_page():
    """The shareable availability calendar (mobile-friendly)."""
    return FileResponse("static/budapest.html")


@app.get("/api/budapest")
async def budapest_state():
    """Return everyone's current selections."""
    from budapest_store import get_state

    return JSONResponse(get_state())


@app.post("/api/budapest")
async def budapest_save(update: AvailabilityUpdate):
    """Save one person's 'can't fly' days and return the updated state."""
    from budapest_store import upsert_participant

    try:
        state = upsert_participant(
            device_id=update.device_id,
            name=update.name,
            unavailable=update.unavailable,
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc

    return JSONResponse(state)


@app.post("/api/generate")
async def generate(
    topic: str = Form(..., min_length=2, max_length=200),
    n_slides: int = Form(8, ge=4, le=20),
    instructions: str = Form("", max_length=500),
    logo: Optional[UploadFile] = File(None),
):
    """
    Generate a presentation from the submitted form fields.

    - topic:        Required. The subject of the presentation.
    - n_slides:     How many slides (4–20). Default 8.
    - instructions: Optional extra guidance for the AI.
    - logo:         Optional logo image (.png / .jpg / .webp).

    Returns the generated .pptx file as a download.
    """
    # Validate API key is set (fail fast with a clear message)
    if not os.environ.get("ANTHROPIC_API_KEY"):
        raise HTTPException(
            status_code=500,
            detail="ANTHROPIC_API_KEY environment variable is not set on the server.",
        )

    logo_path: Optional[str] = None
    pptx_path: Optional[str] = None

    try:
        # ── Save uploaded logo to a temp file ──────────────────────────────
        if logo and logo.filename:
            suffix = Path(logo.filename).suffix or ".png"
            with tempfile.NamedTemporaryFile(suffix=suffix, delete=False) as lf:
                logo_path = lf.name
                content = await logo.read()
                lf.write(content)

        # ── Ask Claude to generate the slide spec ──────────────────────────
        from ai_client import generate_presentation  # local import to keep startup fast

        spec = generate_presentation(
            topic=topic,
            n_slides=n_slides,
            extra_instructions=instructions,
        )

        # ── Render to a temp .pptx file ────────────────────────────────────
        from renderer import render_presentation

        with tempfile.NamedTemporaryFile(suffix=".pptx", delete=False) as pf:
            pptx_path = pf.name

        render_presentation(spec, output_path=pptx_path, logo_path=logo_path)

        # ── Stream the file back and clean up afterwards ───────────────────
        filename = f"{_safe_filename(topic)}.pptx"

        return FileResponse(
            pptx_path,
            media_type=(
                "application/vnd.openxmlformats-officedocument"
                ".presentationml.presentation"
            ),
            filename=filename,
            background=BackgroundTask(_cleanup, pptx_path, logo_path),
        )

    except HTTPException:
        _cleanup(pptx_path, logo_path)
        raise

    except Exception as exc:
        _cleanup(pptx_path, logo_path)
        # Surface the error message to the frontend
        raise HTTPException(status_code=500, detail=str(exc)) from exc
