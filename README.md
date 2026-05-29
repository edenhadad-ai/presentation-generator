# presentation-generator

AI → editable PowerPoint decks, where **the model never touches a pixel.**

Most "AI slide" tools let the model emit positions, colors, and font sizes — and you get inconsistent, slightly-broken layouts every run. This takes the opposite approach: the AI produces **only semantic content**, and a **deterministic renderer** lays it out against a fixed design system. Same input → same pixel-perfect output, every time.

## The idea

Two strictly separated halves:

1. **AI (semantic only).** Claude is given a finite **layout vocabulary** (9 layouts: `title`, `bullet_list`, `three_cards`, `split_image_left`, `full_quote`, …) and, via tool-use/function-calling, returns a **Pydantic-validated** `PresentationSpec` — headings, bullets, card text, which layout. It never specifies coordinates, colors, or sizes. If it tries to break the contract, validation rejects it.
2. **Renderer (deterministic).** A pure renderer turns that spec into a `.pptx` by hand, in raw OOXML — EMU coordinate math, rounded-rectangle corner-radius computation, image clipping, a design system (`design_system.py`) treated as immutable law. No randomness, no AI calls.

The result is editable PowerPoint (real shapes/text, not flattened images) that's consistent and on-brand by construction.

## Why it's built this way

Layout is a *constraint-satisfaction* problem, not a creative one. Letting an LLM freehand pixel positions is where AI deck tools fall apart. Pushing all visual decisions into a deterministic renderer — and only asking the model for *what to say and which shape it belongs in* — is what makes the output trustworthy.

## Stack

- **Python**
- **Claude** (`anthropic`) — structured output via tool-use
- **Pydantic** — the AI↔renderer contract (`schemas.py`)
- **python-pptx** + **lxml** — low-level OOXML rendering (`renderer.py`)
- **FastAPI** — web UI (`app.py`)
- **Click** — CLI (`main.py`)

## Use it

CLI:

```bash
pip install -r requirements.txt
export ANTHROPIC_API_KEY=...

python main.py generate "Machine Learning in Healthcare" --slides 8 --out deck.pptx
python main.py preview  "Topic" --slides 6      # print the spec without rendering
```

Web app:

```bash
uvicorn app:app --reload      # then open the local URL
```

## Layout out

`schemas.py` is the contract, `design_system.py` is the law, `renderer.py` does the geometry, `ai_client.py` is the only place that talks to the model. Start there.

---

Built by [Eden Hadad](https://edenhadad.com) — filmmaker turned AI builder.
