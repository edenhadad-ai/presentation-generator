"""
AI Client — asks Claude to generate a PresentationSpec from a topic.

Architecture:
  - We use Claude's tool_use (function calling) to enforce structured output.
  - The AI receives a schema description and a finite layout vocabulary.
  - It outputs semantic content only — no coordinates, colors, or font sizes.
  - The renderer enforces all design system rules.
"""

from __future__ import annotations

import json
import os
from typing import Optional

import anthropic
from pydantic import ValidationError

from schemas import CardSpec, ColumnSpec, LayoutType, PresentationSpec, SlideSpec

MODEL = "claude-opus-5"
FALLBACK_MODEL = "claude-opus-4-8"  # Opus 5 has had brief outages (status.claude.com); same price/API surface


def _with_model_fallback(call):
    """Run call(model) on Opus 5; on a transient failure (429/5xx/529/connection), retry once on the fallback."""
    try:
        return call(MODEL)
    except anthropic.APIConnectionError:
        return call(FALLBACK_MODEL)
    except anthropic.APIStatusError as e:
        if e.status_code == 429 or e.status_code >= 500:
            return call(FALLBACK_MODEL)
        raise


# ---------------------------------------------------------------------------
# Layout guidance fed to the AI
# ---------------------------------------------------------------------------

LAYOUT_GUIDE = """
Available layouts — pick the best fit for each slide's content:

- title           : Opening/hero slide. One H1, optional subtitle, optional body paragraph.
- section_header  : Chapter divider. One H1, optional short body. Use between major sections.
- bullet_list     : H2 heading + 3–6 checkmark bullet points. Best for facts, steps, features.
- three_cards     : H2 heading + exactly 3 cards. Best for features, pillars, comparisons.
- two_cards       : H2 heading + exactly 2 cards. Best for binary comparisons or 2 key points.
- two_columns     : H2 heading + two text columns each with sub-heading + body. Good for contrast.
- split_image_left : Photo on the left half, text on the right. Use for storytelling or evidence.
- split_image_right: Photo on the right half, text on the left. Variation of above.
- full_quote      : A large pull quote centered on the slide. The heading IS the quote text.

Rules the AI must follow:
- Every slide needs a heading.
- bullet_list requires bullet_points (3–6 items, each 5–12 words).
- three_cards requires exactly 3 cards; two_cards requires exactly 2 cards.
- two_columns requires exactly 2 columns.
- split layouts work best with an image_path. If none is available, set image_path to a
  descriptive label like "team photo" and the renderer will show a placeholder.
- micro_label is optional but recommended for content slides (2–3 ALL-CAPS words, e.g. "KEY INSIGHT").
- Do not repeat the same layout for more than 2 consecutive slides.
- Vary backgrounds: use "gradient" for most slides, "white" occasionally, "light_gray" rarely.
"""

# ---------------------------------------------------------------------------
# Tool definition for structured output
# ---------------------------------------------------------------------------

PRESENTATION_TOOL = {
    "name": "create_presentation",
    "description": "Generate a complete presentation spec as structured JSON.",
    "input_schema": {
        "type": "object",
        "properties": {
            "title": {
                "type": "string",
                "description": "Presentation title"
            },
            "slides": {
                "type": "array",
                "description": "Ordered list of slide specifications",
                "items": {
                    "type": "object",
                    "required": ["layout", "heading"],
                    "properties": {
                        "layout": {
                            "type": "string",
                            "enum": [l.value for l in LayoutType],
                        },
                        "micro_label": {"type": "string"},
                        "heading": {"type": "string"},
                        "subheading": {"type": "string"},
                        "body": {"type": "string"},
                        "bullet_points": {
                            "type": "array",
                            "items": {"type": "string"}
                        },
                        "cards": {
                            "type": "array",
                            "items": {
                                "type": "object",
                                "required": ["icon_label", "heading", "body"],
                                "properties": {
                                    "icon_label": {"type": "string"},
                                    "heading": {"type": "string"},
                                    "body": {"type": "string"},
                                }
                            }
                        },
                        "columns": {
                            "type": "array",
                            "items": {
                                "type": "object",
                                "required": ["heading", "body"],
                                "properties": {
                                    "heading": {"type": "string"},
                                    "body": {"type": "string"},
                                }
                            }
                        },
                        "image_path": {"type": "string"},
                        "background": {
                            "type": "string",
                            "enum": ["gradient", "white", "light_gray"]
                        },
                        "notes": {"type": "string"},
                    }
                }
            }
        },
        "required": ["title", "slides"]
    }
}

# ---------------------------------------------------------------------------
# Main generation function
# ---------------------------------------------------------------------------

def generate_presentation(
    topic: str,
    n_slides: int = 8,
    extra_instructions: str = "",
    api_key: Optional[str] = None,
) -> PresentationSpec:
    """
    Ask Claude to generate a presentation spec for the given topic.

    Args:
        topic:               Topic or title of the presentation.
        n_slides:            How many slides to generate (not counting title).
        extra_instructions:  Any additional guidance (audience, tone, etc.).
        api_key:             Anthropic API key. Falls back to ANTHROPIC_API_KEY env var.

    Returns:
        A validated PresentationSpec ready to pass to render_presentation().
    """
    client = anthropic.Anthropic(api_key=api_key or os.environ.get("ANTHROPIC_API_KEY"))

    system_prompt = (
        "You are an expert presentation designer. "
        "Your job is to generate structured slide content for a professional presentation. "
        "You focus purely on content and layout selection — never on visual style, "
        "colors, fonts, or pixel positions. Those are handled by a design system engine.\n\n"
        + LAYOUT_GUIDE
    )

    user_prompt = (
        f"Create a professional presentation about: {topic}\n\n"
        f"Requirements:\n"
        f"- Total slides: {n_slides} (including opening title slide)\n"
        f"- Start with a 'title' layout slide\n"
        f"- End with a strong closing slide (title or section_header layout)\n"
        f"- Use varied layouts throughout — no two consecutive identical layouts\n"
        f"- Write substantive, specific content — not generic filler\n"
        f"- Every bullet point should be a complete, informative thought\n"
        f"- Card bodies should be 1–2 sentences of real insight\n"
    )

    if extra_instructions:
        user_prompt += f"\nAdditional instructions:\n{extra_instructions}\n"

    user_prompt += "\nCall the create_presentation tool with the complete slide deck."

    response = _with_model_fallback(lambda model: client.messages.create(
        model=model,
        max_tokens=8096,
        system=system_prompt,
        tools=[PRESENTATION_TOOL],
        tool_choice={"type": "tool", "name": "create_presentation"},
        messages=[{"role": "user", "content": user_prompt}],
    ))

    # Extract tool use result
    tool_result = None
    for block in response.content:
        if block.type == "tool_use" and block.name == "create_presentation":
            tool_result = block.input
            break

    if tool_result is None:
        raise RuntimeError("AI did not return a structured presentation spec.")

    # Validate and return
    try:
        return PresentationSpec(**tool_result)
    except ValidationError as e:
        raise ValueError(f"AI returned invalid spec: {e}") from e
