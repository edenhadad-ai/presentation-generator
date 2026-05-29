"""
Slide Spec Schemas — the contract between AI and renderer.

The AI outputs a PresentationSpec (list of SlideSpecs).
The renderer reads it deterministically and applies design tokens.
The AI never emits coordinates, colors, or font sizes — only semantic content.
"""

from __future__ import annotations
from enum import Enum
from typing import List, Optional, Literal
from pydantic import BaseModel, Field


class LayoutType(str, Enum):
    """All supported slide layouts. AI picks one per slide."""
    TITLE          = "title"           # Hero / opening slide
    SECTION_HEADER = "section_header"  # Chapter divider, minimal content
    BULLET_LIST    = "bullet_list"     # H2 + checkmark bullet points
    THREE_CARDS    = "three_cards"     # H2 + three feature/point cards
    TWO_CARDS      = "two_cards"       # H2 + two wider cards
    TWO_COLUMNS    = "two_columns"     # Two side-by-side text columns
    SPLIT_IMAGE_LEFT  = "split_image_left"   # Photo left, text right
    SPLIT_IMAGE_RIGHT = "split_image_right"  # Photo right, text left
    FULL_QUOTE     = "full_quote"      # Large pull quote, centered


class CardSpec(BaseModel):
    """A single card in a cards layout."""
    icon_label: str = Field(
        description="Short label describing the icon concept (e.g. 'chart', 'globe', 'lock'). "
                    "Used to look up an icon file or render a placeholder."
    )
    heading: str = Field(description="Card heading, 2–5 words")
    body: str    = Field(description="Card body text, 1–3 sentences")


class ColumnSpec(BaseModel):
    """A single column in a two-column layout."""
    heading: str
    body: str


class SlideSpec(BaseModel):
    """
    Full specification for a single slide.
    Every field the renderer needs — nothing more, nothing less.
    """
    layout: LayoutType

    # Optional overline / section label (ALL CAPS, shown above heading)
    micro_label: Optional[str] = Field(
        default=None,
        description="Short ALL-CAPS section label shown above the heading. 2–4 words max."
    )

    # Primary text
    heading: str = Field(description="Main slide heading (H1 for title layouts, H2 for content)")
    subheading: Optional[str] = Field(
        default=None,
        description="Secondary heading, used in title and section_header layouts"
    )
    body: Optional[str] = Field(
        default=None,
        description="Body paragraph text. Used in title, section_header, split, and quote layouts."
    )

    # Structured content
    bullet_points: Optional[List[str]] = Field(
        default=None,
        description="List of bullet point strings for bullet_list layout. 3–6 items recommended."
    )
    cards: Optional[List[CardSpec]] = Field(
        default=None,
        description="Card definitions for three_cards or two_cards layouts."
    )
    columns: Optional[List[ColumnSpec]] = Field(
        default=None,
        description="Column definitions for two_columns layout. Must have exactly 2 items."
    )

    # Media
    image_path: Optional[str] = Field(
        default=None,
        description="Path to a photo file for split layouts. Leave null to render a placeholder."
    )

    # Background — one of the three allowed backgrounds
    background: Literal["gradient", "white", "light_gray"] = Field(
        default="gradient",
        description="Background style for this slide."
    )

    # Presenter notes (not rendered on slide)
    notes: Optional[str] = Field(
        default=None,
        description="Presenter notes. Added to the slide notes pane."
    )


class PresentationSpec(BaseModel):
    """Top-level container returned by the AI."""
    title: str = Field(description="Presentation title (used for the file name and metadata)")
    slides: List[SlideSpec]
