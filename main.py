"""
main.py — CLI entry point.

Usage:
  python main.py generate "Machine Learning in Healthcare" --slides 8
  python main.py generate "Topic" --slides 10 --logo logo.png --out deck.pptx
  python main.py preview  "Topic" --slides 6
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

import click

from ai_client import generate_presentation
from renderer import render_presentation
from schemas import PresentationSpec


# ─────────────────────────────────────────────────────────────────────────────
# CLI group
# ─────────────────────────────────────────────────────────────────────────────

@click.group()
def cli():
    """AI Presentation Generator — strict design system, editable .pptx output."""
    pass


# ─────────────────────────────────────────────────────────────────────────────
# generate command
# ─────────────────────────────────────────────────────────────────────────────

@cli.command()
@click.argument("topic")
@click.option("--slides",  "-n",  default=8,    show_default=True, help="Number of slides to generate.")
@click.option("--logo",          default=None,                     help="Path to logo.png.")
@click.option("--out",    "-o",  default=None,                     help="Output .pptx file path.")
@click.option("--instructions",  default="",                       help="Extra instructions for the AI.")
@click.option("--from-json",     default=None,                     help="Skip AI and render from a spec JSON file.")
def generate(topic: str, slides: int, logo: str, out: str,
             instructions: str, from_json: str):
    """
    Generate a presentation deck for TOPIC and export as .pptx.

    Example:\n
      python main.py generate "The Future of Renewable Energy" --slides 10
    """
    # Determine output path
    if out is None:
        safe_name = topic[:40].replace(" ", "_").replace("/", "-").lower()
        out = f"{safe_name}.pptx"

    if from_json:
        click.echo(f"Loading spec from {from_json} ...")
        with open(from_json) as f:
            data = json.load(f)
        spec = PresentationSpec(**data)
    else:
        click.echo(f"Asking Claude to write a {slides}-slide deck about: {topic}")
        click.echo("This may take 10–20 seconds ...")
        try:
            spec = generate_presentation(
                topic=topic,
                n_slides=slides,
                extra_instructions=instructions,
            )
        except Exception as e:
            click.echo(f"Error generating content: {e}", err=True)
            sys.exit(1)

        click.echo(f"Generated {len(spec.slides)} slides.")

    # Render
    click.echo(f"Rendering to {out} ...")
    try:
        abs_path = render_presentation(spec, output_path=out, logo_path=logo)
    except Exception as e:
        click.echo(f"Error rendering: {e}", err=True)
        sys.exit(1)

    click.echo(f"Done. File saved: {abs_path}")


# ─────────────────────────────────────────────────────────────────────────────
# preview command  (print spec JSON without rendering)
# ─────────────────────────────────────────────────────────────────────────────

@cli.command()
@click.argument("topic")
@click.option("--slides", "-n", default=6, show_default=True)
@click.option("--instructions", default="")
@click.option("--save", default=None, help="Save spec to this JSON file.")
def preview(topic: str, slides: int, instructions: str, save: str):
    """
    Generate the slide spec JSON without rendering to .pptx.
    Useful for inspecting or manually editing the spec before rendering.

    Example:\n
      python main.py preview "Quantum Computing" --slides 6 --save spec.json
    """
    click.echo(f"Generating spec for: {topic}")
    try:
        spec = generate_presentation(
            topic=topic,
            n_slides=slides,
            extra_instructions=instructions,
        )
    except Exception as e:
        click.echo(f"Error: {e}", err=True)
        sys.exit(1)

    output = json.dumps(spec.model_dump(exclude_none=True), indent=2)

    if save:
        Path(save).write_text(output)
        click.echo(f"Spec saved to {save}")
        click.echo(f"Render it with:  python main.py generate \"{topic}\" --from-json {save}")
    else:
        click.echo(output)


# ─────────────────────────────────────────────────────────────────────────────
# render command  (render from a JSON spec file)
# ─────────────────────────────────────────────────────────────────────────────

@cli.command()
@click.argument("spec_file", type=click.Path(exists=True))
@click.option("--logo",  default=None, help="Path to logo.png.")
@click.option("--out",   default=None, help="Output .pptx file path.")
def render(spec_file: str, logo: str, out: str):
    """
    Render a .pptx from an existing spec JSON file (no AI call).

    Example:\n
      python main.py render spec.json --out deck.pptx
    """
    with open(spec_file) as f:
        data = json.load(f)
    spec = PresentationSpec(**data)

    if out is None:
        out = Path(spec_file).stem + ".pptx"

    click.echo(f"Rendering {len(spec.slides)} slides to {out} ...")
    abs_path = render_presentation(spec, output_path=out, logo_path=logo)
    click.echo(f"Done. File saved: {abs_path}")


# ─────────────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    cli()
