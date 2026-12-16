"""Shared template-authored shape samples for MCP inspection and freeform rendering."""

from __future__ import annotations

from typing import Any


_CARD_MATERIALS = {
    "waves_blue": {"fill_color_hex": "#FFFFFF", "line_color_hex": "#2563EB", "line_width_pt": 4.5},
    "company_blue": {"fill_color_hex": "#FFFFFF", "line_color_hex": "#0066FF", "line_width_pt": 4.5},
    "garden_green": {"fill_color_hex": "#FFFFFF", "line_color_hex": "#27864A", "line_width_pt": 4.5},
}
_ARROW_COLORS = {"waves_blue": "#2563EB", "company_blue": "#0066FF", "garden_green": "#27864A"}


def shape_and_color_samples(template_id: str) -> dict[str, Any]:
    """Return the template's reported sample shapes, shared by renderer and MCP."""
    card = {"shape": "rounded_rectangle", **_CARD_MATERIALS.get(template_id, {})}
    arrow = {"shape": "block_arrow"}
    if template_id in _ARROW_COLORS:
        arrow["fill_color_hex"] = _ARROW_COLORS[template_id]
    return {"card": card, "arrow": arrow}


def freeform_defaults(template_id: str) -> dict[str, Any]:
    """Translate reported template samples to freeform element property defaults."""
    samples = shape_and_color_samples(template_id)
    card = samples["card"]
    arrow = samples["arrow"]
    return {
        "card": {
            "fill": card.get("fill_color_hex", "surface"),
            "line_color": card.get("line_color_hex", "outline"),
            "line_width": card.get("line_width_pt", 1.5),
        },
        "arrow": {
            "arrow_style": "block" if arrow.get("shape") == "block_arrow" else "line",
            "color": arrow.get("fill_color_hex", "accent"),
        },
    }
