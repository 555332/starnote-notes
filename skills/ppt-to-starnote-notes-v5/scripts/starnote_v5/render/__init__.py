"""Rendering modules for StarNote v5: atomic richtext/MathML lexer and declarative SVG diagrams."""

from .richtext_math import (
    analyze_emphasis,
    esc,
    latex_to_mathml,
    render_code_with_lab_highlights,
    render_rich_block,
    render_rich_inline,
    strip_rich_markup,
    tokenize_inline,
)
from .svg_diagrams import (
    export_diagram_file,
    render_svg_diagram,
    render_svg_to_png,
    validate_diagram_spec,
)

__all__ = [
    "analyze_emphasis",
    "esc",
    "latex_to_mathml",
    "render_code_with_lab_highlights",
    "render_rich_block",
    "render_rich_inline",
    "strip_rich_markup",
    "tokenize_inline",
    "export_diagram_file",
    "render_svg_diagram",
    "render_svg_to_png",
    "validate_diagram_spec",
]
