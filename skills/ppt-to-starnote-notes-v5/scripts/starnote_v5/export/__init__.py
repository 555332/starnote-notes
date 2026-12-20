"""Export package for StarNote v5: Portrait A4 PDF compiler and offline interactive study web app."""

from .pdf_compiler import (
    compile_starnote_v5,
    load_and_merge_chapters_v5,
    load_course_config_v5,
    render_html_to_pdf,
    verify_html_integrity,
    verify_pdf_v5,
)
from .web_app import (
    build_v5_html_document,
    export_web_app,
)

__all__ = [
    "compile_starnote_v5",
    "load_and_merge_chapters_v5",
    "load_course_config_v5",
    "render_html_to_pdf",
    "verify_html_integrity",
    "verify_pdf_v5",
    "build_v5_html_document",
    "export_web_app",
]
