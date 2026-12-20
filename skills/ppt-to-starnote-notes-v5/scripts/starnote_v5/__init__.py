"""
StarNote Course Notes v5.0 Engine (ppt-to-starnote-notes-v5).

Modular architecture:
- ingest: Native python-pptx extraction + PyMuPDF vector-clustered PDF ingestion & COM converter
- schema: Versioned v5 typed models, strict validator, and lossless v4 -> v5 migration
- render: Atomic lexer/tokenizer with offline LaTeX -> MathML Core + declarative HTML/SVG diagram engine
- export: Portrait A4 StarNote PDF compiler (2/3-level /Outlines) + self-contained interactive study web app
"""

__version__ = "5.0.0"
SCHEMA_VERSION = 5
