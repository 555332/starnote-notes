"""Ingestion package for StarNote v5: native PPTX and vector-clustered PDF ingestion."""

from .pdf_ingest import (
    cluster_vector_diagrams,
    convert_ppt_to_pdf_com,
    extract_vector_diagram_crops,
    ingest_pdf,
    prep_workspace,
)
from .pptx_native import (
    extract_pptx,
    format_pptx_shard_text,
)

__all__ = [
    "cluster_vector_diagrams",
    "convert_ppt_to_pdf_com",
    "extract_vector_diagram_crops",
    "ingest_pdf",
    "prep_workspace",
    "extract_pptx",
    "format_pptx_shard_text",
]
