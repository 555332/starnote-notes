"""Schema package for StarNote v5."""

from .model import (
    SCHEMA_VERSION,
    BlockType,
    CalloutStyle,
    ExamLevel,
    ExerciseOrigin,
    FigureKind,
    VALID_BLOCK_TYPES,
    VALID_CALLOUT_STYLES,
    VALID_EXAM_LEVELS,
    VALID_EXERCISE_ORIGINS,
    VALID_FIGURE_KINDS,
    infer_exercise_origin,
)
from .migrate import (
    migrate_directory,
    migrate_v4_chapter_to_v5,
    migrate_v4_config_to_v5,
    migrate_v4_to_v5,
)

__all__ = [
    "SCHEMA_VERSION",
    "BlockType",
    "CalloutStyle",
    "ExamLevel",
    "ExerciseOrigin",
    "FigureKind",
    "VALID_BLOCK_TYPES",
    "VALID_CALLOUT_STYLES",
    "VALID_EXAM_LEVELS",
    "VALID_EXERCISE_ORIGINS",
    "VALID_FIGURE_KINDS",
    "infer_exercise_origin",
    "migrate_directory",
    "migrate_v4_chapter_to_v5",
    "migrate_v4_config_to_v5",
    "migrate_v4_to_v5",
]
