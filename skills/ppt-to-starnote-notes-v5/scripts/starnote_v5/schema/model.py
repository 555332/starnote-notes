"""Typed schema definitions, enums, and helpers for StarNote v5 (schema_version: 5)."""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum
from typing import Any, Dict, List, Optional, Tuple, Union

SCHEMA_VERSION = 5


class ExamLevel(str, Enum):
    NONE = ""
    CORE = "core"
    EXAM = "exam"


class ExerciseOrigin(str, Enum):
    PPT_ORIGINAL = "ppt_original"
    BANK_ORIGINAL = "bank_original"
    TEACHER_QA = "teacher_qa"
    MOCK_INLINE = "mock_inline"
    MOCK_CHAPTER = "mock_chapter"
    MOCK_EXAM = "mock_exam"
    TEXTBOOK_REF = "textbook_ref"


class FigureKind(str, Enum):
    PPTX_MEDIA = "pptx_media"
    PDF_RASTER = "pdf_raster"
    PDF_VECTOR_CROP = "pdf_vector_crop"
    SVG_DIAGRAM = "svg_diagram"
    AUX_IMAGE = "aux_image"
    SLIDE_FALLBACK = "slide_fallback"


class BlockType(str, Enum):
    DEFINITION = "definition"
    MECHANISM = "mechanism"
    STEPS = "steps"
    FORMULA = "formula"
    CODE = "code"
    FIELDS = "fields"
    TABLE = "table"
    EXAMPLE = "example"
    PITFALL = "pitfall"
    CALLOUT = "callout"
    FIGURE = "figure"
    SVG_DIAGRAM = "svg_diagram"
    EXERCISE = "exercise"
    EXERCISE_REF = "exercise_ref"


class CalloutStyle(str, Enum):
    EXAM = "exam"
    TIP = "tip"
    WARN = "warn"
    NOTE = "note"
    TEACHER = "teacher"


VALID_EXAM_LEVELS: Tuple[str, ...] = tuple(e.value for e in ExamLevel)
VALID_EXERCISE_ORIGINS: Tuple[str, ...] = tuple(e.value for e in ExerciseOrigin)
VALID_FIGURE_KINDS: Tuple[str, ...] = tuple(e.value for e in FigureKind)
VALID_BLOCK_TYPES: Tuple[str, ...] = tuple(e.value for e in BlockType)
VALID_CALLOUT_STYLES: Tuple[str, ...] = tuple(e.value for e in CalloutStyle)

ORIGIN_DISPLAY_LABELS: Dict[str, str] = {
    ExerciseOrigin.PPT_ORIGINAL.value: "【原题·PPT】",
    ExerciseOrigin.BANK_ORIGINAL.value: "【原题·题库】",
    ExerciseOrigin.TEACHER_QA.value: "【原题·老师问答】",
    ExerciseOrigin.MOCK_INLINE.value: "【模拟题·加强理解】",
    ExerciseOrigin.MOCK_CHAPTER.value: "【模拟题·章末巩固】",
    ExerciseOrigin.MOCK_EXAM.value: "【模拟题·全真模拟卷】",
    ExerciseOrigin.TEXTBOOK_REF.value: "【教材自查】",
}

ORIGINAL_ORIGINS = frozenset({
    ExerciseOrigin.PPT_ORIGINAL.value,
    ExerciseOrigin.BANK_ORIGINAL.value,
    ExerciseOrigin.TEACHER_QA.value,
})

MOCK_ORIGINS = frozenset({
    ExerciseOrigin.MOCK_INLINE.value,
    ExerciseOrigin.MOCK_CHAPTER.value,
    ExerciseOrigin.MOCK_EXAM.value,
})


def infer_exercise_origin(
    ex: Dict[str, Any],
    placement: str = "kp",
) -> str:
    """Infer explicit ExerciseOrigin enum from an exercise dict and its placement."""
    explicit = str(ex.get("origin") or "").strip().lower()
    if explicit in VALID_EXERCISE_ORIGINS:
        return explicit
    if ex.get("ref_only") is True:
        return ExerciseOrigin.TEXTBOOK_REF.value
    probe = f"{ex.get('type', '')} {ex.get('number', '')} {ex.get('ppt_source', '')}"
    if "全真模拟" in probe or "模拟卷" in probe:
        return ExerciseOrigin.MOCK_EXAM.value
    if "模拟题" in probe or "模拟练习" in probe or "加强理解" in probe or "章末巩固" in probe:
        if placement == "chapter" or "章末" in probe:
            return ExerciseOrigin.MOCK_CHAPTER.value
        return ExerciseOrigin.MOCK_INLINE.value
    if "老师问答" in probe or "课堂问答" in probe or "讲师" in probe:
        return ExerciseOrigin.TEACHER_QA.value
    if "题库" in probe or "历年" in probe or "真题" in probe:
        return ExerciseOrigin.BANK_ORIGINAL.value
    if "原题" in probe or "PPT" in probe.upper():
        return ExerciseOrigin.PPT_ORIGINAL.value
    if placement == "chapter":
        return ExerciseOrigin.MOCK_CHAPTER.value
    if placement == "section":
        return ExerciseOrigin.MOCK_INLINE.value
    return ExerciseOrigin.PPT_ORIGINAL.value


@dataclass
class FigureRef:
    file: str
    caption: str
    kind: str = FigureKind.PDF_RASTER.value
    source: str = ""
    layout: str = "inline"
    legend: str = ""
    is_dir_slide: bool = False

    def to_dict(self) -> Dict[str, Any]:
        d: Dict[str, Any] = {
            "kind": self.kind,
            "file": self.file,
            "caption": self.caption,
            "layout": self.layout,
        }
        if self.source:
            d["source"] = self.source
        if self.legend:
            d["legend"] = self.legend
        if self.is_dir_slide:
            d["is_dir_slide"] = True
        return d


@dataclass
class ExerciseModel:
    stem: str = ""
    answer: str = ""
    origin: str = ExerciseOrigin.PPT_ORIGINAL.value
    id: str = ""
    number: str = ""
    type: str = ""
    syllabus_named: bool = False
    ppt_source: str = ""
    source_slides: List[int] = field(default_factory=list)
    related_kp: Union[str, List[str]] = ""
    options: List[str] = field(default_factory=list)
    ppt_explanation: str = ""
    explanation: str = ""
    supplement_explanation: str = ""
    ai_supplemented: bool = False
    figures: List[Dict[str, Any]] = field(default_factory=list)
    ref_only: bool = False
    title: str = ""
    teacher_hint: str = ""

    def to_dict(self) -> Dict[str, Any]:
        out: Dict[str, Any] = {"origin": self.origin}
        if self.id:
            out["id"] = self.id
        if self.number:
            out["number"] = self.number
        if self.type:
            out["type"] = self.type
        if self.syllabus_named:
            out["syllabus_named"] = True
        if self.ppt_source:
            out["ppt_source"] = self.ppt_source
        if self.source_slides:
            out["source_slides"] = list(self.source_slides)
        if self.related_kp:
            out["related_kp"] = self.related_kp
        if self.ref_only:
            out["ref_only"] = True
            if self.title:
                out["title"] = self.title
        else:
            out["stem"] = self.stem
            if self.options:
                out["options"] = list(self.options)
            out["answer"] = self.answer
            if self.ppt_explanation:
                out["ppt_explanation"] = self.ppt_explanation
            if self.explanation:
                out["explanation"] = self.explanation
            if self.supplement_explanation:
                out["supplement_explanation"] = self.supplement_explanation
            if self.ai_supplemented:
                out["ai_supplemented"] = True
        if self.figures:
            out["figures"] = list(self.figures)
        if self.teacher_hint:
            out["teacher_hint"] = self.teacher_hint
        return out


@dataclass
class KnowledgePointV5:
    kp_id: str
    kp_title: str
    ppt_source: str
    blocks: List[Dict[str, Any]] = field(default_factory=list)
    source_slides: List[int] = field(default_factory=list)
    exam_level: str = ExamLevel.NONE.value
    named_exercises: List[str] = field(default_factory=list)
    teacher_notes: List[str] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        d: Dict[str, Any] = {
            "kp_id": self.kp_id,
            "kp_title": self.kp_title,
            "ppt_source": self.ppt_source,
            "source_slides": list(self.source_slides),
            "exam_level": self.exam_level,
            "blocks": list(self.blocks),
        }
        if self.named_exercises:
            d["named_exercises"] = list(self.named_exercises)
        if self.teacher_notes:
            d["teacher_notes"] = list(self.teacher_notes)
        return d


@dataclass
class SectionV5:
    sec_id: str
    sec_title: str
    knowledge_points: List[Dict[str, Any]] = field(default_factory=list)
    exam_level: str = ExamLevel.NONE.value
    named_exercises: List[str] = field(default_factory=list)
    summary: str = ""
    teacher_notes: List[str] = field(default_factory=list)
    exercises: List[Dict[str, Any]] = field(default_factory=list)
    exercise_refs: List[Any] = field(default_factory=list)
    source_slides: List[int] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        d: Dict[str, Any] = {
            "sec_id": self.sec_id,
            "sec_title": self.sec_title,
            "exam_level": self.exam_level,
            "knowledge_points": list(self.knowledge_points),
        }
        if self.named_exercises:
            d["named_exercises"] = list(self.named_exercises)
        if self.summary:
            d["summary"] = self.summary
        if self.teacher_notes:
            d["teacher_notes"] = list(self.teacher_notes)
        if self.exercises:
            d["exercises"] = list(self.exercises)
        if self.exercise_refs:
            d["exercise_refs"] = list(self.exercise_refs)
        if self.source_slides:
            d["source_slides"] = list(self.source_slides)
        return d


@dataclass
class ChapterV5:
    chapter_num: int
    chapter_title: str
    ppt_range: str
    sections: List[Dict[str, Any]] = field(default_factory=list)
    schema_version: int = SCHEMA_VERSION
    terms: List[Dict[str, Any]] = field(default_factory=list)
    formulas: List[Dict[str, Any]] = field(default_factory=list)
    comparisons: List[Dict[str, Any]] = field(default_factory=list)
    uncertainties: List[Dict[str, Any]] = field(default_factory=list)
    mock_exercises: List[Dict[str, Any]] = field(default_factory=list)
    exercise_refs: List[Any] = field(default_factory=list)
    exercises_title: str = ""
    total_slides: Optional[int] = None
    excluded_slides: Any = None
    syllabus_card: Optional[Dict[str, Any]] = None
    protocols: List[Dict[str, Any]] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        d: Dict[str, Any] = {
            "schema_version": self.schema_version,
            "chapter_num": self.chapter_num,
            "chapter_title": self.chapter_title,
            "ppt_range": self.ppt_range,
            "sections": list(self.sections),
            "terms": list(self.terms),
            "formulas": list(self.formulas),
            "comparisons": list(self.comparisons),
            "uncertainties": list(self.uncertainties),
            "mock_exercises": list(self.mock_exercises),
        }
        if self.exercise_refs:
            d["exercise_refs"] = list(self.exercise_refs)
        if self.exercises_title:
            d["exercises_title"] = self.exercises_title
        if self.total_slides is not None:
            d["total_slides"] = self.total_slides
        if self.excluded_slides is not None:
            d["excluded_slides"] = self.excluded_slides
        if self.syllabus_card is not None:
            d["syllabus_card"] = self.syllabus_card
        if self.protocols:
            d["protocols"] = list(self.protocols)
        return d
