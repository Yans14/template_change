from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE


@dataclass(slots=True)
class CanonicalShape:
    shape_id: int
    name: str
    kind: str
    left: int
    top: int
    width: int
    height: int
    text: str | None = None


@dataclass(slots=True)
class CanonicalSlide:
    slide_index: int
    slide_width: int
    slide_height: int
    shapes: list[CanonicalShape] = field(default_factory=list)

    @property
    def text_shape_count(self) -> int:
        return sum(1 for shape in self.shapes if shape.kind == "text")

    @property
    def image_shape_count(self) -> int:
        return sum(1 for shape in self.shapes if shape.kind == "image")


def _shape_kind(shape: object) -> str:
    shape_type = getattr(shape, "shape_type", None)
    if shape_type == MSO_SHAPE_TYPE.PICTURE:
        return "image"
    if getattr(shape, "has_text_frame", False):
        return "text"
    if getattr(shape, "has_table", False):
        return "table"
    if shape_type == MSO_SHAPE_TYPE.CHART:
        return "chart"
    return "other"


def canonicalize_slide(source_pptx_path: Path, slide_index: int) -> CanonicalSlide:
    presentation = Presentation(str(source_pptx_path))
    slide = presentation.slides[slide_index]

    shapes: list[CanonicalShape] = []
    for shape in slide.shapes:
        text = None
        if getattr(shape, "has_text_frame", False):
            text = shape.text_frame.text.strip() if shape.text_frame else ""
        shapes.append(
            CanonicalShape(
                shape_id=int(shape.shape_id),
                name=str(shape.name),
                kind=_shape_kind(shape),
                left=int(shape.left),
                top=int(shape.top),
                width=int(shape.width),
                height=int(shape.height),
                text=text,
            )
        )

    return CanonicalSlide(
        slide_index=slide_index,
        slide_width=int(presentation.slide_width),
        slide_height=int(presentation.slide_height),
        shapes=shapes,
    )
