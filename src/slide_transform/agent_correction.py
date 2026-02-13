from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from pptx import Presentation
from pptx.util import Pt

from .interfaces import SlideVerificationReport


@dataclass(slots=True)
class RuleBasedCorrectionAgent:
    """Bounded correction loop approximating agent behavior with safe operations."""

    min_font_pt: int = 10

    def apply_corrections(
        self,
        output_pptx_path: Path,
        slide_index: int,
        verification_report: SlideVerificationReport,
    ) -> int:
        if verification_report.passes_structural and verification_report.passes_visual:
            return 0

        presentation = Presentation(str(output_pptx_path))
        slide = presentation.slides[slide_index]

        operations = 0
        operations += _clamp_shapes_to_slide(slide, int(presentation.slide_width), int(presentation.slide_height))

        if verification_report.text_overflow_shapes > 0:
            operations += _shrink_text(slide, self.min_font_pt)

        if verification_report.overlap_area_px > 0:
            operations += _deoverlap_shapes(slide, int(presentation.slide_height))

        if operations > 0:
            presentation.save(str(output_pptx_path))

        return operations


def _clamp_shapes_to_slide(slide: object, slide_width: int, slide_height: int) -> int:
    ops = 0
    for shape in slide.shapes:
        original = (int(shape.left), int(shape.top))
        max_left = max(0, slide_width - int(shape.width))
        max_top = max(0, slide_height - int(shape.height))

        shape.left = min(max(0, int(shape.left)), max_left)
        shape.top = min(max(0, int(shape.top)), max_top)

        if original != (int(shape.left), int(shape.top)):
            ops += 1
    return ops


def _shrink_text(slide: object, min_font_pt: int) -> int:
    ops = 0
    for shape in slide.shapes:
        if not getattr(shape, "has_text_frame", False) or shape.text_frame is None:
            continue
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                size = run.font.size
                if size is None:
                    continue
                current_pt = int(size.pt)
                if current_pt > min_font_pt:
                    run.font.size = Pt(max(min_font_pt, current_pt - 2))
                    ops += 1
    return ops


def _deoverlap_shapes(slide: object, slide_height: int) -> int:
    shapes = list(slide.shapes)
    shapes.sort(key=lambda shape: (int(shape.top), int(shape.left)))
    ops = 0

    for idx in range(1, len(shapes)):
        prev = shapes[idx - 1]
        current = shapes[idx]

        prev_bottom = int(prev.top) + int(prev.height)
        current_top = int(current.top)
        if current_top < prev_bottom and int(current.left) < int(prev.left) + int(prev.width):
            shift = (prev_bottom - current_top) + 10000
            current.top = min(int(current.top) + shift, max(0, slide_height - int(current.height)))
            ops += 1

    return ops
