from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any

import numpy as np
from PIL import Image, ImageFilter
from pptx import Presentation

from .interfaces import SlideVerificationReport, TransformConfig
from .renderer_com import PowerPointComRenderer

EMU_PER_PIXEL = 9525


@dataclass(slots=True)
class SlideVerifier:
    config: TransformConfig
    renderer: PowerPointComRenderer

    def verify_slide(
        self,
        source_pptx_path: Path,
        output_pptx_path: Path,
        slide_index: int,
        template_tokens: dict[str, Any],
        artifacts_dir: Path,
    ) -> SlideVerificationReport:
        artifacts_dir.mkdir(parents=True, exist_ok=True)

        before_png = artifacts_dir / "before.png"
        after_png = artifacts_dir / "after.png"
        self.renderer.render_slide(source_pptx_path, slide_index, before_png)
        self.renderer.render_slide(output_pptx_path, slide_index, after_png)

        ssim, pixel_diff_ratio = _visual_metrics(before_png, after_png)
        overlap_area_px, text_overflow_shapes, style_mismatches = _structural_metrics(
            output_pptx_path,
            slide_index,
            template_tokens,
        )

        thresholds = self.config.thresholds
        passes_structural = (
            overlap_area_px <= thresholds.max_overlap_area_px
            and text_overflow_shapes <= thresholds.max_text_overflow_shapes
            and style_mismatches <= thresholds.max_style_token_mismatches
        )

        passes_visual = True
        if self.config.strict_visual_gate:
            passes_visual = (ssim is not None and ssim >= thresholds.ssim_min)

        issues: list[str] = []
        if not passes_visual:
            issues.append(f"visual_ssim_below_threshold(ssim={ssim}, min={thresholds.ssim_min})")
        if overlap_area_px > thresholds.max_overlap_area_px:
            issues.append(
                "overlap_area_exceeded"
                f"(value={overlap_area_px}, max={thresholds.max_overlap_area_px})"
            )
        if text_overflow_shapes > thresholds.max_text_overflow_shapes:
            issues.append(
                "text_overflow_exceeded"
                f"(value={text_overflow_shapes}, max={thresholds.max_text_overflow_shapes})"
            )
        if style_mismatches > thresholds.max_style_token_mismatches:
            issues.append(
                "style_mismatch_exceeded"
                f"(value={style_mismatches}, max={thresholds.max_style_token_mismatches})"
            )

        return SlideVerificationReport(
            slide_index=slide_index,
            ssim=ssim,
            pixel_diff_ratio=pixel_diff_ratio,
            overlap_area_px=overlap_area_px,
            text_overflow_shapes=text_overflow_shapes,
            style_token_mismatches=style_mismatches,
            passes_structural=passes_structural,
            passes_visual=passes_visual,
            issues=issues,
        )


def _visual_metrics(before_png: Path, after_png: Path) -> tuple[float | None, float | None]:
    before = Image.open(before_png).convert("L").filter(ImageFilter.FIND_EDGES)
    after = Image.open(after_png).convert("L").filter(ImageFilter.FIND_EDGES)

    if before.size != after.size:
        after = after.resize(before.size)

    arr_a = np.asarray(before, dtype=np.float32)
    arr_b = np.asarray(after, dtype=np.float32)

    diff = np.abs(arr_a - arr_b)
    pixel_diff_ratio = float(np.mean(diff > 10.0))
    similarity = 1.0 - float(np.mean(diff) / 255.0)
    similarity = max(0.0, min(1.0, similarity))

    return similarity, pixel_diff_ratio


def _structural_metrics(
    output_pptx_path: Path,
    slide_index: int,
    template_tokens: dict[str, Any],
) -> tuple[int, int, int]:
    presentation = Presentation(str(output_pptx_path))
    slide = presentation.slides[slide_index]

    boxes: list[tuple[int, int, int, int]] = []
    text_shapes: list[Any] = []

    for shape in slide.shapes:
        left = int(shape.left)
        top = int(shape.top)
        right = left + int(shape.width)
        bottom = top + int(shape.height)
        boxes.append((left, top, right, bottom))

        if getattr(shape, "has_text_frame", False):
            text_shapes.append(shape)

    overlap_area = _total_overlap_area_px(boxes)
    text_overflow = _text_overflow_count(text_shapes)
    style_mismatch = _style_mismatch_count(text_shapes, template_tokens)
    return overlap_area, text_overflow, style_mismatch


def _total_overlap_area_px(boxes: list[tuple[int, int, int, int]]) -> int:
    overlap_emu = 0
    for idx, box_a in enumerate(boxes):
        for box_b in boxes[idx + 1 :]:
            overlap_emu += _intersection_area(*box_a, *box_b)
    return int(overlap_emu / (EMU_PER_PIXEL * EMU_PER_PIXEL))


def _intersection_area(
    left_a: int,
    top_a: int,
    right_a: int,
    bottom_a: int,
    left_b: int,
    top_b: int,
    right_b: int,
    bottom_b: int,
) -> int:
    overlap_w = max(0, min(right_a, right_b) - max(left_a, left_b))
    overlap_h = max(0, min(bottom_a, bottom_b) - max(top_a, top_b))
    return overlap_w * overlap_h


def _text_overflow_count(text_shapes: list[Any]) -> int:
    overflow = 0
    for shape in text_shapes:
        text = shape.text_frame.text if shape.text_frame else ""
        chars = len(text.strip())
        width_px = int(shape.width / EMU_PER_PIXEL)
        height_px = int(shape.height / EMU_PER_PIXEL)
        capacity = max(1, int((width_px * height_px) / 95))
        if chars > capacity:
            overflow += 1
    return overflow


def _style_mismatch_count(text_shapes: list[Any], template_tokens: dict[str, Any]) -> int:
    expected_fonts = {template_tokens.get("major_font"), template_tokens.get("minor_font")}
    expected_fonts.discard(None)
    if not expected_fonts:
        return 0

    mismatch = 0
    for shape in text_shapes:
        text_frame = shape.text_frame
        if text_frame is None:
            continue
        for paragraph in text_frame.paragraphs:
            for run in paragraph.runs:
                font_name = run.font.name
                if font_name and font_name not in expected_fonts:
                    mismatch += 1
    return mismatch
