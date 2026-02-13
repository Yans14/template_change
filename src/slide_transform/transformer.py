from __future__ import annotations

import shutil
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor

from .content_mapper import ContentMapping
from .template_catalog import TemplateStyleTokens


def initialize_output_presentation(source_pptx_path: Path, output_pptx_path: Path) -> None:
    if source_pptx_path.resolve() == output_pptx_path.resolve():
        raise ValueError("Source and output PPTX paths must be different.")
    output_pptx_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(source_pptx_path, output_pptx_path)


def apply_deterministic_transform(
    output_pptx_path: Path,
    slide_index: int,
    mapping: ContentMapping,
    style_tokens: TemplateStyleTokens,
) -> list[str]:
    presentation = Presentation(str(output_pptx_path))
    slide = presentation.slides[slide_index]

    shapes_by_id = {int(shape.shape_id): shape for shape in slide.shapes}
    warnings: list[str] = []

    for text_mapping in mapping.text_mappings:
        shape = shapes_by_id.get(text_mapping.shape_id)
        if shape is None:
            warnings.append(f"Missing source text shape id={text_mapping.shape_id}")
            continue
        _set_shape_geometry(shape, text_mapping.left, text_mapping.top, text_mapping.width, text_mapping.height)
        _apply_text_style(shape, style_tokens)

    for image_mapping in mapping.image_mappings:
        shape = shapes_by_id.get(image_mapping.shape_id)
        if shape is None:
            warnings.append(f"Missing source image shape id={image_mapping.shape_id}")
            continue
        _set_shape_geometry(shape, image_mapping.left, image_mapping.top, image_mapping.width, image_mapping.height)

    presentation.save(str(output_pptx_path))
    return warnings


def _set_shape_geometry(shape: object, left: int, top: int, width: int, height: int) -> None:
    shape.left = int(left)
    shape.top = int(top)
    shape.width = int(width)
    shape.height = int(height)


def _apply_text_style(shape: object, style_tokens: TemplateStyleTokens) -> None:
    if not getattr(shape, "has_text_frame", False):
        return

    accent_rgb = _to_rgb(style_tokens.accent_hex) if style_tokens.accent_hex else None
    preferred_font = style_tokens.major_font or style_tokens.minor_font

    text_frame = shape.text_frame
    if text_frame is None:
        return

    for paragraph in text_frame.paragraphs:
        for run in paragraph.runs:
            if preferred_font:
                run.font.name = preferred_font
            if accent_rgb:
                run.font.color.rgb = accent_rgb


def _to_rgb(hex_value: str) -> RGBColor | None:
    cleaned = hex_value.strip().replace("#", "")
    if len(cleaned) != 6:
        return None
    try:
        return RGBColor.from_string(cleaned.upper())
    except ValueError:
        return None
