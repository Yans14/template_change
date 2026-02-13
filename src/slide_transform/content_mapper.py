from __future__ import annotations

from dataclasses import dataclass, field

from .canonicalize import CanonicalShape, CanonicalSlide
from .template_catalog import (
    IMAGE_PLACEHOLDER_TYPES,
    TEXT_PLACEHOLDER_TYPES,
    TemplateLayoutSpec,
    TemplatePlaceholder,
)


@dataclass(slots=True)
class ShapeMapping:
    shape_id: int
    placeholder_idx: int
    placeholder_type: str
    left: int
    top: int
    width: int
    height: int


@dataclass(slots=True)
class ContentMapping:
    text_mappings: list[ShapeMapping] = field(default_factory=list)
    image_mappings: list[ShapeMapping] = field(default_factory=list)


@dataclass(slots=True)
class RuleBasedContentMapper:
    """Matches source shapes to placeholders using position-sorted pairing."""

    def map_content(self, canonical_slide: CanonicalSlide, selected_layout: TemplateLayoutSpec) -> ContentMapping:
        text_shapes = sorted(
            [shape for shape in canonical_slide.shapes if shape.kind == "text"],
            key=_shape_sort_key,
        )
        image_shapes = sorted(
            [shape for shape in canonical_slide.shapes if shape.kind == "image"],
            key=_shape_sort_key,
        )

        text_placeholders = sorted(
            [ph for ph in selected_layout.placeholders if ph.placeholder_type in TEXT_PLACEHOLDER_TYPES],
            key=_placeholder_sort_key,
        )
        image_placeholders = sorted(
            [ph for ph in selected_layout.placeholders if ph.placeholder_type in IMAGE_PLACEHOLDER_TYPES],
            key=_placeholder_sort_key,
        )

        mapping = ContentMapping()
        mapping.text_mappings.extend(_pair_shapes_with_placeholders(text_shapes, text_placeholders))
        mapping.image_mappings.extend(_pair_shapes_with_placeholders(image_shapes, image_placeholders))
        return mapping


def _pair_shapes_with_placeholders(
    shapes: list[CanonicalShape],
    placeholders: list[TemplatePlaceholder],
) -> list[ShapeMapping]:
    mappings: list[ShapeMapping] = []
    for shape, ph in zip(shapes, placeholders):
        mappings.append(
            ShapeMapping(
                shape_id=shape.shape_id,
                placeholder_idx=ph.idx,
                placeholder_type=ph.placeholder_type,
                left=ph.left,
                top=ph.top,
                width=ph.width,
                height=ph.height,
            )
        )
    return mappings


def _shape_sort_key(shape: CanonicalShape) -> tuple[int, int]:
    return (shape.top, shape.left)


def _placeholder_sort_key(placeholder: TemplatePlaceholder) -> tuple[int, int]:
    return (placeholder.top, placeholder.left)
