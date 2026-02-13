from __future__ import annotations

from dataclasses import dataclass

from .canonicalize import CanonicalSlide
from .template_catalog import TemplateCatalog, TemplateLayoutSpec


@dataclass(slots=True)
class RuleBasedLayoutMatcher:
    """Deterministic matcher using content counts and placeholder coverage."""

    def select_layout(
        self,
        canonical_slide: CanonicalSlide,
        template_catalog: TemplateCatalog,
    ) -> tuple[TemplateLayoutSpec, float]:
        if not template_catalog.layouts:
            raise ValueError("Template catalog has no layouts.")

        best_layout = template_catalog.layouts[0]
        best_score = -1.0

        for layout in template_catalog.layouts:
            score = _layout_score(canonical_slide, layout)
            if score > best_score:
                best_layout = layout
                best_score = score

        return best_layout, best_score


def _layout_score(canonical_slide: CanonicalSlide, layout: TemplateLayoutSpec) -> float:
    text_delta = abs(canonical_slide.text_shape_count - layout.text_placeholder_count)
    image_delta = abs(canonical_slide.image_shape_count - layout.image_placeholder_count)

    slide_shapes = max(1, len(canonical_slide.shapes))
    layout_placeholders = max(1, len(layout.placeholders))
    coverage = min(slide_shapes, layout_placeholders) / max(slide_shapes, layout_placeholders)

    content_fit = 1.0 / (1.0 + text_delta + image_delta)
    return 0.7 * content_fit + 0.3 * coverage
