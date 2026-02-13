from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

from pptx import Presentation


DRAWING_NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
TEXT_PLACEHOLDER_TYPES = {
    "TITLE",
    "CENTER_TITLE",
    "SUBTITLE",
    "BODY",
    "OBJECT",
    "VERTICAL_OBJECT",
}
IMAGE_PLACEHOLDER_TYPES = {"PICTURE"}


@dataclass(slots=True)
class TemplatePlaceholder:
    idx: int
    placeholder_type: str
    left: int
    top: int
    width: int
    height: int


@dataclass(slots=True)
class TemplateLayoutSpec:
    layout_index: int
    name: str
    placeholders: list[TemplatePlaceholder] = field(default_factory=list)
    text_placeholder_count: int = 0
    image_placeholder_count: int = 0


@dataclass(slots=True)
class TemplateStyleTokens:
    major_font: str | None = None
    minor_font: str | None = None
    accent_hex: str | None = None


@dataclass(slots=True)
class TemplateCatalog:
    layouts: list[TemplateLayoutSpec] = field(default_factory=list)
    style_tokens: TemplateStyleTokens = field(default_factory=TemplateStyleTokens)


def _extract_theme_tokens(template: Presentation) -> TemplateStyleTokens:
    theme_part = getattr(template.part, "theme_part", None)
    if theme_part is None:
        return TemplateStyleTokens()

    root = ET.fromstring(theme_part.blob)
    major = root.find(".//a:fontScheme/a:majorFont/a:latin", DRAWING_NS)
    minor = root.find(".//a:fontScheme/a:minorFont/a:latin", DRAWING_NS)
    accent = root.find(".//a:clrScheme/a:accent1/a:srgbClr", DRAWING_NS)

    return TemplateStyleTokens(
        major_font=major.get("typeface") if major is not None else None,
        minor_font=minor.get("typeface") if minor is not None else None,
        accent_hex=accent.get("val") if accent is not None else None,
    )


def _extract_layout_specs(template: Presentation) -> list[TemplateLayoutSpec]:
    layouts: list[TemplateLayoutSpec] = []
    for idx, layout in enumerate(template.slide_layouts):
        placeholders: list[TemplatePlaceholder] = []
        text_count = 0
        image_count = 0

        for ph in layout.placeholders:
            if not hasattr(ph, "placeholder_format"):
                continue
            ph_type = getattr(ph.placeholder_format.type, "name", str(ph.placeholder_format.type))
            placeholders.append(
                TemplatePlaceholder(
                    idx=getattr(ph.placeholder_format, "idx", -1),
                    placeholder_type=ph_type,
                    left=int(ph.left),
                    top=int(ph.top),
                    width=int(ph.width),
                    height=int(ph.height),
                )
            )
            if ph_type in TEXT_PLACEHOLDER_TYPES:
                text_count += 1
            elif ph_type in IMAGE_PLACEHOLDER_TYPES:
                image_count += 1

        layouts.append(
            TemplateLayoutSpec(
                layout_index=idx,
                name=layout.name,
                placeholders=placeholders,
                text_placeholder_count=text_count,
                image_placeholder_count=image_count,
            )
        )
    return layouts


def build_template_catalog(template_pptx_path: Path) -> TemplateCatalog:
    template = Presentation(str(template_pptx_path))
    return TemplateCatalog(
        layouts=_extract_layout_specs(template),
        style_tokens=_extract_theme_tokens(template),
    )


def style_tokens_as_mapping(tokens: TemplateStyleTokens) -> dict[str, Any]:
    return {
        "major_font": tokens.major_font,
        "minor_font": tokens.minor_font,
        "accent_hex": tokens.accent_hex,
    }
