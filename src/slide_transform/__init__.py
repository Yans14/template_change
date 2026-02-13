"""Public package exports for slide transformation."""

from .api import transform_deck, transform_slide
from .interfaces import (
    DeckTransformReport,
    LayoutProviderKind,
    RendererKind,
    SlideTransformRequest,
    SlideTransformResult,
    SlideVerificationReport,
    TransformConfig,
    TransformThresholds,
)

__all__ = [
    "DeckTransformReport",
    "LayoutProviderKind",
    "RendererKind",
    "SlideTransformRequest",
    "SlideTransformResult",
    "SlideVerificationReport",
    "TransformConfig",
    "TransformThresholds",
    "transform_deck",
    "transform_slide",
]
