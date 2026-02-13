from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path
from typing import Any, Mapping, Protocol, Sequence


class RendererKind(str, Enum):
    POWERPOINT_COM = "powerpoint_com"


class LayoutProviderKind(str, Enum):
    TEMPLATE_PPTX = "template_pptx"
    PITCH_PRO_PPTX = "pitch_pro_pptx"


@dataclass(slots=True)
class TransformThresholds:
    ssim_min: float = 0.92
    max_overlap_area_px: int = 0
    max_text_overflow_shapes: int = 0
    max_style_token_mismatches: int = 5


@dataclass(slots=True)
class TransformConfig:
    source_pptx_path: Path
    template_pptx_path: Path
    output_pptx_path: Path
    layout_provider: LayoutProviderKind = LayoutProviderKind.TEMPLATE_PPTX
    pitch_template_pptx_path: Path | None = None
    artifacts_root: Path = Path("artifacts")
    renderer: RendererKind = RendererKind.POWERPOINT_COM
    max_correction_loops: int = 2
    thresholds: TransformThresholds = field(default_factory=TransformThresholds)
    slide_selection: Sequence[int] | str = "all"
    run_id: str | None = None
    strict_visual_gate: bool = True


@dataclass(slots=True)
class SlideTransformRequest:
    slide_index: int
    source_pptx_path: Path
    template_pptx_path: Path
    output_pptx_path: Path
    run_id: str
    artifacts_dir: Path


@dataclass(slots=True)
class SlideVerificationReport:
    slide_index: int
    ssim: float | None
    pixel_diff_ratio: float | None
    overlap_area_px: int
    text_overflow_shapes: int
    style_token_mismatches: int
    passes_structural: bool
    passes_visual: bool
    issues: list[str] = field(default_factory=list)


@dataclass(slots=True)
class SlideTransformResult:
    slide_index: int
    success: bool
    attempts: int
    selected_layout_name: str | None
    verification: SlideVerificationReport
    artifacts: dict[str, str]
    warnings: list[str] = field(default_factory=list)


@dataclass(slots=True)
class DeckTransformReport:
    run_id: str
    output_pptx_path: Path
    slide_results: list[SlideTransformResult]
    passed_count: int
    failed_count: int
    summary_path: Path


class RendererAdapter(Protocol):
    def render_slide(self, pptx_path: Path, slide_index: int, out_png_path: Path) -> Path:
        """Renders one slide (0-based index) to PNG and returns output path."""

    def render_deck(self, pptx_path: Path, out_dir: Path) -> list[Path]:
        """Renders the full deck to individual PNG files and returns output paths."""


class LayoutMatcher(Protocol):
    def select_layout(self, canonical_slide: Any, template_catalog: Any) -> tuple[Any, float]:
        """Returns selected layout and a match score."""


class ContentMapper(Protocol):
    def map_content(self, canonical_slide: Any, selected_layout: Any) -> Any:
        """Returns deterministic shape-to-placeholder mapping."""


class Verifier(Protocol):
    def verify_slide(
        self,
        source_pptx_path: Path,
        output_pptx_path: Path,
        slide_index: int,
        template_tokens: Mapping[str, Any],
        artifacts_dir: Path,
    ) -> SlideVerificationReport:
        """Computes visual + structural quality gates for one slide."""


class CorrectionAgent(Protocol):
    def apply_corrections(
        self,
        output_pptx_path: Path,
        slide_index: int,
        verification_report: SlideVerificationReport,
    ) -> int:
        """Applies bounded corrections and returns number of operations applied."""
