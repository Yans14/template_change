from __future__ import annotations

import shutil
from pathlib import Path

from .interfaces import LayoutProviderKind, TransformConfig
from .utils import ensure_dir


def resolve_layout_template_path(cfg: TransformConfig, run_dir: Path | None) -> Path:
    """Resolves the template deck used for layout extraction and optionally snapshots it."""
    if cfg.layout_provider == LayoutProviderKind.PITCH_PRO_PPTX:
        if cfg.pitch_template_pptx_path is None:
            raise RuntimeError(
                "layout_provider='pitch_pro_pptx' requires pitch_template_pptx_path to be provided."
            )
        source_path = cfg.pitch_template_pptx_path
        _validate_pptx_file(source_path, "pitch_template_pptx_path")
    else:
        source_path = cfg.template_pptx_path
        _validate_pptx_file(source_path, "template_pptx_path")

    if run_dir is None:
        return source_path

    snapshot_path = ensure_dir(run_dir / "inputs") / "layout_template.pptx"
    shutil.copyfile(source_path, snapshot_path)
    return snapshot_path


def layout_source_metadata(cfg: TransformConfig, resolved_template_path: Path) -> dict[str, str | None]:
    return {
        "provider": cfg.layout_provider.value,
        "resolved_template_path": str(resolved_template_path),
        "original_pitch_template_path": (
            str(cfg.pitch_template_pptx_path)
            if cfg.layout_provider == LayoutProviderKind.PITCH_PRO_PPTX and cfg.pitch_template_pptx_path
            else None
        ),
    }


def _validate_pptx_file(path: Path, field_name: str) -> None:
    if path.suffix.lower() != ".pptx":
        raise RuntimeError(f"{field_name} must point to a .pptx file, got: {path}")
    if not path.exists():
        raise RuntimeError(f"{field_name} does not exist: {path}")
    if not path.is_file():
        raise RuntimeError(f"{field_name} must be a file: {path}")
