from pathlib import Path

import pytest

from slide_transform.interfaces import LayoutProviderKind, TransformConfig
from slide_transform.layout_source import resolve_layout_template_path


def _touch(path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(b"dummy")
    return path


def test_resolve_layout_template_path_uses_template_provider_by_default(tmp_path: Path) -> None:
    source = _touch(tmp_path / "source.pptx")
    template = _touch(tmp_path / "template.pptx")
    output = tmp_path / "output.pptx"

    cfg = TransformConfig(
        source_pptx_path=source,
        template_pptx_path=template,
        output_pptx_path=output,
    )

    resolved = resolve_layout_template_path(cfg, tmp_path / "artifacts")
    assert resolved.name == "layout_template.pptx"
    assert resolved.exists()


def test_resolve_layout_template_path_uses_pitch_pro_pptx_when_requested(tmp_path: Path) -> None:
    source = _touch(tmp_path / "source.pptx")
    template = _touch(tmp_path / "template.pptx")
    pitch = _touch(tmp_path / "pitch_export.pptx")
    output = tmp_path / "output.pptx"

    cfg = TransformConfig(
        source_pptx_path=source,
        template_pptx_path=template,
        output_pptx_path=output,
        layout_provider=LayoutProviderKind.PITCH_PRO_PPTX,
        pitch_template_pptx_path=pitch,
    )

    resolved = resolve_layout_template_path(cfg, tmp_path / "artifacts")
    assert resolved.exists()
    assert resolved.read_bytes() == pitch.read_bytes()


def test_resolve_layout_template_path_raises_when_pitch_path_missing(tmp_path: Path) -> None:
    source = _touch(tmp_path / "source.pptx")
    template = _touch(tmp_path / "template.pptx")

    cfg = TransformConfig(
        source_pptx_path=source,
        template_pptx_path=template,
        output_pptx_path=tmp_path / "output.pptx",
        layout_provider=LayoutProviderKind.PITCH_PRO_PPTX,
        pitch_template_pptx_path=None,
    )

    with pytest.raises(RuntimeError, match="requires pitch_template_pptx_path"):
        resolve_layout_template_path(cfg, tmp_path / "artifacts")


def test_resolve_layout_template_path_raises_when_pitch_file_missing(tmp_path: Path) -> None:
    source = _touch(tmp_path / "source.pptx")
    template = _touch(tmp_path / "template.pptx")

    cfg = TransformConfig(
        source_pptx_path=source,
        template_pptx_path=template,
        output_pptx_path=tmp_path / "output.pptx",
        layout_provider=LayoutProviderKind.PITCH_PRO_PPTX,
        pitch_template_pptx_path=tmp_path / "missing_pitch_export.pptx",
    )

    with pytest.raises(RuntimeError, match="does not exist"):
        resolve_layout_template_path(cfg, tmp_path / "artifacts")
