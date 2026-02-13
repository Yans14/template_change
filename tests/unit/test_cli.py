from pathlib import Path

import pytest

from slide_transform.cli import _validate_layout_provider_args, build_parser
from slide_transform.interfaces import LayoutProviderKind


def _touch(path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(b"dummy")
    return path


def test_cli_validation_requires_pitch_path_for_pitch_provider(tmp_path: Path) -> None:
    parser = build_parser()
    source = _touch(tmp_path / "source.pptx")
    template = _touch(tmp_path / "template.pptx")
    output = tmp_path / "output.pptx"

    args = parser.parse_args(
        [
            "run",
            "--source",
            str(source),
            "--template",
            str(template),
            "--output",
            str(output),
            "--layout-provider",
            "pitch_pro_pptx",
        ]
    )

    with pytest.raises(SystemExit):
        _validate_layout_provider_args(args, parser)


def test_cli_validation_rejects_non_pptx_pitch_path(tmp_path: Path) -> None:
    parser = build_parser()
    source = _touch(tmp_path / "source.pptx")
    template = _touch(tmp_path / "template.pptx")
    output = tmp_path / "output.pptx"
    invalid_pitch = _touch(tmp_path / "pitch.json")

    args = parser.parse_args(
        [
            "run",
            "--source",
            str(source),
            "--template",
            str(template),
            "--output",
            str(output),
            "--layout-provider",
            "pitch_pro_pptx",
            "--pitch-template-pptx-path",
            str(invalid_pitch),
        ]
    )

    with pytest.raises(SystemExit):
        _validate_layout_provider_args(args, parser)


def test_cli_validation_rejects_missing_pitch_file(tmp_path: Path) -> None:
    parser = build_parser()
    source = _touch(tmp_path / "source.pptx")
    template = _touch(tmp_path / "template.pptx")
    output = tmp_path / "output.pptx"

    args = parser.parse_args(
        [
            "run",
            "--source",
            str(source),
            "--template",
            str(template),
            "--output",
            str(output),
            "--layout-provider",
            "pitch_pro_pptx",
            "--pitch-template-pptx-path",
            str(tmp_path / "missing.pptx"),
        ]
    )

    with pytest.raises(SystemExit):
        _validate_layout_provider_args(args, parser)


def test_cli_validation_accepts_valid_pitch_path(tmp_path: Path) -> None:
    parser = build_parser()
    source = _touch(tmp_path / "source.pptx")
    template = _touch(tmp_path / "template.pptx")
    output = tmp_path / "output.pptx"
    pitch = _touch(tmp_path / "pitch_export.pptx")

    args = parser.parse_args(
        [
            "run",
            "--source",
            str(source),
            "--template",
            str(template),
            "--output",
            str(output),
            "--layout-provider",
            "pitch_pro_pptx",
            "--pitch-template-pptx-path",
            str(pitch),
        ]
    )

    provider = _validate_layout_provider_args(args, parser)
    assert provider == LayoutProviderKind.PITCH_PRO_PPTX
