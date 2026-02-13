from pathlib import Path

import pytest

from slide_transform.renderer_com import PowerPointComRenderer


def test_renderer_reports_missing_pywin32(tmp_path: Path) -> None:
    renderer = PowerPointComRenderer(platform_name="nt")
    with pytest.raises(RuntimeError, match="pywin32 is required"):
        renderer.render_slide(tmp_path / "in.pptx", 0, tmp_path / "out.png")
