import os
from pathlib import Path

import pytest

from slide_transform.renderer_com import PowerPointComRenderer


@pytest.mark.skipif(os.name != "nt", reason="Windows-only PowerPoint COM integration test")
def test_com_render_exports_png(tmp_path: Path) -> None:
    if os.getenv("RUN_WINDOWS_INTEGRATION") != "1":
        pytest.skip("Set RUN_WINDOWS_INTEGRATION=1 to enable COM integration tests")

    pptx = pytest.importorskip("pptx")
    presentation = pptx.Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[1])
    slide.shapes.title.text = "Integration"
    source = tmp_path / "integration_source.pptx"
    presentation.save(str(source))

    renderer = PowerPointComRenderer(platform_name="nt")
    png = renderer.render_slide(source, 0, tmp_path / "slide.png")

    assert png.exists()
    assert png.stat().st_size > 0
