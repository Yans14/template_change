import os
from json import loads
from pathlib import Path

import pytest

from slide_transform.api import transform_deck
from slide_transform.interfaces import LayoutProviderKind, TransformConfig


@pytest.mark.skipif(os.name != "nt", reason="Windows-only pipeline integration test")
def test_deck_pipeline_runs_end_to_end(tmp_path: Path) -> None:
    if os.getenv("RUN_WINDOWS_INTEGRATION") != "1":
        pytest.skip("Set RUN_WINDOWS_INTEGRATION=1 to enable COM integration tests")

    pptx = pytest.importorskip("pptx")
    source = tmp_path / "source.pptx"
    template = tmp_path / "template.pptx"
    output = tmp_path / "output.pptx"

    src_prs = pptx.Presentation()
    src_slide = src_prs.slides.add_slide(src_prs.slide_layouts[1])
    src_slide.shapes.title.text = "Source title"
    src_prs.save(str(source))

    tpl_prs = pptx.Presentation()
    tpl_slide = tpl_prs.slides.add_slide(tpl_prs.slide_layouts[1])
    tpl_slide.shapes.title.text = "Template title"
    tpl_prs.save(str(template))

    cfg = TransformConfig(
        source_pptx_path=source,
        template_pptx_path=template,
        output_pptx_path=output,
        artifacts_root=tmp_path / "artifacts",
        slide_selection="all",
    )

    report = transform_deck(cfg)

    assert output.exists()
    assert report.failed_count >= 0
    assert report.summary_path.exists()
    layout_source_path = report.summary_path.parent / "layout_source.json"
    assert layout_source_path.exists()
    payload = loads(layout_source_path.read_text(encoding="utf-8"))
    assert payload["provider"] == LayoutProviderKind.TEMPLATE_PPTX.value


@pytest.mark.skipif(os.name != "nt", reason="Windows-only pipeline integration test")
def test_deck_pipeline_runs_with_pitch_provider(tmp_path: Path) -> None:
    if os.getenv("RUN_WINDOWS_INTEGRATION") != "1":
        pytest.skip("Set RUN_WINDOWS_INTEGRATION=1 to enable COM integration tests")

    pptx = pytest.importorskip("pptx")
    source = tmp_path / "source.pptx"
    template = tmp_path / "template.pptx"
    pitch_template = tmp_path / "pitch_template.pptx"
    output = tmp_path / "output_pitch.pptx"

    src_prs = pptx.Presentation()
    src_slide = src_prs.slides.add_slide(src_prs.slide_layouts[1])
    src_slide.shapes.title.text = "Source title"
    src_prs.save(str(source))

    tpl_prs = pptx.Presentation()
    tpl_slide = tpl_prs.slides.add_slide(tpl_prs.slide_layouts[1])
    tpl_slide.shapes.title.text = "Template title"
    tpl_prs.save(str(template))

    pitch_prs = pptx.Presentation()
    pitch_slide = pitch_prs.slides.add_slide(pitch_prs.slide_layouts[3])
    pitch_slide.shapes.title.text = "Pitch exported layout"
    pitch_prs.save(str(pitch_template))

    cfg = TransformConfig(
        source_pptx_path=source,
        template_pptx_path=template,
        output_pptx_path=output,
        artifacts_root=tmp_path / "artifacts_pitch",
        slide_selection="all",
        layout_provider=LayoutProviderKind.PITCH_PRO_PPTX,
        pitch_template_pptx_path=pitch_template,
    )

    report = transform_deck(cfg)

    assert output.exists()
    assert report.summary_path.exists()
    layout_source_path = report.summary_path.parent / "layout_source.json"
    assert layout_source_path.exists()
    payload = loads(layout_source_path.read_text(encoding="utf-8"))
    assert payload["provider"] == LayoutProviderKind.PITCH_PRO_PPTX.value
    assert payload["original_pitch_template_path"] == str(pitch_template)
