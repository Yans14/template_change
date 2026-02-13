from pathlib import Path

import pytest
from pptx import Presentation

from slide_transform.api import transform_deck
from slide_transform.interfaces import LayoutProviderKind, TransformConfig


def test_pitch_provider_missing_path_fails_fast(tmp_path: Path) -> None:
    source = tmp_path / "source.pptx"
    template = tmp_path / "template.pptx"
    output = tmp_path / "output.pptx"

    source_prs = Presentation()
    source_prs.slides.add_slide(source_prs.slide_layouts[1])
    source_prs.save(str(source))

    template_prs = Presentation()
    template_prs.slides.add_slide(template_prs.slide_layouts[1])
    template_prs.save(str(template))

    cfg = TransformConfig(
        source_pptx_path=source,
        template_pptx_path=template,
        output_pptx_path=output,
        artifacts_root=tmp_path / "artifacts",
        slide_selection="all",
        layout_provider=LayoutProviderKind.PITCH_PRO_PPTX,
        pitch_template_pptx_path=None,
    )

    with pytest.raises(RuntimeError, match="requires pitch_template_pptx_path"):
        transform_deck(cfg)
