from pathlib import Path

from slide_transform.interfaces import LayoutProviderKind, RendererKind, TransformConfig


def test_default_renderer_is_powerpoint_com() -> None:
    cfg = TransformConfig(
        source_pptx_path=Path("source.pptx"),
        template_pptx_path=Path("template.pptx"),
        output_pptx_path=Path("out.pptx"),
    )
    assert cfg.renderer == RendererKind.POWERPOINT_COM
    assert cfg.layout_provider == LayoutProviderKind.TEMPLATE_PPTX
    assert cfg.pitch_template_pptx_path is None
    assert cfg.max_correction_loops == 2
    assert cfg.thresholds.ssim_min == 0.92
    assert cfg.thresholds.max_overlap_area_px == 0
    assert cfg.thresholds.max_text_overflow_shapes == 0
    assert cfg.thresholds.max_style_token_mismatches == 5
