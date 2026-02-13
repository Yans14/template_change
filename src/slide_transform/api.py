from __future__ import annotations

from dataclasses import asdict
from pathlib import Path

from pptx import Presentation

from .agent_correction import RuleBasedCorrectionAgent
from .canonicalize import canonicalize_slide
from .content_mapper import RuleBasedContentMapper
from .interfaces import (
    DeckTransformReport,
    SlideTransformRequest,
    SlideTransformResult,
    TransformConfig,
)
from .layout_matcher import RuleBasedLayoutMatcher
from .layout_source import layout_source_metadata, resolve_layout_template_path
from .renderer_com import PowerPointComRenderer
from .template_catalog import build_template_catalog, style_tokens_as_mapping
from .transformer import apply_deterministic_transform, initialize_output_presentation
from .utils import ensure_dir, generate_run_id, resolve_slide_indices, write_json
from .verifier import SlideVerifier


def transform_slide(req: SlideTransformRequest, cfg: TransformConfig) -> SlideTransformResult:
    matcher = RuleBasedLayoutMatcher()
    mapper = RuleBasedContentMapper()
    renderer = PowerPointComRenderer()
    verifier = SlideVerifier(config=cfg, renderer=renderer)
    correction_agent = RuleBasedCorrectionAgent()

    ensure_dir(req.artifacts_dir)
    resolved_layout_template_path = resolve_layout_template_path(cfg, req.artifacts_dir)
    write_json(
        req.artifacts_dir / "layout_source.json",
        layout_source_metadata(cfg, resolved_layout_template_path),
    )

    template_catalog = build_template_catalog(resolved_layout_template_path)
    canonical_slide = canonicalize_slide(req.source_pptx_path, req.slide_index)
    selected_layout, _score = matcher.select_layout(canonical_slide, template_catalog)
    mapping = mapper.map_content(canonical_slide, selected_layout)

    if not req.output_pptx_path.exists():
        initialize_output_presentation(req.source_pptx_path, req.output_pptx_path)

    warnings = apply_deterministic_transform(
        req.output_pptx_path,
        req.slide_index,
        mapping,
        template_catalog.style_tokens,
    )

    attempts = 0
    verification = verifier.verify_slide(
        req.source_pptx_path,
        req.output_pptx_path,
        req.slide_index,
        style_tokens_as_mapping(template_catalog.style_tokens),
        req.artifacts_dir,
    )

    while not (verification.passes_visual and verification.passes_structural):
        if attempts >= cfg.max_correction_loops:
            break
        operations = correction_agent.apply_corrections(req.output_pptx_path, req.slide_index, verification)
        attempts += 1
        if operations == 0:
            break
        verification = verifier.verify_slide(
            req.source_pptx_path,
            req.output_pptx_path,
            req.slide_index,
            style_tokens_as_mapping(template_catalog.style_tokens),
            req.artifacts_dir,
        )

    result = SlideTransformResult(
        slide_index=req.slide_index,
        success=verification.passes_visual and verification.passes_structural,
        attempts=attempts,
        selected_layout_name=selected_layout.name,
        verification=verification,
        artifacts={
            "slide_artifacts_dir": str(req.artifacts_dir),
            "before_png": str(req.artifacts_dir / "before.png"),
            "after_png": str(req.artifacts_dir / "after.png"),
        },
        warnings=warnings,
    )

    write_json(req.artifacts_dir / "result.json", asdict(result))
    return result


def transform_deck(cfg: TransformConfig) -> DeckTransformReport:
    run_id = cfg.run_id or generate_run_id()
    run_dir = ensure_dir(cfg.artifacts_root / run_id)

    initialize_output_presentation(cfg.source_pptx_path, cfg.output_pptx_path)

    source_presentation = Presentation(str(cfg.source_pptx_path))
    slide_indices = resolve_slide_indices(len(source_presentation.slides), cfg.slide_selection)

    resolved_layout_template_path = resolve_layout_template_path(cfg, run_dir)
    write_json(
        run_dir / "layout_source.json",
        layout_source_metadata(cfg, resolved_layout_template_path),
    )

    template_catalog = build_template_catalog(resolved_layout_template_path)
    write_json(run_dir / "template_catalog.json", template_catalog)

    matcher = RuleBasedLayoutMatcher()
    mapper = RuleBasedContentMapper()
    renderer = PowerPointComRenderer()
    verifier = SlideVerifier(config=cfg, renderer=renderer)
    correction_agent = RuleBasedCorrectionAgent()

    results: list[SlideTransformResult] = []
    for slide_index in slide_indices:
        slide_artifacts = ensure_dir(run_dir / f"slide_{slide_index + 1:03d}")

        canonical_slide = canonicalize_slide(cfg.source_pptx_path, slide_index)
        selected_layout, score = matcher.select_layout(canonical_slide, template_catalog)
        mapping = mapper.map_content(canonical_slide, selected_layout)

        write_json(slide_artifacts / "canonical.json", canonical_slide)
        write_json(slide_artifacts / "mapping.json", mapping)
        write_json(slide_artifacts / "layout_selection.json", {"name": selected_layout.name, "score": score})

        warnings = apply_deterministic_transform(
            cfg.output_pptx_path,
            slide_index,
            mapping,
            template_catalog.style_tokens,
        )

        attempts = 0
        verification = verifier.verify_slide(
            cfg.source_pptx_path,
            cfg.output_pptx_path,
            slide_index,
            style_tokens_as_mapping(template_catalog.style_tokens),
            slide_artifacts,
        )

        while not (verification.passes_visual and verification.passes_structural):
            if attempts >= cfg.max_correction_loops:
                break
            operations = correction_agent.apply_corrections(cfg.output_pptx_path, slide_index, verification)
            attempts += 1
            if operations == 0:
                break
            verification = verifier.verify_slide(
                cfg.source_pptx_path,
                cfg.output_pptx_path,
                slide_index,
                style_tokens_as_mapping(template_catalog.style_tokens),
                slide_artifacts,
            )

        result = SlideTransformResult(
            slide_index=slide_index,
            success=verification.passes_visual and verification.passes_structural,
            attempts=attempts,
            selected_layout_name=selected_layout.name,
            verification=verification,
            artifacts={
                "slide_artifacts_dir": str(slide_artifacts),
                "before_png": str(slide_artifacts / "before.png"),
                "after_png": str(slide_artifacts / "after.png"),
            },
            warnings=warnings,
        )

        write_json(slide_artifacts / "result.json", asdict(result))
        results.append(result)

    passed = sum(1 for item in results if item.success)
    failed = len(results) - passed

    summary_path = run_dir / "run_summary.json"
    report = DeckTransformReport(
        run_id=run_id,
        output_pptx_path=cfg.output_pptx_path,
        slide_results=results,
        passed_count=passed,
        failed_count=failed,
        summary_path=summary_path,
    )

    write_json(summary_path, report)
    return report
