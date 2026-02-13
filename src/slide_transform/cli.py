from __future__ import annotations

import argparse
from pathlib import Path

from .api import transform_deck
from .interfaces import LayoutProviderKind, TransformConfig, TransformThresholds


def _parse_slides(raw: str) -> str | list[int]:
    value = raw.strip().lower()
    if value == "all":
        return "all"
    return [int(token.strip()) for token in raw.split(",") if token.strip()]


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Slide transformation pipeline")
    subparsers = parser.add_subparsers(dest="command", required=True)

    run_cmd = subparsers.add_parser("run", help="Transform a source deck into template style")
    run_cmd.add_argument("--source", required=True, type=Path)
    run_cmd.add_argument("--template", required=True, type=Path)
    run_cmd.add_argument("--output", required=True, type=Path)
    run_cmd.add_argument(
        "--layout-provider",
        default=LayoutProviderKind.TEMPLATE_PPTX.value,
        choices=[item.value for item in LayoutProviderKind],
        help="Layout source provider",
    )
    run_cmd.add_argument(
        "--pitch-template-pptx-path",
        type=Path,
        default=None,
        help="Pitch Pro exported PPTX path (required when --layout-provider=pitch_pro_pptx)",
    )
    run_cmd.add_argument("--slides", default="all", type=_parse_slides)
    run_cmd.add_argument("--artifacts-root", default=Path("artifacts"), type=Path)
    run_cmd.add_argument("--max-correction-loops", default=2, type=int)
    run_cmd.add_argument("--ssim-min", default=0.92, type=float)
    run_cmd.add_argument("--max-overlap-area-px", default=0, type=int)
    run_cmd.add_argument("--max-text-overflow-shapes", default=0, type=int)
    run_cmd.add_argument("--max-style-token-mismatches", default=5, type=int)
    return parser


def _validate_layout_provider_args(args: argparse.Namespace, parser: argparse.ArgumentParser) -> LayoutProviderKind:
    provider = LayoutProviderKind(args.layout_provider)
    pitch_path = args.pitch_template_pptx_path

    if provider == LayoutProviderKind.PITCH_PRO_PPTX and pitch_path is None:
        parser.error(
            "--pitch-template-pptx-path is required when --layout-provider=pitch_pro_pptx."
        )

    if pitch_path is not None:
        if pitch_path.suffix.lower() != ".pptx":
            parser.error(f"--pitch-template-pptx-path must be a .pptx file: {pitch_path}")
        if not pitch_path.exists():
            parser.error(f"--pitch-template-pptx-path does not exist: {pitch_path}")
        if not pitch_path.is_file():
            parser.error(f"--pitch-template-pptx-path must be a file: {pitch_path}")

    return provider


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    layout_provider = _validate_layout_provider_args(args, parser)

    cfg = TransformConfig(
        source_pptx_path=args.source,
        template_pptx_path=args.template,
        output_pptx_path=args.output,
        layout_provider=layout_provider,
        pitch_template_pptx_path=args.pitch_template_pptx_path,
        artifacts_root=args.artifacts_root,
        max_correction_loops=args.max_correction_loops,
        thresholds=TransformThresholds(
            ssim_min=args.ssim_min,
            max_overlap_area_px=args.max_overlap_area_px,
            max_text_overflow_shapes=args.max_text_overflow_shapes,
            max_style_token_mismatches=args.max_style_token_mismatches,
        ),
        slide_selection=args.slides,
    )

    report = transform_deck(cfg)
    print(f"run_id={report.run_id}")
    print(f"output={report.output_pptx_path}")
    print(f"passed={report.passed_count} failed={report.failed_count}")
    print(f"summary={report.summary_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
