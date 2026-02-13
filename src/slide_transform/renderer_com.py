from __future__ import annotations

import os
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Callable


class PowerPointComRenderer:
    """PowerPoint COM-backed renderer for Windows hosts."""

    def __init__(
        self,
        *,
        visible: bool = False,
        app_factory: Callable[[], Any] | None = None,
        platform_name: str | None = None,
    ) -> None:
        self.visible = visible
        self._app_factory = app_factory
        self._platform_name = platform_name or os.name

    def render_slide(self, pptx_path: Path, slide_index: int, out_png_path: Path) -> Path:
        out_png_path.parent.mkdir(parents=True, exist_ok=True)
        with self._powerpoint_app() as app:
            presentation = app.Presentations.Open(str(pptx_path), False, False, False)
            try:
                slide = presentation.Slides(slide_index + 1)
                slide.Export(str(out_png_path), "PNG")
            finally:
                presentation.Close()
        return out_png_path

    def render_deck(self, pptx_path: Path, out_dir: Path) -> list[Path]:
        out_dir.mkdir(parents=True, exist_ok=True)
        with self._powerpoint_app() as app:
            presentation = app.Presentations.Open(str(pptx_path), False, False, False)
            try:
                output_paths: list[Path] = []
                slide_count = int(presentation.Slides.Count)
                for idx in range(1, slide_count + 1):
                    out_path = out_dir / f"slide_{idx:03d}.png"
                    presentation.Slides(idx).Export(str(out_path), "PNG")
                    output_paths.append(out_path)
                return output_paths
            finally:
                presentation.Close()

    @contextmanager
    def _powerpoint_app(self):
        if self._platform_name != "nt":
            raise RuntimeError(
                "PowerPoint COM rendering is only supported on Windows hosts. "
                "Run this pipeline on Windows with Microsoft PowerPoint installed."
            )

        if self._app_factory is not None:
            app = self._app_factory()
            try:
                yield app
            finally:
                _safe_quit(app)
            return

        try:
            import pythoncom  # type: ignore
            from win32com.client import DispatchEx  # type: ignore
        except ImportError as exc:
            raise RuntimeError(
                "pywin32 is required for renderer='powerpoint_com'. "
                "Install with: pip install pywin32"
            ) from exc

        pythoncom.CoInitialize()
        app = DispatchEx("PowerPoint.Application")
        app.Visible = int(self.visible)
        try:
            yield app
        except Exception as exc:
            raise RuntimeError(
                "PowerPoint COM rendering failed. Ensure Microsoft PowerPoint desktop is installed and COM is available."
            ) from exc
        finally:
            _safe_quit(app)
            pythoncom.CoUninitialize()


def _safe_quit(app: Any) -> None:
    try:
        app.Quit()
    except Exception:
        pass
