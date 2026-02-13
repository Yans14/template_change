from pathlib import Path

import pytest

from slide_transform.renderer_com import PowerPointComRenderer


class _FakeSlide:
    def __init__(self, index: int):
        self.index = index
        self.exports: list[Path] = []

    def Export(self, out_path: str, _format: str) -> None:
        path = Path(out_path)
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(f"slide-{self.index}".encode("utf-8"))
        self.exports.append(path)


class _FakeSlides:
    def __init__(self, count: int):
        self._slides = [_FakeSlide(i) for i in range(1, count + 1)]
        self.Count = count

    def __call__(self, idx: int) -> _FakeSlide:
        return self._slides[idx - 1]


class _FakePresentation:
    def __init__(self, slide_count: int):
        self.Slides = _FakeSlides(slide_count)
        self.closed = False

    def Close(self) -> None:
        self.closed = True


class _FakePresentations:
    def __init__(self, slide_count: int):
        self._presentation = _FakePresentation(slide_count)

    def Open(self, *_args, **_kwargs) -> _FakePresentation:
        return self._presentation


class _FakeApp:
    def __init__(self, slide_count: int = 3):
        self.Presentations = _FakePresentations(slide_count)
        self.quit_called = False

    def Quit(self) -> None:
        self.quit_called = True


def test_render_slide_exports_single_png(tmp_path: Path) -> None:
    fake_app = _FakeApp(slide_count=2)
    renderer = PowerPointComRenderer(
        platform_name="nt",
        app_factory=lambda: fake_app,
    )

    out = renderer.render_slide(tmp_path / "in.pptx", 1, tmp_path / "out" / "slide.png")

    assert out.exists()
    assert out.read_bytes() == b"slide-2"
    assert fake_app.quit_called is True


def test_render_deck_exports_all_slides(tmp_path: Path) -> None:
    fake_app = _FakeApp(slide_count=3)
    renderer = PowerPointComRenderer(
        platform_name="nt",
        app_factory=lambda: fake_app,
    )

    files = renderer.render_deck(tmp_path / "in.pptx", tmp_path / "out")

    assert len(files) == 3
    assert all(path.exists() for path in files)
    assert files[0].name == "slide_001.png"


def test_renderer_fails_on_non_windows(tmp_path: Path) -> None:
    renderer = PowerPointComRenderer(platform_name="posix")
    with pytest.raises(RuntimeError, match="only supported on Windows"):
        renderer.render_slide(tmp_path / "in.pptx", 0, tmp_path / "out" / "x.png")
