from slide_transform.utils import resolve_slide_indices


def test_resolve_slide_indices_all() -> None:
    assert resolve_slide_indices(3, "all") == [0, 1, 2]


def test_resolve_slide_indices_explicit() -> None:
    assert resolve_slide_indices(5, [3, 1, 3]) == [1, 3]


def test_resolve_slide_indices_raises_on_invalid() -> None:
    try:
        resolve_slide_indices(2, [0, 2])
    except ValueError as exc:
        assert "out of range" in str(exc)
    else:
        raise AssertionError("Expected ValueError for out-of-range index")
