"""Add one-based edit locations without exposing replacement values."""
from contextlib import contextmanager


@contextmanager
def operation(location):
    try:
        yield
    except ValueError as exc:
        raise ValueError(f"{location}: {exc}") from exc
