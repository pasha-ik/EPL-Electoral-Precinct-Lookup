"""Lightweight stub for greenlet to satisfy Playwright on platforms without native wheel (e.g., Windows ARM64).

Only the async API of Playwright is used, so greenlet features are not required. Any attempt to use
greenlet APIs will raise at runtime.
"""

class GreenletExit(BaseException):
    """Raised when a greenlet exits."""


class greenlet:
    def __init__(self, *args, **kwargs):  # noqa: D401
        """Placeholder greenlet constructor (no-op)."""
        self.parent = None

    def switch(self, *args, **kwargs):
        raise RuntimeError("greenlet is not available in this build (async-only Playwright).")

    def throw(self, *args, **kwargs):
        raise RuntimeError("greenlet is not available in this build (async-only Playwright).")


def getcurrent():
    """Return a dummy current greenlet."""
    return greenlet()


__all__ = ["greenlet", "getcurrent", "GreenletExit"]
