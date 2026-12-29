#!/usr/bin/env python3
"""Make Chinese command-line output safe on legacy Windows code pages."""

from __future__ import annotations

import sys


def configure_console() -> None:
    """Use UTF-8 for CLI output when the host text streams can be reconfigured.

    GitHub Actions on Windows uses cp1252 for redirected output. The skill's
    user-facing messages are Chinese, so printing them without this guard raises
    UnicodeEncodeError and masks the real result. Captured, replaced, or
    otherwise non-reconfigurable streams keep their existing behavior.
    """
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is None:
            continue
        try:
            reconfigure(encoding="utf-8", errors="backslashreplace")
        except (AttributeError, OSError, ValueError):
            continue
