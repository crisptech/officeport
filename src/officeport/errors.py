"""Errors, and the check every call that writes makes first."""

from __future__ import annotations

import os
from pathlib import Path


class OfficeportError(Exception):
    """A document cannot be read or laid out. The message is meant for the person at the screen."""


def keep_apart(source: str | Path | None, target: str | Path | None) -> None:
    """Refuses a target that is the source itself, under this name or another: writing it would destroy the source."""
    if source is None or target is None:
        return
    try:
        same = os.path.samefile(source, target)
    except (OSError, ValueError, TypeError):  # one of them isn't there (a new target, mostly) or isn't a path
        return
    if same:
        raise OfficeportError("The output is the same file as the input. Choose another name for the output")
