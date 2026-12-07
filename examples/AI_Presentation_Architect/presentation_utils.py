
"""Utilities for handling multilingual presentation content."""

import re
from collections.abc import Callable

_BULLET_PREFIX = re.compile(r"^\s*(?:[-*•]\s+|\d+[.)]\s+)")


def split_bullet_points(content: str) -> list[str]:
    """Split generated slide content into clean, individual bullet points."""
    if not isinstance(content, str):
        raise TypeError("Slide content must be a string.")

    points = []

    for raw_line in content.splitlines():
        line = raw_line.strip()

        if not line:
            continue

        line = _BULLET_PREFIX.sub("", line, count=1).strip()

        if line:
            points.append(line)

    if not points and content.strip():
        return [content.strip()]

    return points


def translate_bullet_points(
    content: str,
    translate_text: Callable[[str], str],
) -> list[str]:
    """Translate each bullet independently while preserving its order."""
    points = split_bullet_points(content)
    return [translate_text(point) for point in points]
