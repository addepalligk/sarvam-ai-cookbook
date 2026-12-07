
from examples.AI_Presentation_Architect.presentation_utils import (
    split_bullet_points,
    translate_bullet_points,
)


def test_split_hyphen_bullets():
    content = "- Threat detection\n- Network monitoring\n- Automated response"

    assert split_bullet_points(content) == [
        "Threat detection",
        "Network monitoring",
        "Automated response",
    ]


def test_split_bullets_with_blank_lines():
    content = "- First point\n\n- Second point"

    assert split_bullet_points(content) == [
        "First point",
        "Second point",
    ]


def test_split_numbered_points():
    content = "1. First point\n2. Second point"

    assert split_bullet_points(content) == [
        "First point",
        "Second point",
    ]


def test_plain_text_remains_one_point():
    assert split_bullet_points("This is plain text.") == [
        "This is plain text."
    ]


def test_empty_content_returns_empty_list():
    assert split_bullet_points(" \n ") == []


def test_translate_each_bullet_separately():
    calls = []

    def fake_translate(text):
        calls.append(text)
        return f"Translated: {text}"

    result = translate_bullet_points(
        "- First point\n- Second point",
        fake_translate,
    )

    assert calls == ["First point", "Second point"]
    assert result == [
        "Translated: First point",
        "Translated: Second point",
    ]


def test_split_unicode_bullet_points():
    content = "\u2022 Threat detection\n\u2022 Network monitoring"

    assert split_bullet_points(content) == [
        "Threat detection",
        "Network monitoring",
    ]
