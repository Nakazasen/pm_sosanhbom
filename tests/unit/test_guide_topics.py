"""The step-by-step guide must keep matching the program: real buttons, three languages, up-to-date output."""

from __future__ import annotations

import json
from pathlib import Path
import re

import pytest

from src.services.guide_topics import GUIDE_TOPICS, LANGS, ROLE_TITLES, button_label, load_locales, render_topics

ROOT = Path(__file__).resolve().parents[2]
LOCALES = load_locales(ROOT / "locales")
SOURCE = "\n".join(p.read_text(encoding="utf-8") for p in (ROOT / "src" / "gui").rglob("*.py"))


def test_every_step_names_a_button_used_by_the_program() -> None:
    lost = [
        (topic["id"], control)
        for topic in GUIDE_TOPICS
        for control, *_texts in topic["steps"]
        if control and (control not in LOCALES["vi"] or f'"{control}"' not in SOURCE)
    ]
    assert lost == [], "Nút đã đổi hoặc bị bỏ: sửa bước tương ứng trong guide_topics.py"


def test_topics_are_complete_in_three_languages() -> None:
    assert len({t["id"] for t in GUIDE_TOPICS}) == len(GUIDE_TOPICS)
    for topic in GUIDE_TOPICS:
        assert topic["role"] in ROLE_TITLES and topic["steps"] and topic["keys"]
        assert all(topic["title"][lang].strip() for lang in LANGS)
        assert not topic["image"] or (ROOT / "docs" / "images" / topic["image"]).is_file()
        for control, *texts in topic["steps"]:
            assert all(text.strip() for text in texts)
            assert {text.count("{}") for text in texts} == {1 if control else 0}, (topic["id"], texts[0])


@pytest.mark.parametrize(
    "raw, shown",
    [
        ("⚡ Tổng hợp Toàn Bộ ({count} máy)", "Tổng hợp Toàn Bộ"),
        ("Cập nhật {count} BOM đã chọn", "Cập nhật N BOM đã chọn"),
        (" Cập nhật BOM mới (PLM && R3)...", "Cập nhật BOM mới (PLM & R3)"),
    ],
)
def test_button_label(raw: str, shown: str) -> None:
    assert button_label(raw) == shown


def test_published_guides_are_up_to_date() -> None:
    """Run scripts/build_html_guide.py after changing a topic or a button name."""
    topics = render_topics(LOCALES)
    assert json.loads((ROOT / "docs" / "guide_topics.json").read_text(encoding="utf-8")) == json.loads(json.dumps(topics))
    for lang, suffix in (("vi", ""), ("ja", "_JA"), ("zh", "_ZH")):
        text = (ROOT / "docs" / f"HUONG_DAN_SU_DUNG{suffix}.md").read_text(encoding="utf-8")
        body = re.search(r"GUIDE_TOPICS:START -->(.*)<!-- GUIDE_TOPICS:END", text, flags=re.S).group(1)
        for topic in topics:
            assert f"### {topic['title'][lang]}\n" in body
            assert all(step[lang] in body for step in topic["steps"])
