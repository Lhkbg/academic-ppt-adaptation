from __future__ import annotations

from common import (check_numbers, extract_numeric_tokens, normalize_ws, split_sentences)
from plan_slides import normalize_title


def test_numeric_tokens_extract_percent_decimals_and_ranges():
    raws = extract_numeric_tokens("ACA achieves 91.3% accuracy, +4.6 pp, n = 1,200 and 86.2–91.3%.")
    assert "91.3%" in raws
    assert "4.6" in raws
    assert "1,200" in raws
    assert "86.2" in raws


def test_check_numbers_exact_and_mismatch():
    ev = [{"content": "ACA achieves 91.3% accuracy on Benchmark X.",
           "evidence_text": "ACA achieves 91.3% accuracy on Benchmark X."}]
    ok = check_numbers("ACA achieves 91.3% accuracy on Benchmark X", ev)
    assert ok["missing"] == []
    bad = check_numbers("ACA achieves 99.9% accuracy on Benchmark X", ev)
    assert "99.9%" in bad["missing"]


def test_check_numbers_accepts_percent_decimal_conversion():
    ev = [{"content": "Accuracy 0.913 on Benchmark X.", "evidence_text": "Accuracy 0.913 on Benchmark X."}]
    res = check_numbers("ACA achieves 91.3% accuracy", ev)
    assert res["missing"] == []
    assert res["converted"] == 1


def test_normalize_title_no_ellipsis_or_midword_cut():
    cases = [
        "ACA achieves 91.3% accuracy on Benchmark X, outperforming the baseline at 82.0% and Domain Adaptation at 87.5%.",
        "Deep neural networks have achieved strong performance in medical imaging, however their reliability under distribution shift remains a challenge.",
        "We propose Adaptive Contrastive Attention (ACA), a lightweight module that aligns feature representations across domains.",
    ]
    for text in cases:
        title = normalize_title(text, max_len=70)
        assert "…" not in title and "..." not in title
        assert len(title) <= 70
        assert not title.endswith((" the", " a", " an", " of", " and", ","))


def test_split_sentences_handles_english_and_chinese_punctuation():
    assert split_sentences("One. Two! Three?") == ["One.", "Two!", "Three?"]
    zh = split_sentences("第一句。第二句！第三句？")
    assert len(zh) == 3


def test_normalize_ws_collapses_whitespace():
    assert normalize_ws(" a   b\n c ") == "a b c"
