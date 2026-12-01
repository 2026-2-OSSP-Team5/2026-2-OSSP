from slideguard.planning.text_segments import sentence_groups


def test_sentence_ranges_keep_connected_explanations_and_all_source_text():
    text = "산업이 성장했다. 따라서 일자리가 늘었다. 다른 지역에서는 새 기술을 도입했다."
    groups = sentence_groups(text)
    assert len(groups) == 2
    assert "따라서" in groups[0].text
    assert "".join(g.text for g in groups) == text
    assert all(text[g.start : g.end] == g.text for g in groups)
    assert groups == sentence_groups(text)


def test_quotes_brackets_abbreviations_numbers_and_unicode_are_kept():
    for quote in ('"예시다. 설명이다."', "'예시다. 설명이다.'", "“예시다. 설명이다.”", "(예시다. 설명이다.)"):
        groups = sentence_groups(f"시작이다. {quote} 마지막 설명이다.")
        assert any(quote in g.text for g in groups)
    groups = sentence_groups("Dr. Smith measured 3.14 units. Another value was 2.05 units. 끝이다 😀.")
    assert len(groups) == 3
    assert groups[0].text.startswith("Dr. Smith measured 3.14")
    assert "".join(g.text for g in groups).endswith("😀.")


def test_incomplete_text_does_not_get_arbitrary_boundaries():
    assert len(sentence_groups("완결된 문장 경계가 없는 긴 설명 " * 20)) == 1
    assert len(sentence_groups("‘인용이 열려 있다. 아직 인용이 끝나지 않았다.")) == 1
