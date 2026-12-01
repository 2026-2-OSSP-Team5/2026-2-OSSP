"""Conservative local sentence groups with exact source ranges, never rewriting."""

import re
from dataclasses import dataclass

_PAIRS = {"(": ")", "[": "]", "{": "}", "“": "”", "‘": "’", "「": "」", "『": "』"}
_ABBREVIATIONS = frozenset({"mr", "mrs", "ms", "dr", "prof", "etc", "vs", "e.g", "i.e", "fig", "no", "inc"})
_DEPENDENT = re.compile(
    r"^(?:따라서|그러므로|그래서|그\s*결과|그렇기\s*때문에|즉|다시\s*말해|예를\s*들[어면]|예컨대|"
    r"이때|이러한|이것[은을이]|이는|하지만|그러나|반면|또한|"
    r"therefore\b|thus\b|for\s+example\b|in\s+other\s+words\b|however\b|this\b|these\b)",
    re.I,
)


@dataclass(frozen=True)
class TextSegment:
    start: int
    end: int
    text: str
    reason: str = "완결된 문장 뒤에서 나눕니다."


def sentence_groups(text: str) -> tuple[TextSegment, ...]:
    """Quoted/bracketed text and explicit connective explanations stay together.

    This is a proposed reading boundary, not a semantic-equivalence claim. Source
    whitespace belongs to the preceding segment, so joining ranges is lossless.
    """
    stack, boundaries = [], []
    pending = False
    for index, char in enumerate(text):
        if char in _PAIRS:
            stack.append(_PAIRS[char])
        elif (
            char == '"'
            or char == "'"
            and (stack and stack[-1] == "'" or index == 0 or not text[index - 1].isalnum())
        ):
            if stack and stack[-1] == char:
                stack.pop()
            else:
                stack.append(char)
        elif stack and char == stack[-1]:
            stack.pop()
        if char in ".!?。！？":
            numeric = (
                char == "."
                and 0 < index < len(text) - 1
                and text[index - 1].isdigit()
                and text[index + 1].isdigit()
            )
            token = re.search(r"[\w.@:/-]+$", text[: index + 1])
            word = token[0].rstrip(".").lower() if token else ""
            abbreviation = char == "." and (
                word in _ABBREVIATIONS
                or re.fullmatch(r"(?:[a-z]\.)*[a-z]", word)
                or "://" in word
                or "@" in word
            )
            if not numeric and not abbreviation:
                pending = True
        elif char not in "\"'”’」』)]} \t\r\n" and not char.isspace():
            pending = False
        if pending and not stack and (index + 1 == len(text) or text[index + 1].isspace()):
            end = index + 1
            while end < len(text) and text[end].isspace():
                end += 1
            if end < len(text) and (not boundaries or end > boundaries[-1]):
                boundaries.append(end)
            pending = False
    ends = sorted(set((*boundaries, len(text))))
    parts, start = [], 0
    for end in ends:
        if end > start:
            parts.append(TextSegment(start, end, text[start:end]))
            start = end
    grouped = []
    for part in parts:
        if grouped and _DEPENDENT.match(part.text.lstrip()):
            previous = grouped.pop()
            grouped.append(
                TextSegment(
                    previous.start,
                    part.end,
                    text[previous.start : part.end],
                    "접속어로 이어진 설명·예시를 앞 문장과 함께 유지합니다.",
                )
            )
        else:
            grouped.append(part)
    return tuple(grouped)
