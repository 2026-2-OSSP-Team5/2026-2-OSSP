"""사용자가 고른 위치에서 슬라이드를 두 쪽으로 나누는 '수동 쪽 나누기'의 계산 부분.

정보 밀도(줄 수·글자 수) 기준을 넘은 슬라이드에서
  1) 가장 글이 많은 본문 상자를 고르고
  2) 문단과 문단 사이마다 "여기서 나누면 앞 쪽·뒤 쪽이 각각 몇 줄·몇 자가 되는지"를 계산한다.

실제로 PowerPoint 문서를 바꾸는 일은 adapters/powerpoint/manual_split.py 가 한다.
이 파일은 PowerPoint 없이도 돌아가는 순수 계산이라 테스트하기 쉽다.

자동 분할(planning/splitting.py)과 다른 점
  - 자동 분할은 본문을 새 배치로 다시 놓고 사본 파일로 저장한다.
  - 수동 쪽 나누기는 제목·그림·상자 위치를 그대로 두고, 같은 상자 안의 문단만 앞/뒤 쪽으로 나눈다.
"""

from __future__ import annotations

import re
from dataclasses import dataclass

from slideguard.checks.layout import (
    _INVISIBLE,
    _counts_for_density,
    _line_count,
    _repeated_on_slides,
    _text_of,
    _visible,
)
from slideguard.domain.models import DeckSnapshot, Shape
from slideguard.domain.policy import TITLE_PLACEHOLDERS, DensityThreshold
from slideguard.planning.text_segments import sentence_groups

PREVIEW_LENGTH = 40  # 목록에 보여 줄 문단 앞부분 글자 수


class ManualSplitUnavailable(ValueError):
    """이 슬라이드는 수동으로 나눌 수 없음 (사용자에게 그대로 보여 줄 문장)."""


@dataclass(frozen=True)
class Paragraph:
    """본문 상자의 문단 하나."""

    index: int  # 0부터 시작하는 문단 번호
    text: str  # 문단 글자 (문단 끝 줄바꿈 제외)
    lines: int  # 화면에서 차지하는 줄 수 (빈 문단은 0)
    chars: int  # 공백을 뺀 글자 수
    start: int = 0
    end: int = 0
    reason: str = "문단 경계에서 나눕니다."


@dataclass(frozen=True)
class SplitPoint:
    """'index번 문단부터 다음 쪽으로' 나눌 때의 예상 결과."""

    index: int  # 이 문단부터 뒤 쪽(새 슬라이드)으로 간다
    first_lines: int  # 앞 쪽 슬라이드 전체 줄 수 (제목 등 다른 글 포함)
    first_chars: int
    second_lines: int  # 뒤 쪽 슬라이드 전체 줄 수 (제목 등은 두 쪽 모두에 남으므로 함께 셈)
    second_chars: int
    fits: bool  # 두 쪽 모두 기준 안인지
    recommended: bool = False  # 가장 고르게 나뉘는 추천 위치


@dataclass(frozen=True)
class SplitPlan:
    """한 슬라이드의 나누기 계획 (화면에 보여 줄 재료)."""

    slide: int
    shape_id: int
    shape_name: str
    source_text: str  # 계획을 만들 때의 상자 글자 (적용 직전에 같은지 다시 확인)
    paragraphs: tuple[Paragraph, ...]
    points: tuple[SplitPoint, ...]
    limits: DensityThreshold
    other_lines: int  # 이 상자를 뺀 나머지 글(제목 등) 줄 수
    other_chars: int
    mode: str = "paragraph"


def canonical(text: str) -> str:
    """줄바꿈 표기를 PowerPoint 문단 구분(\\r)으로 통일한다."""
    return text.replace("\r\n", "\r").replace("\n", "\r")


def _chars(text: str) -> int:
    """공백·폭 없는 글자를 뺀 글자 수 (정보 밀도 검사와 같은 셈)."""
    return len("".join(text.translate(_INVISIBLE).split()))


def _is_top_level(shape: Shape) -> bool:
    """슬라이드에 바로 놓인 상자인지 (그룹 안 상자·표 칸·차트 글자는 나누지 않는다)."""
    return shape.locator is None or (shape.locator.kind == "shape" and len(shape.locator.shape_path) == 1)


def _rendered_lines_per_paragraph(shape: Shape, paragraphs: list[str]) -> list[int] | None:
    """화면 줄(자동 줄바꿈 반영)을 문단별로 나눠 센다. 맞춰 보지 못하면 None."""
    lines = [span.text for span in shape.spans if span.kind == "line"]
    if not lines:
        return None
    # 문단마다 원문에서 시작 위치를 구해 둔다
    starts = []
    position = 0
    for text in paragraphs:
        starts.append(position)
        position += len(text) + 1  # +1 = 문단 구분 \r
    whole = "\r".join(paragraphs)
    counts = [0] * len(paragraphs)
    cursor = 0
    for line in lines:
        piece = canonical(line).strip("\r")
        if not _visible(piece):
            continue
        found = whole.find(piece, cursor)
        if found < 0:
            return None  # 화면 줄과 원문이 맞지 않으면 원문 기준으로 센다
        # found 위치가 속한 문단 찾기 (뒤에서부터 보면 간단하다)
        paragraph = 0
        for number in range(len(starts) - 1, -1, -1):
            if starts[number] <= found:
                paragraph = number
                break
        counts[paragraph] += 1
        cursor = found + len(piece)
    return counts


def read_paragraphs(shape: Shape) -> list[Paragraph]:
    """상자 글을 문단으로 나누고 문단별 줄 수·글자 수를 센다."""
    source = canonical(_text_of(shape))
    texts = source.split("\r")
    rendered = _rendered_lines_per_paragraph(shape, texts)
    result = []
    offset = 0
    for index, text in enumerate(texts):
        source_lines = 1 if _visible(text) else 0
        lines = source_lines
        if rendered is not None and _visible(text):
            lines = max(source_lines, rendered[index])
        result.append(Paragraph(index, text, lines, _chars(text), offset, offset + len(text)))
        offset += len(text) + 1
    # 마지막 문단 뒤 빈 줄(상자 끝 줄바꿈)은 버린다
    while len(result) > 1 and not result[-1].text:
        result.pop()
    if (
        len(result) == 1
        and not re.search(r"[=∑∫√]", source)
        and not any(dict(p.properties).get("bullet") for p in shape.spans if p.kind == "paragraph")
    ):
        segments = sentence_groups(source)
        if len(segments) >= 2:
            total_lines = _line_count(shape)[0]
            result = [
                Paragraph(
                    i,
                    s.text,
                    max(1, round(total_lines * len(s.text) / max(1, len(source)))),
                    _chars(s.text),
                    s.start,
                    s.end,
                    s.reason,
                )
                for i, s in enumerate(segments)
            ]
    return result


def _density_shapes(deck: DeckSnapshot, slide: int) -> list[Shape]:
    """정보 밀도 검사에 들어가는 상자들 (쪽 번호·머리글처럼 반복되는 상자는 뺀다)."""
    repeated = _repeated_on_slides(deck)
    return [
        shape
        for shape in deck.shapes
        if shape.slide_number == slide
        and shape.key not in repeated
        and _text_of(shape).strip()
        and _counts_for_density(shape, deck.height_pt)
    ]


def choose_body(deck: DeckSnapshot, slide: int) -> Shape:
    """나눌 본문 상자 = 글자가 가장 많고, 문단이 둘 이상인 일반 상자."""
    candidates = [
        shape
        for shape in _density_shapes(deck, slide)
        if _is_top_level(shape)
        and shape.effective_visible is not False
        and shape.placeholder_type not in TITLE_PLACEHOLDERS
    ]
    candidates.sort(key=lambda shape: _chars(_text_of(shape)), reverse=True)
    for shape in candidates:
        visible = [p for p in read_paragraphs(shape) if _visible(p.text)]
        if len(visible) >= 2:
            return shape
    raise ManualSplitUnavailable(
        "안전하게 나눌 문단·문장 경계가 없습니다. 인용·관련 설명은 묶어서 유지하며 표·수식·그룹 안의 글은 쪼개지 않습니다."
    )


def build_plan(deck: DeckSnapshot, slide: int, limits: DensityThreshold) -> SplitPlan:
    """slide 번호 슬라이드의 나누기 계획을 만든다."""
    body = choose_body(deck, slide)
    paragraphs = read_paragraphs(body)

    # 이 상자를 뺀 나머지 글(제목 등)은 앞 쪽·뒤 쪽 모두에 그대로 남는다
    other_lines = 0
    other_chars = 0
    for shape in _density_shapes(deck, slide):
        if shape.key == body.key:
            continue
        other_lines += _line_count(shape)[0]
        other_chars += _chars(_text_of(shape))

    points = []
    for index in range(1, len(paragraphs)):
        before = paragraphs[:index]
        after = paragraphs[index:]
        # 앞이나 뒤에 실제 글이 하나도 없으면 나누는 의미가 없다
        if not any(_visible(p.text) for p in before) or not any(_visible(p.text) for p in after):
            continue
        # 빈 문단에서 시작하는 자리는 건너뛴다 (그 다음 글 문단에서 나누는 것과 같음)
        if not _visible(after[0].text):
            continue
        first_lines = other_lines + sum(p.lines for p in before)
        first_chars = other_chars + sum(p.chars for p in before)
        second_lines = other_lines + sum(p.lines for p in after)
        second_chars = other_chars + sum(p.chars for p in after)
        fits = (
            first_lines <= limits.max_lines
            and second_lines <= limits.max_lines
            and first_chars <= limits.max_chars
            and second_chars <= limits.max_chars
        )
        points.append(SplitPoint(index, first_lines, first_chars, second_lines, second_chars, fits))
    if not points:
        raise ManualSplitUnavailable("나눌 수 있는 문단 경계가 없습니다.")

    # 추천 위치: 기준을 지키는 위치를 먼저, 그다음 앞·뒤 줄 수와 글자 수가 가장 고른 위치
    def balance(point: SplitPoint):
        return (
            not point.fits,
            abs(point.first_lines - point.second_lines),
            abs(point.first_chars - point.second_chars),
            point.index,
        )

    best = min(points, key=balance)
    points = [
        SplitPoint(
            p.index,
            p.first_lines,
            p.first_chars,
            p.second_lines,
            p.second_chars,
            p.fits,
            p.index == best.index,
        )
        for p in points
    ]
    return SplitPlan(
        slide,
        body.shape_id,
        body.name,
        canonical(_text_of(body)),
        tuple(paragraphs),
        tuple(points),
        limits,
        other_lines,
        other_chars,
        "sentence" if len(canonical(_text_of(body)).rstrip("\r").split("\r")) == 1 else "paragraph",
    )


def preview(text: str, length: int = PREVIEW_LENGTH) -> str:
    """문단 앞부분만 짧게 (목록 표시용)."""
    value = " ".join(text.split())
    return value if len(value) <= length else value[: length - 1] + "…"


def split_offsets(source_text: str, index: int) -> int:
    """index번 문단이 시작하는 글자 위치 (원문 기준, \\r 구분)."""
    parts = canonical(source_text).split("\r")
    if len(canonical(source_text).rstrip("\r").split("\r")) == 1:
        segments = sentence_groups(canonical(source_text))
        if 0 < index < len(segments):
            return segments[index].start
    if not 0 < index < len(parts):
        raise ManualSplitUnavailable("나눌 위치가 본문 범위를 벗어났습니다.")
    return sum(len(part) + 1 for part in parts[:index])
