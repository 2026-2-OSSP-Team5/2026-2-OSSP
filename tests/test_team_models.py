"""팀 실제 모델(domain.models, domain.policy)과 연결되는지 확인하는 테스트.

검사 규칙(B)이 만드는 Finding 모양을 그대로 만들어 넣습니다.
  - rule_id: contrast / typography / layout.margin / layout.overflow / layout.overlap / layout.density
  - shape_key: "슬라이드:도형ID", severity: warning / review / unknown
  - measured / expected: 숫자 하나씩
"""

from pathlib import Path

import pytest

from slideguard.adapters.powerpoint.patcher import ApplyRejected, PowerPointPatcher, sha256_of
from slideguard.domain.models import (
    AnalysisReport,
    Box,
    DeckSnapshot,
    Finding,
    ObjectLocator,
    Shape,
    TextRun,
)
from slideguard.domain.policy import AnalysisPolicy, Purpose, Strength
from slideguard.planning import MinimumChangePlanner, Property, Rule, RuleBasedPlanner, TeamBindings
from slideguard.planning.bindings import is_recommended
from slideguard.planning.contracts import ChangeProposal, Status
from tests.test_patcher import Doc, DocRun, DocShape, opener_for

# ---------------------------------------------------------------- 만들기 도우미


def text_shape(shape_id, box, size=24.0, color=(0, 0, 0), bold=False, **extra):
    return Shape(
        slide_number=1,
        shape_id=shape_id,
        name=f"글상자 {shape_id}",
        box=box,
        text="글자",
        runs=(TextRun("글자", font_size_pt=size, color=color, bold=bold),),
        background=(255, 255, 255),
        supported=True,
        **extra,
    )


def finding(rule_id, key, severity="warning", measured=None, expected=None, finding_id=None):
    return Finding(
        id=finding_id or f"{rule_id}:{key}",
        rule_id=rule_id,
        shape_key=key,
        severity=severity,
        message="",
        measured=measured,
        expected=expected,
        evidence="",
    )


def deck_of(*shapes, width=720.0, height=540.0, path="deck.pptx", sha="abc"):
    return DeckSnapshot(path, sha, 1, width, height, shapes=shapes)


# ---------------------------------------------------------------- 검사 결과 번역


def test_contrast_colors_come_from_snapshot():
    shape = text_shape(2, Box(60, 60, 400, 100), color=(200, 200, 200))
    info = TeamBindings().read_finding(
        finding("contrast", "1:2", measured=1.67, expected=4.5), deck_of(shape)
    )
    assert info.rule == Rule.CONTRAST
    assert (info.slide_index, info.shape_id) == (1, 2)
    assert info.values["foreground"] == "C8C8C8"
    assert info.values["background"] == "FFFFFF"
    assert info.values["required_ratio"] == 4.5
    assert info.finding_id == "contrast:1:2"


def test_contrast_without_matching_run_does_not_guess_colors():
    shape = text_shape(2, Box(60, 60, 400, 100), color=(0, 0, 0))
    info = TeamBindings().read_finding(
        finding("contrast", "1:2", measured=1.67, expected=4.5), deck_of(shape)
    )
    assert "foreground" not in info.values


def test_severity_names():
    bindings = TeamBindings()
    assert bindings.read_finding(finding("typography", "1:2", "warning")).status == Status.WARNING
    assert bindings.read_finding(finding("typography", "1:2", "review")).status == Status.REVIEW
    assert bindings.read_finding(finding("typography", "1:2", "unknown")).status == Status.UNMEASURABLE


def test_margin_rule_depends_on_severity():
    bindings = TeamBindings()
    assert bindings.read_finding(finding("layout.margin", "1:2", "warning")).rule == Rule.OFF_SLIDE
    assert bindings.read_finding(finding("layout.margin", "1:2", "review")).rule == Rule.SAFE_MARGIN


def test_overflow_needed_height_includes_inner_margins():
    shape = text_shape(
        3,
        Box(60, 200, 400, 100),
        rendered_box=Box(60, 195, 400, 140),
        content_box=Box(67.2, 207.2, 385.6, 85.6),
    )
    info = TeamBindings().read_finding(finding("layout.overflow", "1:3", measured=35.0), deck_of(shape))
    assert info.values["needed_height"] == pytest.approx(154.4)


def test_overflow_without_content_box_does_not_guess():
    shape = text_shape(3, Box(60, 200, 400, 100), rendered_box=Box(60, 195, 400, 140))
    info = TeamBindings().read_finding(finding("layout.overflow", "1:3", measured=35.0), deck_of(shape))
    assert "needed_height" not in info.values


@pytest.mark.parametrize(
    ("anchor", "finding_id", "other"),
    [
        ("1:2", "layout.overlap:1:2:1:12", 12),
        ("1:12", "layout.overlap:1:2:1:12", 2),
    ],
)
def test_overlap_partner_from_finding_id(anchor, finding_id, other):
    info = TeamBindings().read_finding(finding("layout.overlap", anchor, "review", finding_id=finding_id))
    assert info.values["other_shape_id"] == other


def test_density_line_count():
    f = finding("layout.density", "1:2", "review", measured=9, finding_id="layout.density:1:lines")
    assert TeamBindings().read_finding(f).values["line_count"] == 9


# ---------------------------------------------------------------- 스냅샷 번역


def test_slide_size_uses_real_deck_size():
    assert TeamBindings().slide_size(deck_of(width=720.0, height=540.0)) == (720.0, 540.0)


def test_read_shape_uses_box_and_rgb_tuple():
    info = TeamBindings().read_shape(text_shape(2, Box(10, 20, 300, 40), size=12, color=(255, 0, 0)))
    assert (info.left, info.top, info.width, info.height) == (10, 20, 300, 40)
    assert info.runs[0].size_pt == 12
    assert info.runs[0].color == "FF0000"
    assert info.kind == "text"


def test_group_child_is_not_patchable():
    child = text_shape(7, Box(10, 20, 300, 40), locator=ObjectLocator((5, 7)))
    deck = deck_of(child)
    bindings = TeamBindings()
    info = bindings.read_finding(finding("typography", child.key, measured=10.0, expected=14.0), deck)
    assert not bindings.can_patch(info)
    result = RuleBasedPlanner().plan(
        deck, [finding("typography", child.key, measured=10.0, expected=14.0)], AnalysisPolicy()
    )
    assert result.proposals == []
    assert "그룹" in result.skipped[0].reason


# ---------------------------------------------------------------- 정책 번역


@pytest.mark.parametrize(
    ("strength", "level"),
    [(Strength.LIGHT, "passive"), (Strength.STANDARD, "balanced"), (Strength.STRONG, "aggressive")],
)
def test_strength_names(strength, level):
    assert TeamBindings().strength(AnalysisPolicy(strength=strength)) == level


@pytest.mark.parametrize(
    ("purpose", "name"),
    [
        (Purpose.PRESENTATION, Purpose.PRESENTATION),
        (Purpose.LECTURE, Purpose.LECTURE),
        (Purpose.REPORT, Purpose.REPORT),
    ],
)
def test_purpose_names(purpose, name):
    assert TeamBindings().purpose(AnalysisPolicy(purpose=purpose)) == name


def test_locked_shape_key_is_respected():
    policy = AnalysisPolicy(locked_shapes=frozenset({"1:2"}))
    bindings = TeamBindings()
    assert bindings.is_locked(policy, 1, 2, Property.FONT_SIZE)
    assert not bindings.is_locked(policy, 1, 3, Property.FONT_SIZE)


def test_locked_property_is_respected():
    policy = AnalysisPolicy(locked_properties=frozenset({"font_size"}))
    bindings = TeamBindings()
    assert bindings.is_locked(policy, 1, 2, Property.FONT_SIZE)
    assert bindings.is_locked(policy, 1, 2, Property.AUTOFIT)
    assert not bindings.is_locked(policy, 1, 2, Property.FONT_COLOR)


def test_slides_outside_policy_scope_are_locked():
    policy = AnalysisPolicy(slides=(2,))
    assert TeamBindings().is_locked(policy, 1, 2, Property.FONT_COLOR)


# ---------------------------------------------------------------- 팀 인터페이스 (ports.py)


def small_gray_deck(path="deck.pptx", sha="abc"):
    return deck_of(text_shape(2, Box(60, 60, 400, 100), size=10.0, color=(200, 200, 200)), path=path, sha=sha)


def small_gray_findings():
    return [
        finding("typography", "1:2", measured=10.0, expected=14.0, finding_id="typography:1:2:1"),
        finding("contrast", "1:2", measured=1.67, expected=4.5, finding_id="contrast:1:2:1"),
    ]


def test_propose_returns_team_change_proposals():
    report = AnalysisReport(deck=small_gray_deck(), findings=small_gray_findings())
    planner = MinimumChangePlanner()
    proposals = planner.propose(report, AnalysisPolicy())

    by_property = {p.property: p for p in proposals if not is_recommended(p.id)}  # 최소 수정
    assert by_property[Property.FONT_SIZE].after == 14.0
    recommended = {p.property: p for p in proposals if is_recommended(p.id)}  # 권장 수정 (권장 18pt)
    assert recommended[Property.FONT_SIZE].after == 18.0
    assert by_property[Property.FONT_SIZE].finding_id == "typography:1:2:1"
    assert by_property[Property.FONT_SIZE].shape_key == "1:2"
    assert by_property[Property.FONT_COLOR].before == "C8C8C8"
    assert len({p.id for p in proposals}) == len(proposals)
    assert planner.last_result is not None


def test_team_proposal_round_trip_keeps_group():
    bindings = TeamBindings()
    original = ChangeProposal(
        1, 3, Property.SHAPE_POSITION, (60.0, 200.0), (60.0, 260.0), 0.1, "overflow", group="g1"
    )
    team = bindings.to_team_proposal(original)
    back = bindings.from_team_proposal(team)
    assert team.id == "shape.position@1:3#g1"
    assert (back.slide_index, back.shape_id, back.prop, back.group) == (1, 3, Property.SHAPE_POSITION, "g1")
    assert back.before == (60.0, 200.0)


def test_apply_to_copy_applies_selected_proposals(tmp_path):
    source = tmp_path / "deck.pptx"
    source.write_bytes(b"fake pptx bytes")
    deck = small_gray_deck(str(source), sha256_of(str(source)))
    report = AnalysisReport(deck=deck, findings=small_gray_findings())
    report.proposals = MinimumChangePlanner().propose(report, AnalysisPolicy())

    run = DocRun(10.0, "C8C8C8")
    doc = Doc(DocShape(runs=[run]))
    doc.shapes = {(1, 2): doc.shapes[(1, 5)]}
    patcher = PowerPointPatcher(opener_for(doc))
    size_id = next(p.id for p in report.proposals if p.property == Property.FONT_SIZE)

    output = patcher.apply_to_copy(report, [size_id], tmp_path / "out.pptx", AnalysisPolicy())

    assert output == Path(tmp_path / "out.pptx")
    assert run.size == 14.0
    assert run.color == "C8C8C8"  # 고르지 않은 후보는 적용하지 않음
    assert doc.saved


def test_apply_to_copy_rejects_unknown_id(tmp_path):
    report = AnalysisReport(deck=small_gray_deck(), findings=[])
    with pytest.raises(ApplyRejected):
        PowerPointPatcher(opener_for(Doc(DocShape()))).apply_to_copy(
            report, ["없는 후보"], tmp_path / "out.pptx", AnalysisPolicy()
        )


# ---------------------------------------------------------------- 배경이 한 가지 색이 아닌 글씨


def photo_text_shape(samples=()):
    return Shape(
        slide_number=1,
        shape_id=4,
        name="사진 위 글자",
        box=Box(60, 60, 400, 100),
        text="글자",
        runs=(TextRun("글자", font_size_pt=24.0, color=(255, 255, 255), bold=False),),
        background=None,
        supported=True,
        background_samples=samples,
    )


def test_unknown_background_text_is_marked_for_a_scrim():
    info = TeamBindings().read_finding(finding("contrast", "1:4", "unknown"), deck_of(photo_text_shape()))
    assert info.values == {
        "foreground": "FFFFFF",
        "background_kind": "image",
        "text_colors": ("FFFFFF",),
        "background_samples": (),
    }


def test_scrim_keeps_every_text_color_readable():
    """빨간 글씨만 보고 검정판을 깔면 같은 상자의 검은 글씨가 묻힌다 (자바게티 20쪽)."""
    shape = Shape(
        slide_number=1,
        shape_id=4,
        name="빨강+검정 글상자",
        box=Box(60, 60, 400, 100),
        text="포인트제 활용 대출기한 연장",
        runs=(
            TextRun("포인트제 활용", font_size_pt=24.0, color=(255, 0, 0), bold=False),
            TextRun("대출기한 연장", font_size_pt=24.0, color=(0, 0, 0), bold=False),
        ),
        background=None,
        supported=True,
    )
    review = finding("contrast", "1:4", "unknown")
    result = RuleBasedPlanner().plan(deck_of(shape), [review], AnalysisPolicy(strength=Strength.STRONG))
    assert [p.after["color"] for p in result.proposals if p.prop == Property.SHAPE_FILL] == ["FFFFFF"]


def test_b_sample_review_gets_text_color_then_scrim_at_strong():
    # 사진처럼 밝은 곳(200)과 어두운 곳(90)이 섞인 배경
    samples = tuple((float(i), 0.0, *([200] * 3 if i % 2 else [90] * 3)) for i in range(8))
    deck = deck_of(photo_text_shape(samples))
    review = finding("contrast", "1:4", "review", measured=1.67, expected=3.0)

    strong = RuleBasedPlanner().plan(deck, [review], AnalysisPolicy(strength=Strength.STRONG))
    standard = RuleBasedPlanner().plan(deck, [review], AnalysisPolicy())

    assert [p.prop for p in strong.proposals] == [Property.SHAPE_FILL]
    assert strong.proposals[0].after["color"] == "000000"
    # 표준(배경판 불가)에서도 글자 둘레 픽셀 모두에서 기준을 넘는 글자색 후보를 만든다
    assert [p.prop for p in standard.proposals] == [Property.FONT_COLOR]


def test_small_table_cells_become_one_table_font_proposal():
    """표 칸마다 후보를 내지 않고 표 하나에 '표 전체 글자 크기' 후보 하나 (함정 PPT 7쪽)."""
    table = Shape(slide_number=1, shape_id=5, name="표", box=Box(40, 100, 600, 300), text="", supported=True)
    cells = [
        finding("typography", f"1:5:table_cell:{row},1", measured=size, expected=14.0)
        for row, size in ((1, 10.0), (2, 10.0), (3, 11.0))
    ]
    result = RuleBasedPlanner().plan(deck_of(table), cells, AnalysisPolicy())
    assert [(p.slide_index, p.shape_id, p.prop, p.before, p.after) for p in result.proposals] == [
        (1, 5, Property.FONT_SIZE, 10.0, 14.0)
    ]
    assert "표 전체" in result.proposals[0].note and "3개" in result.proposals[0].note


def test_card_off_slide_shrinks_with_the_text_inside():
    """함정 PPT 2쪽: 세 번째 카드가 오른쪽 끝을 넘음 → 카드와 안쪽 글상자를 같은 만큼 줄인다 (옮기면 옆 카드와 겹침)."""
    card = Shape(1, 3, "카드 3", Box(655, 151, 331, 281), text="", supported=True)
    neighbour = Shape(1, 9, "카드 2", Box(349, 151, 284, 281), text="", supported=True)
    body = text_shape(4, Box(680, 238, 281, 173))
    off = finding(
        "layout.margin", "1:3", "warning", measured=-26.0, expected=0.0, finding_id="layout.margin:1:3:card"
    )
    result = RuleBasedPlanner().plan(deck_of(card, neighbour, body, width=960.0), [off], AnalysisPolicy())
    changes = {(p.shape_id, p.prop): (p.before, p.after) for p in result.proposals}
    assert changes[(3, Property.SHAPE_WIDTH)] == (331, 257)  # 오른쪽 끝을 960 - 여백 48 = 912에
    assert changes[(4, Property.SHAPE_WIDTH)] == (281, 207)  # 카드와의 여유 25pt 유지
    assert len({p.group for p in result.proposals}) == 1


def test_plain_rendered_background_gets_a_text_color_fix_not_a_scrim():
    """렌더링해 보니 글자 뒤가 흰색뿐이면 배경판이 아니라 글자색을 고친다 (함정 PPT 3쪽 출처 글씨)."""
    samples = tuple((float(i), 0.0, 255, 255, 255) for i in range(10))
    shape = Shape(
        slide_number=1,
        shape_id=4,
        name="출처",
        box=Box(60, 60, 400, 30),
        text="출처",
        runs=(TextRun("출처", font_size_pt=18.0, color=(0x9A, 0xA0, 0xA8), bold=False),),
        background=None,
        supported=True,
        background_samples=samples,
    )
    warning = finding("contrast", "1:4", "warning", measured=2.64, expected=4.5)
    info = TeamBindings().read_finding(warning, deck_of(shape))
    assert info.values["background_kind"] == "solid" and info.values["background"] == "FFFFFF"
    result = RuleBasedPlanner().plan(deck_of(shape), [warning], AnalysisPolicy())
    assert [p.prop for p in result.proposals] == [Property.FONT_COLOR]
