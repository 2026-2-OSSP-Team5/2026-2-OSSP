"""수동 쪽 나누기: 나눌 위치 계산 + PowerPoint(COM) 대역으로 나누기·되돌리기 확인."""

import copy
import itertools

import pytest

from slideguard.adapters.powerpoint.manual_split import SlideSplitter, split_slide, undo_split
from slideguard.domain.models import Box, DeckSnapshot, Shape, TextSpan
from slideguard.domain.policy import DensityThreshold
from slideguard.planning.manual_split import ManualSplitUnavailable, build_plan, split_offsets

LIMITS = DensityThreshold(max_chars=100, max_lines=6)
BODY = "\r".join(f"{n}번째 항목 설명" for n in range(1, 9))  # 8줄 → 6줄 기준 초과


def _deck(body_text=BODY, *, spans=()):
    title = Shape(1, 2, "제목", Box(40, 20, 640, 60), "발표 제목", placeholder_type=1)
    body = Shape(1, 3, "본문", Box(40, 100, 640, 380), body_text, spans=spans)
    picture = Shape(1, 4, "그림", Box(500, 200, 100, 100))
    return DeckSnapshot("deck.pptx", "hash", 1, 720, 540, (title, body, picture))


# ------------------------------------------------------------------ 계산


def test_plan_picks_body_and_recommends_balanced_point():
    plan = build_plan(_deck(), 1, LIMITS)
    assert plan.shape_id == 3
    assert plan.other_lines == 1  # 제목 1줄은 두 쪽 모두에 남는다
    recommended = [p for p in plan.points if p.recommended]
    assert len(recommended) == 1
    point = recommended[0]
    assert point.index == 4  # 4줄 + 4줄
    assert (point.first_lines, point.second_lines) == (5, 5)
    assert point.fits


def test_points_report_when_one_side_still_over_limit():
    plan = build_plan(_deck(), 1, LIMITS)
    first = next(p for p in plan.points if p.index == 1)
    assert first.second_lines == 8  # 제목 1 + 남은 7줄
    assert not first.fits


def test_rendered_lines_are_assigned_to_paragraphs():
    text = "짧은 첫 문단\r아주 긴 두 번째 문단이 화면에서 두 줄로 접힘"
    spans = (
        TextSpan("line", 0, "짧은 첫 문단\r"),
        TextSpan("line", 1, "아주 긴 두 번째 문단이 "),
        TextSpan("line", 2, "화면에서 두 줄로 접힘"),
    )
    plan = build_plan(_deck(text, spans=spans), 1, LIMITS)
    assert [p.lines for p in plan.paragraphs] == [1, 2]


def test_single_paragraph_cannot_be_split():
    with pytest.raises(ManualSplitUnavailable):
        build_plan(_deck("한 문단뿐인 긴 글"), 1, LIMITS)


def test_single_paragraph_with_sentences_has_lossless_candidates():
    text = "첫 문장의 내용이다. 따라서 이어지는 설명이다. 다른 주제를 설명한다. 마지막 내용이다."
    plan = build_plan(_deck(text), 1, LIMITS)
    assert plan.mode == "sentence"
    assert len(plan.paragraphs) == 3
    assert "따라서" in plan.paragraphs[0].text
    assert "".join(p.text for p in plan.paragraphs) == text
    for point in plan.points:
        cut = split_offsets(text, point.index)
        assert text[:cut] == "".join(p.text for p in plan.paragraphs[: point.index])
        assert text[cut:] == "".join(p.text for p in plan.paragraphs[point.index :])
    assert split_offsets(text + "\r", 1) == split_offsets(text, 1)


def test_sentence_dialog_previews_complete_text_instead_of_list_excerpts(application):
    from slideguard.ui.split_dialog import SlideSplitDialog

    text = "이것은 원래의 문장을 요약하지 않고 전부 읽을 수 있어야 하는 첫 번째 긴 문장이다. 다른 사건에서는 두 번째 긴 문장의 내용도 마지막까지 온전히 읽을 수 있어야 한다."
    plan = build_plan(_deck(text), 1, LIMITS)
    dialog = SlideSplitDialog(plan, on_split=lambda _i: None, on_undo=lambda: None)
    try:
        assert plan.paragraphs[0].text.strip() in dialog.first_text.text()
        assert plan.paragraphs[1].text.strip() in dialog.second_text.text()
        assert "…" not in dialog.first_text.text() + dialog.second_text.text()
    finally:
        dialog.close()


def test_split_offset_is_start_of_paragraph():
    assert split_offsets("가\r나다\r라", 2) == 5
    with pytest.raises(ManualSplitUnavailable):
        split_offsets("가\r나", 0)


# ------------------------------------------------------------------ PowerPoint 대역

_ids = itertools.count(256)


class FakeRange:
    def __init__(self, frame, start=1, length=None):
        self.frame, self.start, self.length = frame, start, length

    @property
    def Text(self):
        return self.frame.text

    def Characters(self, start, length):
        return FakeRange(self.frame, start, length)

    def Delete(self):
        text = self.frame.text.encode("utf-16-le")
        self.frame.text = (text[: (self.start - 1) * 2] + text[(self.start - 1 + self.length) * 2 :]).decode(
            "utf-16-le"
        )

    def Paragraphs(self, start, length):
        return FakeParagraph()


class FakeParagraph:
    class ParagraphFormat:
        class Bullet:
            Type = 0
            Number = 0


class FakeFrame:
    def __init__(self, text):
        self.text = text

    @property
    def TextRange(self):
        return FakeRange(self)


class FakeShapeCom:
    def __init__(self, shape_id, text=None):
        self.Id = shape_id
        self.HasTextFrame = -1 if text is not None else 0
        self.TextFrame = FakeFrame(text or "")


class FakeShapes:
    def __init__(self, items):
        self.items = items

    @property
    def Count(self):
        return len(self.items)

    def Item(self, index):
        return self.items[index - 1]


class FakeSlide:
    def __init__(self, presentation, shapes):
        self.presentation = presentation
        self.Shapes = FakeShapes(shapes)
        self.SlideID = next(_ids)

    @property
    def SlideIndex(self):
        return self.presentation.slides.index(self) + 1

    def Duplicate(self):
        clone = FakeSlide(self.presentation, copy.deepcopy(self.Shapes.items))
        self.presentation.slides.insert(self.SlideIndex, clone)
        return FakeShapes([clone])

    def Delete(self):
        self.presentation.slides.remove(self)


class FakeSlides:
    def __init__(self, presentation):
        self.presentation = presentation

    @property
    def Count(self):
        return len(self.presentation.slides)

    def Item(self, index):
        return self.presentation.slides[index - 1]

    def FindBySlideID(self, slide_id):
        for slide in self.presentation.slides:
            if slide.SlideID == slide_id:
                return slide
        raise LookupError(slide_id)

    def InsertFromFile(self, path, index, start, end):
        source = self.presentation.saved[path]
        for offset, texts in enumerate(source[start - 1 : end]):
            shapes = [FakeShapeCom(shape_id, text) for shape_id, text in texts]
            self.presentation.slides.insert(index + offset, FakeSlide(self.presentation, shapes))


class FakePresentation:
    def __init__(self, bodies):
        self.slides = []
        for text in bodies:
            self.slides.append(FakeSlide(self, [FakeShapeCom(2, "제목"), FakeShapeCom(3, text)]))
        self.Slides = FakeSlides(self)
        self.saved = {}

    def SaveCopyAs(self, path):
        open(path, "wb").close()  # 실제 파일도 만들어 둔다 (되돌리기에서 존재 확인)
        self.saved[path] = [
            [
                (shape.Id, shape.TextFrame.text if shape.HasTextFrame == -1 else None)
                for shape in s.Shapes.items
            ]
            for s in self.slides
        ]

    def texts(self):
        return [slide.Shapes.Item(2).TextFrame.text for slide in self.slides]


def test_split_keeps_title_and_moves_tail_to_new_slide(tmp_path):
    presentation = FakePresentation(["앞 슬라이드", "가\r나\r다\r라", "뒤 슬라이드"])
    record = split_slide(presentation, 2, 3, "가\r나\r다\r라", 2, str(tmp_path / "b.pptx"))
    assert presentation.texts() == ["앞 슬라이드", "가\r나", "다\r라", "뒤 슬라이드"]
    assert [s.Shapes.Item(1).TextFrame.text for s in presentation.slides] == ["제목"] * 4
    assert record.slide == 2
    undo_split(presentation, record)
    assert presentation.texts() == ["앞 슬라이드", "가\r나\r다\r라", "뒤 슬라이드"]


def test_sentence_split_keeps_boundary_spaces_unicode_and_can_undo(tmp_path):
    text = "첫 문장 😀이다. 따라서 설명도 함께 둔다. 다른 사건을 설명한다. 마지막 결론이다."
    presentation = FakePresentation([text])
    cut = split_offsets(text, 1)
    record = split_slide(presentation, 1, 3, text, 1, str(tmp_path / "sentences.pptx"))
    assert presentation.texts() == [text[:cut], text[cut:]]
    assert "".join(presentation.texts()) == text
    undo_split(presentation, record)
    assert presentation.texts() == [text]


def test_failed_preflight_never_changes_the_open_slides(tmp_path):
    presentation = FakePresentation([BODY])

    def reject(*_args):
        raise ManualSplitUnavailable("나눈 결과에서 줄 겹침 발견")

    with pytest.raises(ManualSplitUnavailable, match="겹침"):
        split_slide(presentation, 1, 3, BODY, 2, str(tmp_path / "backup.pptx"), validator=reject)
    assert presentation.texts() == [BODY]


def test_split_refuses_when_text_changed_after_check(tmp_path):
    presentation = FakePresentation(["가\r나\r다"])
    with pytest.raises(ManualSplitUnavailable):
        split_slide(presentation, 1, 3, "가\r바뀜\r다", 1, str(tmp_path / "b.pptx"))
    assert presentation.texts() == ["가\r나\r다"]  # 아무것도 바뀌지 않음


def test_splitter_uses_open_document_session_and_undo(tmp_path):
    presentation = FakePresentation(["가\r나\r다"])
    saves = []

    class Session:
        def __init__(self, _path):
            pass

        def __enter__(self):
            return type("Doc", (), {"_pres": presentation, "save": lambda _self: saves.append(1)})()

        def __exit__(self, *args):
            return False

    splitter = SlideSplitter(Session)
    splitter.split(str(tmp_path / "deck.pptx"), 1, 3, "가\r나\r다", 1)
    assert presentation.texts() == ["가", "나\r다"]
    assert saves == [1]  # 나눈 뒤 바로 저장 → 재검사
    splitter.undo()
    assert saves == [1, 1]
    assert presentation.texts() == ["가\r나\r다"]
    with pytest.raises(ManualSplitUnavailable):
        splitter.undo()  # 되돌리기는 한 번만


# ------------------------------------------------------------------ 화면


@pytest.fixture(scope="module")
def application():
    from PySide6.QtWidgets import QApplication

    return QApplication.instance() or QApplication([])


def test_density_badge_has_split_button(application):
    from PySide6.QtCore import QPointF, QRect, Qt
    from PySide6.QtGui import QMouseEvent
    from PySide6.QtWidgets import QApplication

    from slideguard.ui.slide_lens import BadgeHandle, LensMark

    handle = BadgeHandle()
    seen = []
    handle.split_requested.connect(seen.append)
    try:
        handle.set_mark(
            LensMark("1:density", Box(0, 0, 10, 10), "review", "정보 밀도", "8줄"), QRect(0, 0, 180, 26)
        )
        handle.expand()
        button = handle._layout()["split_action"]
        assert button is not None
        for kind in (QMouseEvent.Type.MouseMove, QMouseEvent.Type.MouseButtonPress):
            event = QMouseEvent(
                kind,
                QPointF(button.center()),
                QPointF(button.center()),
                Qt.MouseButton.LeftButton,
                Qt.MouseButton.LeftButton,
                Qt.KeyboardModifier.NoModifier,
            )
            QApplication.sendEvent(handle, event)
        assert seen == ["1:density"]
        # 다른 배지에는 쪽 나누기 버튼이 없다
        handle.set_mark(
            LensMark("1:3", Box(0, 0, 10, 10), "review", "글자 크기", "12pt"), QRect(0, 0, 180, 26)
        )
        assert handle._layout()["split_action"] is None
    finally:
        handle.close()


def test_dialog_preselects_recommended_point_and_splits_then_undoes(application):
    from slideguard.ui.split_dialog import SlideSplitDialog

    plan = build_plan(_deck(), 1, LIMITS)
    calls = []
    dialog = SlideSplitDialog(
        plan, on_split=lambda index: calls.append(("split", index)), on_undo=lambda: calls.append("undo")
    )
    try:
        assert dialog.selected_index() == 4
        assert dialog.list.item(4).text().startswith("✂ 여기부터 새 슬라이드")
        assert "✂" not in dialog.list.item(3).text()
        # 아래 두 칸에 앞 쪽 / 뒤 쪽 문단이 글로 나뉘어 보인다
        assert "4. 4번째" in dialog.first_text.text() and "5번째" not in dialog.first_text.text()
        assert "5. 5번째" in dialog.second_text.text() and "8. 8번째" in dialog.second_text.text()
        assert "새로 생김" in dialog.second_box.title() and "✔" in dialog.second_box.title()
        assert "모두 기준 안" in dialog.summary.text()
        dialog._on_action()
        dialog.job.wait()
        application.processEvents()
        assert calls == [("split", 4)] and dialog.state == "split"
        assert dialog.action_button.text() == "나누기 되돌리기"
        dialog._on_action()
        dialog.job.wait()
        application.processEvents()
        assert calls[-1] == "undo" and dialog.state == "undone"
    finally:
        dialog.close()


def test_undo_refuses_when_user_edited_split_text(tmp_path):
    presentation = FakePresentation(["가\r나\r다"])
    record = split_slide(presentation, 1, 3, "가\r나\r다", 1, str(tmp_path / "b.pptx"))
    presentation.slides[1].Shapes.Item(2).TextFrame.text = "나\r다 고침"
    with pytest.raises(ManualSplitUnavailable):
        undo_split(presentation, record)
    assert presentation.texts() == ["가", "나\r다 고침"]  # 사용자 수정은 그대로
