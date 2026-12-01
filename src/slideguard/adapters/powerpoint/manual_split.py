"""열려 있는 PowerPoint 문서에서 슬라이드 하나를 사용자가 고른 문단 위치로 두 쪽으로 나눈다.

하는 일 (버튼 한 번)
  1) 되돌리기용으로 지금 문서 상태를 임시 사본 파일로 저장한다.
  2) 슬라이드를 복제한다 → 바로 뒤에 똑같은 슬라이드가 생긴다 (제목·그림·도형 모두 그대로).
  3) 원래 슬라이드의 본문 상자에서는 고른 문단부터 끝까지 지운다 (앞 쪽).
  4) 복제한 슬라이드의 같은 본문 상자에서는 고른 문단 앞까지 지운다 (뒤 쪽).
     상자 위치·크기는 그대로라서 뒤 쪽 글은 앞 쪽 글이 시작하던 바로 그 자리에서 시작한다.
  5) 문서를 저장한다 → 자동 재검사가 돌고 렌즈가 나눈 결과로 다시 나타난다.

되돌리기
  나눈 두 슬라이드를 지우고, 1)에서 만든 임시 사본에서 원래 슬라이드를 다시 가져온 뒤 저장한다.
  나눈 뒤 사용자가 그 본문을 직접 고쳤다면 그 수정이 사라지지 않도록 되돌리지 않는다.

안전장치
  - 사용자가 PowerPoint에 열어 둔 문서에만 쓴다 (live_edit.OpenDocumentSession).
  - 나누기 직전 본문 글자가 검사할 때와 같은지 확인한다. 그 사이 사용자가 고쳤으면 나누지 않는다.
  - 중간에 실패하면 만든 복제 슬라이드를 지우고 원래 상태로 돌려놓는다.
"""

from __future__ import annotations

import hashlib
import os
import shutil
import tempfile
from collections.abc import Callable
from contextlib import AbstractContextManager
from dataclasses import dataclass

from slideguard.planning.manual_split import ManualSplitUnavailable, canonical, split_offsets

from .incremental import expect_changed_slides
from .live_edit import LiveEditUnavailable, OpenDocumentSession

MSO_TRUE = -1
PP_BULLET_NUMBERED = 2  # 번호 목록 (1. 2. 3. …)


@dataclass(frozen=True)
class SplitRecord:
    """되돌리기에 필요한 정보 (COM 객체가 아니라 번호·경로만 기억한다)."""

    path: str  # 나눈 문서 경로
    slide: int  # 앞 쪽 슬라이드 번호 (뒤 쪽은 slide + 1)
    first_id: int  # 앞 쪽 슬라이드의 SlideID (번호가 바뀌어도 변하지 않는 값)
    second_id: int  # 뒤 쪽(새로 생긴) 슬라이드의 SlideID
    backup: str  # 나누기 전 문서 상태를 저장한 임시 사본
    position: int = 0  # 본문 상자가 슬라이드에서 몇 번째 도형인지 (1부터)
    head: str = ""  # 나눈 직후 앞 쪽 본문 글
    tail: str = ""  # 나눈 직후 뒤 쪽 본문 글


def _u16(text: str) -> int:
    """PowerPoint 글자 위치는 UTF-16 단위로 센다 (이모지 등은 2칸)."""
    return len(text.encode("utf-16-le")) // 2


def _text(shape) -> str:
    return canonical(str(shape.TextFrame.TextRange.Text))


def _same(actual: str, expected: str) -> bool:
    """끝의 문단 구분 하나 차이는 같은 글로 본다 (PowerPoint가 상자 끝 \\r을 생략하기도 함)."""
    return actual.rstrip("\r") == expected.rstrip("\r")


def _find_shape(slide, shape_id: int):
    """(몇 번째 도형인지, 도형) — 슬라이드에 바로 놓인 도형만 찾는다."""
    shapes = slide.Shapes
    for position in range(1, shapes.Count + 1):
        shape = shapes.Item(position)
        if int(shape.Id) == shape_id:
            return position, shape
    return None, None


def _bullet_number(shape, paragraph: int) -> int | None:
    """paragraph번째(1부터) 문단이 번호 목록이면 그 번호. 아니면 None."""
    try:
        bullet = shape.TextFrame.TextRange.Paragraphs(paragraph, 1).ParagraphFormat.Bullet
        if int(bullet.Type) == PP_BULLET_NUMBERED:
            return int(bullet.Number)
    except Exception:  # noqa: BLE001 - 번호를 못 읽으면 번호 이어 붙이기만 건너뛴다
        return None
    return None


def split_slide(
    presentation,
    slide_number: int,
    shape_id: int,
    source_text: str,
    index: int,
    backup: str,
    *,
    validator=None,
):
    """presentation(COM)에서 slide_number 슬라이드를 index번(0부터) 문단 앞에서 나눈다.

    성공하면 SplitRecord를 돌려준다. 실패하면 문서를 원래대로 두고 ManualSplitUnavailable.
    """
    slides = presentation.Slides
    if not 1 <= slide_number <= slides.Count:
        raise ManualSplitUnavailable("슬라이드를 찾지 못했습니다. 저장 후 다시 검사해 주세요.")
    original = slides.Item(slide_number)
    position, body = _find_shape(original, shape_id)
    if body is None or int(body.HasTextFrame) != MSO_TRUE:
        raise ManualSplitUnavailable("본문 상자를 찾지 못했습니다. 저장 후 다시 검사해 주세요.")

    text = _text(body)
    if not _same(text, source_text):
        raise ManualSplitUnavailable(
            "검사한 뒤 본문 글자가 바뀌었습니다. 저장해서 다시 검사한 뒤 나눠 주세요."
        )
    cut = split_offsets(text, index)  # 뒤 쪽 첫 문단이 시작하는 위치
    head_end = cut - 1 if text[cut - 1] == "\r" else cut
    head = text[:head_end]  # 문장 사이 공백·문장부호는 그대로 보존한다.
    tail = text[cut:]  # 뒤 쪽에 남길 글
    number = _bullet_number(body, index + 1) if "\r" in text else None

    # 1) 되돌리기용 사본 (사용자 파일은 저장하지 않는다)
    try:
        presentation.SaveCopyAs(backup)
    except Exception as error:  # noqa: BLE001
        raise ManualSplitUnavailable(
            f"되돌리기용 사본을 만들지 못해 나누지 않았습니다: {type(error).__name__}"
        ) from error

    if validator is not None:
        validator(backup, slide_number, shape_id, source_text, index)

    # 2) 복제 → 바로 뒤에 같은 슬라이드
    copy = original.Duplicate().Item(1)
    try:
        copy_body = copy.Shapes.Item(position)
        if not _same(_text(copy_body), text):
            raise ManualSplitUnavailable("복제한 슬라이드에서 같은 본문 상자를 찾지 못했습니다.")

        # 3) 앞 쪽: index번 문단부터 끝까지 지우기 (그 앞의 문단 구분 \r 포함)
        total = _u16(text)
        start = _u16(text[:head_end])
        body.TextFrame.TextRange.Characters(start + 1, total - start).Delete()

        # 4) 뒤 쪽: index번 문단 앞까지 지우기
        copy_body.TextFrame.TextRange.Characters(1, _u16(text[:cut])).Delete()

        # 번호 목록이면 뒤 쪽 번호가 1부터 다시 시작하지 않게 이어 붙인다 (예: 4. 5. 6.)
        if number is not None and number > 1:
            try:
                copy_body.TextFrame.TextRange.Paragraphs(1, 1).ParagraphFormat.Bullet.StartValue = number
            except Exception:  # noqa: BLE001 - 번호를 못 맞춰도 글은 그대로 남는다
                pass

        if not _same(_text(body), head) or not _same(_text(copy_body), tail):
            raise ManualSplitUnavailable("나눈 결과가 원문과 맞지 않아 되돌렸습니다.")
    except Exception as error:
        # 실패: 복제한 슬라이드를 지우고, 앞 쪽 글이 이미 지워졌다면 사본에서 되살린다
        _rollback(presentation, original, copy, slide_number, backup, text)
        if isinstance(error, ManualSplitUnavailable):
            raise
        raise ManualSplitUnavailable(f"슬라이드를 나누지 못했습니다: {type(error).__name__}") from error

    return SplitRecord(
        "", slide_number, int(original.SlideID), int(copy.SlideID), backup, position, head, tail
    )


def _rollback(presentation, original, copy, slide_number: int, backup: str, text: str):
    """나누기 도중 실패했을 때 원래 상태로 돌린다."""
    try:
        copy.Delete()
    except Exception:  # noqa: BLE001
        pass
    try:
        for position in range(1, original.Shapes.Count + 1):
            shape = original.Shapes.Item(position)
            if int(shape.HasTextFrame) == MSO_TRUE and _same(_text(shape), text):
                return  # 앞 쪽 글이 그대로면 더 할 일이 없다
        # 앞 쪽 글이 이미 바뀌었으면 원래 슬라이드를 사본에서 다시 가져온다
        original.Delete()
        presentation.Slides.InsertFromFile(backup, slide_number - 1, slide_number, slide_number)
    except Exception:  # noqa: BLE001 - 되돌리기마저 실패하면 사용자가 Ctrl+Z로 되돌릴 수 있다
        pass


def undo_split(presentation, record: SplitRecord) -> None:
    """나눈 두 슬라이드를 지우고 나누기 전 슬라이드를 되살린다."""
    slides = presentation.Slides
    try:
        first = slides.FindBySlideID(record.first_id)
        second = slides.FindBySlideID(record.second_id)
    except Exception as error:  # noqa: BLE001
        raise ManualSplitUnavailable("나눈 슬라이드 중 하나가 지워져서 되돌릴 수 없습니다.") from error
    if int(first.SlideIndex) + 1 != int(second.SlideIndex):
        raise ManualSplitUnavailable("나눈 두 슬라이드의 순서가 바뀌어서 되돌릴 수 없습니다.")
    # 나눈 뒤 사용자가 본문을 더 고쳤다면, 되돌리면 그 수정이 사라지므로 하지 않는다
    if record.position:
        try:
            first_text = _text(first.Shapes.Item(record.position))
            second_text = _text(second.Shapes.Item(record.position))
        except Exception as error:  # noqa: BLE001
            raise ManualSplitUnavailable("나눈 본문 상자를 찾지 못해 되돌릴 수 없습니다.") from error
        if not _same(first_text, record.head) or not _same(second_text, record.tail):
            raise ManualSplitUnavailable(
                "나눈 뒤 본문을 직접 고쳐서 되돌리지 않았습니다. PowerPoint의 실행 취소(Ctrl+Z)를 이용해 주세요."
            )
    if not os.path.exists(record.backup):
        raise ManualSplitUnavailable("되돌리기용 사본이 없어 되돌릴 수 없습니다.")
    slide_number = int(first.SlideIndex)
    # 되살릴 슬라이드를 먼저 끼워 넣고(앞 쪽 바로 앞), 나눈 두 장을 지운다 → 중간에 실패해도 글이 사라지지 않음
    slides.InsertFromFile(record.backup, slide_number - 1, record.slide, record.slide)
    second.Delete()
    first.Delete()


def _save_with_hint(document, path: str, changed_ids) -> None:
    """저장하면서 '바뀐 슬라이드는 이것뿐'이라고 검사 쪽에 알린다 → 나머지 슬라이드는 다시 읽지 않는다.

    저장하자마자 자동 검사가 시작될 수 있어서, 저장 '전에' 먼저 알리고 저장 뒤 파일 지문으로 확정한다.
    """
    expect_changed_slides(path, changed_ids)
    document.save()
    try:
        with open(path, "rb") as handle:
            digest = hashlib.sha256(handle.read()).hexdigest()
        expect_changed_slides(path, changed_ids, digest)
    except OSError:
        pass  # 지문을 못 읽어도 '다음 판' 알림은 그대로 남는다


def _validate_split_copy(backup, slide, shape_id, source_text, index):
    """Render/check a private candidate before the open document is changed."""
    from pathlib import Path

    from slideguard.bootstrap import build_powerpoint_reader
    from slideguard.checks.layout import LayoutRule
    from slideguard.checks.readability import ReadabilityRule
    from slideguard.domain.policy import AnalysisPolicy
    from slideguard.ui.preview import render_slide_previews

    from .patcher import ComDocumentSession

    with tempfile.TemporaryDirectory(prefix="slideguard-split-check-") as temporary:
        path = Path(temporary) / "candidate.pptx"
        shutil.copy2(backup, path)
        with ComDocumentSession(str(path)) as document:
            split_slide(
                document._pres, slide, shape_id, source_text, index, str(Path(temporary) / "backup.pptx")
            )
            document.save()
        pages = (slide, slide + 1)
        images = render_slide_previews(path, pages)
        if set(images) != set(pages) or not all(images.values()):
            raise ManualSplitUnavailable("앞뒤 슬라이드를 모두 렌더링하지 못해 원본은 나누지 않았습니다.")
        snapshot = build_powerpoint_reader(render=True).read_incremental(path, slide_numbers=pages)
        policy = AnalysisPolicy(slides=pages)
        findings = LayoutRule().evaluate(snapshot, policy) + ReadabilityRule().evaluate(snapshot, policy)
        failures = [
            f
            for f in findings
            if f.shape_key.split(":")[1] == str(shape_id)
            and (
                f.rule_id in ("layout.overflow", "layout.overlap")
                or f.rule_id == "layout.margin"
                and f.severity == "warning"
                or f.rule_id.startswith(("readability.line_collision", "readability.word_wrap."))
            )
        ]
        if failures:
            raise ManualSplitUnavailable(
                "나눈 결과에서 배치 문제가 남아 원본은 바꾸지 않았습니다: "
                + "; ".join(dict.fromkeys(f.message for f in failures))
            )


class SlideSplitter:
    """수동 쪽 나누기 실행기. 마지막으로 나눈 기록 하나만 기억해서 되돌리기를 제공한다."""

    def __init__(
        self, session_factory: Callable[[str], AbstractContextManager] | None = None, *, validator=None
    ):
        self.session_factory = session_factory or OpenDocumentSession
        self.validator = validator or (_validate_split_copy if session_factory is None else None)
        self.last: SplitRecord | None = None
        self._folder: str | None = None

    def split(self, path: str, slide: int, shape_id: int, source_text: str, index: int) -> SplitRecord:
        self.forget()
        self._folder = tempfile.mkdtemp(prefix="slideguard-split-")
        extension = os.path.splitext(path)[1] or ".pptx"
        backup = os.path.join(self._folder, f"before-split{extension}")
        try:
            if self.validator is not None:
                from .incremental import slide_fingerprints

                probe_source = os.path.join(self._folder, f"preflight-source{extension}")
                current_source = os.path.join(self._folder, f"preflight-current{extension}")
                # No live COM object survives the independent rendering sessions.
                with self.session_factory(path) as document:
                    document._pres.SaveCopyAs(probe_source)
                self.validator(probe_source, slide, shape_id, source_text, index)
            with self.session_factory(path) as document:
                if self.validator is not None:
                    document._pres.SaveCopyAs(current_source)
                    if slide_fingerprints(probe_source) != slide_fingerprints(current_source):
                        raise ManualSplitUnavailable(
                            "검증하는 동안 문서가 바뀌었습니다. 원본은 나누지 않았습니다. 저장 후 다시 시도해 주세요."
                        )
                record = split_slide(document._pres, slide, shape_id, source_text, index, backup)
                # 바로 저장 → 재검사가 돌아서 렌즈(배지)가 나눈 결과로 다시 나타난다.
                # 되돌리기용 사본은 따로 있으므로 '나누기 되돌리기'는 저장 뒤에도 된다.
                _save_with_hint(document, path, {record.first_id, record.second_id})
        except LiveEditUnavailable as error:
            self.forget()
            raise ManualSplitUnavailable(str(error)) from error
        except Exception:
            self.forget()
            raise
        self.last = SplitRecord(
            path,
            record.slide,
            record.first_id,
            record.second_id,
            record.backup,
            record.position,
            record.head,
            record.tail,
        )
        return self.last

    def undo(self) -> None:
        record = self.last
        if record is None:
            raise ManualSplitUnavailable("되돌릴 쪽 나누기가 없습니다.")
        try:
            with self.session_factory(record.path) as document:
                undo_split(document._pres, record)
                # 되돌린 상태로 저장 → 다시 검사 (되살린 슬라이드는 새 ID라서 그것만 다시 읽음)
                _save_with_hint(document, record.path, {record.first_id, record.second_id})
        except LiveEditUnavailable as error:
            raise ManualSplitUnavailable(str(error)) from error
        self.forget()

    def forget(self) -> None:
        """기록과 임시 사본을 지운다 (문서는 그대로)."""
        self.last = None
        if self._folder is not None:
            shutil.rmtree(self._folder, ignore_errors=True)
            self._folder = None
