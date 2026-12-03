"""'쪽 나누기' 창: 사용자가 다음 쪽에서 시작할 문단을 고르고 버튼 한 번으로 슬라이드를 나눈다.

화면 구성
  - 위: 본문 상자의 문단 목록 (번호를 붙여 보여 줌). 고른 문단 앞에 '✂ 여기부터 새 슬라이드'가 붙는다.
  - 아래: 나눈 결과 미리보기 두 칸. 왼쪽 '앞 쪽'과 오른쪽 '뒤 쪽(새 슬라이드)'에 어떤 문단이
    들어가는지 글로 그대로 보여 주고, 칸 제목에 예상 줄 수·글자 수와 기준 통과 여부를 적는다.
    (색으로만 구분하면 어느 문장이 어느 쪽인지 알아보기 어려워서 글로 나눠 보여 준다)
  - [여기서 나누기] 버튼 → 나눈 뒤에는 [나누기 되돌리기] 버튼으로 바뀐다.

PowerPoint 작업(COM)은 시간이 걸릴 수 있어 화면이 멈추지 않도록 작업 스레드에서 한다.
"""

from __future__ import annotations

from collections.abc import Callable

from PySide6.QtCore import Qt, QThread, Signal
from PySide6.QtWidgets import (
    QDialog,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QScrollArea,
    QVBoxLayout,
)

from slideguard.planning.manual_split import SplitPlan, SplitPoint, preview

CUT_MARK = "✂ 여기부터 새 슬라이드 ▶ "


class _Job(QThread):
    """함수 하나를 작업 스레드에서 실행하고 (성공 여부, 오류 문장)을 알려 준다."""

    done = Signal(bool, str)

    def __init__(self, work: Callable[[], object]):
        super().__init__()
        self.work = work

    def run(self):
        try:
            self.work()
            self.done.emit(True, "")
        except Exception as error:  # noqa: BLE001 - 어떤 오류든 창에 문장으로 보여 준다
            message = str(error) or type(error).__name__
            self.done.emit(False, message)


def point_summary(point: SplitPoint, plan: SplitPlan) -> str:
    """고른 위치로 나눴을 때의 한 줄 결론 (자세한 숫자는 아래 두 칸 제목에 있음)."""
    limits = plan.limits
    unit = "문장 묶음" if plan.mode == "sentence" else "문단"
    base = (
        f"추천 근거: {unit}의 경계를 지키고 앞뒤 분량을 고르게 나눕니다. 인용·이어지는 예시는 함께 둡니다.\n"
    )
    base += (
        f"참고 기준: 한 슬라이드 {limits.max_lines}줄·{limits.max_chars}자 이내 (줄 수·글자 수는 예상치)\n"
    )
    if point.fits:
        return base + "예상 분량은 두 슬라이드 모두 기준 안입니다. 실제 배치는 적용 전 사본에서 검증합니다."
    over = []
    if point.first_lines > limits.max_lines or point.first_chars > limits.max_chars:
        over.append("앞 쪽")
    if point.second_lines > limits.max_lines or point.second_chars > limits.max_chars:
        over.append("뒤 쪽")
    return base + f"{'·'.join(over)}은 아직 기준을 넘습니다. 나눈 뒤 그 슬라이드를 한 번 더 나눌 수 있습니다."


class SlideSplitDialog(QDialog):
    """나눌 위치를 고르고 나누는 창."""

    split_finished = Signal(int)  # 나누기 성공 (뒤 쪽 슬라이드 번호)
    undo_finished = Signal(int)  # 되돌리기 성공 (원래 슬라이드 번호)

    def __init__(
        self,
        plan: SplitPlan,
        *,
        on_split: Callable[[int], object],
        on_undo: Callable[[], object],
        parent=None,
    ):
        super().__init__(parent)
        self.plan = plan
        self.on_split = on_split
        self.on_undo = on_undo
        self.points = {point.index: point for point in plan.points}  # 문단 번호 → 나누기 결과
        self.job: _Job | None = None
        self.state = "choose"  # choose(고르는 중) → split(나눈 뒤) → undone(되돌린 뒤)

        self.setWindowTitle(f"본문 나누기 · 슬라이드 {plan.slide}")
        self.setMinimumWidth(640)
        self.resize(760, 680)
        self.setStyleSheet("""
            QDialog, QGroupBox, QScrollArea, QLabel { background:#ffffff; color:#202938; }
            QListWidget { background:#ffffff; color:#202938; border:1px solid #d7dee8; }
            QListWidget::item:selected { background:#e4eeff; color:#174f9c; }
            QPushButton { background:#ffffff; color:#202938; border:1px solid #d7dee8; padding:8px; }
            QPushButton:default { background:#2468d8; color:#ffffff; }
            QScrollBar:vertical { background:#edf1f7; width:10px; margin:0; }
            QScrollBar::handle:vertical { background:#8fa1b9; min-height:24px; }
            QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical { height:0; }
        """)

        layout = QVBoxLayout(self)
        unit = "문장 묶음" if plan.mode == "sentence" else "문단"
        guide = QLabel(
            f"‘{plan.shape_name}’에서 <b>뒷 슬라이드의 첫 {unit}</b>을 고르세요.<br>"
            "기존 슬라이드를 복제해 <b>제목·배경·그림·글자 서식과 상자 위치</b>를 유지합니다. "
            "앞쪽에는 앞부분, 뒤쪽에는 뒷부분만 남기며 요약하거나 문장을 바꾸지 않습니다."
        )
        guide.setWordWrap(True)
        layout.addWidget(guide)

        # 문단 목록 (첫 문단은 나누는 위치가 될 수 없으므로 고를 수 없게 한다)
        self.list = QListWidget()
        for paragraph in plan.paragraphs:
            item = QListWidgetItem()
            item.setData(Qt.ItemDataRole.UserRole, paragraph.index)
            if paragraph.index not in self.points:
                item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsSelectable)
            self.list.addItem(item)
        self.list.currentRowChanged.connect(self._on_row_changed)
        layout.addWidget(self.list, 1)

        # 나눈 결과 미리보기: 앞 쪽 / 뒤 쪽(새 슬라이드)에 들어갈 문단을 글로 보여 준다
        pages = QHBoxLayout()
        self.first_box, self.first_text = self._page_box()
        self.second_box, self.second_text = self._page_box()
        pages.addWidget(self.first_box, 1)
        pages.addWidget(self.second_box, 1)
        layout.addLayout(pages, 1)

        self.summary = QLabel()
        self.summary.setWordWrap(True)
        layout.addWidget(self.summary)

        buttons = QHBoxLayout()
        buttons.addStretch(1)
        self.action_button = QPushButton("여기서 나누기")
        self.action_button.setDefault(True)
        self.action_button.clicked.connect(self._on_action)
        self.close_button = QPushButton("닫기")
        self.close_button.clicked.connect(self.close)
        buttons.addWidget(self.action_button)
        buttons.addWidget(self.close_button)
        layout.addLayout(buttons)

        # 추천 위치를 미리 골라 둔다 → 바로 '여기서 나누기'만 눌러도 된다
        recommended = next((p.index for p in plan.points if p.recommended), plan.points[0].index)
        self.list.setCurrentRow(recommended)
        self._refresh_rows()

    # ------------------------------------------------------------ 표시
    @staticmethod
    def _page_box():
        """미리보기 칸 하나 (제목 있는 테두리 + 문단 글)."""
        box = QGroupBox()
        text = QLabel()
        text.setWordWrap(True)
        text.setTextFormat(Qt.TextFormat.PlainText)
        text.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop)
        inner = QVBoxLayout(box)
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QScrollArea.Shape.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        scroll.setWidget(text)
        inner.addWidget(scroll)
        return box, text

    def _numbered(self, paragraph, *, complete=False) -> str:
        text = paragraph.text.strip() if complete else preview(paragraph.text)
        return f"{paragraph.index + 1}. {text or '(빈 줄)'}"

    def _refresh_pages(self):
        """아래 두 칸(앞 쪽 / 뒤 쪽)에 들어갈 문단과 예상 줄 수·글자 수를 보여 준다."""
        chosen = self.selected_index()
        slide = self.plan.slide
        limits = self.plan.limits
        if chosen is None:
            self.first_box.setTitle(f"앞 쪽 · 슬라이드 {slide}")
            self.second_box.setTitle(f"뒤 쪽 · 슬라이드 {slide + 1} (새로 생김)")
            self.first_text.setText("")
            self.second_text.setText("")
            return
        point = self.points[chosen]
        before = [
            self._numbered(p, complete=True)
            for p in self.plan.paragraphs
            if p.index < chosen and p.text.strip()
        ]
        after = [
            self._numbered(p, complete=True)
            for p in self.plan.paragraphs
            if p.index >= chosen and p.text.strip()
        ]

        def title(name, lines, chars):
            ok = lines <= limits.max_lines and chars <= limits.max_chars
            return f"{name} · {lines}줄·{chars}자 {'✔ 기준 안' if ok else '⚠ 아직 많음'}"

        self.first_box.setTitle(title(f"앞 쪽 · 슬라이드 {slide}", point.first_lines, point.first_chars))
        self.second_box.setTitle(
            title(f"뒤 쪽 · 슬라이드 {slide + 1} (새로 생김)", point.second_lines, point.second_chars)
        )
        self.first_text.setText("\n".join(before))
        self.second_text.setText("\n".join(after))

    def selected_index(self) -> int | None:
        item = self.list.currentItem()
        if item is None:
            return None
        index = int(item.data(Qt.ItemDataRole.UserRole))
        return index if index in self.points else None

    def _refresh_rows(self):
        """문단 목록: 번호 + 글. 고른 문단 앞에만 '✂ 여기부터 새 슬라이드'를 붙인다."""
        chosen = self.selected_index()
        for row in range(self.list.count()):
            item = self.list.item(row)
            paragraph = self.plan.paragraphs[row]
            point = self.points.get(paragraph.index)
            mark = "   (추천 위치)" if point is not None and point.recommended else ""
            cut = CUT_MARK if paragraph.index == chosen else ""
            item.setText(f"{cut}{self._numbered(paragraph)}{mark}")
        self._refresh_pages()

    def _on_row_changed(self, _row: int):
        if self.state != "choose":
            return
        index = self.selected_index()
        if index is None:
            self.summary.setText("이 문단에서는 나눌 수 없습니다. 아래쪽 다른 문단을 골라 주세요.")
            self.action_button.setEnabled(False)
        else:
            self.summary.setText(point_summary(self.points[index], self.plan))
            self.action_button.setEnabled(self.job is None)
        self._refresh_rows()

    # ------------------------------------------------------------ 버튼
    def _on_action(self):
        if self.job is not None:
            return
        if self.state == "choose":
            index = self.selected_index()
            if index is None:
                return
            self._run(
                lambda: self.on_split(index), "사본에서 앞뒤 배치를 검증한 뒤 슬라이드를 나누고 있습니다…"
            )
        elif self.state == "split":
            self._run(self.on_undo, "되돌리는 중…")

    def _run(self, work, busy_text: str):
        self.action_button.setEnabled(False)
        self.list.setEnabled(False)
        self.summary.setText(busy_text)
        job = _Job(work)
        job.done.connect(self._on_done, Qt.ConnectionType.QueuedConnection)
        self.job = job
        job.start()

    def _on_done(self, ok: bool, message: str):
        job, self.job = self.job, None
        if job is not None:
            job.wait()
            job.deleteLater()
        slide = self.plan.slide
        if not ok:
            self.summary.setText(f"실패: {message}")
            self.action_button.setEnabled(True)
            self.list.setEnabled(self.state == "choose")
            return
        if self.state == "choose":
            self.state = "split"
            self.summary.setText(
                f"슬라이드 {slide}을 {slide}쪽·{slide + 1}쪽 두 장으로 나누고 저장했습니다.\n"
                "나눈 결과로 다시 검사합니다. 마음에 들지 않으면 이 창이 열려 있는 동안 되돌릴 수 있습니다."
            )
            self.action_button.setText("나누기 되돌리기")
            self.action_button.setEnabled(True)
            self.split_finished.emit(slide + 1)
        else:
            self.state = "undone"
            self.summary.setText("나누기 전으로 되돌리고 저장했습니다. 다시 검사합니다.")
            self.action_button.setEnabled(False)
            self.undo_finished.emit(slide)

    def closeEvent(self, event):
        if self.job is not None:  # PowerPoint 작업 중에는 닫지 않는다
            event.ignore()
            return
        super().closeEvent(event)
