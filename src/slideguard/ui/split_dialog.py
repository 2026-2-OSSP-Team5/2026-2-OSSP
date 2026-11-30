"""'쪽 나누기' 창: 사용자가 다음 쪽에서 시작할 문단을 고르고 버튼 한 번으로 슬라이드를 나눈다.

화면 구성
  - 본문 상자의 문단 목록. 문단 하나를 고르면 그 문단부터 아래는 [뒤 쪽], 위는 [앞 쪽]으로 표시된다.
  - 고른 위치로 나눴을 때 앞 쪽·뒤 쪽의 예상 줄 수·글자 수 (기준과 비교)
  - [여기서 나누기] 버튼 → 나눈 뒤에는 [나누기 되돌리기] 버튼으로 바뀐다.

PowerPoint 작업(COM)은 시간이 걸릴 수 있어 화면이 멈추지 않도록 작업 스레드에서 한다.
"""

from __future__ import annotations

from collections.abc import Callable

from PySide6.QtCore import Qt, QThread, Signal
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QDialog,
    QHBoxLayout,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QVBoxLayout,
)

from slideguard.planning.manual_split import SplitPlan, SplitPoint, preview

FIRST_COLOR = QColor("#1F3B63")  # 앞 쪽 문단 배경
SECOND_COLOR = QColor("#3D2A10")  # 뒤 쪽 문단 배경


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
    """'앞 쪽 4줄·62자 / 뒤 쪽 3줄·55자 (기준 6줄·100자)' 같은 안내 문장."""
    limits = plan.limits
    text = (
        f"앞 쪽 {point.first_lines}줄·{point.first_chars}자  /  "
        f"뒤 쪽 {point.second_lines}줄·{point.second_chars}자  "
        f"(기준 {limits.max_lines}줄·{limits.max_chars}자, 예상치)"
    )
    if point.fits:
        return text + "\n두 쪽 모두 기준 안에 들어옵니다."
    over = []
    if point.first_lines > limits.max_lines or point.first_chars > limits.max_chars:
        over.append("앞 쪽")
    if point.second_lines > limits.max_lines or point.second_chars > limits.max_chars:
        over.append("뒤 쪽")
    return text + f"\n{'·'.join(over)}은 아직 기준을 넘습니다. 나눈 뒤 그 쪽을 한 번 더 나눌 수 있습니다."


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

        self.setWindowTitle(f"쪽 나누기 · 슬라이드 {plan.slide}")
        self.setMinimumWidth(520)

        layout = QVBoxLayout(self)
        guide = QLabel(
            f"‘{plan.shape_name}’ 상자에서 <b>다음 쪽에서 시작할 문단</b>을 고르세요.<br>"
            "제목·그림·다른 상자는 두 쪽 모두에 그대로 남고, 뒤 쪽 글은 같은 자리에서 시작합니다."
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
    def selected_index(self) -> int | None:
        item = self.list.currentItem()
        if item is None:
            return None
        index = int(item.data(Qt.ItemDataRole.UserRole))
        return index if index in self.points else None

    def _refresh_rows(self):
        """선택 위치 기준으로 각 문단 앞에 [앞 쪽]/[뒤 쪽] 표시를 붙인다."""
        chosen = self.selected_index()
        for row in range(self.list.count()):
            item = self.list.item(row)
            paragraph = self.plan.paragraphs[row]
            text = preview(paragraph.text) or "(빈 줄)"
            if chosen is None:
                side, color = "", None
            elif paragraph.index < chosen:
                side, color = "[앞 쪽] ", FIRST_COLOR
            else:
                side, color = "[뒤 쪽] ", SECOND_COLOR
            point = self.points.get(paragraph.index)
            mark = "  ★추천" if point is not None and point.recommended else ""
            cut = "✂ " if paragraph.index == chosen else "   "
            item.setText(f"{cut}{side}{text}{mark}")
            if color is not None:
                item.setBackground(color)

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
            self._run(lambda: self.on_split(index), "슬라이드를 나누는 중…")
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
                f"슬라이드 {slide}을 {slide}쪽·{slide + 1}쪽 두 장으로 나눴습니다.\n"
                "PowerPoint에서 저장하면 나눈 결과로 다시 검사합니다. 마음에 들지 않으면 되돌릴 수 있습니다."
            )
            self.action_button.setText("나누기 되돌리기")
            self.action_button.setEnabled(True)
            self.split_finished.emit(slide + 1)
        else:
            self.state = "undone"
            self.summary.setText("나누기 전으로 되돌렸습니다. 저장하면 다시 검사합니다.")
            self.action_button.setEnabled(False)
            self.undo_finished.emit(slide)

    def closeEvent(self, event):
        if self.job is not None:  # PowerPoint 작업 중에는 닫지 않는다
            event.ignore()
            return
        super().closeEvent(event)
