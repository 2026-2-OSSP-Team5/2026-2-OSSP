import shutil
from dataclasses import replace
from pathlib import Path
from threading import Event
from types import SimpleNamespace

import pytest
from PySide6.QtCore import QItemSelectionModel, QPoint, QRect, Qt
from PySide6.QtGui import QColor, QPixmap
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication

from slideguard.adapters.powerpoint.patcher import ApplyResult
from slideguard.adapters.storage.sqlite import WorkspaceSettings
from slideguard.bootstrap import build_analyzer
from slideguard.domain.models import (
    AnalysisReport,
    Box,
    ChangeProposal,
    DeckSnapshot,
    Finding,
    Shape,
    TextRun,
)
from slideguard.domain.policy import AnalysisPolicy
from slideguard.planning.bindings import TeamBindings
from slideguard.ui import desktop, overlay, slide_lens


@pytest.fixture(scope="module")
def application():
    return QApplication.instance() or QApplication([])


@pytest.fixture(autouse=True)
def isolated_startup_settings(monkeypatch):
    monkeypatch.setattr(overlay.startup, "is_enabled", lambda: False)
    monkeypatch.setattr(
        overlay.startup, "set_enabled", lambda _value: pytest.fail("Unexpected Windows startup registration")
    )


@pytest.fixture(autouse=True)
def no_real_input(monkeypatch):
    # PowerPoint 조회는 사용자 입력이 있을 때만 한다(slide_lens.InputActivity).
    # 이 파일의 테스트는 입력 없이 poll_powerpoint()만 반복하므로, 테스트를 돌리는 PC의 실제
    # 마우스·키보드 상태(CI 서버는 입력이 전혀 없음)에 결과가 좌우되지 않게 "입력 정보 없음"으로 둔다.
    # 입력에 따른 동작 자체는 test_slide_lens.py에서 가짜 입력으로 따로 확인한다.
    monkeypatch.setattr(slide_lens, "last_input", lambda: None)


def _report(path: Path, source_sha256: str) -> AnalysisReport:
    return AnalysisReport(
        deck=DeckSnapshot(
            source_path=str(path),
            source_sha256=source_sha256,
            slide_count=1,
            width_pt=960,
            height_pt=540,
        ),
        findings=[
            Finding(
                id="typography:1:2",
                rule_id="typography.font_size",
                shape_key="1:2",
                severity="unknown",
                message="글자 크기를 판정할 수 없습니다.",
                measured=None,
                expected="14 pt 이상",
                evidence="측정 정보가 없습니다.",
            )
        ],
        executed_rules=("typography",),
        status="analyzed",
    )


def _proposal_report(path: Path, source_sha256: str) -> AnalysisReport:
    warning = Finding(
        id="typography:1:2",
        rule_id="typography",
        shape_key="1:2",
        severity="warning",
        message="글자가 작습니다.",
        measured=10.0,
        expected=14.0,
        evidence="10pt < 14pt",
    )
    review = Finding(
        id="layout.margin:1:3",
        rule_id="layout.margin",
        shape_key="1:3",
        severity="review",
        message="안전 여백을 확인하세요.",
        measured=10.0,
        expected=27.0,
        evidence="여백 확인 필요",
    )
    unknown = Finding(
        id="contrast:1:4",
        rule_id="contrast",
        shape_key="1:4",
        severity="unknown",
        message="명암비를 판정할 수 없습니다.",
        measured=None,
        expected=None,
        evidence="배경색 확인 불가",
    )
    return AnalysisReport(
        deck=DeckSnapshot(str(path), source_sha256, 1, 960, 540),
        findings=[warning, review, unknown],
        proposals=[
            ChangeProposal(
                "font.size@1:2#bundle-a",
                warning.id,
                "1:2",
                "font.size",
                10.0,
                14.0,
                0.1,
            ),
            ChangeProposal(
                "shape.height@1:2#bundle-a",
                warning.id,
                "1:2",
                "shape.height",
                40.0,
                50.0,
                0.1,
            ),
            ChangeProposal(
                "shape.position@1:3",
                review.id,
                "1:3",
                "shape.position",
                (10.0, 10.0),
                (27.0, 27.0),
                0.1,
            ),
        ],
        executed_rules=("typography", "layout", "contrast"),
        status="analyzed",
    )


def test_collapsed_overlay_counts_only_actionable_proposals(application, tmp_path):
    path = tmp_path / "deck.pptx"
    path.write_bytes(b"deck")
    widget = overlay.OverlayWidget()
    try:
        widget.set_target(overlay.PowerPointWindow(1, QRect(0, 0, 1200, 800), "deck.pptx - PowerPoint"))
        widget.show_report(_report(path, overlay._sha256(path)))
        application.processEvents()

        assert widget.collapsed is True
        assert widget.size().width() == 58
        assert widget.size().height() == 58
        assert widget.count_badge.text() == ""
        assert widget.count_badge.isVisible() is False
        assert widget.findings_table.rowCount() == 1
        assert widget.apply_button.isEnabled() is False
        widget.show_report(_proposal_report(path, overlay._sha256(path)))
        assert widget.count_badge.text() == "3"
        assert widget.count_badge.isVisible() is True
        assert widget.testAttribute(Qt.WidgetAttribute.WA_TranslucentBackground) is False
        assert widget.mask().isEmpty() is False
        assert isinstance(widget.shield_button, overlay.ShieldButton)
        assert widget.shield_button.text() == ""
    finally:
        widget.close()


def test_only_one_desktop_instance_can_hold_the_user_lock(tmp_path):
    lock_path = tmp_path / "slideguard-instance.lock"
    first = desktop._acquire_instance_lock(lock_path)
    assert first is not None
    try:
        assert desktop._acquire_instance_lock(lock_path) is None
    finally:
        first.unlock()

    next_instance = desktop._acquire_instance_lock(lock_path)
    assert next_instance is not None
    next_instance.unlock()


def test_start_overlay_reuses_the_existing_controller(monkeypatch):
    connections = []
    controller = SimpleNamespace(stop=lambda: None)
    application = SimpleNamespace(
        setQuitOnLastWindowClosed=lambda value: connections.append(("quit", value)),
        aboutToQuit=SimpleNamespace(connect=lambda callback: connections.append(("connect", callback))),
    )
    creations = []
    monkeypatch.setattr(
        overlay,
        "OverlayController",
        lambda: creations.append(True) or controller,
    )

    assert overlay.start_overlay(application) is controller
    assert overlay.start_overlay(application) is controller
    assert creations == [True]
    assert connections == [("quit", False), ("connect", controller.stop)]


def test_exit_button_emits_exit_request(application):
    widget = overlay.OverlayWidget()
    requests = []
    widget.exit_requested.connect(lambda: requests.append(True))
    try:
        widget.set_collapsed(False)
        widget.exit_button.click()

        assert requests == [True]
        assert widget.exit_button.text() == "종료"
        assert widget.exit_button.objectName() == "exit"
    finally:
        widget.close()


def test_collapsing_visible_overlay_keeps_one_visible_window(application, monkeypatch):
    widget = overlay.OverlayWidget()
    target = overlay.PowerPointWindow(1, QRect(0, 0, 1200, 800), "deck.pptx - PowerPoint")
    try:
        widget.set_target(target)
        application.processEvents()

        widget.set_collapsed(False)
        application.processEvents()

        assert widget.isVisible() is True
        assert widget.collapsed is False
        assert widget.testAttribute(Qt.WidgetAttribute.WA_ShowWithoutActivating) is False
        assert widget.mask().isEmpty() is True
        assert widget.geometry().left() == overlay.PANEL_SIDE_PADDING
        assert widget.geometry().top() == 32
        assert widget.geometry().width() == 1120
        assert widget.geometry().height() <= overlay.PANEL_HEIGHT

        geometry_calls = []
        monkeypatch.setattr(widget, "setGeometry", lambda *_args: geometry_calls.append(True))
        widget._apply_geometry()
        assert geometry_calls == []
    finally:
        widget.close()


def test_expanded_overlay_uses_real_minimum_height_and_stays_on_screen(application):
    widget = overlay.OverlayWidget()
    available = QRect(0, 0, 1920, 1040)
    target = overlay.PowerPointWindow(
        1,
        QRect(374, 626, 1146, 440),
        "deck.pptx - PowerPoint",
        screen_rect=QRect(0, 0, 1920, 1080),
        available_rect=available,
    )
    try:
        widget.set_target(target)
        widget.set_collapsed(False)
        application.processEvents()

        geometry = widget.geometry()
        assert geometry.height() <= overlay.PANEL_HEIGHT
        assert geometry.left() >= available.left()
        assert geometry.top() >= available.top()
        assert geometry.right() <= available.right()
        assert geometry.bottom() <= available.bottom()
    finally:
        widget.close()


def test_compact_overlay_keeps_populated_actions_visible_and_proposals_scrollable(application, tmp_path):
    widget = overlay.OverlayWidget()
    try:
        widget.set_target(overlay.PowerPointWindow(1, QRect(0, 0, 1440, 900), "deck.pptx - PowerPoint"))
        widget.set_collapsed(False)
        report = _proposal_report(tmp_path / "deck.pptx", "source-hash")
        report.proposals.extend(replace(report.proposals[0], id=f"scroll-row-{index}") for index in range(20))
        widget.show_report(report)
        for row in range(widget.findings_table.rowCount()):
            widget.findings_table.setCurrentCell(row, 0)
            application.processEvents()
            widget._apply_geometry()
            application.processEvents()

            assert widget.geometry().height() < 300
            for control in (
                widget.detail_scroll,
                widget.locate_button,
                widget.lock_button,
                widget.apply_all_button,
                widget.apply_all_recommended_button,
                widget.apply_button,
            ):
                bounds = QRect(control.mapTo(widget.expanded_page, QPoint(0, 0)), control.size())
                assert control.isVisible()
                assert widget.expanded_page.rect().contains(bounds)

        # Guidance now includes the actual changes; long text belongs inside
        # the scroll viewport, while action buttons remain outside and visible.
        widget.findings_table.setCurrentCell(0, 0)
        application.processEvents()
        application.processEvents()
        scroll = widget.detail_scroll.verticalScrollBar()
        assert scroll.maximum() > 0
        scroll.setValue(scroll.maximum())
        application.processEvents()
        assert (
            widget.detail_evidence.mapTo(
                widget.detail_scroll.viewport(), QPoint(0, widget.detail_evidence.height())
            ).y()
            <= widget.detail_scroll.viewport().height()
        )
        proposals = widget.proposals_list
        assert proposals.verticalScrollBar().maximum() > 0
        last_item = proposals.item(proposals.count() - 1)
        proposals.scrollToItem(last_item)
        application.processEvents()
        assert proposals.viewport().rect().contains(proposals.visualItemRect(last_item))
    finally:
        widget.close()


def test_floating_shield_paint_is_centered_in_its_round_window(application):
    widget = overlay.OverlayWidget()
    try:
        widget.set_target(overlay.PowerPointWindow(1, QRect(10, 20, 1200, 800), "deck.pptx - PowerPoint"))
        application.processEvents()
        button = widget.shield_button
        assert widget.geometry().top() == 78
        assert widget.testAttribute(Qt.WidgetAttribute.WA_ShowWithoutActivating) is True
        assert button.geometry() == widget.rect()
        assert widget.count_badge.testAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)
        rendered = button.grab().toImage()
        width, height = rendered.width(), rendered.height()
        shield_pixels = []
        for y in range(height // 5, height * 4 // 5):
            for x in range(width // 5, width * 4 // 5):
                color = rendered.pixelColor(x, y)
                if color.red() < 80 and color.green() < 140 and color.blue() > 150:
                    shield_pixels.append((x, y))
        assert shield_pixels
        xs, ys = zip(*shield_pixels, strict=True)
        assert abs(min(xs) + max(xs) - (width - 1)) <= 2
        assert abs(min(ys) + max(ys) - (height - 1)) <= 2
    finally:
        widget.close()


def test_floating_shield_drag_clamps_and_stays_in_place_after_click_and_window_move(application):
    widget = overlay.OverlayWidget()
    target = overlay.PowerPointWindow(1, QRect(100, 100, 600, 500), "deck.pptx - PowerPoint")
    try:
        widget.set_target(target)
        button = widget.shield_button
        center = button.rect().center()
        original = widget.pos()

        QTest.mousePress(button, Qt.MouseButton.LeftButton, pos=center)
        QTest.mouseMove(button, center + QPoint(-100, 90))
        QTest.mouseRelease(button, Qt.MouseButton.LeftButton, pos=center)
        assert widget.collapsed
        assert widget.pos() == original + QPoint(-100, 90)

        moved = overlay.PowerPointWindow(1, target.rect.translated(50, 40), target.title)
        widget.set_target(moved)
        assert widget.pos() == original + QPoint(-50, 130)
        QTest.mouseClick(button, Qt.MouseButton.LeftButton, pos=center)
        assert not widget.collapsed
        widget.collapse_button.click()
        assert widget.pos() == original + QPoint(-50, 130)

        QTest.mousePress(button, Qt.MouseButton.LeftButton, pos=center)
        QTest.mouseMove(button, center - QPoint(900, 900))
        QTest.mouseRelease(button, Qt.MouseButton.LeftButton, pos=center)
        assert widget.collapsed
        assert widget.pos() == moved.rect.topLeft()
        assert moved.rect.contains(widget.geometry())
    finally:
        widget.close()


def test_save_dialog_owner_keeps_the_overlay_attached():
    parents = {1: 0, 2: 1, 3: 2, 4: 0}
    windows = SimpleNamespace(
        IsWindow=lambda hwnd: hwnd in parents, GetWindow=lambda hwnd, _flag: parents[hwnd]
    )
    assert overlay.PowerPointTracker._owns_foreground(3, {1}, windows, 4)
    assert not overlay.PowerPointTracker._owns_foreground(4, {1}, windows, 4)


def test_powerpoint_physical_rect_is_mapped_to_qt_monitor_coordinates():
    rect = overlay._to_qt_rect(
        (2560, 709, 4480, 1789),
        (2560, 709, 4480, 1789),
        QRect(2560, 709, 1536, 864),
    )

    assert rect == QRect(2560, 709, 1536, 864)


def test_proposal_selection_by_severity_and_bundle(application, tmp_path):
    source = tmp_path / "deck.pptx"
    source.write_bytes(b"deck")
    report = _proposal_report(source, overlay._sha256(source))
    widget = overlay.OverlayWidget()
    try:
        widget.show_report(report, {report.findings[2].id: "측정값이 없어 제안을 만들지 않았습니다."})
        warning, review = widget.select_warning_button, widget.select_review_button
        assert warning.property("selected") is False and review.property("selected") is False
        warning.click()

        assert set(widget.selected_proposal_ids()) == {
            "font.size@1:2#bundle-a",
            "shape.height@1:2#bundle-a",
        }
        assert widget.selected_count_label.text() == "선택 2건"
        assert warning.property("selected") is True and review.property("selected") is False

        widget.proposal_items["font.size@1:2#bundle-a"].setSelected(False)
        assert widget.selected_proposal_ids() == ()
        assert warning.property("selected") is False

        review.click()
        assert widget.selected_proposal_ids() == ("shape.position@1:3",)
        assert review.property("selected") is True
        warning.click()
        assert review.property("selected") is True and warning.property("selected") is True
        requests = []
        widget.apply_requested.connect(lambda: requests.append(widget.selected_proposal_ids()))
        widget.proposals_list.setCurrentItem(
            widget.proposal_items["shape.position@1:3"], QItemSelectionModel.SelectionFlag.NoUpdate
        )
        selected = widget.selected_proposal_ids()
        widget.apply_button.click()
        assert len(selected) == 3
        assert requests == [selected]
        assert widget.selected_proposal_ids() == selected
        first_item = widget.proposals_list.item(0)
        assert widget.proposals_list.itemWidget(first_item) is None
        assert (
            widget.proposals_list.verticalScrollMode() == overlay.QAbstractItemView.ScrollMode.ScrollPerPixel
        )
        widget.clear_proposals()
        assert widget.apply_button.isEnabled() is False
        assert warning.property("selected") is False and review.property("selected") is False

        widget.select_severity("warning")
        assert widget.apply_button.isEnabled() is True
        widget.show_detected(source)
        assert widget.manual_button.isEnabled() is False
        assert widget.apply_button.isEnabled() is False

        widget.show_report(report)
        assert widget.manual_button.isEnabled() is True
        assert widget.apply_button.isEnabled() is False
    finally:
        widget.close()


def test_severity_buttons_toggle_each_category_without_clearing_the_other(application, tmp_path):
    widget = overlay.OverlayWidget()
    try:
        widget.show_report(_proposal_report(tmp_path / "deck.pptx", "hash"))
        warning, review = widget.select_warning_button, widget.select_review_button
        warning.click()
        assert warning.isChecked() and len(widget.selected_proposal_ids()) == 2
        warning.click()
        assert not warning.isChecked() and widget.selected_proposal_ids() == ()
        review.click()
        warning.click()
        assert review.isChecked() and warning.isChecked()
        warning.click()
        assert widget.selected_proposal_ids() == ("shape.position@1:3",)
        assert review.isChecked() and not warning.isChecked()
        review.click()
        assert widget.selected_proposal_ids() == () and not review.isChecked()
    finally:
        widget.close()


def test_whole_proposal_row_and_keyboard_toggle_without_checkbox(application, tmp_path):
    widget = overlay.OverlayWidget()
    events = []
    widget.proposal_user_toggled.connect(lambda ids, checked: events.append((set(ids), checked)))
    try:
        widget.set_target(overlay.PowerPointWindow(0, QRect(0, 0, 1440, 900), "deck.pptx"))
        widget.set_collapsed(False)
        widget.show_report(_proposal_report(tmp_path / "deck.pptx", "hash"))
        application.processEvents()
        listing = widget.proposals_list
        first = widget.proposal_items["font.size@1:2#bundle-a"]
        assert not first.flags() & Qt.ItemFlag.ItemIsUserCheckable
        assert first.data(Qt.ItemDataRole.CheckStateRole) is None
        row = listing.visualItemRect(first)
        # Click well away from the old indicator, including the empty row end.
        point = QPoint(row.right() - 5, row.center().y())
        QTest.mouseClick(listing.viewport(), Qt.MouseButton.LeftButton, pos=point)
        selected = set(widget.selected_proposal_ids())
        assert selected == {"font.size@1:2#bundle-a", "shape.height@1:2#bundle-a"}
        assert first.isSelected() and events == [(selected, True)]
        QTest.mouseClick(listing.viewport(), Qt.MouseButton.LeftButton, pos=point)
        assert widget.selected_proposal_ids() == () and events[-1] == (selected, False)
        listing.setCurrentItem(first, QItemSelectionModel.SelectionFlag.NoUpdate)
        QTest.keyClick(listing, Qt.Key.Key_Space)
        assert set(widget.selected_proposal_ids()) == selected
        QTest.keyClick(listing, Qt.Key.Key_Space)
        assert widget.selected_proposal_ids() == ()
    finally:
        widget.close()


def test_details_get_more_width_and_wrap_long_titles(application, tmp_path):
    widget = overlay.OverlayWidget()
    try:
        widget.set_target(overlay.PowerPointWindow(0, QRect(0, 0, 1440, 900), "deck.pptx"))
        widget.set_collapsed(False)
        widget.show_report(_proposal_report(tmp_path / "deck.pptx", "hash"))
        widget.detail_title.setText("이 슬라이드의 글자와 배경을 함께 확인해야 합니다. " * 5)
        application.processEvents()
        assert widget.findings_table.width() <= 210
        assert widget.detail_scroll.parentWidget().width() > widget.findings_table.width() * 2
        assert widget.detail_title.wordWrap()
        assert widget.detail_title.height() >= widget.detail_title.heightForWidth(widget.detail_title.width())
        assert widget.detail_scroll.horizontalScrollBar().maximum() == 0
        assert widget.detail_scroll.verticalScrollBar().maximum() > 0
        assert widget.height() <= overlay.PANEL_HEIGHT
    finally:
        widget.close()


def test_changing_finding_shows_details_from_the_top(application, tmp_path, monkeypatch):
    from slideguard.ui.finding_details import FindingExplanation

    explanation = FindingExplanation(
        "긴 검사 제목 " * 8, "판정 근거와 설명 " * 40, (), "권장 수정 내용 " * 20
    )
    monkeypatch.setattr(overlay, "describe_finding", lambda _finding: explanation)
    widget = overlay.OverlayWidget()
    try:
        widget.set_target(overlay.PowerPointWindow(0, QRect(0, 0, 1440, 900), "deck.pptx"))
        widget.set_collapsed(False)
        widget.show_report(_proposal_report(tmp_path / "deck.pptx", "hash"))
        application.processEvents()
        bar = widget.detail_scroll.verticalScrollBar()
        assert bar.maximum() > 0
        bar.setValue(bar.maximum())
        widget.findings_table.setCurrentCell(1, 0)
        application.processEvents()
        assert bar.value() == 0
    finally:
        widget.close()


def test_preview_image_always_fits_the_small_panel(application):
    label = overlay.PreviewImageLabel()
    source = QPixmap(1600, 900)
    source.fill(QColor("white"))
    label.resize(210, 135)
    label.set_source_pixmap(source)
    label.show()
    application.processEvents()
    try:
        shown = label.pixmap()
        assert shown is not None
        assert shown.width() <= label.contentsRect().width()
        assert shown.height() <= label.contentsRect().height()
        assert shown.width() / shown.height() == pytest.approx(16 / 9, rel=0.02)
        assert label.sizePolicy().horizontalPolicy() == overlay.QSizePolicy.Policy.Ignored
    finally:
        label.close()


def test_completed_report_defaults_preview_to_after_tab(application, tmp_path):
    source = tmp_path / "deck.pptx"
    source.write_bytes(b"deck")
    widget = overlay.OverlayWidget()
    try:
        widget.preview_tabs.setCurrentIndex(0)
        widget.show_report(_proposal_report(source, overlay._sha256(source)))

        assert widget.preview_tabs.tabText(widget.preview_tabs.currentIndex()) == "적용 후"
        assert "QTabBar::tab:selected" in widget.styleSheet()
        assert "#e7f0ff" in widget.styleSheet()
    finally:
        widget.close()


def test_proposal_actions_use_header_and_right_rail_to_leave_list_space(application, tmp_path):
    widget = overlay.OverlayWidget()
    try:
        actions = (widget.apply_button, widget.apply_all_button, widget.apply_all_recommended_button)
        assert [button.text() for button in actions] == [
            "선택 적용",
            "최소안 적용",
            "권장안 적용",
        ]
        proposal = widget.apply_button.parentWidget()
        assert proposal.objectName() == "proposal"
        assert all(button.parentWidget() is proposal for button in actions)
        widget.set_target(overlay.PowerPointWindow(0, QRect(0, 0, 1440, 900), "deck.pptx"))
        widget.set_collapsed(False)
        widget.show_report(_proposal_report(tmp_path / "deck.pptx", "hash"))
        application.processEvents()
        listing = QRect(widget.proposals_list.mapTo(proposal, QPoint()), widget.proposals_list.size())
        assert widget.proposals_list.viewport().height() >= 80
        assert widget.proposals_list.viewport().height() >= 3 * widget.proposals_list.sizeHintForRow(0)
        assert widget.proposals_list.horizontalScrollBarPolicy() == Qt.ScrollBarPolicy.ScrollBarAlwaysOff
        for button in actions:
            assert button.mapTo(proposal, QPoint()).x() > listing.right()
        for button in (widget.select_warning_button, widget.select_review_button):
            assert button.mapTo(proposal, QPoint()).y() < listing.top()
        assert all(button.text() != "선택 해제" for button in proposal.findChildren(overlay.QPushButton))
        assert widget.expanded_page.layout().count() == 2
        assert widget.selected_count_label.parentWidget() is proposal
        assert widget.apply_button.objectName() == "primary"
    finally:
        widget.close()


def test_copy_apply_success_uses_compact_result_popup(application, tmp_path, monkeypatch):
    settings = _SettingsRepository(tmp_path)
    collection = _Collection()
    shown = []
    monkeypatch.setattr(overlay, "build_workspace_settings_repository", lambda: settings)
    monkeypatch.setattr(
        overlay.QMessageBox,
        "exec",
        lambda box: shown.append((box.windowTitle(), box.text())),
    )
    tracker = _Tracker(overlay.PowerPointWindow(1, QRect(0, 0, 1200, 800), "deck.pptx - PowerPoint"))
    controller = overlay.OverlayController(
        tracker=tracker,
        path_provider=lambda: tmp_path / "deck.pptx",
        collection_builder=lambda *_args, **_kwargs: collection,
    )
    outcome = overlay.CopyApplyOutcome(
        output_path=tmp_path / "copy.pptx",
        selected_ids=("proposal",),
        applied_ids=("proposal",),
        rejected=(),
        warnings=(),
        slide_changes={},
    )
    try:
        controller.poll_powerpoint()
        controller._on_apply_succeeded(outcome)

        assert shown == [
            (
                "사본 저장 완료",
                f"선택한 제안을 사본에 저장했습니다.\n성공 1건 · 적용하지 못함 0건\n\n{outcome.output_path}",
            )
        ]
        assert controller._result_dialog is None
        tracker.target = None
        controller.poll_powerpoint()
        shown.clear()
        controller._on_apply_succeeded(outcome)
        assert not shown
    finally:
        controller.stop()
        controller.settings_dialog.close()
        controller.overlay.close()


def test_current_b_finding_is_connected_to_c_proposal_planner(tmp_path):
    source = tmp_path / "deck.pptx"
    source.write_bytes(b"deck")
    deck = DeckSnapshot(
        source_path=str(source),
        source_sha256=overlay._sha256(source),
        slide_count=1,
        width_pt=960,
        height_pt=540,
        shapes=(
            Shape(
                slide_number=1,
                shape_id=2,
                name="Body",
                box=Box(100, 100, 400, 100),
                text="small text",
                runs=(TextRun("small text", font_size_pt=10, color=(0, 0, 0)),),
                background=(255, 255, 255),
                supported=True,
            ),
        ),
    )
    analyzer = build_analyzer()
    report = AnalysisReport(deck=deck)
    for rule in analyzer.rules:
        report.findings.extend(rule.evaluate(deck, AnalysisPolicy()))

    report.proposals = analyzer.planner.propose(report, AnalysisPolicy())

    typography = [item for item in report.findings if item.rule_id == "typography"]
    assert any(item.severity == "warning" and item.measured == 10 for item in typography)
    proposal = next(item for item in report.proposals if item.property == "font.size")
    assert proposal.shape_key == "1:2"
    assert proposal.before == 10
    assert proposal.after == 14


def test_selection_conflicts_detect_alternatives_and_partial_bundles(tmp_path):
    source = tmp_path / "deck.pptx"
    source.write_bytes(b"deck")
    report = _proposal_report(source, overlay._sha256(source))
    alternative = ChangeProposal(
        "font.size@1:2#alternative",
        report.findings[0].id,
        "1:2",
        "font.size",
        10.0,
        18.0,
        0.2,
    )
    report.proposals.append(alternative)

    conflicts = overlay._selection_conflicts(
        report,
        [report.proposals[0], alternative],
    )

    assert any("함께 적용" in message for message in conflicts)
    assert any("서로 다른 글자 크기" in message for message in conflicts)
    assert all("#alternative" not in message for message in conflicts)


class _SettingsRepository:
    def __init__(self, workspace: Path):
        self.settings = WorkspaceSettings(workspace, False, "presentation")

    def load(self):
        return self.settings

    def save(self, workspace, recursive, purpose=None, *, policy=None, document=None):
        purpose = policy.purpose.value if policy is not None else purpose
        self.settings = WorkspaceSettings(workspace, recursive, purpose or self.settings.purpose)


class _Collector:
    def __init__(self):
        self.requests = []

    def request(self, path):
        self.requests.append(path)


class _Collection:
    def __init__(self):
        self.collector = _Collector()
        self.started = False
        self.stopped = False

    def start(self):
        self.started = True

    def stop(self, *, wait=True):
        self.stopped = True


class _Tracker:
    def __init__(self, target):
        self.target = target

    def poll(self, _owned_hwnds):
        return self.target


@pytest.mark.parametrize("recursive", [False, True])
def test_shield_follows_only_presentations_in_tracked_scope(application, tmp_path, monkeypatch, recursive):
    settings = _SettingsRepository(tmp_path)
    settings.settings = WorkspaceSettings(tmp_path, recursive)
    monkeypatch.setattr(overlay, "build_workspace_settings_repository", lambda: settings)
    monkeypatch.setattr(
        overlay, "build_report_repository", lambda: SimpleNamespace(find_successful=lambda *_args: None)
    )
    tracker = _Tracker(None)
    current = {"path": None}
    controller = overlay.OverlayController(
        tracker=tracker,
        path_provider=lambda: current["path"],
        collection_builder=lambda *_args, **_kwargs: _Collection(),
    )
    try:
        cases = [
            (tmp_path / "deck.pptx", True),
            (tmp_path.parent / "outside.pptx", False),
            (None, False),
            (tmp_path / "sub" / "nested.pptx", recursive),
            (tmp_path / "deck.pptx", True),
        ]
        for index, (path, visible) in enumerate(cases):
            tracker.target = overlay.PowerPointWindow(index + 1, QRect(0, 0, 1200, 800), str(path))
            current["path"] = path
            controller.poll_powerpoint()
            assert controller.overlay.isVisible() is visible
        tracker.target = None
        controller.poll_powerpoint()
        assert not controller.overlay.isVisible()
    finally:
        controller.stop()
        controller.settings_dialog.close()
        controller.overlay.close()


@pytest.mark.parametrize("initial", [False, True])
def test_settings_save_changes_logon_registration(application, tmp_path, monkeypatch, initial):
    monkeypatch.setattr(overlay, "build_workspace_settings_repository", lambda: _SettingsRepository(tmp_path))
    monkeypatch.setattr(overlay.startup, "is_enabled", lambda: initial)
    registrations = []
    monkeypatch.setattr(overlay.startup, "set_enabled", registrations.append)
    dialog = overlay.SettingsDialog(path_provider=lambda: None)
    try:
        assert dialog.start_on_login.isChecked() is initial
        dialog.start_on_login.setChecked(not initial)
        assert not registrations
        dialog.save()
        assert registrations == [not initial]
        assert dialog.result() == dialog.DialogCode.Accepted
    finally:
        dialog.close()


def test_same_title_save_as_updates_shield_scope(application, tmp_path, monkeypatch):
    monkeypatch.setattr(overlay, "build_workspace_settings_repository", lambda: _SettingsRepository(tmp_path))
    monkeypatch.setattr(
        overlay, "build_report_repository", lambda: SimpleNamespace(find_successful=lambda *_args: None)
    )
    current = {"path": tmp_path / "deck.pptx", "time": 1.0}
    monkeypatch.setattr(overlay, "monotonic", lambda: current["time"])
    target = overlay.PowerPointWindow(1, QRect(0, 0, 1200, 800), "deck.pptx - PowerPoint")
    controller = overlay.OverlayController(
        tracker=_Tracker(target),
        path_provider=lambda: current["path"],
        collection_builder=lambda *_args, **_kwargs: _Collection(),
    )
    try:
        controller.poll_powerpoint()
        assert controller.overlay.isVisible()
        current.update(path=tmp_path.parent / "deck.pptx", time=2.1)
        controller.poll_powerpoint()
        assert not controller.overlay.isVisible()
        current.update(path=tmp_path / "deck.pptx", time=3.2)
        controller.poll_powerpoint()
        assert controller.overlay.isVisible()
    finally:
        controller.stop()
        controller.settings_dialog.close()
        controller.overlay.close()


def test_manual_and_saved_analysis_share_collection_and_stale_result_is_rejected(
    application, tmp_path, monkeypatch
):
    active = tmp_path / "active.pptx"
    other = tmp_path / "other.pptx"
    active.write_bytes(b"active")
    other.write_bytes(b"other")
    settings = _SettingsRepository(tmp_path)
    collection = _Collection()
    callbacks = {}

    def build_collection(_folder, on_snapshot, **kwargs):
        callbacks["snapshot"] = on_snapshot
        callbacks.update(kwargs)
        return collection

    current = {"path": active}
    monkeypatch.setattr(overlay, "build_workspace_settings_repository", lambda: settings)
    tracker = _Tracker(overlay.PowerPointWindow(1, QRect(0, 0, 1200, 800), "active.pptx - PowerPoint"))
    controller = overlay.OverlayController(
        tracker=tracker,
        path_provider=lambda: current["path"],
        collection_builder=build_collection,
    )
    try:
        controller.poll_powerpoint()
        controller.request_manual()
        assert collection.started is True
        assert collection.collector.requests == [active]
        assert callbacks["on_detected"] is not None
        assert controller.overlay.manual_button.isEnabled() is False

        current["path"] = other
        controller._on_completed(_report(active, overlay._sha256(active)))
        assert controller.overlay._report is None

        current["path"] = active
        controller._on_completed(_report(active, overlay._sha256(active)))
        application.processEvents()
        assert controller.overlay._report is not None
        assert controller.overlay.findings_table.rowCount() == 1
        assert controller.overlay.manual_button.isEnabled() is True
    finally:
        controller.stop()
        controller.settings_dialog.close()
        controller.overlay.close()


def test_changed_file_revision_cannot_replace_current_result(application, tmp_path, monkeypatch):
    active = tmp_path / "active.pptx"
    active.write_bytes(b"before")
    settings = _SettingsRepository(tmp_path)
    collection = _Collection()
    monkeypatch.setattr(overlay, "build_workspace_settings_repository", lambda: settings)
    controller = overlay.OverlayController(
        tracker=_Tracker(None),
        path_provider=lambda: active,
        collection_builder=lambda *_args, **_kwargs: collection,
    )
    try:
        report = _report(active, overlay._sha256(active))
        active.write_bytes(b"after")
        controller._on_completed(report)
        application.processEvents()
        assert controller.overlay._report is None
    finally:
        controller.stop()
        controller.settings_dialog.close()
        controller.overlay.close()


def test_settings_dialog_persists_workspace_recursion_and_supported_purpose(
    application, tmp_path, monkeypatch
):
    workspace = tmp_path / "presentations"
    workspace.mkdir()
    repository = _SettingsRepository(workspace)
    monkeypatch.setattr(overlay, "build_workspace_settings_repository", lambda: repository)
    dialog = overlay.SettingsDialog()
    saved = []
    dialog.settings_saved.connect(lambda: saved.append(True))
    try:
        dialog.folder_edit.setText(str(workspace))
        dialog.recursive.setChecked(True)
        dialog.purpose.setCurrentIndex(dialog.purpose.findData("lecture"))

        dialog.save()
        application.processEvents()

        assert repository.load() == WorkspaceSettings(workspace, True, "lecture")
        assert saved == [True]
    finally:
        dialog.close()


def test_settings_dialog_stays_above_overlay_and_tracker_does_not_reshow_visible_overlay(
    application, tmp_path, monkeypatch
):
    workspace = tmp_path / "presentations"
    workspace.mkdir()
    repository = _SettingsRepository(workspace)
    monkeypatch.setattr(overlay, "build_workspace_settings_repository", lambda: repository)
    widget = overlay.OverlayWidget()
    dialog = overlay.SettingsDialog(widget)
    target = overlay.PowerPointWindow(1, QRect(0, 0, 1200, 800), "deck.pptx - PowerPoint")
    try:
        assert dialog.parentWidget() is widget
        assert not (dialog.windowFlags() & Qt.WindowType.WindowStaysOnTopHint)
        assert not (widget.windowFlags() & Qt.WindowType.WindowStaysOnTopHint)

        widget.set_target(target)
        application.processEvents()
        show_calls = []
        geometry_calls = []
        monkeypatch.setattr(widget, "show", lambda: show_calls.append(True))
        monkeypatch.setattr(widget, "setGeometry", lambda *_args: geometry_calls.append(True))

        widget.set_target(target)

        assert show_calls == []
        assert geometry_calls == []
    finally:
        dialog.close()
        widget.close()


def test_powerpoint_settings_hide_outside_powerpoint_and_restore_draft(application, tmp_path, monkeypatch):
    monkeypatch.setattr(overlay, "build_workspace_settings_repository", lambda: _SettingsRepository(tmp_path))
    target = overlay.PowerPointWindow(1, QRect(0, 0, 1200, 800), "deck.pptx - PowerPoint")
    tracker = _Tracker(target)
    controller = overlay.OverlayController(
        tracker=tracker,
        path_provider=lambda: tmp_path / "deck.pptx",
        collection_builder=lambda *_args, **_kwargs: _Collection(),
    )
    dialog = controller.settings_dialog
    try:
        controller.poll_powerpoint()
        controller.show_settings()
        dialog.threshold_fields["minimum_font"].setText("18")
        assert dialog.isVisible()

        tracker.target = None
        controller.poll_powerpoint()
        assert not controller.overlay.isVisible()
        assert not dialog.isVisible()

        tracker.target = target
        controller.poll_powerpoint()
        assert controller.overlay.isVisible()
        assert dialog.isVisible()
        assert dialog.threshold_fields["minimum_font"].text() == "18"
    finally:
        controller.stop()
        dialog.close()
        controller.overlay.close()


def test_clicking_finding_navigates_without_a_box_or_collapsing(application, tmp_path, monkeypatch):
    path = tmp_path / "deck.pptx"
    target = overlay.PowerPointWindow(1, QRect(0, 0, 1200, 800), "deck.pptx - PowerPoint")
    monkeypatch.setattr(overlay, "build_workspace_settings_repository", lambda: _SettingsRepository(tmp_path))
    calls = []
    controller = overlay.OverlayController(
        tracker=_Tracker(target),
        path_provider=lambda: path,
        collection_builder=lambda *_args, **_kwargs: _Collection(),
        slide_navigator=lambda *args: calls.append(args) or True,
    )
    widget = controller.overlay
    try:
        controller.poll_powerpoint()
        widget.set_collapsed(False)
        widget.show_report(_report(path, "hash"))
        assert not calls

        table = widget.findings_table
        QTest.mouseClick(
            table.viewport(), Qt.MouseButton.LeftButton, pos=table.visualItemRect(table.item(0, 0)).center()
        )
        assert calls == [(path, 1)]
        assert not widget.collapsed

        widget.mark_report_stale("검사 필요")
        table.cellClicked.emit(0, 0)
        assert calls == [(path, 1)]
    finally:
        controller.stop()
        widget.close()


class _SuccessfulPatcher:
    def __init__(self):
        self.last_result = None

    def apply_to_copy(self, report, proposal_ids, output, policy):
        del policy
        shutil.copy2(report.deck.source_path, output)
        selected = [item for item in report.proposals if item.id in proposal_ids]
        bindings = TeamBindings()
        self.last_result = ApplyResult(
            str(output),
            applied=[bindings.from_team_proposal(item) for item in selected],
        )
        return output


def test_copy_worker_applies_only_checked_proposals_and_preserves_original(tmp_path):
    source = tmp_path / "source.pptx"
    output = tmp_path / "copy.pptx"
    source.write_bytes(b"original bytes")
    report = _proposal_report(source, overlay._sha256(source))
    selected = (report.proposals[2].id,)
    outcomes = []
    failures = []
    worker = overlay.CopyApplyWorker(
        report,
        selected,
        output,
        AnalysisPolicy(),
        patcher_builder=_SuccessfulPatcher,
        preview_renderer=lambda _path, _slides: {},
    )
    worker.succeeded.connect(outcomes.append)
    worker.failed.connect(failures.append)

    worker.run()

    assert failures == []
    assert len(outcomes) == 1
    assert outcomes[0].applied_ids == selected
    assert outcomes[0].slide_changes == {1: (report.proposals[2],)}
    assert source.read_bytes() == b"original bytes"
    assert output.read_bytes() == b"original bytes"


def test_live_preview_worker_reuses_original_when_current_slide_has_no_selected_changes(tmp_path):
    source = tmp_path / "source.pptx"
    source.write_bytes(b"original bytes")
    report = _proposal_report(source, overlay._sha256(source))
    outcomes = []
    worker = overlay.LivePreviewWorker(
        7,
        report,
        (),
        1,
        AnalysisPolicy(),
        patcher_builder=lambda: pytest.fail("patcher must not run without slide changes"),
        preview_renderer=lambda _path, _slides: {1: b"original preview"},
    )
    worker.completed.connect(outcomes.append)

    worker.run()

    assert len(outcomes) == 1
    assert outcomes[0].no_changes is True
    assert outcomes[0].original == b"original preview"
    assert outcomes[0].changed == b"original preview"


def test_live_preview_worker_applies_selection_to_temporary_copy(tmp_path, monkeypatch):
    source = tmp_path / "source.pptx"
    source.write_bytes(b"original bytes")
    report = _proposal_report(source, overlay._sha256(source))
    selected = (report.proposals[2].id,)
    rendered_paths = []
    outcomes = []

    def render(path, _slides):
        rendered_paths.append(Path(path))
        return {1: b"original" if Path(path) == source else b"changed"}

    worker = overlay.LivePreviewWorker(
        8,
        report,
        selected,
        1,
        AnalysisPolicy(),
        patcher_builder=_SuccessfulPatcher,
        preview_renderer=render,
    )
    worker.completed.connect(outcomes.append)

    worker.run()

    assert outcomes[0].error is None
    assert outcomes[0].proposal_ids == selected
    assert outcomes[0].original == b"original"
    assert outcomes[0].changed == b"changed"
    assert rendered_paths[1].name == "preview.pptx"
    assert not rendered_paths[1].exists()


def test_copy_save_uses_selection_snapshot_from_button_click(application, tmp_path, monkeypatch):
    source = tmp_path / "source.pptx"
    source.write_bytes(b"original bytes")
    report = _proposal_report(source, overlay._sha256(source))
    settings = _SettingsRepository(tmp_path)
    collection = _Collection()
    captured = []
    monkeypatch.setattr(overlay, "build_workspace_settings_repository", lambda: settings)
    controller = overlay.OverlayController(
        tracker=_Tracker(None),
        path_provider=lambda: source,
        state_provider=lambda: overlay.PresentationState(source, True),
        collection_builder=lambda *_args, **_kwargs: collection,
    )
    try:
        controller.overlay.show_report(report)
        first = report.proposals[0].id
        controller.overlay.proposal_items[first].setSelected(True)
        snapshot = controller.overlay.selected_proposal_ids()

        def choose_output(*_args):
            controller.overlay.clear_proposals()
            controller.overlay.proposal_items[report.proposals[2].id].setSelected(True)
            return str(tmp_path / "saved.pptx"), ""

        monkeypatch.setattr(overlay.QFileDialog, "getSaveFileName", choose_output)
        monkeypatch.setattr(
            controller,
            "apply_to_output",
            lambda output, *, report, proposal_ids: captured.append((output, report, proposal_ids)),
        )

        controller.apply_selected()

        assert captured == [(tmp_path / "saved.pptx", report, snapshot)]
    finally:
        controller.stop()
        controller.settings_dialog.close()
        controller.overlay.close()


def test_stale_live_preview_result_cannot_replace_current_ui(application, tmp_path, monkeypatch):
    source = tmp_path / "source.pptx"
    source.write_bytes(b"original bytes")
    report = _proposal_report(source, overlay._sha256(source))
    settings = _SettingsRepository(tmp_path)
    collection = _Collection()
    monkeypatch.setattr(overlay, "build_workspace_settings_repository", lambda: settings)
    controller = overlay.OverlayController(
        tracker=_Tracker(None),
        path_provider=lambda: source,
        collection_builder=lambda *_args, **_kwargs: collection,
    )
    try:
        controller.overlay.show_report(report)
        controller._preview_token = 12
        controller.overlay.preview_status.setText("latest state")
        controller._on_preview_finished(
            overlay.LivePreviewOutcome(
                token=11,
                source_path=source,
                source_sha256=report.deck.source_sha256,
                proposal_ids=(),
                slide_number=1,
                original=b"old original",
                changed=b"old changed",
            )
        )

        assert controller.overlay.preview_status.text() == "latest state"
    finally:
        controller.stop()
        controller.settings_dialog.close()
        controller.overlay.close()


def test_preview_finishes_safely_across_repeated_toolbar_reopens(application, tmp_path, monkeypatch):
    source = tmp_path / "source.pptx"
    source.write_bytes(b"deck")
    report = _proposal_report(source, overlay._sha256(source))
    monkeypatch.setattr(overlay, "build_workspace_settings_repository", lambda: _SettingsRepository(tmp_path))
    entered, release = Event(), Event()

    def render(_path, slides):
        entered.set()
        assert release.wait(3)
        return {slides[0]: b"preview"}

    target = overlay.PowerPointWindow(1, QRect(0, 0, 1600, 920), "deck.pptx - PowerPoint")
    controller = overlay.OverlayController(
        tracker=_Tracker(target),
        path_provider=lambda: source,
        preview_renderer=render,
        collection_builder=lambda *_args, **_kwargs: _Collection(),
    )
    widget = controller.overlay
    try:
        controller.poll_powerpoint()
        controller.timer.stop()
        widget.show_report(report)
        assert not controller.preview_timer.isActive()

        for _ in range(12):
            controller._original_preview_cache.clear()
            entered.clear()
            release.clear()
            widget.shield_button.click()
            assert not widget.collapsed and controller.preview_timer.isActive()
            controller.preview_timer.stop()
            controller._start_preview()
            assert entered.wait(3)
            assert controller._preview_thread.thread() is controller.thread()

            widget.collapse_button.click()
            assert widget.collapsed and not controller.preview_timer.isActive()
            release.set()
            for _ in range(100):
                application.processEvents()
                if controller._preview_thread is None:
                    break
                QTest.qWait(10)
            assert controller._preview_thread is None
            assert not controller.preview_timer.isActive()
    finally:
        release.set()
        controller.stop()
        widget.close()


def test_unsaved_active_presentation_blocks_copy_apply(application, tmp_path, monkeypatch):
    source = tmp_path / "source.pptx"
    source.write_bytes(b"original bytes")
    report = _proposal_report(source, overlay._sha256(source))
    settings = _SettingsRepository(tmp_path)
    collection = _Collection()
    warnings = []
    monkeypatch.setattr(overlay, "build_workspace_settings_repository", lambda: settings)
    monkeypatch.setattr(
        overlay.QMessageBox,
        "warning",
        lambda _parent, title, message: warnings.append((title, message)),
    )
    monkeypatch.setattr(
        overlay.QFileDialog,
        "getSaveFileName",
        lambda *_args: pytest.fail("save dialog must not open for unsaved content"),
    )
    controller = overlay.OverlayController(
        tracker=_Tracker(None),
        path_provider=lambda: source,
        state_provider=lambda: overlay.PresentationState(source, False),
        collection_builder=lambda *_args, **_kwargs: collection,
    )
    try:
        controller.overlay.show_report(report)
        controller.overlay.proposal_items[report.proposals[0].id].setSelected(True)

        controller.apply_selected()

        assert len(warnings) == 1
        assert "저장" in warnings[0][1]
        assert controller._apply_thread is None
    finally:
        controller.stop()
        controller.settings_dialog.close()
        controller.overlay.close()


def test_changed_saved_file_marks_report_stale_and_reenables_manual_check(application, tmp_path, monkeypatch):
    source = tmp_path / "source.pptx"
    source.write_bytes(b"original bytes")
    report = _proposal_report(source, overlay._sha256(source))
    settings = _SettingsRepository(tmp_path)
    collection = _Collection()
    warnings = []
    monkeypatch.setattr(overlay, "build_workspace_settings_repository", lambda: settings)
    monkeypatch.setattr(
        overlay.QMessageBox,
        "warning",
        lambda _parent, title, message: warnings.append((title, message)),
    )
    monkeypatch.setattr(
        overlay.QFileDialog,
        "getSaveFileName",
        lambda *_args: pytest.fail("save dialog must not open for a stale report"),
    )
    controller = overlay.OverlayController(
        tracker=_Tracker(None),
        path_provider=lambda: source,
        state_provider=lambda: overlay.PresentationState(source, True),
        collection_builder=lambda *_args, **_kwargs: collection,
    )
    try:
        controller.overlay.show_report(report)
        controller.overlay.proposal_items[report.proposals[0].id].setSelected(True)
        assert controller.overlay.apply_button.isEnabled() is True
        source.write_bytes(b"saved after analysis")

        controller.apply_selected()

        assert len(warnings) == 1
        assert "재검사" in warnings[0][0]
        assert controller.overlay.status_label.text() == "재검사 필요"
        assert controller.overlay.manual_button.isEnabled() is True
        assert controller.overlay.apply_button.isEnabled() is False
    finally:
        controller.stop()
        controller.settings_dialog.close()
        controller.overlay.close()
