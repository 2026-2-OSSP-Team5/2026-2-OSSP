from dataclasses import replace
from pathlib import Path

import pytest
from PySide6.QtCore import QRect
from PySide6.QtGui import QTextDocument
from PySide6.QtWidgets import QApplication, QPushButton

from slideguard.ui import overlay
from tests.test_overlay import _Collection, _proposal_report, _SettingsRepository, _Tracker


@pytest.fixture
def action_controller(tmp_path, monkeypatch):
    app = QApplication.instance() or QApplication([])
    path = tmp_path / "deck.pptx"
    path.write_bytes(b"saved document")
    monkeypatch.setattr(overlay, "build_workspace_settings_repository", lambda: _SettingsRepository(tmp_path))
    monkeypatch.setattr(overlay.startup, "is_enabled", lambda: False)
    selected = []
    controller = overlay.OverlayController(
        tracker=_Tracker(overlay.PowerPointWindow(1, QRect(0, 0, 1440, 900), "deck.pptx - PowerPoint")),
        path_provider=lambda: path,
        collection_builder=lambda *_a, **_kw: _Collection(),
        outline_locator=lambda *_a, **_kw: None,
        object_revealer=lambda path, key: selected.append((path, key)),
    )
    controller.poll_powerpoint()
    controller.timer.stop()
    report = _proposal_report(path, overlay._sha256(path))
    controller.overlay.show_report(report)
    controller.overlay.set_collapsed(False)
    yield app, controller, report, selected
    controller.stop()
    controller.overlay.close()


def test_spacing_guidance_is_inline_without_a_fixes_button_or_dialog(action_controller):
    app, controller, report, _selected = action_controller
    finding = replace(
        report.findings[0],
        id="spacing:1:2",
        rule_id="readability.spacing.1",
        measured=1.0,
        expected=1.2,
        message="본문의 줄 간격이 좁습니다",
    )
    report.findings = [finding]
    report.proposals = []
    controller.overlay.show_report(report)
    app.processEvents()
    document = QTextDocument()
    document.setHtml(controller.overlay.detail_evidence.text())
    text = document.toPlainText()
    assert "자동 수정안이 없습니다" in text
    assert "1.2배" in text and "글상자 높이" in text
    assert not hasattr(controller.overlay, "view_fixes_button")
    assert not any(
        b.text() in ("수정안 보기", "수정 방법") for b in controller.overlay.findChildren(QPushButton)
    )
    assert not hasattr(controller.overlay, "_proposal_dialog")
    assert controller._split_worker is None


def test_existing_changes_are_visible_inline_without_rebuilding_split(action_controller):
    app, controller, _report, _selected = action_controller
    app.processEvents()
    document = QTextDocument()
    document.setHtml(controller.overlay.detail_evidence.text())
    assert "10pt → 14pt" in document.toPlainText()
    assert "수정 제안 목록" in document.toPlainText()
    assert controller._split_worker is None


def test_split_validation_failure_is_explained_inline(action_controller):
    app, controller, _report, _selected = action_controller
    controller._on_fixes_failed("원문을 확인하지 못했습니다")
    controller._fixes_finished()
    app.processEvents()
    assert "원문을 확인하지 못했습니다" in controller.overlay.detail_evidence.text()
    assert "검증하고 있습니다" not in controller.overlay.detail_evidence.text()


def test_management_window_also_shows_changes_inline(action_controller, tmp_path, monkeypatch):
    from slideguard.ui.desktop import MainWindow

    app, _controller, report, _selected = action_controller
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "management-state"))
    window = MainWindow()
    try:
        window.show_report(report)
        app.processEvents()
        assert not hasattr(window, "view_fixes_button")
        document = QTextDocument()
        document.setHtml(window.detail_reason.text())
        assert "10pt → 14pt" in document.toPlainText()
        assert "수정 제안 목록" in document.toPlainText()
    finally:
        window.close()


def test_location_selects_actual_object_even_when_screen_outline_is_unavailable(action_controller):
    _app, controller, report, selected = action_controller
    finding = replace(report.findings[0], box=overlay.Box(50, 100, 200, 40))
    controller.locate_finding(finding)
    assert selected == [(Path(report.deck.source_path), "1:2")]
    assert controller.overlay.collapsed


def test_location_failure_has_visible_feedback(action_controller, monkeypatch):
    _app, controller, report, _selected = action_controller
    messages = []
    monkeypatch.setattr(
        overlay.QMessageBox, "information", lambda _parent, title, text: messages.append((title, text))
    )

    def reject(*_args):
        raise ValueError("PowerPoint에서 파일을 열어 주세요.")

    controller.object_revealer = reject
    controller.locate_finding(replace(report.findings[0], box=overlay.Box(50, 100, 200, 40)))
    assert messages and "파일을 열어" in messages[0][1]
    assert not controller.overlay.collapsed
