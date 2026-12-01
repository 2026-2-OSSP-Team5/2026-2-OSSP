"""An editable but unpainted shape must not become a text occluder."""

import pytest
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Pt

from slideguard.adapters.powerpoint.reader import PowerPointDeckReader
from slideguard.adapters.powerpoint.session import PowerPointReadSession
from slideguard.checks.layout import LayoutRule
from slideguard.domain.policy import AnalysisPolicy

pytestmark = pytest.mark.powerpoint


def test_empty_frame_is_excluded_but_visible_cover_is_reported(powerpoint_environment, tmp_path):
    source = tmp_path / "empty-frame.pptx"
    deck = Presentation()
    for visible in (False, True):
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        text = slide.shapes.add_textbox(Pt(50), Pt(80), Pt(500), Pt(100))
        text.text = "본문 위의 빈 도형은 글자를 가리지 않습니다."
        frame = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(60), Pt(90), Pt(24), Pt(24))
        frame.line.fill.background()
        if visible:
            frame.fill.solid()
        else:
            frame.fill.background()
    deck.save(source)
    original = source.read_bytes()
    snapshot = PowerPointDeckReader(PowerPointReadSession()).read(source)
    frame = next(s for s in snapshot.shapes if s.slide_number == 1 and not s.text)
    assert frame.effective_visible is True
    assert ("no_fill", True) in frame.properties and ("no_line", True) in frame.properties
    findings = [f for f in LayoutRule().evaluate(snapshot, AnalysisPolicy()) if f.rule_id == "layout.overlap"]
    assert [f.shape_key.split(":")[0] for f in findings] == ["2"]
    assert source.read_bytes() == original
