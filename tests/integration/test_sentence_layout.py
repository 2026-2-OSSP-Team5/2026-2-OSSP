"""Real Office checks for broken labels and template-preserving sentence splits."""

from io import BytesIO

import pytest
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.util import Inches, Pt

from slideguard.adapters.powerpoint.patcher import PowerPointPatcher
from slideguard.adapters.powerpoint.restructure import prepare_split_proposals, split_preview
from slideguard.bootstrap import build_analyzer, build_powerpoint_reader
from slideguard.checks.readability import ReadabilityRule
from slideguard.domain.policy import AnalysisPolicy, ThresholdOverrides

pytestmark = pytest.mark.powerpoint


def test_native_word_fragment_and_same_frame_collision(tmp_path, powerpoint_environment):
    source = tmp_path / "broken-labels.pptx"
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    label = slide.shapes.add_textbox(Pt(50), Pt(50), Pt(110), Pt(100))
    label.text = "구현 방법"
    label.text_frame.word_wrap = True
    label.text_frame.auto_size = MSO_AUTO_SIZE.NONE
    label.text_frame.paragraphs[0].font.size = Pt(24)
    body = slide.shapes.add_textbox(Pt(50), Pt(200), Pt(500), Pt(150))
    body.text = "첫 번째 줄입니다.\v두 번째 줄입니다.\v세 번째 줄입니다."
    body.text_frame.word_wrap = True
    body.text_frame.auto_size = MSO_AUTO_SIZE.NONE
    body.text_frame.paragraphs[0].font.size = Pt(24)
    body.text_frame.paragraphs[0].line_spacing = Pt(8)
    deck.save(source)
    snapshot = build_powerpoint_reader(render=True).read(source)
    findings = ReadabilityRule().evaluate(snapshot, AnalysisPolicy())
    assert any("word_wrap" in f.rule_id and f.shape_key == f"1:{label.shape_id}" for f in findings), [
        (s.text, [(p.kind, p.text) for p in s.spans]) for s in snapshot.shapes
    ]
    assert any("line_collision" in f.rule_id and f.shape_key == f"1:{body.shape_id}" for f in findings)


def test_single_paragraph_copy_keeps_design_and_exact_text(tmp_path, powerpoint_environment):
    source, output = tmp_path / "sentence-source.pptx", tmp_path / "sentence-result.pptx"
    deck = Presentation()
    deck.slide_width, deck.slide_height = Inches(13.333), Inches(7.5)
    slide = deck.slides.add_slide(deck.slide_layouts[5])
    slide.shapes.title.text = "산업 변화의 흐름"
    slide.shapes.title.left, slide.shapes.title.top = Inches(0.7), Inches(0.4)
    slide.shapes.title.width, slide.shapes.title.height = Inches(11.8), Inches(0.7)
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor(240, 234, 220)
    body = slide.shapes.add_textbox(Inches(0.8), Inches(1.7), Inches(6.5), Inches(4.7))
    body.text = " ".join(
        [
            "새로운 산업의 등장으로 사람들이 일하는 방식과 사회의 모습이 크게 달라졌다.",
            "따라서 당시의 생활을 살펴보면 변화의 영향을 자세하게 이해할 수 있다.",
            "새로운 도구를 도입한 공장에서는 이전과 다른 기술을 가진 사람들이 필요했다.",
            "지역마다 새로운 산업에 적응하는 과정과 사람들이 겪는 경험은 서로 달랐다.",
            "사람들은 각자의 경험을 나누면서 더 나은 작업 환경을 만들기 위해 노력했다.",
            "협력하는 사람들은 일터에서 필요한 규칙과 제도를 함께 만들어 나갔다.",
            "사회 구성원들은 이러한 변화의 의미를 배우고 다음 시대를 준비하였다.",
        ]
    )
    body.text_frame.paragraphs[0].font.size = Pt(12)
    body.text_frame.paragraphs[0].font.color.rgb = RGBColor(70, 55, 35)
    body.text_frame.word_wrap = True
    body.text_frame.auto_size = MSO_AUTO_SIZE.NONE
    image = BytesIO()
    Image.new("RGB", (180, 120), "#456F99").save(image, format="PNG")
    picture = slide.shapes.add_picture(BytesIO(image.getvalue()), Inches(8), Inches(2), width=Inches(3))
    deck.save(source)
    original = source.read_bytes()
    policy = AnalysisPolicy(
        thresholds=ThresholdOverrides(recommended_font=24, minimum_font=18, max_chars=200, max_lines=10)
    )
    report = build_analyzer(build_powerpoint_reader(render=True)).execute(source, policy)
    prepare_split_proposals(report, policy)
    proposals = [p for p in report.proposals if p.property == "slide.split"]
    assert len(proposals) == 1, report.proposal_notes
    proposal = proposals[0]
    assert proposal.payload["layout_mode"] == "preserve" and proposal.after >= 2
    assert len(split_preview(proposal.payload)) == proposal.after
    PowerPointPatcher().apply_to_copy(report, [proposal.id], output, policy)
    result = Presentation(output)
    assert len(result.slides) == proposal.after
    chunks = []
    for page in result.slides:
        assert page.shapes.title.text == slide.shapes.title.text
        assert page.background.fill.fore_color.rgb == slide.background.fill.fore_color.rgb
        after_body = next(s for s in page.shapes if s.shape_id == body.shape_id)
        assert (after_body.left, after_body.top, after_body.width) == (body.left, body.top, body.width)
        chunks.append(after_body.text)
        after_picture = next(s for s in page.shapes if s.shape_id == picture.shape_id)
        assert after_picture.image.blob == picture.image.blob
        assert (after_picture.left, after_picture.top, after_picture.width, after_picture.height) == (
            picture.left,
            picture.top,
            picture.width,
            picture.height,
        )
    assert "".join(chunks) == body.text
    assert source.read_bytes() == original


def test_native_manual_sentence_split_validates_copy_and_supports_undo(tmp_path, powerpoint_environment):
    import gc

    import pythoncom
    import win32com.client

    from slideguard.adapters.powerpoint.manual_split import SlideSplitter
    from slideguard.planning.manual_split import split_offsets

    path = tmp_path / "manual-sentences.pptx"
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    title = slide.shapes.add_textbox(Pt(40), Pt(30), Pt(600), Pt(60))
    title.text = "문장 분할 예시"
    body = slide.shapes.add_textbox(Pt(40), Pt(150), Pt(600), Pt(220))
    source = "첫 번째 사건의 배경과 과정을 함께 설명하는 문장이다. 따라서 이 설명은 앞 문장과 함께 둔다. 다른 사건에서는 새로운 도구를 도입하는 과정을 설명한다. 마지막에는 이 변화의 결과를 차례로 살펴본다."
    body.text = source
    body.text_frame.word_wrap = True
    body.text_frame.auto_size = MSO_AUTO_SIZE.NONE
    body.text_frame.paragraphs[0].font.size = Pt(18)
    deck.save(path)
    pythoncom.CoInitialize()
    application = None
    splitter = SlideSplitter()
    try:
        application = win32com.client.DispatchEx("PowerPoint.Application")
        application.Presentations.Open(str(path), ReadOnly=0, Untitled=0, WithWindow=-1)
        application = None
        record = splitter.split(str(path), 1, body.shape_id, source, 1)
        result = Presentation(path)
        cut = split_offsets(source, 1)
        chunks = [next(s for s in page.shapes if s.shape_id == body.shape_id).text for page in result.slides]
        assert chunks == [source[:cut], source[cut:]]
        assert all(
            next(s for s in page.shapes if s.shape_id == title.shape_id).text == title.text
            for page in result.slides
        )
        assert record.head + record.tail == source
        splitter.undo()
        restored = Presentation(path)
        assert len(restored.slides) == 1
        assert next(s for s in restored.slides[0].shapes if s.shape_id == body.shape_id).text == source
    finally:
        splitter.forget()
        try:
            application = win32com.client.GetActiveObject("PowerPoint.Application")
            for i in range(1, application.Presentations.Count + 1):
                candidate = application.Presentations.Item(i)
                if str(candidate.FullName).lower() == str(path).lower():
                    candidate.Saved = -1
                    candidate.Close()
                    break
            candidate = None
        except Exception:
            pass
        application = None
        gc.collect()
        pythoncom.CoUninitialize()
