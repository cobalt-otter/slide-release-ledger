import json
import subprocess
import sys

import pytest
from pptx import Presentation
from pptx.util import Inches
from pypdf import PdfWriter
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfgen.canvas import Canvas

from examples.make_demo import make_demo
from slide_release_ledger.check import audit
from slide_release_ledger.cli import main

A = "Overview and introduction"
B = "Questions for participants"
C = "Draft budget assumptions"
NOTE = "Private phone call scheduled tomorrow"


def deck_at(tmp_path, *rows):
    path = tmp_path / "source.pptx"
    deck = Presentation()
    for row in rows:
        text, show, notes = (row, "1", "") if isinstance(row, str) else row
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        slide._element.set("show", show)
        slide.shapes.add_textbox(0, 0, Inches(5), Inches(1)).text = text
        if notes:
            slide.notes_slide.notes_text_frame.text = notes
    deck.save(path)
    return path


def pdf_at(tmp_path, *texts, chinese=False):
    path = tmp_path / "export.pdf"
    pdf = Canvas(str(path))
    if chinese:
        pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))
    for text in texts:
        if chinese:
            pdf.setFont("STSong-Light", 12)
        if text:
            pdf.drawString(36, 100, text)
        pdf.showPage()
    pdf.save()
    return path


def test_demo_cli(tmp_path):
    make_demo(tmp_path)
    deck = tmp_path / "deck.pptx"
    for name, code in [("clean", 0), ("issues", 1)]:
        pdf = tmp_path / f"{name}.pdf"
        before = deck.read_bytes(), pdf.read_bytes()
        run = subprocess.run(
            [sys.executable, "-m", "slide_release_ledger", deck, pdf, "--json"],
            text=True, capture_output=True,
        )
        assert run.returncode == code and not run.stderr
        assert before == (deck.read_bytes(), pdf.read_bytes())
        assert "private pilot" not in run.stdout
        result = json.loads(run.stdout)
        assert result["schema_version"] == 1
        if name == "clean":
            assert result["status"] == "clean"
            assert result["slides"][1]["state"] == "hidden_excluded"
        else:
            assert {(f["kind"], f["slide"], f["page"]) for f in result["findings"]} == {
                ("hidden_included", 2, 2), ("visible_missing", 3, None), ("note_match", 1, 2)
            }
            hit = next(f for f in result["findings"] if f["kind"] == "note_match")
            assert hit["channel"] == "annotation" and hit["chars"] == 16


def test_presentation_order_and_boolean_show(tmp_path):
    path = deck_at(tmp_path, (A, "false", ""), (B, "true", ""))
    deck = Presentation(str(path))
    ids = deck.slides._sldIdLst
    ids.insert(0, ids[-1])
    deck.save(path)
    report = audit(path, pdf_at(tmp_path, A, B))
    assert report["findings"] == [dict(kind="hidden_included", slide=2, page=1)]
    assert report["pages"][1]["slides"] == [1]


def test_note_window_in_different_page_and_shared_body(tmp_path):
    path = deck_at(tmp_path, (A, "1", B + " " + NOTE), B)
    assert audit(path, pdf_at(tmp_path, A, B))["status"] == "clean"
    report = audit(path, pdf_at(tmp_path, A, B + " PRIVATE Phone, CALL scheduled"))
    assert report["status"] == "findings"
    hit, = report["findings"]
    assert (hit["slide"], hit["page"], hit["channel"]) == (1, 2, "body")
    assert "private" not in json.dumps(report).lower()


@pytest.mark.parametrize("note", ["Short pin", "!!!", B])
def test_unassessable_note_is_uncertain(tmp_path, note):
    report = audit(deck_at(tmp_path, (A, "1", note), B), pdf_at(tmp_path, A, B))
    assert report["status"] == "uncertain"
    assert not report["findings"]


def test_unicode(tmp_path):
    body = "年终项目进展情况介绍以及答疑"
    note = "内部讨论秘密预算细节请不要公开这个消息"
    path = deck_at(tmp_path, (body, "1", note))
    report = audit(path, pdf_at(tmp_path, body + note, chinese=True))
    assert report["status"] == "findings"
    assert report["findings"][0]["kind"] == "note_match"


@pytest.mark.parametrize("rows, pages", [
    ([A, (A, "0", "")], [A]), ([A, B], [A, A]), ([A, B], [A + B]),
    ([A, B], [A, ""]), ([A, B], [A, "unexpected content"]), ([A, B], [A, B[:12]]),
    ([A, ""], [A]), (["Hi"], ["Hi"]), ([A], [A, A + " 2"]),
    ([B, A], [A + " 1", A + " 2"]),
    ([(A, "invalid", "")], [A]),
])
def test_unresolved_pages_are_not_omissions(tmp_path, rows, pages):
    report = audit(deck_at(tmp_path, *rows), pdf_at(tmp_path, *pages))
    assert report["status"] == "uncertain"
    assert not report["findings"]


def test_uncertainty_preserves_other_evidence(tmp_path):
    path = deck_at(tmp_path, (A, "0", NOTE), B, C)
    report = audit(path, pdf_at(tmp_path, "", A, NOTE))
    assert report["status"] == "uncertain"
    assert {f["kind"] for f in report["findings"]} == {"hidden_included", "note_match"}
    assert report["slides"][1]["state"] == "uncertain"


def test_encrypted(tmp_path):
    path = tmp_path / "encrypted.pdf"
    writer = PdfWriter()
    writer.add_blank_page(640, 480)
    writer.encrypt("demo")
    writer.write(path)
    report = audit(deck_at(tmp_path, A), path)
    assert report["status"] == "uncertain"
    assert report["uncertainties"] == [{"kind": "encrypted_pdf"}]
    assert not report["findings"]


def test_missing_or_damaged(tmp_path, capsys):
    path = tmp_path / "broken.pdf"
    path.write_bytes(b"broken")
    assert main([str(tmp_path / "missing.pptx"), str(path), "--json"]) == 2
    captured = capsys.readouterr()
    assert not captured.err
    report = json.loads(captured.out)
    assert report["status"] == "uncertain" and not report["findings"]
    assert {"deck_read_error", "pdf_read_error"} <= {p["kind"] for p in report["uncertainties"]}


def test_shared_note_reports_candidates_and_offset(tmp_path):
    path = deck_at(tmp_path, (A, "1", NOTE), (B, "1", NOTE))
    result = audit(path, pdf_at(tmp_path, A, B + " " + NOTE))
    hit, = result["findings"]
    assert hit["slide"] is None and hit["source_slides"] == [1, 2]
    assert hit["start"] == len(B.replace(" ", "")) + 1
    assert hit["annotation"] is None


def test_print_scope_in_help(capsys):
    with pytest.raises(SystemExit) as result:
        main(["--help"])
    assert result.value.code == 0
    help_text = " ".join(capsys.readouterr().out.split())
    assert "Before printing, check page order and layout" in help_text


@pytest.mark.parametrize("reversed_pages", [False, True])
def test_clean_print_guidance(tmp_path, capsys, reversed_pages):
    deck = deck_at(tmp_path, A, (B, "0", ""), C)
    pdf = pdf_at(tmp_path, *([C, A] if reversed_pages else [A, C]))
    args = [str(deck), str(pdf)]
    assert main(args) == 0
    text = capsys.readouterr().out
    assert "Before printing, check page order and layout" in text
    assert ("Order differs" in text) == reversed_pages
    if reversed_pages:
        assert "p.1 matches slide 3 and p.2 matches slide 1" in text
    assert main([*args, "--json"]) == 0
    assert json.loads(capsys.readouterr().out) == audit(deck, pdf)


def test_text_report(tmp_path, capsys):
    make_demo(tmp_path)
    assert main([str(tmp_path / "deck.pptx"), str(tmp_path / "issues.pdf")]) == 1
    output = capsys.readouterr().out
    assert output.index("[note_match]") < output.index("p.2 -> 2")
    assert "annotation #1" in output and "normalized character 1" in output
    assert "private pilot" not in output


@pytest.mark.parametrize("remove", [
    "ppt/notesSlides/notesSlide1.xml",
    "ppt/slides/_rels/slide1.xml.rels",
    "ppt/notesSlides/_rels/notesSlide1.xml.rels",
])
def test_broken_notes_links(tmp_path, remove):
    from zipfile import ZipFile

    make_demo(tmp_path)
    path = tmp_path / "broken.pptx"
    with ZipFile(tmp_path / "deck.pptx") as source, ZipFile(path, "w") as dest:
        for name in source.namelist():
            if name != remove:
                dest.writestr(name, source.read(name))
    report = audit(path, tmp_path / "issues.pdf")
    assert report["status"] == "uncertain"
    assert {"kind": "notes_relationship_error"} in report["uncertainties"]
    assert any(f["kind"] == "hidden_included" for f in report["findings"])


def test_image_only_pdf(tmp_path):
    from PIL import Image

    path = tmp_path / "image_only.pdf"
    pdf = Canvas(str(path))
    pdf.drawInlineImage(Image.new("RGB", (64, 64), "navy"), 50, 50)
    pdf.showPage()
    pdf.save()
    report = audit(deck_at(tmp_path, A), path)
    assert report["status"] == "uncertain" and not report["findings"]
    assert {"kind": "no_pdf_text", "page": 1} in report["uncertainties"]


def test_duplicate_note_relationship(tmp_path):
    from zipfile import ZipFile

    make_demo(tmp_path)
    path = tmp_path / "duplicate.pptx"
    with ZipFile(tmp_path / "deck.pptx") as source, ZipFile(path, "w") as dest:
        for name in source.namelist():
            data = source.read(name)
            if name == "ppt/slides/_rels/slide1.xml.rels":
                first = data.index(b'<Relationship Id="rId2"')
                end = data.index(b"</Relationships>")
                data = data[:end] + data[first:end].replace(b"rId2", b"rId3") + data[end:]
            dest.writestr(name, data)
    result = audit(path, tmp_path / "clean.pdf")
    assert result["status"] == "uncertain"
    assert {"kind": "notes_relationship_error"} in result["uncertainties"]


@pytest.mark.parametrize("extra", ["textbox", "picture", "standard"])
def test_extra_notes_shapes(tmp_path, extra):
    from pptx.shapes.shapetree import SlideShapes
    from PIL import Image

    path = deck_at(tmp_path, (A, "1", NOTE))
    deck = Presentation(str(path))
    notes = deck.slides[0].notes_slide
    shapes = SlideShapes(notes.shapes.element, notes)
    if extra == "textbox":
        shapes.add_textbox(0, 0, Inches(3), Inches(1)).text = B
    elif extra == "picture":
        image = tmp_path / "extra.png"
        Image.new("RGB", (32, 32), "navy").save(image)
        shapes.add_picture(str(image), 0, 0)
    else:
        from pptx.enum.shapes import PP_PLACEHOLDER as PH

        for shape in deck.notes_master.placeholders:
            if shape.placeholder_format.type in (PH.HEADER, PH.FOOTER, PH.DATE):
                notes.shapes.clone_placeholder(shape)
    deck.save(path)
    report = audit(path, pdf_at(tmp_path, A))
    assert not report["findings"]
    if extra == "standard":
        assert report["status"] == "clean"
    else:
        assert report["status"] == "uncertain"
        assert {"kind": "unsupported_note_shape", "slide": 1} in report["uncertainties"]


@pytest.mark.parametrize("marker", ["\x00", "\ufffd"])
def test_unreadable_characters_cannot_create_a_clean_match(tmp_path, marker):
    deck = deck_at(tmp_path, A)
    path = pdf_at(tmp_path, A[:5] + marker + A[5:], chinese=True)
    report = audit(deck, path)
    assert report["status"] == "uncertain"
    assert {"kind": "pdf_encoding", "page": 1} in report["uncertainties"]
    assert not report["findings"]
    assert report["slides"][0]["state"] == "uncertain"


@pytest.mark.parametrize("marker", ["\x00", "\ufffd"])
def test_unreadable_annotation_preserves_other_note_evidence(tmp_path, marker):
    deck = deck_at(tmp_path, (A, "1", NOTE))
    path = tmp_path / "comments.pdf"
    pdf = Canvas(str(path))
    pdf.drawString(36, 100, A)
    pdf.textAnnotation("课" + marker + "程", Rect=(50, 50, 80, 80))
    pdf.textAnnotation(NOTE, Rect=(90, 50, 120, 80))
    pdf.showPage()
    pdf.save()
    report = audit(deck, path)
    assert report["status"] == "uncertain"
    assert {"kind": "annotation_encoding", "page": 1} in report["uncertainties"]
    assert [hit["annotation"] for hit in report["findings"]] == [2]
    assert "private" not in json.dumps(report).lower()


def test_each_annotation_reports_its_first_note_hit(tmp_path):
    deck = deck_at(tmp_path, (A, "1", NOTE))
    path = tmp_path / "comments.pdf"
    pdf = Canvas(str(path))
    pdf.drawString(36, 100, A)
    for text in (NOTE + NOTE, "Unrelated", "FYI: " + NOTE):
        pdf.textAnnotation(text, Rect=(50, 50, 80, 80))
    pdf.showPage()
    pdf.save()

    report = audit(deck, path)
    assert report["status"] == "findings"
    assert [(hit["annotation"], hit["start"]) for hit in report["findings"]] == [(1, 1), (3, 4)]
    assert "private" not in json.dumps(report).lower()


def test_broken_annotation_preserves_later_note_hit(tmp_path):
    from pypdf.generic import NullObject

    deck = deck_at(tmp_path, (A, "1", NOTE))
    path = tmp_path / "comments.pdf"
    pdf = Canvas(str(path))
    pdf.drawString(36, 100, A)
    pdf.textAnnotation(NOTE, Rect=(50, 50, 80, 80))
    pdf.showPage()
    pdf.save()
    writer = PdfWriter(clone_from=str(path))
    writer.pages[0].annotations.insert(0, NullObject())
    damaged = tmp_path / "damaged.pdf"
    writer.write(str(damaged))

    report = audit(deck, damaged)
    assert report["status"] == "uncertain"
    assert {"kind": "annotation_error", "page": 1} in report["uncertainties"]
    assert [(hit["kind"], hit["annotation"]) for hit in report["findings"]] == [("note_match", 2)]
