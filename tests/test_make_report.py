import os

import pytest
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

import make_report


@pytest.fixture
def doc():
    return make_report.make_document()


def _paragraph_styles(document):
    return [p.style.name for p in document.paragraphs]


def test_make_document_applies_normal_style():
    document = make_report.make_document()
    normal = document.styles["Normal"]
    assert normal.font.name == "Calibri"
    assert normal.font.size == Pt(11)
    # A freshly created document has no body paragraphs yet.
    assert document.paragraphs == []


def test_h_adds_heading_with_level(doc):
    para = make_report.h(doc, "My Heading", level=2)
    assert para.text == "My Heading"
    assert para.style.name == "Heading 2"
    assert doc.paragraphs[-1].text == "My Heading"


def test_h_defaults_to_level_1(doc):
    para = make_report.h(doc, "Top Heading")
    assert para.style.name == "Heading 1"


def test_p_plain_text(doc):
    para = make_report.p(doc, "Hello world")
    assert para.text == "Hello world"
    run = para.runs[0]
    # Unset formatting stays falsy (None or False), never truthy.
    assert not run.bold
    assert not run.italic


def test_p_bold_and_italic(doc):
    para = make_report.p(doc, "Emphasised", bold=True, italic=True)
    run = para.runs[0]
    assert run.bold is True
    assert run.italic is True


def test_bullets_uses_list_bullet_style(doc):
    items = ["first", "second", "third"]
    make_report.bullets(doc, items)
    added = doc.paragraphs[-len(items):]
    assert [p.text for p in added] == items
    assert all(p.style.name == "List Bullet" for p in added)


def test_numbers_uses_list_number_style(doc):
    items = ["one", "two"]
    make_report.numbers(doc, items)
    added = doc.paragraphs[-len(items):]
    assert [p.text for p in added] == items
    assert all(p.style.name == "List Number" for p in added)


def test_bullets_and_numbers_empty_list_add_nothing(doc):
    before = len(doc.paragraphs)
    make_report.bullets(doc, [])
    make_report.numbers(doc, [])
    assert len(doc.paragraphs) == before


def test_add_analysis_table_structure(doc):
    rows = [
        ("Region A", "<a>", "Grid"),
        ("Region B", "<b>", "Flex"),
    ]
    table = make_report.add_analysis_table(doc, rows=rows)
    assert len(table.rows) == len(rows) + 1  # header + data rows
    header = [c.text for c in table.rows[0].cells]
    assert header == ["Wireframe region", "HTML element", "Layout technique"]
    assert [c.text for c in table.rows[1].cells] == list(rows[0])
    assert [c.text for c in table.rows[2].cells] == list(rows[1])


def test_add_analysis_table_default_rows(doc):
    table = make_report.add_analysis_table(doc)
    assert len(table.rows) == len(make_report.ANALYSIS_ROWS) + 1


def test_add_challenges_bolds_the_name(doc):
    challenges = [("Title", "Body text.")]
    make_report.add_challenges(doc, challenges=challenges)
    para = doc.paragraphs[-1]
    assert para.text == "Title. Body text."
    assert para.runs[0].text == "Title. "
    assert para.runs[0].bold is True
    assert not para.runs[1].bold


def test_add_screenshots_skips_missing_files(doc):
    before = len(doc.paragraphs)
    added = make_report.add_screenshots(
        doc, screenshots=[("Nope", "/nonexistent/path/img.png", 6.0)]
    )
    assert added == []
    assert len(doc.paragraphs) == before


def test_add_screenshots_includes_existing_files(doc, tmp_path):
    # A 1x1 PNG so python-docx can embed it.
    png_bytes = bytes.fromhex(
        "89504e470d0a1a0a0000000d4948445200000001000000010806000000"
        "1f15c4890000000a49444154789c6300010000050001"
        "0d0a2db40000000049454e44ae426082"
    )
    img = tmp_path / "shot.png"
    img.write_bytes(png_bytes)

    added = make_report.add_screenshots(
        doc, screenshots=[("Desktop", str(img), 6.0)]
    )
    assert added == ["Desktop"]
    caption = doc.paragraphs[-2]
    assert caption.text == "Desktop"
    assert caption.runs[0].bold is True
    figure = doc.paragraphs[-1]
    assert figure.alignment == WD_ALIGN_PARAGRAPH.CENTER


def test_build_report_uses_provided_doc(doc):
    returned = make_report.build_report(doc)
    assert returned is doc


def test_build_report_creates_doc_when_none():
    document = make_report.build_report()
    assert document is not None
    assert len(document.paragraphs) > 0


def test_build_report_has_centered_title_and_sections():
    document = make_report.build_report()
    title = document.paragraphs[0]
    assert title.text.startswith("Week 1 Task Report")
    assert title.style.name == "Title"
    assert title.alignment == WD_ALIGN_PARAGRAPH.CENTER

    subtitle = document.paragraphs[1]
    assert subtitle.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert subtitle.runs[0].italic is True
    assert subtitle.runs[0].font.color.rgb == RGBColor(0x60, 0x60, 0x60)

    headings = [p.text for p in document.paragraphs if p.style.name == "Heading 1"]
    for section in [
        "1. Objective",
        "2. Analysis of the Wireframe",
        "3. HTML Structure and Semantics",
        "4. CSS Strategy and Organisation",
        "5. Responsiveness",
        "6. Challenges and How They Were Resolved",
        "7. Testing and Validation",
        "8. Screenshots",
        "9. Conclusion",
    ]:
        assert section in headings


def test_build_report_includes_analysis_table():
    document = make_report.build_report()
    assert len(document.tables) == 1
    assert len(document.tables[0].rows) == len(make_report.ANALYSIS_ROWS) + 1


def test_main_saves_document(tmp_path):
    out = tmp_path / "report.docx"
    result = make_report.main(output_path=str(out))
    assert result == str(out)
    assert os.path.exists(out)
    assert out.stat().st_size > 0
