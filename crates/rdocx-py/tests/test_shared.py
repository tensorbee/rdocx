import io
import zipfile

import pytest


def test_alignment_center_and_inches_match_python_contract():
    from rdocx import Inches, WD_ALIGN_PARAGRAPH

    assert WD_ALIGN_PARAGRAPH.CENTER == 1
    assert Inches(1) == 914400


def test_length_is_an_int_with_unit_properties():
    from rdocx import Cm, Emu, Inches, Length, Mm, Pt, RGBColor
    from rdocx.shared import Inches as SharedInches
    from rdocx.shared import RGBColor as SharedRGBColor

    assert SharedInches is Inches
    assert SharedRGBColor is RGBColor
    assert Cm(cm=2.54) == 914400
    assert Mm(mm=25.4) == 914400

    values = (Inches(1), Cm(2.54), Mm(25.4), Pt(72), Emu(914400))
    assert all(isinstance(value, Length) for value in values)
    assert all(isinstance(value, int) for value in values)
    assert Inches(1).inches == pytest.approx(1.0)
    assert Cm(2.54).cm == pytest.approx(2.54)
    assert Mm(25.4).mm == pytest.approx(25.4)
    assert Pt(72).pt == pytest.approx(72.0)
    assert Emu(914400).emu == 914400
    assert Length(914400).twips == 1440

    color = RGBColor(0x12, 0xAB, 0x00)
    assert color == (0x12, 0xAB, 0x00)
    assert str(color) == "12AB00"
    assert RGBColor.from_string("12AB00") == color
    assert RGBColor(r=0x12, g=0xAB, b=0x00) == color
    with pytest.raises(ValueError):
        RGBColor(256, 0, 0)


def test_fractional_lengths_truncate_toward_zero():
    from rdocx import Cm, Emu, Inches, Mm, Pt

    cases = (
        (Inches, 914400.0),
        (Cm, 360000.0),
        (Mm, 36000.0),
        (Pt, 12700.0),
        (Emu, 1.0),
    )
    for constructor, factor in cases:
        assert constructor(1.75 / factor) == 1
        assert constructor(-1.75 / factor) == -1


def test_approved_enums_have_exact_values_and_docs():
    from rdocx import (
        WD_ALIGN_PARAGRAPH,
        WD_CELL_VERTICAL_ALIGNMENT,
        WD_TABLE_ALIGNMENT,
        WD_UNDERLINE,
    )
    from rdocx.enum.table import (
        WD_CELL_VERTICAL_ALIGNMENT as TableCellVerticalAlignment,
    )
    from rdocx.enum.table import WD_TABLE_ALIGNMENT as TableAlignment
    from rdocx.enum.text import WD_ALIGN_PARAGRAPH as TextParagraphAlignment
    from rdocx.enum.text import WD_UNDERLINE as TextUnderline

    assert TextParagraphAlignment is WD_ALIGN_PARAGRAPH
    assert TextUnderline is WD_UNDERLINE
    assert TableAlignment is WD_TABLE_ALIGNMENT
    assert TableCellVerticalAlignment is WD_CELL_VERTICAL_ALIGNMENT

    expected = {
        WD_ALIGN_PARAGRAPH: {
            "LEFT": 0,
            "CENTER": 1,
            "RIGHT": 2,
            "JUSTIFY": 3,
        },
        WD_TABLE_ALIGNMENT: {"LEFT": 0, "CENTER": 1, "RIGHT": 2},
        WD_CELL_VERTICAL_ALIGNMENT: {"TOP": 0, "CENTER": 1, "BOTTOM": 3},
        WD_UNDERLINE: {
            "NONE": 0,
            "SINGLE": 1,
            "WORDS": 2,
            "DOUBLE": 3,
            "DOTTED": 4,
            "THICK": 6,
            "DASH": 7,
            "DOT_DASH": 9,
            "DOT_DOT_DASH": 10,
            "WAVY": 11,
            "DOTTED_HEAVY": 20,
            "DASH_HEAVY": 23,
            "DOT_DASH_HEAVY": 25,
            "DOT_DOT_DASH_HEAVY": 26,
            "WAVY_HEAVY": 27,
            "DASH_LONG": 39,
            "WAVY_DOUBLE": 43,
            "DASH_LONG_HEAVY": 55,
        },
    }
    for enum_type, members in expected.items():
        assert enum_type.__doc__
        assert {member.name: member.value for member in enum_type} == members


def test_exceptions_have_the_required_hierarchy():
    from rdocx import LayoutError, PackageError, RdocxError, StaleElementError, XmlError

    assert issubclass(RdocxError, Exception)
    for error_type in (PackageError, XmlError, StaleElementError, LayoutError):
        assert issubclass(error_type, RdocxError)


def package_with_document_xml(document_xml):
    from rdocx import Document

    source = Document()
    source.add_paragraph("valid before corruption")
    source_bytes = io.BytesIO(source.to_bytes())
    output_bytes = io.BytesIO()
    with zipfile.ZipFile(source_bytes) as source_zip:
        with zipfile.ZipFile(output_bytes, "w") as output_zip:
            for info in source_zip.infolist():
                data = source_zip.read(info.filename)
                if info.filename == "word/document.xml":
                    data = document_xml
                output_zip.writestr(info, data)
    return output_bytes.getvalue()


def test_binding_errors_raise_public_exception_classes():
    from rdocx import Document, PackageError, RdocxError, StaleElementError

    with pytest.raises(PackageError):
        Document.from_bytes(b"not an OPC package")


def test_malformed_namespace_scan_keeps_the_public_xml_error_class():
    from rdocx import Document, XmlError

    with pytest.raises(XmlError):
        Document.from_bytes(package_with_document_xml(b"</w:nope>"))


def test_namespace_declaration_decoding_keeps_the_public_xml_error_class():
    from rdocx import Document, XmlError

    word_namespace = b"http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    for value in (b"urn:plain", b"urn:a&amp;b"):
        document_xml = (
            b'<w:document xmlns:w="'
            + word_namespace
            + b'" xmlns:x="'
            + value
            + b'"><w:body/></w:document>'
        )
        Document.from_bytes(package_with_document_xml(document_xml))

    malformed_xml = (
        b'<w:document xmlns:w="'
        + word_namespace
        + b'" xmlns:x="urn:&bad;"><w:body/></w:document>'
    )
    with pytest.raises(XmlError):
        Document.from_bytes(package_with_document_xml(malformed_xml))


def test_stale_handles_raise_the_public_stale_element_error_class():
    from rdocx import Document, RdocxError, StaleElementError

    live = Document()
    live.add_paragraph("zero")
    held = live.paragraphs[0]
    retired_run = held.runs[0]
    live.add_paragraph("one")
    assert held.text == "zero"
    with pytest.raises(StaleElementError) as raised:
        _ = retired_run.text
    assert isinstance(raised.value, RdocxError)


def test_fx206_word_first_cause_survives_later_unrelated_edits():
    from rdocx import Document, StaleElementError

    document = Document()
    document.add_paragraph("original")
    paragraph = document.paragraphs[0]
    retired_run = paragraph.runs[0]
    document.add_table(1, 1)
    document.add_paragraph("later")
    assert paragraph.text == "original"
    with pytest.raises(StaleElementError) as raised:
        _ = retired_run.text
    assert "First invalidated by Document.add_table at committed revision 2." in str(raised.value)
    assert "Document.add_paragraph" not in str(raised.value)


def test_fx206_word_failed_and_zero_replacements_preserve_live_handles():
    from rdocx import Document, ReplacementCountError

    document = Document()
    document.add_paragraph("needle")
    held = document.paragraphs[0]
    before = document.to_bytes()
    with pytest.raises(ReplacementCountError):
        document.try_replace_text("needle", "replacement", expect=2)
    assert document.to_bytes() == before
    assert held.text == "needle"
    assert document.try_replace_text("missing", "replacement", expect=0) == 0
    assert document.to_bytes() == before
    assert held.text == "needle"


def test_fx206_word_paragraph_and_cell_labels_remain_distinct():
    from rdocx import Document, StaleElementError

    for cell_route in (False, True):
        document = Document()
        if cell_route:
            document.add_table(1, 1)
            current = document.tables[0].rows[0].cells[0]
        else:
            document.add_paragraph("before")
            current = document.paragraphs[0]
        current.text = "needle"
        current = document.tables[0].rows[0].cells[0] if cell_route else document.paragraphs[0]
        assert current.replace_text("needle", "changed", expect=1) == 1
        with pytest.raises(StaleElementError) as raised:
            _ = current.text
        label = "Cell.replace_text" if cell_route else "Paragraph.replace_text"
        assert f"First invalidated by {label} " in str(raised.value)


def test_fx206_word_manual_item_inherits_only_bound_story_authority_and_foreign_precedes_lookup():
    from rdocx import Document, Story, StoryItem, StaleElementError

    document = Document()
    document.add_paragraph("owned")
    owned = document.story_items[0]
    story = document.stories[0]
    manual_story = Story(kind=story.kind, part_name=story.part_name, owner_index=story.owner_index)
    assert manual_story == story
    inherited = StoryItem(story=story, kind=owned.kind, index_path=owned.index_path,
                          text=owned.text, xml=owned.xml, direct_body_index=owned.direct_body_index)
    assert inherited.revision == 0 and owned.revision == 1
    before = document.to_bytes()
    assert document.replace_text_at(inherited, "missing", "unused", expect=0) == 0
    assert document.to_bytes() == before
    explicit = StoryItem(story=manual_story, kind=owned.kind, index_path=owned.index_path,
                         text=owned.text, xml=owned.xml, revision=0)
    with pytest.raises(StaleElementError, match="Causal provenance is unavailable"):
        document.replace_text_at(explicit, "missing", "unused", expect=0)
    missing = StoryItem(story=Story(kind="header", part_name="/word/missing.xml", owner_index=0),
                        kind="paragraph", index_path=(0,), text="missing", revision=0)
    from rdocx import RdocxError
    with pytest.raises(RdocxError, match="no header story"):
        document.replace_text_at(missing, "missing", "unused", expect=0)
    assert document.to_bytes() == before
    document.add_table(1, 1)
    with pytest.raises(StaleElementError, match="First invalidated by Document.add_table "):
        document.replace_text_at(inherited, "missing", "unused", expect=0)
    other = Document()
    with pytest.raises(ValueError, match="different document"):
        other.replace_text_at(inherited, "missing", "unused", expect=0)
    with pytest.raises(ValueError, match="different document"):
        other.replace_text_at(owned, "missing", "unused", expect=0)
