"""Tests for batch Open XML document construction."""

from docx import Document
from docx.bulk import BulkDocumentBuilder


class DescribeBulkDocumentBuilder:
    def it_builds_paragraphs_with_regular_document_semantics(self):
        builder = BulkDocumentBuilder.new()

        paragraph = builder.add_paragraph("left\tright\nnext", style="Heading 1")

        assert paragraph.text == "left\tright\nnext"
        assert builder.document.paragraphs[-1].text == "left\tright\nnext"
        style = builder.document.paragraphs[-1].style
        assert style is not None
        assert style.name == "Heading 1"

    def it_builds_a_batch_without_wrapping_each_paragraph(self):
        document = Document()
        builder = BulkDocumentBuilder(document)

        count = builder.add_paragraphs(["one", "two", "three"], style="Heading 1")

        assert count == 3
        assert [paragraph.text for paragraph in document.paragraphs] == ["one", "two", "three"]
        for paragraph in document.paragraphs:
            assert paragraph.style is not None
            assert paragraph.style.name == "Heading 1"

    def it_preserves_empty_paragraphs(self):
        builder = BulkDocumentBuilder.new()

        paragraph = builder.add_paragraph("")

        assert paragraph.text == ""
        assert len(paragraph) == 0
