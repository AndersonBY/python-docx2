"""Unit-test suite for `docx.oxml.document` module."""

from __future__ import annotations

from typing import cast

from lxml import etree

from docx.oxml.document import CT_Body, CT_Document
from docx.oxml.ns import qn
from docx.oxml.parser import parse_xml
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P

from ..unitutil.cxml import element, element_as


class DescribeCT_Document:
    def it_preserves_the_optional_body_and_its_generated_methods(self):
        document = element_as(CT_Document, "w:document")
        assert document.body is None

        body = document.get_or_add_body()
        assert isinstance(body, CT_Body)
        assert document.required_body is body

        document._remove_body()
        assert document.body is None


class DescribeCT_Body:
    """Unit-test suite for selected units of `docx.oxml.document.CT_Body`."""

    def it_knows_its_inner_content_block_item_elements(self):
        body = cast(CT_Body, element("w:body/(w:tbl, w:p,w:p)"))
        assert [type(e) for e in body.inner_content_elements] == [CT_Tbl, CT_P, CT_P]

    def it_inserts_paragraphs_and_tables_before_the_section_properties(self):
        body = cast(CT_Body, element("w:body/w:sectPr"))

        body.add_p()
        body.add_tbl()

        assert [child.tag for child in body] == [
            body.p_lst[0].tag,
            body.tbl_lst[0].tag,
            qn("w:sectPr"),
        ]

    def it_inserts_before_an_existing_section_properties_element_when_content_follows_it(self):
        body = cast(CT_Body, element("w:body/(w:sectPr,w:p)"))

        body.add_p()

        assert [child.tag for child in body] == [
            body.p_lst[0].tag,
            qn("w:sectPr"),
            body.p_lst[1].tag,
        ]

    def it_clears_non_section_content_and_preserves_section_properties(self):
        body = cast(CT_Body, element("w:body/(w:p,w:bookmarkStart,w:sectPr,w:tbl)"))

        body.clear_content()

        assert len(body) == 1
        assert body[0].tag == qn("w:sectPr")

    def it_preserves_comments_and_processing_instructions_when_clearing_content(self):
        body = cast(
            CT_Body,
            parse_xml(
                '<w:body xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                "<w:p/><!-- comment --><?instruction data?><w:sectPr/></w:body>"
            ),
        )

        body.clear_content()

        assert [child.tag for child in body] == [
            etree.Comment,
            etree.ProcessingInstruction,
            qn("w:sectPr"),
        ]
