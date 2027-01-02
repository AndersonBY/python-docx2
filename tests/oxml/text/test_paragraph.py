"""Test suite for the CT_P XML text scanner."""

from __future__ import annotations

from typing import cast

from lxml import etree

from docx.oxml.ns import qn
from docx.oxml.parser import parse_xml
from docx.oxml.text.paragraph import CT_P

from ...unitutil.cxml import element


class DescribeCT_P:
    """Unit-test suite for the CT_P (<w:p>) element."""

    def it_scans_empty_paragraphs(self):
        for cxml in ("w:p", "w:p/w:pPr", "w:p/w:r", "w:p/w:r/w:t"):
            p = cast(CT_P, element(cxml))
            assert p.text == ""

    def it_scans_runs_and_hyperlinks_inside_inline_wrappers(self):
        p = cast(
            CT_P,
            element(
                'w:p/(w:r/w:t"before",w:ins/(w:hyperlink/w:r/(w:t"link",w:tab,w:br),'
                'w:r/w:sym{w:char=F0DC}),w:sdt/(w:sdtPr,w:sdtContent/(w:r/w:t"sdt",'
                'w:ins/w:r/w:t"inserted",w:hyperlink/w:r/w:t"linked",'
                'w:del/w:r/w:delText"deleted")), '
                'w:smartTag/w:r/w:t"smart",w:r/w:t"after")'
            ),
        )

        assert p.text == "beforelink\t\n\uf0dcsdtinsertedlinkedsmartafter"

    def it_preserves_deleted_and_paragraph_property_traversal_semantics(self):
        p = cast(
            CT_P,
            element(
                'w:p/(w:pPr/w:r/w:t"property",w:del/w:r/w:delText"deleted",'
                'w:moveFrom/w:r/w:delText"moved",w:r/w:t"visible")'
            ),
        )

        assert p.text == "visible"

    def it_includes_hyperlink_runs_but_ignores_non_run_hyperlink_children(self):
        p = cast(
            CT_P,
            element('w:p/w:hyperlink/(w:proofErr,w:r/w:t"one",w:r/w:t"two")'),
        )

        assert p.text == "onetwo"

    def it_traverses_structured_fields_and_custom_xml_wrappers(self):
        p = cast(
            CT_P,
            element(
                'w:p/(w:sdt/(w:sdtPr,w:sdtEndPr,w:sdtContent/w:p/w:r/w:t"sdt"),'
                'w:fldSimple/w:r/w:t"field",w:customXml/w:p/w:r/w:t"custom")'
            ),
        )

        assert p.text == "sdtfieldcustom"

    def it_ignores_drawing_textboxes_inside_runs_but_traverses_paragraph_wrappers(self):
        p = cast(
            CT_P,
            parse_xml(
                '<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
                'xmlns:v="urn:schemas-microsoft-com:vml">'
                "<w:r><w:t>before</w:t>"
                "<w:pict><v:shape><v:textbox><w:txbxContent><w:p><w:r><w:t>textbox</w:t>"
                "</w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict>"
                "<w:t>after</w:t></w:r>"
                '<w:ins><w:r><w:t>inserted</w:t></w:r></w:ins>'
                '<w:customXml><w:r><w:t>custom</w:t></w:r></w:customXml></w:p>'
            ),
        )

        assert p.text == "beforeafterinsertedcustom"

    def it_preserves_comments_and_processing_instructions_when_clearing_content(self):
        p = cast(
            CT_P,
            parse_xml(
                '<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                "<w:pPr/><!-- comment --><?instruction data?><w:r/></w:p>"
            ),
        )

        p.clear_content()

        assert [child.tag for child in p] == [
            qn("w:pPr"),
            etree.Comment,
            etree.ProcessingInstruction,
        ]
