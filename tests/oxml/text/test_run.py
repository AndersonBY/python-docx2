"""Test suite for the docx.oxml.text.run module."""

from typing import cast

import pytest
from lxml import etree

from docx.oxml.exceptions import InvalidXmlError
from docx.oxml.ns import qn
from docx.oxml.parser import parse_xml
from docx.oxml.text.run import CT_R

from ...unitutil.cxml import element, xml


class DescribeCT_R:
    """Unit-test suite for the CT_R (run, <w:r>) element."""

    @pytest.mark.parametrize(
        ("initial_cxml", "text", "expected_cxml"),
        [
            ("w:r", "foobar", 'w:r/w:t"foobar"'),
            ("w:r", "foobar ", 'w:r/w:t{xml:space=preserve}"foobar "'),
            (
                "w:r/(w:rPr/w:rStyle{w:val=emphasis}, w:cr)",
                "foobar",
                'w:r/(w:rPr/w:rStyle{w:val=emphasis}, w:cr, w:t"foobar")',
            ),
        ],
    )
    def it_can_add_a_t_preserving_edge_whitespace(
        self, initial_cxml: str, text: str, expected_cxml: str
    ):
        r = cast(CT_R, element(initial_cxml))
        expected_xml = xml(expected_cxml)

        r.add_t(text)

        assert r.xml == expected_xml

    @pytest.mark.parametrize("text", ["", " a", "a ", " ", "\n", "\t", "\u2003"])
    def it_can_add_t_with_edge_whitespace(self, text: str):
        r = cast(CT_R, element("w:r"))

        t = r.add_t(text)

        assert str(t) == text
        expected_space = "preserve" if text and (text[0].isspace() or text[-1].isspace()) else None
        assert t.get(qn("xml:space")) == expected_space

    def it_can_assemble_the_text_in_the_run(self):
        cxml = 'w:r/(w:br,w:cr,w:noBreakHyphen,w:ptab,w:sym{w:char=F0DC},w:t"foobar",w:tab)'
        r = cast(CT_R, element(cxml))

        assert r.text == "\n\n-\t\uf0dcfoobar\t"

    @pytest.mark.parametrize("text", ["", " a", "a ", " ", "\ta\n\rb\t", "\u2003x\u2003"])
    def it_writes_text_with_edge_whitespace_without_stripping(self, text: str):
        r = cast(CT_R, element("w:r"))

        r.text = text

        assert r.text == text.replace("\r", "\n")
        if "\t" not in text and "\n" not in text and "\r" not in text:
            if text:
                assert r.t_lst[0].text == text
                expected_space = "preserve" if text[0].isspace() or text[-1].isspace() else None
                assert r.t_lst[0].get(qn("xml:space")) == expected_space
            else:
                assert r.t_lst == []
        else:
            assert [t.text for t in r.t_lst] == ["a", "b"]

    def it_writes_consecutive_tabs_and_breaks_as_separate_elements(self):
        r = cast(CT_R, element("w:r"))

        r.text = "\t\t\n\r"

        assert [child.tag for child in r] == [
            r.tab_lst[0].tag,
            r.tab_lst[1].tag,
            r.br_lst[0].tag,
            r.br_lst[1].tag,
        ]

    def it_writes_crlf_as_two_break_elements(self):
        r = cast(CT_R, element("w:r"))

        r.text = "a\r\nb"

        assert [(child.tag, child.text) for child in r] == [
            (r.t_lst[0].tag, "a"),
            (r.br_lst[0].tag, None),
            (r.br_lst[1].tag, None),
            (r.t_lst[1].tag, "b"),
        ]

    def it_clears_content_and_preserves_run_properties(self):
        r = cast(CT_R, element('w:r/(w:rPr/w:rStyle{w:val=emphasis},w:t"old",w:tab)'))

        r.clear_content()

        assert r.rPr is not None
        assert r.t_lst == []
        assert r.tab_lst == []

    def it_preserves_comments_and_processing_instructions_when_clearing_content(self):
        r = cast(
            CT_R,
            parse_xml(
                '<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                "<w:rPr/><!-- comment --><?instruction data?><w:t>old</w:t></w:r>"
            ),
        )

        r.clear_content()

        assert [child.tag for child in r] == [
            qn("w:rPr"),
            etree.Comment,
            etree.ProcessingInstruction,
        ]

    @pytest.mark.parametrize(
        ("cxml", "expected_text"),
        [
            ('w:r/(w:t"foo",w:t,w:t" bar ")', "foo bar "),
            ("w:r/(w:tab,w:ptab,w:cr,w:noBreakHyphen)", "\t\t\n-"),
            ("w:r/w:br", "\n"),
            ('w:r/w:br{w:type=textWrapping}', "\n"),
            ('w:r/w:br{w:type=page}', ""),
            ('w:r/w:br{w:type=column}', ""),
            ('w:r/w:br{w:type=unexpected}', ""),
            ('w:r/(w:t"left",w:sym{w:char=f0dc},w:t"right")', "left\uf0dcright"),
        ],
    )
    def it_scans_run_content_without_allocating_run_proxies(self, cxml: str, expected_text: str):
        r = cast(CT_R, element(cxml))

        assert r.text == expected_text

    def it_does_not_leak_text_from_a_drawing_text_box(self):
        r = cast(
            CT_R,
            element(
                'w:r/(w:t"outer",w:drawing/w:inline/w:txbxContent/w:p/w:r/w:t"inner",'
                'w:t"tail")'
            ),
        )

        assert r.text == "outertail"

    def it_does_not_leak_text_from_a_pict_text_box(self):
        r = cast(
            CT_R,
            parse_xml(
                '<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
                'xmlns:v="urn:schemas-microsoft-com:vml">'
                "<w:t>outer</w:t>"
                "<w:pict><v:shape><v:textbox><w:txbxContent><w:p><w:r><w:t>inner</w:t>"
                "</w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict>"
                "<w:t>tail</w:t></w:r>"
            ),
        )

        assert r.text == "outertail"

    def it_raises_when_a_symbol_has_no_character_attribute(self):
        r = cast(CT_R, element("w:r/w:sym"))

        with pytest.raises(InvalidXmlError) as exc_info:
            _ = r.text

        assert str(exc_info.value) == (
            "required 'w:char' attribute not present on element "
            "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}sym"
        )

    def it_raises_value_error_for_an_invalid_symbol_character(self):
        r = cast(CT_R, element('w:r/w:sym{w:char=ZZZZ}'))

        with pytest.raises(ValueError, match="ZZZZ"):
            _ = r.text
