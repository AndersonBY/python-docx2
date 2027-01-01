"""Test suite for the docx.oxml.styles module."""

from typing import cast

import pytest

from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.parser import parse_xml
from docx.oxml.styles import CT_Styles

from ..unitutil.cxml import element, xml


class DescribeCT_Styles:
    def it_can_add_a_style_of_type(self, add_fixture):
        styles, name, style_type, builtin, expected_xml = add_fixture
        style = styles.add_style_of_type(name, style_type, builtin)
        assert styles.xml == expected_xml
        assert style is styles[-1]

    def it_can_find_a_style_name_containing_quotes(self):
        styles = cast(
            CT_Styles,
            parse_xml(
                b'<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                b'<w:style w:styleId="quoted"><w:name '
                b'w:val="A &quot;quoted&quot; style"/></w:style>'
                b"</w:styles>"
            ),
        )

        assert styles.get_by_name('A "quoted" style') is styles[0]

    def it_can_find_a_style_id_containing_quotes(self):
        styles = cast(
            CT_Styles,
            parse_xml(
                b'<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                b'<w:style w:styleId="id&quot;quoted"/>'
                b"</w:styles>"
            ),
        )

        assert styles.get_by_id('id"quoted') is styles[0]

    # fixtures -------------------------------------------------------

    @pytest.fixture(
        params=[
            (
                "w:styles",
                "Foo Bar",
                WD_STYLE_TYPE.LIST,
                False,
                "w:styles/w:style{w:type=numbering,w:customStyle=1,w:styleId=FooBar"
                "}/w:name{w:val=Foo Bar}",
            ),
            (
                "w:styles",
                "heading 1",
                WD_STYLE_TYPE.PARAGRAPH,
                True,
                "w:styles/w:style{w:type=paragraph,w:styleId=Heading1}/w:name{w:val=heading 1}",
            ),
        ]
    )
    def add_fixture(self, request):
        styles_cxml, name, style_type, builtin, expected_cxml = request.param
        styles = element(styles_cxml)
        expected_xml = xml(expected_cxml)
        return styles, name, style_type, builtin, expected_xml
