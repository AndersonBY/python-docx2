"""Test suite for the docx.oxml.styles module."""

import gc
from typing import cast
from weakref import ref

import pytest

from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.oxml.parser import OxmlElement, parse_xml
from docx.oxml.styles import CT_Style, CT_Styles, _styles_index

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

    def it_uses_first_duplicate_id_and_name_and_last_default(self):
        styles = cast(
            CT_Styles,
            element(
                "w:styles/("
                "w:style{w:type=paragraph,w:default=1,w:styleId=duplicate}/w:name{w:val=Same},"
                "w:style{w:type=paragraph,w:default=1,w:styleId=duplicate}/w:name{w:val=Same})"
            ),
        )

        assert styles.get_by_id("duplicate") is styles[0]
        assert styles.get_by_name("Same") is styles[0]
        assert styles.default_for(WD_STYLE_TYPE.PARAGRAPH) is styles[1]

    def it_invalidates_the_index_for_live_attribute_wrappers(self):
        styles = cast(
            CT_Styles,
            element(
                "w:styles/("
                "w:style{w:type=paragraph,w:default=1,w:styleId=first}/w:name{w:val=First},"
                "w:style{w:type=paragraph,w:styleId=second}/w:name{w:val=Second},"
                "w:style{w:type=paragraph,w:styleId=third}/w:name{w:val=Third})"
            ),
        )
        s0, s1, s2 = styles[:]

        assert styles.default_for(WD_STYLE_TYPE.PARAGRAPH) is s0

        attrib = s1.attrib
        attrib[qn("w:default")] = "1"
        assert styles.default_for(WD_STYLE_TYPE.PARAGRAPH) is s1
        attrib[qn("w:default")] = "0"
        assert styles.default_for(WD_STYLE_TYPE.PARAGRAPH) is s0

        s1.attrib[qn("w:styleId")] = "Dup"
        assert styles.get_by_id("Dup") is s1
        del s1.attrib[qn("w:styleId")]
        assert styles.get_by_id("Dup") is None

        name_elm = s1.find(qn("w:name"))
        assert name_elm is not None
        name_elm.attrib[qn("w:val")] = "Renamed"
        assert styles.get_by_name("Renamed") is s1
        assert styles.get_by_name("Second") is None

    def it_invalidates_the_index_for_middle_replacement_and_reordering(self):
        styles = cast(
            CT_Styles,
            element(
                "w:styles/("
                "w:style{w:type=paragraph,w:styleId=first},"
                "w:style{w:type=paragraph,w:default=1,w:styleId=middle},"
                "w:style{w:type=paragraph,w:default=1,w:styleId=last},"
                "w:style{w:type=paragraph,w:styleId=tail})"
            ),
        )
        first, middle, last, tail = styles[:]
        assert styles.default_for(WD_STYLE_TYPE.PARAGRAPH) is last

        replacement = cast(CT_Style, OxmlElement("w:style"))
        replacement.set(qn("w:styleId"), "replacement")
        styles[1] = replacement
        assert styles.get_by_id("middle") is None
        assert styles.get_by_id("replacement") is replacement

        first, replacement, last, tail = styles[:]
        first.set(qn("w:default"), "0")
        replacement.set(qn("w:type"), "paragraph")
        replacement.set(qn("w:default"), "1")
        last.set(qn("w:default"), "1")
        first.addnext(last)
        assert styles.default_for(WD_STYLE_TYPE.PARAGRAPH) is replacement
        last.addprevious(tail)
        assert styles.default_for(WD_STYLE_TYPE.PARAGRAPH) is replacement

    def it_does_not_validate_unrelated_style_attributes_while_indexing(self):
        malformed_default = cast(
            CT_Styles,
            element(
                "w:styles/w:style{w:type=character,w:default=bogus,w:styleId=bad}"
                "/w:name{w:val=Bad}"
            ),
        )
        assert malformed_default.get_by_id("bad") is malformed_default[0]
        assert malformed_default.get_by_name("Bad") is malformed_default[0]
        assert malformed_default.default_for(WD_STYLE_TYPE.PARAGRAPH) is None

        invalid_type = cast(
            CT_Styles,
            element(
                "w:styles/w:style{w:type=invalid,w:default=1,w:styleId=invalid}"
                "/w:name{w:val=Invalid}"
            ),
        )
        assert invalid_type.get_by_id("invalid") is invalid_type[0]
        assert invalid_type.get_by_name("Invalid") is invalid_type[0]

    def it_invalidates_the_index_for_proxy_and_raw_mutations(self):
        styles = cast(
            CT_Styles,
            element(
                "w:styles/("
                "w:style{w:type=paragraph,w:styleId=first}/w:name{w:val=First},"
                "w:style{w:type=paragraph,w:styleId=middle}/w:name{w:val=Middle})"
            ),
        )
        first, middle = styles[:]

        assert styles.get_by_id("first") is first
        assert styles.get_by_name("First") is first

        first.set(qn("w:styleId"), "renamed-id")
        name = first.find(qn("w:name"))
        assert name is not None
        name.set(qn("w:val"), "Renamed")
        assert styles.get_by_id("first") is None
        assert styles.get_by_id("renamed-id") is first
        assert styles.get_by_name("First") is None
        assert styles.get_by_name("Renamed") is first

        styles.remove(middle)
        appended = cast(CT_Style, OxmlElement("w:style"))
        appended.set(qn("w:styleId"), "appended")
        appended.set(qn("w:type"), "paragraph")
        styles.append(appended)
        assert styles.get_by_id("middle") is None
        assert styles.get_by_id("appended") is appended

        appended.set(qn("w:default"), "1")
        assert styles.default_for(WD_STYLE_TYPE.PARAGRAPH) is appended

    def it_drops_index_entries_when_the_styles_tree_is_collected(self):
        styles = cast(CT_Styles, element("w:styles/w:style{w:styleId=temporary}"))
        styles.get_by_id("temporary")
        styles_ref = ref(styles)
        del styles
        gc.collect()

        assert styles_ref() is None
        assert not _styles_index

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
