"""Batch Open XML construction helpers for large generated documents."""

from __future__ import annotations

from typing import TYPE_CHECKING, Iterable
from xml.sax.saxutils import escape, quoteattr

from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import nsdecls, qn
from docx.oxml.parser import OxmlElement, parse_xml

if TYPE_CHECKING:
    from lxml.etree import _Element

    from docx.document import Document
    from docx.oxml.document import CT_Body
    from docx.oxml.text.paragraph import CT_P


_XML_SPACE = qn("xml:space")
_W_VAL = qn("w:val")


class BulkDocumentBuilder:
    """Build a document body with fewer Python proxy allocations.

    This helper is intended for generated documents containing many plain-text
    paragraphs. It writes the same paragraph and run XML used by the regular public
    API, then returns the normal :class:`~docx.document.Document` for further editing
    or saving.
    """

    def __init__(self, document: Document):
        self._document = document
        self._body: CT_Body = document._element.required_body
        self._style_ids: dict[str, str] = {}

    @classmethod
    def new(cls) -> BulkDocumentBuilder:
        """Return a builder backed by a new default document."""
        from docx.api import Document

        return cls(Document())

    @property
    def document(self) -> Document:
        """Return the regular document object backed by this builder."""
        return self._document

    def add_paragraph(self, text: str = "", style: str | None = None) -> CT_P:
        """Append one plain-text paragraph and return its XML element.

        ``text`` uses the same tab and line-break conversion as
        :meth:`docx.document.Document.add_paragraph`. ``style`` accepts a style name.
        """
        paragraph = self._body.add_p()
        if style is not None:
            style_id = self._style_id(style)
            pPr = OxmlElement("w:pPr")
            pPr.append(OxmlElement("w:pStyle", attrs={_W_VAL: style_id}))
            paragraph.insert(0, pPr)
        if text:
            run = OxmlElement("w:r")
            _append_text(run, text)
            paragraph.append(run)
        return paragraph

    def add_paragraphs(self, texts: Iterable[str], style: str | None = None) -> int:
        """Append each text value as a paragraph and return the number added.

        The input is serialized as one XML fragment and attached to the document in
        one operation. This is the main performance benefit over repeated public API
        calls for large generated documents.
        """
        style_id = self._style_id(style) if style is not None else None
        paragraphs = [_paragraph_xml(text, style_id) for text in texts]
        if not paragraphs:
            return 0

        batch = parse_xml(f"<w:batch {nsdecls('w')}>{''.join(paragraphs)}</w:batch>")
        sectPr = self._body.sectPr
        if sectPr is not None:
            self._body.remove(sectPr)
        self._body.extend(iter(batch))
        if sectPr is not None:
            self._body.append(sectPr)
        return len(paragraphs)

    def _style_id(self, style: str) -> str:
        style_id = self._style_ids.get(style)
        if style_id is None:
            style_id = self._document.styles.get_style_id(style, WD_STYLE_TYPE.PARAGRAPH)
            if style_id is None:
                raise ValueError(f"paragraph style not found: {style}")
            self._style_ids[style] = style_id
        return style_id


def _append_text(run: _Element, text: str) -> None:
    start = 0
    for index, char in enumerate(text):
        if char not in "\t\r\n":
            continue
        if start < index:
            run.append(_new_text_element(text[start:index]))
        run.append(OxmlElement("w:tab" if char == "\t" else "w:br"))
        start = index + 1
    if start < len(text):
        run.append(_new_text_element(text[start:]))


def _new_text_element(text: str) -> _Element:
    text_element = OxmlElement("w:t")
    if len(text.strip()) < len(text):
        text_element.set(_XML_SPACE, "preserve")
    text_element.text = text
    return text_element


def _paragraph_xml(text: str, style_id: str | None) -> str:
    pPr = "" if style_id is None else f"<w:pPr><w:pStyle w:val={quoteattr(style_id)}/></w:pPr>"
    run = "" if not text else f"<w:r>{_run_content_xml(text)}</w:r>"
    return f"<w:p>{pPr}{run}</w:p>"


def _run_content_xml(text: str) -> str:
    content: list[str] = []
    start = 0
    for index, char in enumerate(text):
        if char not in "\t\r\n":
            continue
        if start < index:
            content.append(_text_xml(text[start:index]))
        content.append("<w:tab/>" if char == "\t" else "<w:br/>")
        start = index + 1
    if start < len(text):
        content.append(_text_xml(text[start:]))
    return "".join(content)


def _text_xml(text: str) -> str:
    xml_space = ' xml:space="preserve"' if len(text.strip()) < len(text) else ""
    return f"<w:t{xml_space}>{escape(text)}</w:t>"
