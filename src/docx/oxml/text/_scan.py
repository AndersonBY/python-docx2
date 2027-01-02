# pyright: reportPrivateUsage=false

"""Low-level XML text scanning helpers."""

from __future__ import annotations

from collections.abc import Callable

from lxml import etree

from docx.oxml.exceptions import InvalidXmlError
from docx.oxml.ns import qn

_W_BR = qn("w:br")
_W_CHAR = qn("w:char")
_W_CR = qn("w:cr")
_W_HYPERLINK = qn("w:hyperlink")
_W_NOBREAK_HYPHEN = qn("w:noBreakHyphen")
_W_P = qn("w:p")
_W_PPR = qn("w:pPr")
_W_PTAB = qn("w:ptab")
_W_R = qn("w:r")
_W_SYM = qn("w:sym")
_W_T = qn("w:t")
_W_TAB = qn("w:tab")
_W_TYPE = qn("w:type")


def append_run_text(r: etree._Element, append: Callable[[str], None]) -> None:
    """Append the semantic text of direct run children to ``append``."""
    for child in r:
        tag = child.tag
        if tag == _W_T:
            if child.text:
                append(child.text)
        elif tag == _W_TAB or tag == _W_PTAB:  # noqa: SIM109
            append("\t")
        elif tag == _W_CR:
            append("\n")
        elif tag == _W_NOBREAK_HYPHEN:
            append("-")
        elif tag == _W_BR:
            br_type = child.get(_W_TYPE)
            if br_type is None or br_type == "textWrapping":
                append("\n")
        elif tag == _W_SYM:
            char = child.get(_W_CHAR)
            if char is None:
                raise InvalidXmlError(
                    f"required 'w:char' attribute not present on element {child.tag}"
                )
            append(chr(int(char, 16)))


def run_text(r: etree._Element) -> str:
    """Return the semantic text of a run."""
    parts: list[str] = []
    append_run_text(r, parts.append)
    return "".join(parts)


def append_hyperlink_text(hyperlink: etree._Element, append: Callable[[str], None]) -> None:
    """Append the semantic text of direct hyperlink runs to ``append``."""
    for child in hyperlink:
        if child.tag == _W_R:
            append_run_text(child, append)


def hyperlink_text(hyperlink: etree._Element) -> str:
    """Return the semantic text of a hyperlink."""
    parts: list[str] = []
    append_hyperlink_text(hyperlink, parts.append)
    return "".join(parts)


def append_paragraph_text(element: etree._Element, append: Callable[[str], None]) -> None:
    """Append semantic paragraph text, traversing supported inline wrappers."""
    for child in element:
        tag = child.tag
        if tag == _W_R:
            append_run_text(child, append)
        elif tag == _W_HYPERLINK:
            append_hyperlink_text(child, append)
        elif tag != _W_PPR:
            append_paragraph_text(child, append)


def paragraph_text(p: etree._Element) -> str:
    """Return the semantic text of a paragraph."""
    parts: list[str] = []
    append_paragraph_text(p, parts.append)
    return "".join(parts)


def tc_text(tc: etree._Element) -> str:
    """Return the semantic text of direct paragraph children of a table cell."""
    parts: list[str] = []
    append = parts.append
    has_paragraph = False
    for child in tc:
        if child.tag == _W_P:
            if has_paragraph:
                append("\n")
            append_paragraph_text(child, append)
            has_paragraph = True
    return "".join(parts)
