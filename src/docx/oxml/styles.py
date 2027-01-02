"""Custom element classes related to the styles part."""

from __future__ import annotations

from typing import TYPE_CHECKING, Callable, Iterable, NamedTuple, cast
from weakref import ReferenceType, WeakKeyDictionary, WeakSet, ref

from lxml.etree import QName, _Element  # pyright: ignore[reportPrivateUsage]

if TYPE_CHECKING:
    from lxml.etree import _Attrib  # pyright: ignore[reportPrivateUsage]

from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.oxml.shared import CT_DecimalNumber, CT_OnOff, CT_String
from docx.oxml.simpletypes import ST_DecimalNumber, ST_OnOff, ST_String
from docx.oxml.xmlchemy import (
    BaseOxmlElement,
    OptionalAttribute,
    RequiredAttribute,
    ZeroOrMore,
    ZeroOrOne,
)

_W_DEFAULT = qn("w:default")
_W_NAME = qn("w:name")
_W_STYLES = qn("w:styles")
_W_STYLE = qn("w:style")
_W_STYLE_ID = qn("w:styleId")
_W_TYPE = qn("w:type")
_W_VAL = qn("w:val")

_styles_mutation_epoch = 0
_live_attrib_refs: set[ReferenceType[object]] = set()
_attrib_accessed_styles: WeakSet[CT_Styles] = WeakSet()


def _bump_styles_mutation_epoch() -> None:
    global _styles_mutation_epoch
    _styles_mutation_epoch += 1


def _register_live_attrib(attrib_obj: object) -> None:
    """Keep weakly-referenceable live ``_Attrib`` wrappers discoverable."""
    try:
        attrib_ref = ref(attrib_obj)
    except TypeError:
        return
    _live_attrib_refs.difference_update(
        live_ref for live_ref in _live_attrib_refs if live_ref() is None
    )
    _live_attrib_refs.add(attrib_ref)


def register_styles_attrib_access(element: BaseOxmlElement) -> None:
    parent = element.getparent()
    if element.tag == _W_NAME and parent is not None:
        parent = parent.getparent()
    if parent is not None and parent.tag == _W_STYLES:
        _attrib_accessed_styles.add(cast(CT_Styles, parent))


bump_styles_mutation_epoch = _bump_styles_mutation_epoch
register_live_attrib = _register_live_attrib


def styleId_from_name(name: str) -> str:
    """Return the style id corresponding to `name`, taking into account special-case
    names such as 'Heading 1'."""
    return {
        "caption": "Caption",
        "heading 1": "Heading1",
        "heading 2": "Heading2",
        "heading 3": "Heading3",
        "heading 4": "Heading4",
        "heading 5": "Heading5",
        "heading 6": "Heading6",
        "heading 7": "Heading7",
        "heading 8": "Heading8",
        "heading 9": "Heading9",
    }.get(name, name.replace(" ", ""))


class CT_LatentStyles(BaseOxmlElement):
    """`w:latentStyles` element, defining behavior defaults for latent styles and
    containing `w:lsdException` child elements that each override those defaults for a
    named latent style."""

    add_lsdException: Callable[[], CT_LsdException]
    lsdException_lst: list[CT_LsdException]
    lsdException = ZeroOrMore("w:lsdException", successors=())

    count: int | None = OptionalAttribute("w:count", ST_DecimalNumber)  # pyright: ignore[reportAssignmentType]
    defLockedState: bool | None = OptionalAttribute("w:defLockedState", ST_OnOff)  # pyright: ignore[reportAssignmentType]
    defQFormat: bool | None = OptionalAttribute("w:defQFormat", ST_OnOff)  # pyright: ignore[reportAssignmentType]
    defSemiHidden: bool | None = OptionalAttribute("w:defSemiHidden", ST_OnOff)  # pyright: ignore[reportAssignmentType]
    defUIPriority: int | None = OptionalAttribute("w:defUIPriority", ST_DecimalNumber)  # pyright: ignore[reportAssignmentType]
    defUnhideWhenUsed: bool | None = OptionalAttribute("w:defUnhideWhenUsed", ST_OnOff)  # pyright: ignore[reportAssignmentType]

    def bool_prop(self, attr_name: str) -> bool:
        """Return the boolean value of the attribute having `attr_name`, or |False| if
        not present."""
        if attr_name == "defLockedState":
            value = self.defLockedState
        elif attr_name == "defQFormat":
            value = self.defQFormat
        elif attr_name == "defSemiHidden":
            value = self.defSemiHidden
        elif attr_name == "defUnhideWhenUsed":
            value = self.defUnhideWhenUsed
        else:
            raise ValueError(f"unsupported boolean property: {attr_name}")
        if value is None:
            return False
        return value

    def get_by_name(self, name: str) -> CT_LsdException | None:
        """Return the `w:lsdException` child having `name`, or |None| if not found."""
        return next(
            (
                exception
                for exception in self.lsdException_lst
                if exception.get(_W_NAME) == name
            ),
            None,
        )

    def set_bool_prop(self, attr_name: str, value: object) -> None:
        """Set the on/off attribute having `attr_name` to `value`."""
        bool_value = bool(value)
        if attr_name == "defLockedState":
            self.defLockedState = bool_value
        elif attr_name == "defQFormat":
            self.defQFormat = bool_value
        elif attr_name == "defSemiHidden":
            self.defSemiHidden = bool_value
        elif attr_name == "defUnhideWhenUsed":
            self.defUnhideWhenUsed = bool_value
        else:
            raise ValueError(f"unsupported boolean property: {attr_name}")


class CT_LsdException(BaseOxmlElement):
    """``<w:lsdException>`` element, defining override visibility behaviors for a named
    latent style."""

    locked: bool | None = OptionalAttribute("w:locked", ST_OnOff)  # pyright: ignore[reportAssignmentType]
    name: str = RequiredAttribute("w:name", ST_String)  # pyright: ignore[reportAssignmentType]
    qFormat: bool | None = OptionalAttribute("w:qFormat", ST_OnOff)  # pyright: ignore[reportAssignmentType]
    semiHidden: bool | None = OptionalAttribute("w:semiHidden", ST_OnOff)  # pyright: ignore[reportAssignmentType]
    uiPriority: int | None = OptionalAttribute("w:uiPriority", ST_DecimalNumber)  # pyright: ignore[reportAssignmentType]
    unhideWhenUsed: bool | None = OptionalAttribute("w:unhideWhenUsed", ST_OnOff)  # pyright: ignore[reportAssignmentType]

    def delete(self):
        """Remove this `w:lsdException` element from the XML document."""
        parent = self.getparent()
        if parent is None:
            raise ValueError("cannot delete an element without a parent")
        parent.remove(self)

    def on_off_prop(self, attr_name: str) -> bool | None:
        """Return the boolean value of the attribute having `attr_name`, or |None| if
        not present."""
        if attr_name == "locked":
            return self.locked
        if attr_name == "qFormat":
            return self.qFormat
        if attr_name == "semiHidden":
            return self.semiHidden
        if attr_name == "unhideWhenUsed":
            return self.unhideWhenUsed
        raise ValueError(f"unsupported on/off property: {attr_name}")

    def set_on_off_prop(self, attr_name: str, value: bool | None) -> None:
        """Set the on/off attribute having `attr_name` to `value`."""
        if attr_name == "locked":
            self.locked = value
        elif attr_name == "qFormat":
            self.qFormat = value
        elif attr_name == "semiHidden":
            self.semiHidden = value
        elif attr_name == "unhideWhenUsed":
            self.unhideWhenUsed = value
        else:
            raise ValueError(f"unsupported on/off property: {attr_name}")


class CT_Style(BaseOxmlElement):
    """A ``<w:style>`` element, representing a style definition."""

    _tag_seq = (
        "w:name",
        "w:aliases",
        "w:basedOn",
        "w:next",
        "w:link",
        "w:autoRedefine",
        "w:hidden",
        "w:uiPriority",
        "w:semiHidden",
        "w:unhideWhenUsed",
        "w:qFormat",
        "w:locked",
        "w:personal",
        "w:personalCompose",
        "w:personalReply",
        "w:rsid",
        "w:pPr",
        "w:rPr",
        "w:tblPr",
        "w:trPr",
        "w:tcPr",
        "w:tblStylePr",
    )
    name: CT_String | None = ZeroOrOne("w:name", successors=_tag_seq[1:])  # pyright: ignore[reportAssignmentType]
    get_or_add_name: Callable[[], CT_String]
    _add_name: Callable[[], CT_String]
    _remove_name: Callable[[], None]
    basedOn: CT_String | None = ZeroOrOne("w:basedOn", successors=_tag_seq[3:])  # pyright: ignore[reportAssignmentType]
    get_or_add_basedOn: Callable[[], CT_String]
    _add_basedOn: Callable[[], CT_String]
    _remove_basedOn: Callable[[], None]
    next: CT_String | None = ZeroOrOne("w:next", successors=_tag_seq[4:])  # pyright: ignore[reportAssignmentType]
    get_or_add_next: Callable[[], CT_String]
    _add_next: Callable[[], CT_String]
    _remove_next: Callable[[], None]
    uiPriority: CT_DecimalNumber | None = ZeroOrOne("w:uiPriority", successors=_tag_seq[8:])  # pyright: ignore[reportAssignmentType]
    _add_uiPriority: Callable[[], CT_DecimalNumber]
    _remove_uiPriority: Callable[[], None]
    semiHidden: CT_OnOff | None = ZeroOrOne("w:semiHidden", successors=_tag_seq[9:])  # pyright: ignore[reportAssignmentType]
    _add_semiHidden: Callable[[], CT_OnOff]
    _remove_semiHidden: Callable[[], None]
    unhideWhenUsed: CT_OnOff | None = ZeroOrOne("w:unhideWhenUsed", successors=_tag_seq[10:])  # pyright: ignore[reportAssignmentType]
    _add_unhideWhenUsed: Callable[[], CT_OnOff]
    _remove_unhideWhenUsed: Callable[[], None]
    qFormat: CT_OnOff | None = ZeroOrOne("w:qFormat", successors=_tag_seq[11:])  # pyright: ignore[reportAssignmentType]
    _add_qFormat: Callable[[], CT_OnOff]
    _remove_qFormat: Callable[[], None]
    locked: CT_OnOff | None = ZeroOrOne("w:locked", successors=_tag_seq[12:])  # pyright: ignore[reportAssignmentType]
    _add_locked: Callable[[], CT_OnOff]
    _remove_locked: Callable[[], None]
    pPr: BaseOxmlElement | None = ZeroOrOne("w:pPr", successors=_tag_seq[17:])  # pyright: ignore[reportAssignmentType]
    rPr: BaseOxmlElement | None = ZeroOrOne("w:rPr", successors=_tag_seq[18:])  # pyright: ignore[reportAssignmentType]
    del _tag_seq

    type: WD_STYLE_TYPE | None = OptionalAttribute(  # pyright: ignore[reportAssignmentType]
        "w:type", WD_STYLE_TYPE
    )
    styleId: str | None = OptionalAttribute(  # pyright: ignore[reportAssignmentType]
        "w:styleId", ST_String
    )
    default = OptionalAttribute("w:default", ST_OnOff)
    customStyle: bool | None = OptionalAttribute("w:customStyle", ST_OnOff)  # pyright: ignore[reportAssignmentType]

    @property
    def basedOn_val(self) -> str | None:
        """Value of `w:basedOn/@w:val` or |None| if not present."""
        basedOn = self.basedOn
        if basedOn is None:
            return None
        return basedOn.val

    @basedOn_val.setter
    def basedOn_val(self, value: str | None) -> None:
        if value is None:
            self._remove_basedOn()
        else:
            self.get_or_add_basedOn().val = value

    @property
    def base_style(self):
        """Sibling CT_Style element this style is based on or |None| if no base style or
        base style not found."""
        basedOn = self.basedOn
        if basedOn is None:
            return None
        styles = self.getparent()
        if styles is None:
            return None
        base_style = cast(CT_Styles, styles).get_by_id(basedOn.val)
        if base_style is None:
            return None
        return base_style

    def delete(self):
        """Remove this `w:style` element from its parent `w:styles` element."""
        parent = self.getparent()
        if parent is None:
            raise ValueError("cannot delete an element without a parent")
        parent.remove(self)

    def set(
        self, key: str | bytes | bytearray | QName, value: str | bytes | bytearray | QName
    ) -> None:
        _bump_styles_mutation_epoch()
        super().set(key, value)

    def addnext(self, element: _Element) -> None:
        _bump_styles_mutation_epoch()
        super().addnext(element)

    def addprevious(self, element: _Element) -> None:
        _bump_styles_mutation_epoch()
        super().addprevious(element)

    @property
    def attrib(self) -> _Attrib:
        attr = super().attrib
        _bump_styles_mutation_epoch()
        _register_live_attrib(attr)
        register_styles_attrib_access(self)
        return attr

    @property
    def locked_val(self) -> bool:
        """Value of `w:locked/@w:val` or |False| if not present."""
        locked = self.locked
        if locked is None:
            return False
        return locked.val

    @locked_val.setter
    def locked_val(self, value: bool | None) -> None:
        self._remove_locked()
        if value is True:
            locked = self._add_locked()
            locked.val = value

    @property
    def name_val(self) -> str | None:
        """Value of ``<w:name>`` child or |None| if not present."""
        name = self.name
        if name is None:
            return None
        return name.val

    @name_val.setter
    def name_val(self, value: str | None) -> None:
        _bump_styles_mutation_epoch()
        self._remove_name()
        if value is not None:
            name = self._add_name()
            name.val = value

    @property
    def next_style(self) -> CT_Style | None:
        """Sibling CT_Style element identified by the value of `w:name/@w:val` or |None|
        if no value is present or no style with that style id is found."""
        next = self.next
        if next is None:
            return None
        styles = self.getparent()
        if styles is None:
            return None
        return cast(CT_Styles, styles).get_by_id(next.val)  # None if not found

    @property
    def qFormat_val(self) -> bool:
        """Value of `w:qFormat/@w:val` or |False| if not present."""
        qFormat = self.qFormat
        if qFormat is None:
            return False
        return qFormat.val

    @qFormat_val.setter
    def qFormat_val(self, value: bool | None) -> None:
        self._remove_qFormat()
        if value:
            self._add_qFormat()

    @property
    def semiHidden_val(self) -> bool:
        """Value of ``<w:semiHidden>`` child or |False| if not present."""
        semiHidden = self.semiHidden
        if semiHidden is None:
            return False
        return semiHidden.val

    @semiHidden_val.setter
    def semiHidden_val(self, value: bool | None) -> None:
        self._remove_semiHidden()
        if value is True:
            semiHidden = self._add_semiHidden()
            semiHidden.val = value

    @property
    def uiPriority_val(self) -> int | None:
        """Value of ``<w:uiPriority>`` child or |None| if not present."""
        uiPriority = self.uiPriority
        if uiPriority is None:
            return None
        return uiPriority.val

    @uiPriority_val.setter
    def uiPriority_val(self, value: int | None) -> None:
        self._remove_uiPriority()
        if value is not None:
            uiPriority = self._add_uiPriority()
            uiPriority.val = value

    @property
    def unhideWhenUsed_val(self) -> bool:
        """Value of `w:unhideWhenUsed/@w:val` or |False| if not present."""
        unhideWhenUsed = self.unhideWhenUsed
        if unhideWhenUsed is None:
            return False
        return unhideWhenUsed.val

    @unhideWhenUsed_val.setter
    def unhideWhenUsed_val(self, value: bool | None) -> None:
        self._remove_unhideWhenUsed()
        if value is True:
            unhideWhenUsed = self._add_unhideWhenUsed()
            unhideWhenUsed.val = value


class CT_Styles(BaseOxmlElement):
    """``<w:styles>`` element, the root element of a styles part, i.e. styles.xml."""

    _tag_seq = ("w:docDefaults", "w:latentStyles", "w:style")
    latentStyles: CT_LatentStyles | None = ZeroOrOne("w:latentStyles", successors=_tag_seq[2:])  # pyright: ignore[reportAssignmentType]
    get_or_add_latentStyles: Callable[[], CT_LatentStyles]
    _add_latentStyles: Callable[[], CT_LatentStyles]
    _remove_latentStyles: Callable[[], None]
    add_style: Callable[[], CT_Style]
    style_lst: list[CT_Style]
    style = ZeroOrMore("w:style", successors=())
    del _tag_seq

    def __setitem__(self, key: int | slice, value: Iterable[_Element]) -> None:
        _bump_styles_mutation_epoch()
        if isinstance(key, slice):
            super().__setitem__(key, value)
            return
        if not isinstance(value, _Element):
            raise TypeError("an integer index requires a single XML element")
        old_element = super().__getitem__(key)
        super().replace(old_element, value)

    def __delitem__(self, key: int | slice) -> None:
        _bump_styles_mutation_epoch()
        super().__delitem__(key)

    def append(self, element: _Element) -> None:
        _bump_styles_mutation_epoch()
        super().append(element)

    def extend(  # pyright: ignore[reportIncompatibleMethodOverride]
        self, elements: Iterable[_Element]
    ) -> None:
        _bump_styles_mutation_epoch()
        super().extend(elements)

    def insert(self, index: int, element: _Element) -> None:
        _bump_styles_mutation_epoch()
        super().insert(index, element)

    def remove(self, element: _Element) -> None:
        _bump_styles_mutation_epoch()
        super().remove(element)

    def replace(self, old_element: _Element, new_element: _Element) -> None:
        _bump_styles_mutation_epoch()
        super().replace(old_element, new_element)

    def _insert_style(self, style: CT_Style) -> CT_Style:
        self.append(style)
        return style

    def add_style_of_type(
        self, name: str, style_type: WD_STYLE_TYPE, builtin: bool
    ) -> CT_Style:
        """Return a newly added `w:style` element having `name` and `style_type`.

        `w:style/@customStyle` is set based on the value of `builtin`.
        """
        style = self.add_style()
        style.type = style_type
        style.customStyle = None if builtin else True
        style.styleId = styleId_from_name(name)
        style.name_val = name
        return style

    def default_for(self, style_type: WD_STYLE_TYPE) -> CT_Style | None:
        """Return `w:style[@w:type="*{style_type}*][-1]` or |None| if not found."""
        index, _ = _get_styles_index(self)
        if style_type not in index.defaults:
            matches = [
                style
                for style in self._iter_styles()
                if style.type == style_type and style.default
            ]
            index.defaults[style_type] = matches[-1] if matches else None
        return index.defaults[style_type]

    def get_by_id(self, styleId: str) -> CT_Style | None:
        """`w:style` child where @styleId = `styleId`.

        |None| if not found.
        """
        index, freshly_built = _get_styles_index(self)
        style = index.by_id.get(styleId)
        if style is not None and style.getparent() is self and style.get(_W_STYLE_ID) == styleId:
            return style
        if freshly_built:
            return index.by_id.get(styleId)
        return _rebuild_styles_index(self).by_id.get(styleId)

    def get_by_name(self, name: str) -> CT_Style | None:
        """`w:style` child with `w:name` grandchild having value `name`.

        |None| if not found.
        """
        index, freshly_built = _get_styles_index(self)
        style = index.by_name.get(name)
        if style is not None:
            name_elm = style.find(_W_NAME)
            if style.getparent() is self and name_elm is not None and name_elm.get(_W_VAL) == name:
                return style
        if freshly_built:
            return index.by_name.get(name)
        return _rebuild_styles_index(self).by_name.get(name)

    def _iter_styles(self):
        """Generate each of the `w:style` child elements in document order."""
        return (cast(CT_Style, style) for style in self.findall(_W_STYLE))


class _StylesIndex(NamedTuple):
    token: int
    by_id: dict[str, CT_Style]
    by_name: dict[str, CT_Style]
    defaults: dict[WD_STYLE_TYPE, CT_Style | None]


_styles_index: WeakKeyDictionary[CT_Styles, _StylesIndex] = WeakKeyDictionary()


def _styles_index_token(styles_elm: CT_Styles) -> int:
    return _styles_mutation_epoch


def _build_styles_index(styles_elm: CT_Styles) -> _StylesIndex:
    by_id: dict[str, CT_Style] = {}
    by_name: dict[str, CT_Style] = {}
    defaults: dict[WD_STYLE_TYPE, CT_Style | None] = {}
    for style in styles_elm.findall(_W_STYLE):
        style = cast(CT_Style, style)
        style_id = style.get(_W_STYLE_ID)
        if style_id is not None and style_id not in by_id:
            by_id[style_id] = style
        name = style.find(_W_NAME)
        name_val = None if name is None else name.get(_W_VAL)
        if name_val is not None and name_val not in by_name:
            by_name[name_val] = style
    return _StylesIndex(_styles_index_token(styles_elm), by_id, by_name, defaults)


def _get_styles_index(styles_elm: CT_Styles) -> tuple[_StylesIndex, bool]:
    if styles_elm in _attrib_accessed_styles:
        return _rebuild_styles_index(styles_elm), True
    token = _styles_index_token(styles_elm)
    index = _styles_index.get(styles_elm)
    if index is None or index.token != token:
        index = _build_styles_index(styles_elm)
        _styles_index[styles_elm] = index
        return index, True
    return index, False


def _rebuild_styles_index(styles_elm: CT_Styles) -> _StylesIndex:
    index = _build_styles_index(styles_elm)
    _styles_index[styles_elm] = index
    return index
