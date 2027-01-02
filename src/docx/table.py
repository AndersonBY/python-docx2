"""The |Table| object and related proxy classes."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import TYPE_CHECKING, cast, overload

from typing_extensions import TypeAlias

from docx.blkcntnr import BlockItemContainer
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml.simpletypes import ST_Merge
from docx.oxml.table import (
    CT_TblGridCol,
    _prev_tr_or_none,
    _row_cache_token,
    _tbl_cache_token,
)
from docx.shared import Emu, Inches, Parented, StoryChild, lazyproperty

if TYPE_CHECKING:
    import docx.types as t
    from docx.enum.table import WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT, WD_TABLE_DIRECTION
    from docx.oxml.table import CT_Row, CT_Tbl, CT_TblGrid, CT_TblPr, CT_Tc
    from docx.shared import Length
    from docx.styles.style import (
        ParagraphStyle,
        _TableStyle,
    )

TableParent: TypeAlias = "Table | _Columns | _Rows"
RowCacheToken: TypeAlias = tuple[int, object, object]
TableCacheToken: TypeAlias = tuple[int, int, int, object, object]

_W_TBL_GRID = qn("w:tblGrid")


class Table(StoryChild):
    """Proxy class for a WordprocessingML ``<w:tbl>`` element."""

    _element: CT_Tbl
    _parent: t.ProvidesStoryPart

    def __init__(self, tbl: CT_Tbl, parent: t.ProvidesStoryPart):
        self._parent = parent
        self._element = self._tbl = tbl

    def add_column(self, width: Length):
        """Return a |_Column| object of `width`, newly added rightmost to the table."""
        tblGrid = self._tbl.tblGrid
        gridCol = tblGrid.add_gridCol()
        gridCol.w = width
        width_twips = Emu(width).twips
        for tr in self._tbl.tr_lst:
            tr._add_tc_with_width_twips(width_twips)
        return _Column(gridCol, self)

    def add_row(self):
        """Return a |_Row| instance, newly added bottom-most to the table."""
        tbl = self._tbl
        tr = tbl.add_tr()
        for gridCol in tbl.tblGrid.gridCol_lst:
            width = gridCol.w
            width_twips = None if width is None else Emu(width).twips
            tr._add_tc_with_width_twips(width_twips)
        return _Row(tr, self)

    @property
    def alignment(self) -> WD_TABLE_ALIGNMENT | None:
        """Read/write.

        A member of :ref:`WdRowAlignment` or None, specifying the positioning of this
        table between the page margins. |None| if no setting is specified, causing the
        effective value to be inherited from the style hierarchy.
        """
        return self._tblPr.alignment

    @alignment.setter
    def alignment(self, value: WD_TABLE_ALIGNMENT | None):
        self._tblPr.alignment = value

    @property
    def autofit(self) -> bool:
        """|True| if column widths can be automatically adjusted to improve the fit of
        cell contents.

        |False| if table layout is fixed. Column widths are adjusted in either case if
        total column width exceeds page width. Read/write boolean.
        """
        return self._tblPr.autofit

    @autofit.setter
    def autofit(self, value: bool):
        self._tblPr.autofit = value

    def cell(self, row_idx: int, col_idx: int) -> _Cell:
        """|_Cell| at `row_idx`, `col_idx` intersection.

        (0, 0) is the top, left-most cell.
        """
        tr = self._tbl.tr_lst[row_idx]
        return self._cell_at_grid_offset(tr, col_idx)

    def column_cells(self, column_idx: int) -> list[_Cell]:
        """Sequence of cells in the column at `column_idx` in this table."""
        cells: list[_Cell] = []
        cell_cache: dict[CT_Tc, _Cell] = {}
        for tr in self._tbl.tr_lst:
            try:
                cells.append(self._cell_at_grid_offset(tr, column_idx, cell_cache))
            except ValueError:
                continue
        return cells

    def _all_column_cells(self) -> dict[int, tuple[_Cell, ...]]:
        """Return the cells occupying each present layout-grid column."""
        columns_by_idx: dict[int, list[_Cell]] = {}
        cell_cache: dict[CT_Tc, _Cell] = {}
        prev_row_layout: list[tuple[int, CT_Tc, int]] | None = None
        for tr in self._tbl.tr_lst:
            tcs = tr.tc_lst
            above_by_offset: dict[int, tuple[CT_Tc, int]] | None = None
            row_layout: list[tuple[int, CT_Tc, int]] = []
            current_offset = tr.grid_before
            for tc in tcs:
                vmerge, span = tc._tc_pr_vmerge_and_span()
                row_layout.append((current_offset, tc, span))
                if vmerge == ST_Merge.CONTINUE and prev_row_layout is not None:
                    if above_by_offset is None:
                        above_by_offset = {
                            offset: (above_tc, above_span)
                            for offset, above_tc, above_span in prev_row_layout
                        }
                    above_info = above_by_offset.get(current_offset)
                    if (
                        above_info is not None
                        and above_info[1] == span
                        and above_info[0] in cell_cache
                    ):
                        cell_cache[tc] = cell_cache[above_info[0]]
                cell = self._cell_for_tc(
                    tc,
                    cell_cache,
                    grid_offset=current_offset,
                    vmerge_span=(vmerge, span),
                )
                for col_offset in range(current_offset, current_offset + span):
                    columns_by_idx.setdefault(col_offset, []).append(cell)
                current_offset += span
            prev_row_layout = row_layout
        return {col_idx: tuple(col_cells) for col_idx, col_cells in columns_by_idx.items()}

    @lazyproperty
    def columns(self):
        """|_Columns| instance representing the sequence of columns in this table."""
        return _Columns(self._tbl, self)

    def row_cells(self, row_idx: int) -> list[_Cell]:
        """DEPRECATED: Use `table.rows[row_idx].cells` instead.

        Sequence of cells in the row at `row_idx` in this table.
        """
        return list(self.rows[row_idx].cells)

    @lazyproperty
    def rows(self) -> _Rows:
        """|_Rows| instance containing the sequence of rows in this table."""
        return _Rows(self._tbl, self)

    @property
    def style(self) -> _TableStyle | None:
        """|_TableStyle| object representing the style applied to this table.

        Read/write. The default table style for the document (often `Normal Table`) is
        returned if the table has no directly-applied style. Assigning |None| to this
        property removes any directly-applied table style causing it to inherit the
        default table style of the document.

        Note that the style name of a table style differs slightly from that displayed
        in the user interface; a hyphen, if it appears, must be removed. For example,
        `Light Shading - Accent 1` becomes `Light Shading Accent 1`.
        """
        style_id = self._tbl.tblStyle_val
        return cast("_TableStyle | None", self.part.get_style(style_id, WD_STYLE_TYPE.TABLE))

    @style.setter
    def style(self, style_or_name: _TableStyle | str | None):
        style_id = self.part.get_style_id(style_or_name, WD_STYLE_TYPE.TABLE)
        self._tbl.tblStyle_val = style_id

    @property
    def table(self):
        """Provide child objects with reference to the |Table| object they belong to,
        without them having to know their direct parent is a |Table| object.

        This is the terminus of a series of `parent._table` calls from an arbitrary
        child through its ancestors.
        """
        return self

    @property
    def table_direction(self) -> WD_TABLE_DIRECTION | None:
        """Member of :ref:`WdTableDirection` indicating cell-ordering direction.

        For example: `WD_TABLE_DIRECTION.LTR`. |None| indicates the value is inherited
        from the style hierarchy.
        """
        return cast("WD_TABLE_DIRECTION | None", self._tbl.bidiVisual_val)

    @table_direction.setter
    def table_direction(self, value: WD_TABLE_DIRECTION | None):
        self._element.bidiVisual_val = value

    @property
    def _cells(self) -> list[_Cell]:
        """A sequence of |_Cell| objects, one for each cell of the layout grid.

        If the table contains a span, one or more |_Cell| object references are
        repeated.
        """
        cells: list[_Cell] = []
        cell_cache: dict[CT_Tc, _Cell] = {}
        prev_row_layout: list[tuple[int, CT_Tc, int]] | None = None
        for tr in self._tbl.tr_lst:
            tcs = tr.tc_lst
            above_by_offset: dict[int, tuple[CT_Tc, int]] | None = None
            row_layout: list[tuple[int, CT_Tc, int]] = []
            current_offset = tr.grid_before
            for tc in tcs:
                vmerge, span = tc._tc_pr_vmerge_and_span()
                row_layout.append((current_offset, tc, span))
                if vmerge == ST_Merge.CONTINUE and prev_row_layout is not None:
                    if above_by_offset is None:
                        above_by_offset = {
                            offset: (above_tc, above_span)
                            for offset, above_tc, above_span in prev_row_layout
                        }
                    above_info = above_by_offset.get(current_offset)
                    if (
                        above_info is not None
                        and above_info[1] == span
                        and above_info[0] in cell_cache
                    ):
                        cell_cache[tc] = cell_cache[above_info[0]]
                cell = self._cell_for_tc(
                    tc,
                    cell_cache,
                    grid_offset=current_offset,
                    vmerge_span=(vmerge, span),
                )
                if span == 1:
                    cells.append(cell)
                else:
                    cells.extend([cell] * span)
                current_offset += span
            prev_row_layout = row_layout
        return cells

    def _cell_at_grid_offset(
        self, tr: CT_Row, grid_offset: int, cell_cache: dict[CT_Tc, _Cell] | None = None
    ) -> _Cell:
        """Return the cell occupying `grid_offset` in `tr`."""
        current_offset = tr.grid_before
        for tc in tr.tc_lst:
            vmerge, span = tc._tc_pr_vmerge_and_span()
            if current_offset <= grid_offset < current_offset + span:
                return self._cell_for_tc(
                    tc,
                    cell_cache,
                    grid_offset=current_offset,
                    vmerge_span=(vmerge, span),
                )
            current_offset += span
        raise ValueError(f"no cell at grid_offset={grid_offset}")

    def _cell_for_tc(
        self,
        tc: CT_Tc,
        cell_cache: dict[CT_Tc, _Cell] | None = None,
        grid_offset: int | None = None,
        vmerge_span: tuple[str | None, int] | None = None,
    ) -> _Cell:
        """Return the proxy for `tc`, resolving a vertical merge to its root cell."""
        if cell_cache is not None and tc in cell_cache:
            return cell_cache[tc]

        vmerge, span = (
            tc._tc_pr_vmerge_and_span() if vmerge_span is None else vmerge_span
        )
        if vmerge != ST_Merge.CONTINUE:
            cell = _Cell(tc, self)
            if cell_cache is not None:
                cell_cache[tc] = cell
            return cell

        visited: list[CT_Tc] = []
        curr_tc = tc
        grid_offset = tc.grid_offset if grid_offset is None else grid_offset
        curr_span = span
        while True:
            visited.append(curr_tc)
            prev_tr = _prev_tr_or_none(curr_tc._tr)
            if prev_tr is None:
                cell = _Cell(curr_tc, self)
                if cell_cache is not None:
                    cell_cache[curr_tc] = cell
                break
            try:
                above_tc = prev_tr.tc_at_grid_offset(grid_offset)
            except ValueError:
                cell = _Cell(curr_tc, self)
                if cell_cache is not None:
                    cell_cache[curr_tc] = cell
                break

            above_vmerge, above_span = above_tc._tc_pr_vmerge_and_span()
            if above_span != curr_span:
                cell = _Cell(curr_tc, self)
                break
            if cell_cache is not None and above_tc in cell_cache:
                cell = cell_cache[above_tc]
                break

            curr_tc = above_tc
            curr_span = above_span
            if above_vmerge != ST_Merge.CONTINUE:
                cell = _Cell(curr_tc, self)
                if cell_cache is not None:
                    cell_cache[curr_tc] = cell
                break

        if cell_cache is not None:
            for visited_tc in visited:
                cell_cache[visited_tc] = cell
        return cell

    @property
    def _column_count(self):
        """The number of grid columns in this table."""
        return self._tbl.col_count

    @property
    def _tblPr(self) -> CT_TblPr:
        return self._tbl.tblPr


class _Cell(BlockItemContainer):
    """Table cell."""

    _element: CT_Tc
    _parent: TableParent

    def __init__(self, tc: CT_Tc, parent: TableParent):
        self._parent = parent
        self._tc = self._element = tc

    def add_paragraph(self, text: str = "", style: str | ParagraphStyle | None = None):
        """Return a paragraph newly added to the end of the content in this cell.

        If present, `text` is added to the paragraph in a single run. If specified, the
        paragraph style `style` is applied. If `style` is not specified or is |None|,
        the result is as though the 'Normal' style was applied. Note that the formatting
        of text in a cell can be influenced by the table style. `text` can contain tab
        (``\\t``) characters, which are converted to the appropriate XML form for a tab.
        `text` can also include newline (``\\n``) or carriage return (``\\r``)
        characters, each of which is converted to a line break.
        """
        return super(_Cell, self).add_paragraph(text, style)

    def add_table(  # ty: ignore[incompatible-method-override]
        self, rows: int, cols: int, style: str | _TableStyle | None = None
    ) -> Table:
        """Return a table newly added to this cell after any existing cell content.

        The new table will have `rows` rows and `cols` columns.

        An empty paragraph is added after the table because Word requires a paragraph
        element as the last element in every cell.
        """
        if style is not None:
            self.part.get_style_id(style, WD_STYLE_TYPE.TABLE)
        width = self.width if self.width is not None else Inches(1)
        table = super(_Cell, self).add_table(rows, cols, width)
        if style is not None:
            table.style = style
        self.add_paragraph()
        return table

    @property
    def grid_span(self) -> int:
        """Number of layout-grid cells this cell spans horizontally.

        A "normal" cell has a grid-span of 1. A horizontally merged cell has a grid-span of 2 or
        more.
        """
        return self._tc.grid_span

    def merge(self, other_cell: _Cell):
        """Return a merged cell created by spanning the rectangular region having this
        cell and `other_cell` as diagonal corners.

        Raises |InvalidSpanError| if the cells do not define a rectangular region.
        """
        tc, tc_2 = self._tc, other_cell._tc
        merged_tc = tc.merge(tc_2)
        return _Cell(merged_tc, self._parent)

    @property
    def paragraphs(self):
        """List of paragraphs in the cell.

        A table cell is required to contain at least one block-level element and end
        with a paragraph. By default, a new cell contains a single paragraph. Read-only
        """
        return super(_Cell, self).paragraphs

    @property
    def tables(self):
        """List of tables in the cell, in the order they appear.

        Read-only.
        """
        return super(_Cell, self).tables

    @property
    def text(self) -> str:
        """The entire contents of this cell as a string of text.

        Assigning a string to this property replaces all existing content with a single
        paragraph containing the assigned text in a single run.
        """
        return self._tc.text

    @text.setter
    def text(self, text: str):
        """Write-only.

        Set entire contents of cell to the string `text`. Any existing content or
        revisions are replaced.
        """
        tc = self._tc
        tc.clear_content()
        p = tc.add_p()
        r = p.add_r()
        r.text = text

    @property
    def vertical_alignment(self):
        """Member of :ref:`WdCellVerticalAlignment` or None.

        A value of |None| indicates vertical alignment for this cell is inherited.
        Assigning |None| causes any explicitly defined vertical alignment to be removed,
        restoring inheritance.
        """
        tcPr = self._element.tcPr
        if tcPr is None:
            return None
        return tcPr.vAlign_val

    @vertical_alignment.setter
    def vertical_alignment(self, value: WD_CELL_VERTICAL_ALIGNMENT | None):
        tcPr = self._element.get_or_add_tcPr()
        tcPr.vAlign_val = value

    @property
    def width(self):
        """The width of this cell in EMU, or |None| if no explicit width is set."""
        return self._tc.width

    @width.setter
    def width(self, value: Length):
        self._tc.width = value


@dataclass
class _ColumnCellsCache:
    token: TableCacheToken | None = None
    columns_map: dict[int, tuple[_Cell, ...]] | None = None


def _new_origin_map() -> dict[CT_Tc, tuple[CT_Tc, int]]:
    return {}


@dataclass
class _OriginCache:
    token: RowCacheToken | None = None
    origins: dict[CT_Tc, tuple[CT_Tc, int]] = field(default_factory=_new_origin_map)


def _column_cache_token_for_tbl(tbl: CT_Tbl) -> TableCacheToken:
    tblGrid = tbl.find(_W_TBL_GRID)
    if tblGrid is None:
        raise ValueError("w:tblGrid element is required")
    return _tbl_cache_token(tbl, cast("CT_TblGrid", tblGrid))


def _row_cache_token_for_tbl(tbl: CT_Tbl) -> RowCacheToken:
    return _row_cache_token(tbl)


class _Column(Parented):
    """Table column."""

    _parent: TableParent

    def __init__(
        self,
        gridCol: CT_TblGridCol,
        parent: TableParent,
        col_idx: int | None = None,
        column_cells_box: _ColumnCellsCache | None = None,
    ):
        self._parent = parent
        self._gridCol = gridCol
        self._col_idx = col_idx
        self._column_cells_box = column_cells_box

    @property
    def cells(self) -> tuple[_Cell, ...]:
        """Sequence of |_Cell| instances corresponding to cells in this column."""
        col_idx = self.index
        table = self.table
        cache = self._column_cells_box
        if cache is None:
            return tuple(table.column_cells(col_idx))
        token = _column_cache_token_for_tbl(table._tbl)
        if cache.token != token or cache.columns_map is None:
            cache.columns_map = table._all_column_cells()
            cache.token = token
        return cache.columns_map.get(col_idx, ())

    @property
    def table(self) -> Table:
        """Reference to the |Table| object this column belongs to."""
        return self._parent.table

    @property
    def width(self) -> Length | None:
        """The width of this column in EMU, or |None| if no explicit width is set."""
        return self._gridCol.w

    @width.setter
    def width(self, value: Length | None):
        self._gridCol.w = value

    @property
    def index(self) -> int:
        """Index of this column in its table, starting from zero."""
        return self._col_idx if self._col_idx is not None else self._gridCol.gridCol_idx

    @property
    def _index(self):
        return self.index


class _Columns(Parented):
    """Sequence of |_Column| instances corresponding to the columns in a table.

    Supports ``len()``, iteration and indexed access.
    """

    _parent: TableParent

    def __init__(self, tbl: CT_Tbl, parent: TableParent):
        self._parent = parent
        self._tbl = tbl

    def __getitem__(self, idx: int):
        """Provide indexed access, e.g. 'columns[0]'."""
        gridCols = self._gridCol_lst
        try:
            gridCol = gridCols[idx]
        except IndexError:
            msg = "column index [%d] is out of range" % idx
            raise IndexError(msg)
        resolved_idx = idx if idx >= 0 else len(gridCols) + idx
        return _Column(gridCol, self, resolved_idx)

    def __iter__(self):
        column_cells_box = _ColumnCellsCache(_column_cache_token_for_tbl(self._tbl))
        for idx, gridCol in enumerate(self._gridCol_lst):
            yield _Column(gridCol, self, idx, column_cells_box)

    def __len__(self):
        return len(self._gridCol_lst)

    @property
    def table(self) -> Table:
        """Reference to the |Table| object this column collection belongs to."""
        return self._parent.table

    @property
    def _gridCol_lst(self):
        """Sequence containing ``<w:gridCol>`` elements for this table, each
        representing a table column."""
        tblGrid = self._tbl.tblGrid
        return tblGrid.gridCol_lst


class _Row(Parented):
    """Table row."""

    _element: CT_Row
    _parent: TableParent

    def __init__(
        self,
        tr: CT_Row,
        parent: TableParent,
        origin_cache: _OriginCache | None = None,
    ):
        self._parent = parent
        self._tr = self._element = tr
        self._origin_cache = origin_cache

    @property
    def cells(self) -> tuple[_Cell, ...]:
        """Sequence of |_Cell| instances corresponding to cells in this row.

        Note that Word allows table rows to start later than the first column and end before the
        last column.

        - Only cells actually present are included in the return value.
        - This implies the length of this cell sequence may differ between rows of the same table.
        - If you are reading the cells from each row to form a rectangular "matrix" data structure
          of the table cell values, you will need to account for empty leading and/or trailing
          layout-grid positions using `.grid_cols_before` and `.grid_cols_after`.

        """

        table = self.table
        cells: list[_Cell] = []
        current_offset = self._tr.grid_before
        origin_cache_box = self._origin_cache
        if origin_cache_box is None:
            origin_cache = None
        else:
            token = _row_cache_token_for_tbl(table._tbl)
            if token != origin_cache_box.token:
                origin_cache_box.origins.clear()
                origin_cache_box.token = token
            origin_cache = origin_cache_box.origins
        tcs = self._tr.tc_lst
        above_by_offset: dict[int, tuple[CT_Tc, int]] | None = None
        for tc in tcs:
            if origin_cache is not None and tc in origin_cache:
                origin_tc, span = origin_cache[tc]
            else:
                tc_vmerge, tc_span = tc._tc_pr_vmerge_and_span()
                if tc_vmerge != ST_Merge.CONTINUE:
                    if origin_cache is not None:
                        origin_cache[tc] = (tc, tc_span)
                    origin_tc, span = tc, tc_span
                else:
                    if origin_cache is not None:
                        if above_by_offset is None:
                            above_by_offset = {}
                            if len(tcs) > 1:
                                previous_tr = _prev_tr_or_none(self._tr)
                                if previous_tr is not None:
                                    previous_tcs = previous_tr.tc_lst
                                    if all(
                                        above_tc in origin_cache for above_tc in previous_tcs
                                    ):
                                        above_offset = previous_tr.grid_before
                                        for above_tc in previous_tcs:
                                            _, prev_own_span = (
                                                above_tc._tc_pr_vmerge_and_span()
                                            )
                                            above_by_offset[above_offset] = (
                                                above_tc,
                                                prev_own_span,
                                            )
                                            above_offset += prev_own_span
                        above_info = above_by_offset.get(current_offset)
                        if above_info is not None and above_info[1] == tc_span:
                            above_tc, _ = above_info
                            origin_cache[tc] = origin_cache[above_tc]
                    if origin_cache is not None and tc in origin_cache:
                        origin_tc, span = origin_cache[tc]
                    else:
                        origin_tc, span = tc._vmerge_origin_and_span(
                            grid_offset=current_offset,
                            origin_cache=origin_cache,
                        )
            cell = _Cell(origin_tc, table)
            if span == 1:
                cells.append(cell)
            else:
                cells.extend([cell] * span)
            current_offset += span
        return tuple(cells)

    @property
    def grid_cols_after(self) -> int:
        """Count of unpopulated grid-columns after the last cell in this row.

        Word allows a row to "end early", meaning that one or more cells are not present at the
        end of that row.

        Note these are not simply "empty" cells. The renderer reads this value and "skips" this
        many columns after drawing the last cell.

        Note this also implies that not all rows are guaranteed to have the same number of cells,
        e.g. `_Row.cells` could have length `n` for one row and `n - m` for the next row in the same
        table. Visually this appears as a column (at the beginning or end, not in the middle) with
        one or more cells missing.
        """
        return self._tr.grid_after

    @property
    def grid_cols_before(self) -> int:
        """Count of unpopulated grid-columns before the first cell in this row.

        Word allows a row to "start late", meaning that one or more cells are not present at the
        beginning of that row.

        Note these are not simply "empty" cells. The renderer reads this value and skips forward to
        the table layout-grid position of the first cell in this row; the renderer "skips" this many
        columns before drawing the first cell.

        Note this also implies that not all rows are guaranteed to have the same number of cells,
        e.g. `_Row.cells` could have length `n` for one row and `n - m` for the next row in the same
        table.
        """
        return self._tr.grid_before

    @property
    def height(self) -> Length | None:
        """Return a |Length| object representing the height of this cell, or |None| if
        no explicit height is set."""
        return self._tr.trHeight_val

    @height.setter
    def height(self, value: Length | None):
        self._tr.trHeight_val = value

    @property
    def height_rule(self) -> WD_ROW_HEIGHT_RULE | None:
        """Return the height rule of this cell as a member of the :ref:`WdRowHeightRule`.

        This value is |None| if no explicit height_rule is set.
        """
        return self._tr.trHeight_hRule

    @height_rule.setter
    def height_rule(self, value: WD_ROW_HEIGHT_RULE | None):
        self._tr.trHeight_hRule = value

    @property
    def table(self) -> Table:
        """Reference to the |Table| object this row belongs to."""
        return self._parent.table

    @property
    def repeat_as_header(self) -> bool | None:
        """Whether this row repeats as a header on subsequent pages.

        ``True`` enables repeating, ``False`` explicitly disables it, and ``None``
        removes the direct setting.
        """
        return self._tr.tblHeader_val

    @repeat_as_header.setter
    def repeat_as_header(self, value: bool | None):
        self._tr.tblHeader_val = value

    @property
    def index(self) -> int:
        """Index of this row in its table, starting from zero."""
        return self._tr.tr_idx

    @property
    def _index(self) -> int:
        return self.index


class _Rows(Parented):
    """Sequence of |_Row| objects corresponding to the rows in a table.

    Supports ``len()``, iteration, indexed access, and slicing.
    """

    _parent: TableParent

    def __init__(self, tbl: CT_Tbl, parent: TableParent):
        self._parent = parent
        self._tbl = tbl

    @overload
    def __getitem__(self, idx: int) -> _Row: ...

    @overload
    def __getitem__(self, idx: slice) -> list[_Row]: ...

    def __getitem__(self, idx: int | slice) -> _Row | list[_Row]:
        """Provide indexed access, (e.g. `rows[0]` or `rows[1:3]`)"""
        trs = self._tbl.tr_lst
        if isinstance(idx, slice):
            origin_cache = _OriginCache(_row_cache_token_for_tbl(self._tbl))
            return [_Row(tr, self, origin_cache) for tr in trs[idx]]
        return _Row(trs[idx], self)

    def __iter__(self):
        origin_cache = _OriginCache(_row_cache_token_for_tbl(self._tbl))
        return (_Row(tr, self, origin_cache) for tr in self._tbl.tr_lst)

    def __len__(self):
        return len(self._tbl.tr_lst)

    @property
    def table(self) -> Table:
        """Reference to the |Table| object this row collection belongs to."""
        return self._parent.table
