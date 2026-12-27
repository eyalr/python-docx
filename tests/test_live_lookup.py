"""Table.cell must read the current XML, even after edits outside the proxy."""

from copy import deepcopy
from typing import cast
from weakref import ref

import pytest
from lxml import etree

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.oxml.table import CT_Tbl, CT_Tc
from docx.shared import Inches


@pytest.fixture
def layout_builds(monkeypatch):
    if not hasattr(etree._Element, "_watch_structure"):
        pytest.skip("lxml has no structural watcher")
    builds = []
    build = CT_Tbl.layout_rows

    def record_build(tbl, width):
        builds.append(width)
        return build(tbl, width)

    monkeypatch.setattr(CT_Tbl, "layout_rows", record_build)
    return builds


def it_observes_cell_swaps_replacements_and_row_moves_through_an_alias():
    doc = Document()
    table = doc.add_table(4, 4)
    other = doc.tables[0]._tbl
    a, b = table.cell(0, 0)._tc, table.cell(0, 1)._tc
    row = other.tr_lst[0]
    row.insert(0, b)
    assert table.cell(0, 0)._tc is b
    assert table.cell(0, 1)._tc is a
    new = deepcopy(a)
    row.replace(a, new)
    assert table.cell(0, 1)._tc is new
    other.append(row)
    assert table.cell(-1, 1)._tc is new
    assert table.cell(0, 0)._tc is not b


def it_resolves_flat_slots_after_raw_property_and_grid_edits():
    doc = Document()
    table = doc.add_table(4, 4)
    xml = doc.tables[0]._tbl
    r0, r1, r2, _ = xml.tr_lst
    top = table.cell(0, 1)._tc
    r0.remove(r0.tc_lst[2])
    top.grid_span = 2
    top.vMerge = "restart"
    for row in (r1, r2):
        row.remove(row.tc_lst[2])
        tc = row.tc_lst[1]
        tc.grid_span = 2
        tc.get_or_add_tcPr().append(OxmlElement("w:vMerge"))
    assert table.cell(2, 2)._tc is top
    middle = r1.tc_lst[1]
    middle.vMerge = "restart"
    assert table.cell(2, 2)._tc is middle
    middle.vMerge = "continue"
    r1.insert(0, etree.Comment("ignore"))
    r1.insert(1, etree.Element("{urn:test}tc"))
    assert table.cell(2, 2)._tc is top
    r0.remove(r0.tc_lst[-1])
    r0.get_or_add_trPr().append(OxmlElement("w:gridAfter", {qn("w:val"): "1"}))
    for _ in range(2):
        cells = table._cells
        for idx in range(-len(cells), len(cells)):
            assert table.cell(0, idx)._tc is cells[idx]._tc
        middle.vMerge = "restart"
        xml.tblGrid.add_gridCol()
        assert table.cell(1, 0)._tc is table._cells[table._column_count]._tc


def it_observes_nested_edits_without_changing_the_outer_table():
    table = Document().add_table(2, 3)
    last = table.cell(1, 2)._tc
    nested = table.cell(0, 0).add_table(2, 2)
    anchor = nested.cell(0, 0).merge(nested.cell(1, 1))
    assert table.cell(1, 2)._tc is last
    assert nested.cell(1, 1)._tc is anchor._tc
    nested._tbl.tr_lst[-1].tc_lst[0].vMerge = None
    assert nested.cell(1, 1)._tc is not anchor._tc
    assert table.cell(-1, -1)._tc is table._cells[-4]._tc


def it_keeps_the_original_error_for_a_continuation_without_a_predecessor():
    table = Document().add_table(2, 3)
    table._tbl.tr_lst[0].tc_lst[2].vMerge = "continue"
    with pytest.raises(IndexError):
        table.cell(0, 0)


def it_handles_a_custom_index_only_once():
    class Index:
        calls = 0

        def __add__(self, other: int):
            return self

        def __index__(self):
            self.calls += 1
            return -1 if self.calls == 1 else 0

    table = Document().add_table(2, 3)
    index = Index()
    assert table.cell(0, cast(int, index))._tc is table._cells[-1]._tc
    assert index.calls == 1


def it_reuses_the_layout_again_after_edits_through_an_alias(layout_builds):
    doc = Document()
    table = doc.add_table(3, 3)
    alias = doc.tables[0]
    assert table.cell(0, 0)._tc is alias.cell(0, 0)._tc
    assert layout_builds == [3, 3]

    row = alias._tbl.tr_lst[0]
    for _ in range(3):
        moved = row.tc_lst[-1]
        row.insert(0, moved)
        assert table.cell(0, 0)._tc is moved
        assert alias.cell(0, 0)._tc is moved
    # A lookup after every edit should not rebuild the entire layout.
    assert layout_builds == [3, 3]

    cells = table._cells
    for idx in range(-len(cells), len(cells)):
        assert table.cell(1, idx - 3)._tc is cells[idx]._tc
    assert alias.cell(0, 0)._tc is moved
    table.cell(0, 0).text = "updated"
    assert table.cell(0, 0).text == "updated"
    assert layout_builds == [3, 3, 3, 3]


def it_retries_an_unsupported_layout_after_it_is_repaired(layout_builds):
    table = Document().add_table(2, 3)
    row = table._tbl.tr_lst[0]
    removed = row.tc_lst[0]
    row.remove(removed)
    for _ in range(2):
        assert table.cell(1, -1)._tc is table._cells[2]._tc
    assert layout_builds == [3]

    row.insert(0, removed)
    for _ in range(3):
        assert table.cell(0, 0)._tc is removed
    assert layout_builds == [3, 3]


def it_releases_detached_rows_on_the_first_lookup_after_an_edit(layout_builds):
    table = Document().add_table(3, 3)
    table.cell(0, 0)
    removed = table._tbl.tr_lst[0]
    removed_ref = ref(removed)
    table._tbl.remove(removed)
    del removed
    assert removed_ref() is not None

    assert table.cell(0, 0)._tc is table._tbl.tr_lst[0].tc_lst[0]
    assert removed_ref() is None
    assert layout_builds == [3]


def it_discards_a_layout_invalidated_during_the_build(layout_builds, monkeypatch):
    table = Document().add_table(2, 3)
    before, after = table._tbl.tr_lst
    build = CT_Tbl.layout_rows

    def build_then_move(tbl, width):
        rows = build(tbl, width)
        if len(layout_builds) == 1:
            tbl.append(before)
        return rows

    monkeypatch.setattr(CT_Tbl, "layout_rows", build_then_move)
    assert table.cell(0, 0)._tc is after.tc_lst[0]
    assert table.cell(0, 0)._tc is after.tc_lst[0]
    assert table.cell(0, 0)._tc is after.tc_lst[0]
    assert layout_builds == [3, 3]


@pytest.mark.parametrize("warm", [False, True])
def it_uses_live_width_for_merge_resolution_after_reentrant_index_arithmetic(warm):
    table = Document().add_table(2, 3)
    if warm:
        table.cell(0, 0)

    class RowIndex:
        calls = 0

        def __mul__(self, old_width):
            self.calls += 1
            table.add_column(Inches(1))
            table._tbl.tr_lst[1].tc_lst[0].vMerge = "continue"
            # Retain the flat offset computed with the width at call entry.
            return old_width

    idx = RowIndex()
    assert table.cell(cast(int, idx), 1)._tc is table._tbl.tr_lst[0].tc_lst[0]
    assert idx.calls == 1


@pytest.mark.parametrize("tag", ["w:tc", "w:tcPr"])
def it_observes_generic_proxies_until_their_aliases_are_released(tag):
    table = Document().add_table(2, 3)
    first = table.cell(0, 0)._tc
    last = table._tbl.tr_lst[-1].tc_lst[-1]
    original = last if tag == "w:tc" else last.tcPr
    raw = etree.Element(qn(tag))
    original.getparent().replace(original, raw)
    for _ in range(2):
        with pytest.raises(AttributeError):
            table.cell(0, 0)
    del raw
    assert table.cell(0, 0)._tc is first
    if hasattr(etree._Element, "_watch_structure"):
        assert table._layout is not None and table._layout.rows is not None


def it_reports_the_first_invalid_merge_before_a_later_bad_span():
    table = Document().add_table(2, 3)
    table.cell(0, 0)
    table._tbl.tr_lst[0].tc_lst[0].vMerge = "continue"
    last = table._tbl.tr_lst[-1].tc_lst[-1]
    last.get_or_add_tcPr().append(OxmlElement("w:gridSpan", {qn("w:val"): "bad"}))
    for _ in range(3):
        with pytest.raises(IndexError):
            table.cell(0, 0)


def it_bypasses_a_warmed_layout_for_custom_cell_bindings():
    from docx.oxml.parser import register_element_cls

    class DoubleWidth(CT_Tc):
        @property
        def grid_span(self):
            return 2

    table = Document().add_table(2, 3)
    table.cell(0, 0)
    try:
        register_element_cls("w:tc", DoubleWidth)
        assert table.cell(0, 1)._tc is table._cells[1]._tc
    finally:
        register_element_cls("w:tc", CT_Tc)
    assert table.cell(0, 1)._tc is table._cells[1]._tc


def it_finds_unmarked_ragged_cells_on_the_first_lookup_after_each_edit(monkeypatch):
    if not hasattr(etree._Element, "find_unmarked_descendant"):
        pytest.skip("lxml has no live descendant lookup")
    table = Document().add_table(3, 3)
    table.cell(0, 0)
    row = table._tbl.tr_lst[0]
    row.remove(row.tc_lst[-1])

    def unexpected_live_lookup(*args, **kwargs):
        pytest.fail("an unmarked table should use the fused walk")

    monkeypatch.setattr(CT_Tbl, "live_tc_at", unexpected_live_lookup)
    for index in range(-9, 9):
        row.insert(0, row.tc_lst[-1])
        if -8 <= index < 8:
            assert table.cell(0, index)._tc is table._cells[index]._tc
        else:
            with pytest.raises(IndexError, match="list index out of range"):
                table.cell(0, index)


def it_recovers_when_a_foreign_span_proxy_is_released_without_an_xml_edit():
    from docx.oxml.ns import nsmap
    from docx.oxml.shared import CT_DecimalNumber

    class DoubleSpan(CT_DecimalNumber):
        @property
        def val(self):
            return 2

    table = Document().add_table(2, 3)
    first, second, _ = table._tbl.tr_lst[0].tc_lst
    parser = etree.XMLParser()
    lookup = etree.ElementNamespaceClassLookup()
    lookup.get_namespace(nsmap["w"])["gridSpan"] = DoubleSpan
    parser.set_element_class_lookup(lookup)
    span = parser.makeelement(qn("w:gridSpan"), {qn("w:val"): "1"})
    first.get_or_add_tcPr().append(span)
    assert table.cell(0, 1)._tc is first
    del span
    assert table.cell(0, 1)._tc is second
    if hasattr(etree._Element, "_watch_structure"):
        assert table._layout is not None and table._layout.rows is not None


def it_rechecks_classes_when_a_warmed_table_moves_to_a_different_parser():
    from docx.oxml.ns import nsmap
    from docx.oxml.parser import element_class_lookup

    class DoubleWidth(CT_Tc):
        @property
        def grid_span(self):
            return 2

    table = Document().add_table(2, 3)
    table.cell(0, 0)
    parser = etree.XMLParser()
    lookup = etree.ElementNamespaceClassLookup(fallback=element_class_lookup)
    lookup.get_namespace(nsmap["w"])["tc"] = DoubleWidth
    parser.set_element_class_lookup(lookup)
    destination = etree.fromstring(b"<destination/>", parser)
    destination.append(table._tbl)
    assert table.cell(0, 1)._tc is table._cells[1]._tc


@pytest.mark.parametrize("index", [0, False])
def it_releases_cached_rows_before_resolving_a_custom_row_class(index):
    from docx.oxml.parser import register_element_cls
    from docx.oxml.table import CT_Row

    class ReversedRow(CT_Row):
        @property
        def tc_lst(self):
            return super().tc_lst[::-1]

    table = Document().add_table(2, 3)
    table.cell(0, 0)
    last = table._tbl.tr_lst[0].tc_lst[-1]
    try:
        register_element_cls("w:tr", ReversedRow)
        assert table.cell(index, 0)._tc is last
    finally:
        register_element_cls("w:tr", CT_Row)
