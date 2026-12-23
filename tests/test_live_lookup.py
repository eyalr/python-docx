"""Table.cell must read the current XML, even after edits outside the proxy."""

from copy import deepcopy
from typing import cast

import pytest
from lxml import etree

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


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
