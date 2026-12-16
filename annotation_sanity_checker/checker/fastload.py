"""Fast workbook loading.

openpyxl spends most of its load time parsing pivot-cache *records* (a copy of the
pivot source data). On the sample this is about 30 of 40 seconds. The checker never
reads them, so loading skips them. Pivot tables keep their layout, and each pivot
cache is marked refreshOnLoad so Excel rebuilds the cache from the source range when
the file is opened.
"""
from __future__ import annotations

import warnings

import openpyxl
import openpyxl.reader.workbook as _reader_workbook
from openpyxl.pivot.record import RecordList

_original_get_rel = _reader_workbook.get_rel


def _get_rel_skip_records(archive, deps, id=None, cls=None):
    if cls is RecordList:
        return None
    return _original_get_rel(archive, deps, id=id, cls=cls)


def load_workbook_fast(path):
    """Return (workbook, notes) where notes lists data Excel will rebuild or drop."""
    notes = []
    _reader_workbook.get_rel = _get_rel_skip_records
    try:
        with warnings.catch_warnings(record=True) as caught:
            warnings.simplefilter("always")
            wb = openpyxl.load_workbook(path)
    finally:
        _reader_workbook.get_rel = _original_get_rel
    if any("Data Validation extension" in str(w.message) for w in caught):
        notes.append("Excel-extension dropdowns in the input cannot be copied to the output. "
                     "Use --live to rebuild the dropdowns.")
    pivots = 0
    for ws in wb.worksheets:
        for pivot in getattr(ws, "_pivots", []):
            cache = pivot.cache
            if cache is not None and cache.records is None:
                cache.saveData = False
                cache.refreshOnLoad = True
                cache.recordCount = None
                pivots += 1
    if pivots:
        notes.append(f"{pivots} pivot table(s) will refresh when the output is opened in Excel.")
    return wb, notes
