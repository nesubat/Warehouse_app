"""The Packing Sheet's "Job numbers" tab (matrix_engine.write_job_numbers_sheet): "Job Series" in row 1, every series
of the job in row 2 ("J476523, J476524 & J476530"), a divider, then one block per pack with its job numbers grouped by
series and sorted by number, with no "Series ..." row of their own. Shared job numbers keep their red and their note.

Written through Excel (xlwings) in the app; here through a stand-in that records what each cell gets, so the test runs
without Excel."""
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from engine.packing_sheets.matrix_engine import series_list, write_job_numbers_sheet  # noqa: E402


class _Anything:
    """Excel's .api: any attribute or call is taken and does nothing (alignment, borders)."""
    def __getattr__(self, name):
        if name == 'EntireColumn':
            return self
        return _Anything()

    def __call__(self, *a, **k):
        return _Anything()

    def __setattr__(self, name, value):
        pass


class _Font:
    def __init__(self, rng):
        object.__setattr__(self, 'rng', rng)

    def __setattr__(self, name, value):
        for cell in self.rng.cells():
            self.rng.sheet.fonts.setdefault(cell, {})[name] = value


class _AutoFit(_Anything):
    def __init__(self, sheet, what):
        object.__setattr__(self, 'sheet', sheet)
        object.__setattr__(self, 'what', what)

    def __getattr__(self, name):
        if name == 'EntireColumn':
            return self
        if name == 'AutoFit':
            return lambda: self.sheet.events.append(('autofit', self.what))
        return _Anything()


class _Range:
    WIDTH = 6

    def __init__(self, sheet, a, b=None):
        self.__dict__.update(sheet=sheet, a=a, b=b or a)

    def cells(self):
        (r1, c1), (r2, c2) = self.a, self.b
        return [(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]

    @property
    def font(self):
        return _Font(self)

    @property
    def api(self):
        return _AutoFit(self.sheet, self.a) if self.a[0] == 0 else _Anything()

    def __setattr__(self, name, value):
        if name == 'value':
            self.sheet.values[self.a] = value
            self.sheet.events.append(('value', self.a))
        elif name == 'color':
            for cell in self.cells():
                self.sheet.fills[cell] = value
        elif name == 'row_height':
            self.sheet.heights[self.a[0]] = value


class _Sheet:
    def __init__(self, name):
        self.name, self.values, self.fills, self.fonts, self.heights, self.events = name, {}, {}, {}, {}, []

    def range(self, a, b=None):
        if isinstance(a, str):
            if re.fullmatch(r'\d+:\d+', a):  # a whole row: '3:3'
                r = int(a.split(':')[0])
                return _Range(self, (r, 1), (r, _Range.WIDTH))
            col = ord(a[0]) - 64  # a whole column: 'A:A'
            return _Range(self, (0, col))
        return _Range(self, a, b)


class _Sheets(list):
    def add(self, name, after=None):
        sheet = _Sheet(name)
        self.append(sheet)
        return sheet


class _Book:
    def __init__(self):
        self.sheets = _Sheets([_Sheet("Packing Sheet")])


BLACK, PINK, GREY = (0, 0, 0), (255, 199, 206), (242, 242, 242)


def tab(groups):
    book = _Book()
    write_job_numbers_sheet(book, groups)
    sheet = book.sheets[-1]
    assert sheet.name == "Job numbers"
    return sheet


def column_a(sheet):
    last = max(r for r, c in sheet.values)
    return [sheet.values.get((r, 1)) for r in range(1, last + 1)]


def test_the_series_are_listed_once_at_the_top_with_commas_and_an_ampersand():
    assert series_list([{"header": "T | Pack 1", "jobs": ["J476523-01", "J476523-02"]}]) == "J476523"
    assert series_list([{"header": "T | Pack 1", "jobs": ["J476524-01"]},
                        {"header": "T | Pack 2", "jobs": ["J476523-03", "J476524-02"]}]) == "J476524 & J476523"
    assert series_list([{"header": "a", "jobs": ["J476523-01", "J476524"]}, {"header": "b", "jobs": ["J476530-07"]}]) == \
        "J476523, J476524 & J476530"  # first seen first; a job number with no '-' is its own series
    assert series_list([{"header": "T | Pack 1", "jobs": []}]) == ""


def test_job_series_on_top_then_each_packs_job_numbers_with_no_series_rows():
    groups = [{"header": "Running Zones | Pack 1", "jobs": ["J488298-02", "J488298-01"]},
              {"header": "Running Zones | Pack 2", "jobs": ["J488450-03", "J488298-05", "J488450-01"]}]
    sheet = tab(groups)
    assert column_a(sheet) == [
        "Job Series", "J488298 & J488450", None,
        "Running Zones | Pack 1", "J488298-01", "J488298-02", None,
        # As before: grouped by series (in the order first seen in the pack), each sorted by number
        "Running Zones | Pack 2", "J488450-01", "J488450-03", "J488298-05"]
    assert not any(str(v).startswith("Series") for v in sheet.values.values())
    # Row 2 grey and smaller italic; the dividers black and thin; job numbers big and bold
    assert sheet.fills[(2, 1)] == GREY and sheet.fonts[(2, 1)]['italic'] and sheet.fonts[(2, 1)]['size'] == 13
    assert all(sheet.fills[(r, 1)] == BLACK and sheet.heights[r] == 7.5 for r in (3, 7))
    assert sheet.fonts[(5, 1)]['size'] == 16 and sheet.fonts[(5, 1)]['bold'] and sheet.fonts[(1, 1)]['bold']
    # The list goes in after column A is sized, so a long one spills across instead of widening every block
    events = sheet.events
    assert events.index(('autofit', (0, 1))) < events.index(('value', (2, 1)))


def test_shared_job_numbers_keep_their_red_and_their_note():
    groups = [{"header": "Running Zones | Pack 1", "jobs": ["J488298-05"]},
              {"header": "Window Display | Pack 1", "jobs": ["J488298-05", "J488450-04"]}]
    sheet = tab(groups)
    rows = {v: r for (r, c), v in sheet.values.items() if c == 1}
    first, second = [r for (r, c), v in sheet.values.items() if c == 1 and v == "J488298-05"]
    assert sheet.values[(first, 2)] == "⚠ Shared with: Window Display | Pack 1"
    assert sheet.values[(second, 2)] == "⚠ Shared with: Running Zones | Pack 1"
    assert sheet.fills[(first, 1)] == sheet.fills[(first, 2)] == PINK
    assert (rows["J488450-04"], 2) not in sheet.values and sheet.fills.get((rows["J488450-04"], 1)) != PINK


def test_a_job_with_no_job_numbers_says_so_in_both_places():
    sheet = tab([{"header": "Running Zones | Pack 1", "jobs": []}])
    assert column_a(sheet) == ["Job Series", "No job number found", None, "Running Zones | Pack 1", "No job number found"]
