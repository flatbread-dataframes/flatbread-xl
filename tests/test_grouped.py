import unittest
import warnings

import pandas as pd
from openpyxl import Workbook

from flatbreadxl.table.grouped import GroupedExcelTableWriter, resolve_group_levels


def write(df, **kwargs):
    worksheet = Workbook().active
    with warnings.catch_warnings():
        # sorting mixed group keys; not what these tests are about
        warnings.simplefilter("ignore", RuntimeWarning)
        GroupedExcelTableWriter(df, worksheet, **kwargs).write_all()
    return worksheet


def rows(worksheet):
    return [[cell.value for cell in row] for row in worksheet.iter_rows()]


class TestResolveGroupLevels(unittest.TestCase):
    def test_int(self):
        self.assertEqual(resolve_group_levels(0, 2), [0])

    def test_sorted(self):
        self.assertEqual(resolve_group_levels([1, 0], 3), [0, 1])

    def test_keeps_one_level(self):
        self.assertEqual(resolve_group_levels([0, 1], 2), [0])


class TestGrouped(unittest.TestCase):
    def setUp(self):
        index = pd.MultiIndex.from_tuples([("x", 2024), ("x", 2025), ("y", 2024)])
        self.df = pd.DataFrame({"a": [1.0, None, 3.0]}, index=index)

    def test_layout(self):
        self.assertEqual(
            rows(write(self.df, group_levels=0)),
            [[None, "a"], ["x", None], [2024, 1], [2025, ""], ["y", None], [2024, 3]],
        )

    def test_formats_of_grouped_levels_left_out(self):
        worksheet = write(self.df, group_levels=0, index_number_formats=["@", "0"])
        self.assertEqual(worksheet["A3"].number_format, "0")
        self.assertEqual(worksheet["A2"].number_format, "General")   # header "x"

    def test_header_rows_empty_with_na_rep(self):
        table = rows(write(self.df, group_levels=0, na_rep="-"))
        self.assertEqual(table[1], ["x", None])
        self.assertEqual(table[3], [2025, "-"])


if __name__ == "__main__":
    unittest.main()
