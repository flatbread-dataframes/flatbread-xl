import unittest

import pandas as pd
from openpyxl import Workbook

from flatbreadxl.table.writer import ExcelTableWriter, is_date_only, level_formats


DATES = pd.to_datetime(["2024-01-01", "2024-02-01"])
TIMES = pd.to_datetime(["2024-01-01 10:30", "2024-02-01 00:00"])


def write(df, **kwargs):
    """Write df to a new worksheet and return the worksheet."""
    worksheet = Workbook().active
    ExcelTableWriter(df, worksheet, **kwargs).write_all()
    return worksheet


def rows(worksheet):
    return [[cell.value for cell in row] for row in worksheet.iter_rows()]


def formats_of(worksheet, value):
    """Number formats of the cells holding value."""
    return [
        cell.number_format
        for row in worksheet.iter_rows()
        for cell in row
        if cell.value == value
    ]


# region helpers
class TestLevelFormats(unittest.TestCase):
    def test_none(self):
        self.assertEqual(level_formats(None, 2), [None, None])

    def test_list(self):
        self.assertEqual(level_formats(["0", None], 2), ["0", None])

    def test_list_wrong_length(self):
        with self.assertRaises(ValueError):
            level_formats(["0"], 2)

    def test_dict(self):
        self.assertEqual(level_formats({1: "0"}, 2), [None, "0"])

    def test_dict_out_of_range(self):
        with self.assertRaises(IndexError):
            level_formats({2: "0"}, 2)


class TestIsDateOnly(unittest.TestCase):
    def test_dates(self):
        self.assertTrue(is_date_only(pd.Series(DATES)))
        self.assertTrue(is_date_only(DATES))

    def test_times(self):
        self.assertFalse(is_date_only(pd.Series(TIMES)))

    def test_time_zone(self):
        self.assertTrue(is_date_only(DATES.tz_localize("Europe/Amsterdam")))

    def test_missing_values_skipped(self):
        self.assertTrue(is_date_only(pd.Series([DATES[0], pd.NaT])))

    def test_mixed_object_values(self):
        values = pd.Series(["Totals", DATES[0], None], dtype=object)
        self.assertTrue(is_date_only(values))

    def test_no_datetimes(self):
        self.assertFalse(is_date_only(pd.Series(["a", "b"])))
        self.assertFalse(is_date_only(pd.Series([], dtype="datetime64[ns]")))


# region number formats
class TestIndexNumberFormats(unittest.TestCase):
    def test_flat_index(self):
        df = pd.DataFrame({"a": [1.5]}, index=[0.25])
        worksheet = write(df, index_number_formats=["0%"])
        self.assertEqual(formats_of(worksheet, 0.25), ["0%"])

    def test_multiindex_by_position(self):
        index = pd.MultiIndex.from_tuples([("x", 2024, 0.5)])
        worksheet = write(pd.DataFrame({"a": [7]}, index=index), index_number_formats={1: "0", 2: "0.0%"})
        self.assertEqual(formats_of(worksheet, 2024), ["0"])
        self.assertEqual(formats_of(worksheet, 0.5), ["0.0%"])

    def test_text_left_alone(self):
        worksheet = write(pd.DataFrame({"a": [1]}, index=["x"]), index_number_formats=["0%"])
        self.assertEqual(formats_of(worksheet, "x"), ["General"])


class TestNumberFormats(unittest.TestCase):
    def test_column_pattern(self):
        df = pd.DataFrame({"pct": [0.5], "n": [3]})
        worksheet = write(df, number_formats={"columns": {"pct": "0%"}})
        self.assertEqual(formats_of(worksheet, 0.5), ["0%"])
        self.assertEqual(formats_of(worksheet, 3), ["General"])

    def test_default(self):
        worksheet = write(pd.DataFrame({"n": [3000]}), default_number_format="#,##0")
        self.assertEqual(formats_of(worksheet, 3000), ["#,##0"])


# region dates
class TestDates(unittest.TestCase):
    def test_date_and_time_columns(self):
        df = pd.DataFrame({"date": DATES, "time": TIMES})
        worksheet = write(df)
        date_cell, time_cell = worksheet["B2"], worksheet["C2"]
        self.assertEqual(date_cell.number_format, ExcelTableWriter.DATE_FORMAT)
        self.assertNotEqual(time_cell.number_format, ExcelTableWriter.DATE_FORMAT)

    def test_date_index(self):
        worksheet = write(pd.DataFrame({"a": [1, 2]}, index=DATES))
        self.assertEqual(worksheet["A2"].number_format, ExcelTableWriter.DATE_FORMAT)

    def test_date_column_labels(self):
        worksheet = write(pd.DataFrame([[1, 2]], columns=DATES, index=["a"]))
        self.assertEqual(worksheet["B1"].number_format, ExcelTableWriter.DATE_FORMAT)

    def test_default_number_format_not_applied_to_dates(self):
        worksheet = write(pd.DataFrame({"date": DATES}), default_number_format="#,##0")
        self.assertEqual(worksheet["B2"].number_format, ExcelTableWriter.DATE_FORMAT)


# region missing values
class TestNaRep(unittest.TestCase):
    def setUp(self):
        self.df = pd.DataFrame({"a": [1.0, None]})

    def test_default_is_empty(self):
        self.assertEqual(rows(write(self.df))[2], [1, ExcelTableWriter.NA_REPRESENTATION])

    def test_argument(self):
        self.assertEqual(rows(write(self.df, na_rep="-"))[2], [1, "-"])


if __name__ == "__main__":
    unittest.main()
