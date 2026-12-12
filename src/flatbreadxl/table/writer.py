import datetime
from pathlib import Path
from typing import Any, cast

import pandas as pd
import numpy as np
from openpyxl.cell import Cell
from openpyxl.worksheet.worksheet import Worksheet

from flatbreadxl import spans
from flatbreadxl.layout import TableLayout, CellPosition
from flatbreadxl.pattern import PatternMatcher
from flatbreadxl.merge import MergeManager
from flatbreadxl.borders import BorderManager
from flatbreadxl.style import (
    StyleManager,
    HorizontalAlignment,
    VerticalAlignment,
)


class ExcelTableWriter:
    """
    Writes pandas DataFrame to Excel with proper formatting and layout.
    Uses the TableLayout system to manage cell positioning.
    """
    # Default styles
    INDEX_NAMES_STYLE = {
        "bold": True,
        "horizontal_alignment": HorizontalAlignment.LEFT,
        "vertical_alignment": VerticalAlignment.CENTER,
    }

    COLUMN_NAMES_STYLE = {
        "bold": True,
        "horizontal_alignment": HorizontalAlignment.RIGHT,
        "vertical_alignment": VerticalAlignment.CENTER,
    }

    INDEX_STYLE = {
        "bold": True,
        "horizontal_alignment": HorizontalAlignment.LEFT,
        "vertical_alignment": VerticalAlignment.TOP,
    }

    COLUMN_STYLE = {
        "bold": True,
        "horizontal_alignment": HorizontalAlignment.CENTER,
        "vertical_alignment": VerticalAlignment.CENTER,
    }

    # Default value for NA/NaN values
    NA_REPRESENTATION = ""
    # for columns and index levels whose datetimes are all at midnight
    DATE_FORMAT = "yyyy-mm-dd"

    def __init__(
        self,
        df: pd.DataFrame,
        worksheet: Worksheet,
        x_offset: int = 0,
        y_offset: int = 0,
        min_border_level: int = 1,
        default_number_format: str | None = None,
        number_formats: dict | None = None,
        border_specs: Any | None = None,
        index_number_formats: list[str | None] | dict[int, str | None] | None = None,
        na_rep: str | None = None,
    ):
        """
        Initialize the Excel writer with DataFrame and layout information.

        Parameters
        ----------
        df : pd.DataFrame
            The DataFrame to write to Excel
        worksheet : Worksheet
            The openpyxl worksheet to write to
        x_offset : int, default 0
            Horizontal offset in cells (0-based)
        y_offset : int, default 0
            Vertical offset in cells (0-based)
        default_number_format : str, optional
            Default Excel number format string for numeric cells
        number_formats : dict, optional
            Specific number formats for rows/columns
        border_specs : dict or list or str, optional
            Labels where borders should be drawn
        index_number_formats : list or dict, optional
            Excel number format per index level: a list with one entry
            (or None) per level, or a dict of level positions to formats.
            Applied to numeric index values.
        na_rep : str, optional
            Value written for missing values; ``NA_REPRESENTATION`` (an
            empty cell) if not given.
        """
        self.df = df
        self.worksheet = worksheet
        self.layout = TableLayout.from_df(df, x_offset, y_offset)
        self.min_border_level = min_border_level
        self.default_number_format = default_number_format
        self.na_rep = self.NA_REPRESENTATION if na_rep is None else na_rep

        self.style_manager = StyleManager(default_styles={
            'index': self.INDEX_STYLE,
            'column': self.COLUMN_STYLE,
            'index_names': self.INDEX_NAMES_STYLE,
            'column_names': self.COLUMN_NAMES_STYLE,
        })
        self.merge_manager = MergeManager(worksheet)
        self.border_manager = BorderManager(worksheet)

        # Store formatting and border configs for later processing
        self.number_formats = number_formats or {}
        self.border_specs = border_specs
        self.index_formats = level_formats(index_number_formats, df.index.nlevels)

        # date formats: per column, per index level and per column level
        self.column_date_formats = [
            self._date_format(df.iloc[:, j]) for j in range(df.shape[1])
        ]
        self.index_date_formats = [
            self._date_format(df.index.get_level_values(level))
            for level in range(df.index.nlevels)
        ]
        self.column_level_date_formats = [
            self._date_format(df.columns.get_level_values(level))
            for level in range(df.columns.nlevels)
        ]

        # Initialize format specs (will be processed in a separate method)
        self.row_formats: list[str | None] = [None] * self.layout.index.height
        self.column_formats: list[str | None] = [None] * self.layout.columns.width
        self.row_borders: list[bool] = [False] * self.layout.index.height
        self.column_borders: list[bool] = [False] * self.layout.columns.width

        # Process number formats
        self._process_number_formats()
        self._process_border_specs()

    def _process_number_formats(self) -> None:
        """Pre-process number formats into position-specific formats."""
        if not self.number_formats:
            return

        row_patterns, col_patterns = self._extract_format_patterns()
        self._apply_row_formats(row_patterns)
        self._apply_column_formats(col_patterns)

    def _extract_format_patterns(self) -> tuple[list, list]:
        """Extract row and column pattern-value pairs from number format specs."""
        if not isinstance(self.number_formats, dict):
            pattern = self.number_formats
            pairs = [(pattern, self.default_number_format)]
            return pairs, pairs

        if 'rows' in self.number_formats or 'columns' in self.number_formats:
            row_patterns = self._to_pattern_pairs(self.number_formats.get('rows'))
            col_patterns = self._to_pattern_pairs(self.number_formats.get('columns'))
            return row_patterns, col_patterns

        pairs = list(self.number_formats.items())
        return pairs, pairs

    def _to_pattern_pairs(self, specs) -> list:
        """Normalize format specs into a list of (pattern, value) pairs."""
        if specs is None:
            return []
        if isinstance(specs, dict):
            return list(specs.items())
        if isinstance(specs, list):
            return specs
        return [(specs, self.default_number_format)]

    def _apply_row_formats(self, patterns: list) -> None:
        for i, row_idx in enumerate(self.df.index):
            match = PatternMatcher.find_match(row_idx, patterns)
            if match is not None:
                self.row_formats[i] = match

    def _apply_column_formats(self, patterns: list) -> None:
        for j, col_name in enumerate(self.df.columns):
            match = PatternMatcher.find_match(col_name, patterns)
            if match is not None:
                self.column_formats[j] = match

    def _process_border_specs(self) -> None:
        """Pre-process border specifications into position-specific flags."""
        if not self.border_specs:
            return

        row_patterns, col_patterns = self._extract_border_patterns()
        self._apply_row_borders(row_patterns)
        self._apply_column_borders(col_patterns)

    def _extract_border_patterns(self) -> tuple[list, list]:
        """Extract row and column patterns from border specs."""
        if not isinstance(self.border_specs, dict):
            patterns = [self.border_specs] if not isinstance(self.border_specs, list) else self.border_specs
            return patterns, patterns

        if 'rows' in self.border_specs or 'columns' in self.border_specs:
            row_specs = self.border_specs.get('rows', [])
            col_specs = self.border_specs.get('columns', [])
            row_patterns = [row_specs] if not isinstance(row_specs, list) else row_specs
            col_patterns = [col_specs] if not isinstance(col_specs, list) else col_specs
            return row_patterns, col_patterns

        patterns = list(self.border_specs.keys())
        return patterns, patterns

    def _apply_row_borders(self, patterns: list) -> None:
        for i, row_idx in enumerate(self.df.index):
            for pattern in patterns:
                if PatternMatcher.is_match(row_idx, pattern):
                    self.row_borders[i] = True
                    break

    def _apply_column_borders(self, patterns: list) -> None:
        col_spans = spans.get_level_spans(self.df.columns)
        for j, col_name in enumerate(self.df.columns):
            for pattern in patterns:
                level = PatternMatcher.matching_level(col_name, pattern)
                if level is None:
                    continue
                if self._is_span_boundary(j, level, col_spans):
                    self.column_borders[j] = True
                    break

    @staticmethod
    def _is_span_boundary(
        position: int,
        level: int,
        level_spans: list[list[dict[str, Any]]],
    ) -> bool:
        """Check if a position is the start of a span at the given level.

        Parameters
        ----------
        position : int
            Column (or row) position to check.
        level : int
            The level at which to check for a span boundary.
        level_spans : list[list[dict[str, Any]]]
            Spans from ``spans.get_level_spans``.

        Returns
        -------
        bool
            True if a span starts at this position at the given level.
        """
        if level >= len(level_spans):
            return True  # leaf level, every position is its own span
        return any(s['start'] == position for s in level_spans[level])

    def write_all(self) -> None:
        """Write all DataFrame components to the worksheet."""
        self.write_column_headers()
        self.write_index_values()

        if self.layout.has_column_names:
            self.write_column_names()

        if self.layout.has_index_names:
            self.write_index_names()

        self.write_data()

        # Calculate merge ranges and apply them
        merge_ranges = spans.get_all_merge_ranges(self.df, self.layout)
        self.merge_manager.apply_merges(merge_ranges)

        # Calculate spans for level borders
        row_spans = spans.get_level_spans(self.df.index)
        column_spans = spans.get_level_spans(self.df.columns)

        # Add various types of borders separately
        self.border_manager.add_vertical_index_border(self.layout)
        self.border_manager.add_horizontal_header_border(self.layout)
        self.border_manager.add_level_borders(
            self.layout,
            row_spans,
            column_spans,
            min_border_level=self.min_border_level,
        )
        self.border_manager.add_custom_borders(
            self.layout,
            self.row_borders,
            self.column_borders
        )

    def _date_format(self, values: pd.Series | pd.Index) -> str | None:
        """``DATE_FORMAT`` if the values are dates (see ``is_date_only``), else None."""
        return self.DATE_FORMAT if is_date_only(values) else None

    def _write_cell(
        self,
        position: CellPosition,
        value: Any,
        style: dict | None = None,
        number_format: str | None = None,
        date_format: str | None = None,
    ) -> Cell:
        """
        Write a value to a cell with proper formatting.

        Parameters
        ----------
        position : CellPosition
            The position where to write the cell
        value : Any
            The value to write
        style : dict, optional
            Style dictionary to apply
        number_format : str, optional
            Excel number format string, applied to numbers
        date_format : str, optional
            Excel number format string, applied to datetimes. Without it,
            openpyxl's default for datetimes applies (date and time).
        """
        # Handle NA values
        value = self._handle_na_value(value)

        # Get Excel coordinates
        row, col = position.excel_position

        # Write to worksheet
        # Cast type to Cell because we can assume that this is not a merged cell
        # (merging happens after writing the data)
        cell = cast(Cell, self.worksheet.cell(row=row, column=col, value=value))

        # Apply style if provided
        if style:
            self.style_manager.apply_style(cell, style)

        # Apply number format if it's a number and format is provided
        if number_format and isinstance(value, (int, float, np.number)):
            cell.number_format = number_format
        elif date_format and isinstance(value, datetime.datetime):
            cell.number_format = date_format

        return cell

    def _handle_na_value(self, value) -> Any:
        """Convert NA/NaN values to a representation Excel can handle."""
        if pd.isna(value):
            return self.na_rep
        return value

    # Placeholder methods that will be implemented next
    def write_data(self) -> None:
        """Write the actual data values to the worksheet."""
        for i, j, position in self.layout.iter_data_positions():
            if self._is_blank_row(i):
                continue
            value = self.df.iloc[i, j]

            # Determine the number format to use
            col_format = self.column_formats[j]
            row_format = self.row_formats[i]
            # Priority: Column format > Row format > Default format
            number_format = row_format or col_format or self.default_number_format

            self._write_cell(
                position = position,
                value = value,
                number_format = number_format,
                date_format = self.column_date_formats[j],
            )

    def _is_blank_row(self, i: int) -> bool:
        """Whether the data cells of row ``i`` are left empty."""
        return False

    def write_column_headers(self) -> None:
        """Write column headers with proper formatting."""
        for j, level, position in self.layout.iter_column_positions():
            if isinstance(self.df.columns[j], tuple):
                value = self.df.columns[j][level]
            else:
                # For single-level columns, only write at level 0
                if level > 0:
                    continue
                value = self.df.columns[j]

            self._write_cell(
                position=position,
                value=value,
                style=self.COLUMN_STYLE,
                date_format=self.column_level_date_formats[level],
            )

    def write_index_values(self) -> None:
        """Write index values with proper formatting."""
        for i, level, position in self.layout.iter_index_positions():
            if isinstance(self.df.index[i], tuple):
                value = self.df.index[i][level]
            else:
                # For single-level indices, only write at level 0
                if level > 0:
                    continue
                value = self.df.index[i]

            self._write_cell(
                position=position,
                value=value,
                style=self.INDEX_STYLE,
                number_format=self.index_formats[level],
                date_format=self.index_date_formats[level],
            )

    def write_column_names(self) -> None:
        """Write column names with proper formatting."""
        if not self.layout.has_column_names:
            return

        for level, position in self.layout.iter_column_name_positions():
            name = self.df.columns.names[level]
            if name is not None:
                self._write_cell(
                    position=position,
                    value=name,
                    style=self.COLUMN_NAMES_STYLE
                )

    def write_index_names(self) -> None:
        """Write index names with proper formatting."""
        if not self.layout.has_index_names:
            return

        for level, position in self.layout.iter_index_name_positions():
            name = self.df.index.names[level]
            if name is not None:
                self._write_cell(
                    position=position,
                    value=name,
                    style=self.INDEX_NAMES_STYLE
                )


def level_formats(
    formats: list[str | None] | dict[int, str | None] | None,
    nlevels: int,
) -> list[str | None]:
    """
    Normalize number formats per index level into a list, one per level.

    Parameters
    ----------
    formats : list, dict or None
        A list with one format (or None) per level, or a dict of level
        positions to formats.
    nlevels : int
        Number of index levels.

    Returns
    -------
    list[str | None]
        Format (or None) per level, in level order.

    Raises
    ------
    ValueError
        If a list does not have one entry per level.
    IndexError
        If a dict key is not a level position.
    """
    if formats is None:
        return [None] * nlevels
    if isinstance(formats, list):
        if len(formats) != nlevels:
            raise ValueError(
                f"Expected {nlevels} index number formats, got {len(formats)}"
            )
        return list(formats)
    result: list[str | None] = [None] * nlevels
    for position, number_format in formats.items():
        if not 0 <= position < nlevels:
            raise IndexError(
                f"Index has {nlevels} level(s), got position {position}"
            )
        result[position] = number_format
    return result


def is_date_only(values: pd.Series | pd.Index) -> bool:
    """
    Check if values hold datetimes, all of them at midnight.

    Missing values and values that are not datetimes are skipped, so an
    index level with group headers or totals labels still counts.

    Parameters
    ----------
    values : pd.Series | pd.Index
        A column, or the values of an index or column level.

    Returns
    -------
    bool
        True if there is at least one datetime and none has a time.
    """
    if pd.api.types.is_datetime64_any_dtype(values.dtype):
        dates = pd.DatetimeIndex(values.dropna())
        return len(dates) > 0 and bool((dates == dates.normalize()).all())

    found = False
    for value in values:
        if isinstance(value, datetime.datetime):
            if value.time() != datetime.time():
                return False
            found = True
    return found
