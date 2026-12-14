"""oxlsx: a fast .xlsx/.xlsm reader and writer with an openpyxl-style API."""

from oxlsx._oxlsx import (
    AutoFilter,
    Cell,
    CellIsRule,
    Color,
    Comment,
    ConditionalFormatting,
    DefinedName,
    DefinedNames,
    Fill,
    Font,
    FormulaRule,
    Hyperlink,
    PatternFill,
    Table,
    TableColumn,
    TableStyleInfo,
    Workbook,
    Worksheet,
    column_index_from_string,
    dataframe_to_rows,
    get_column_letter,
    load_workbook,
)


def register_pandas_writer() -> None:
    """Explicitly register the ``"oxlsx"`` ExcelWriter engine with pandas.

    Pandas is an optional runtime dependency: importing ``oxlsx`` never imports
    or monkeypatches pandas. Call this function once before using
    ``df.to_excel(..., engine="oxlsx")`` or ``styler.to_excel(..., engine="oxlsx")``.
    """
    from oxlsx.pandas import register_pandas_writer as _register

    _register()


__all__ = [
    "AutoFilter",
    "Cell",
    "CellIsRule",
    "Color",
    "Comment",
    "ConditionalFormatting",
    "DefinedName",
    "DefinedNames",
    "Fill",
    "Font",
    "FormulaRule",
    "Hyperlink",
    "PatternFill",
    "Table",
    "TableColumn",
    "TableStyleInfo",
    "Workbook",
    "Worksheet",
    "column_index_from_string",
    "dataframe_to_rows",
    "get_column_letter",
    "load_workbook",
    "register_pandas_writer",
]
