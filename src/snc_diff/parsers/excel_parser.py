"""Excel / xls / xlsb 解析。"""

from __future__ import annotations

from pathlib import Path

from snc_diff.models import KIND_EXCEL, ParsedDocument, SheetContent
from snc_diff.parsers.text_parsers import ParseError, _addr


def parse_excel(path: Path) -> ParsedDocument:
    ext = path.suffix.lower()
    if ext == ".xls":
        return _parse_xls(path)
    if ext == ".xlsb":
        return _parse_xlsb(path)
    return _parse_xlsx(path)


def _parse_xlsx(path: Path) -> ParsedDocument:
    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        raise ParseError("缺少 openpyxl，无法解析 Excel 文档。") from exc

    try:
        workbook = load_workbook(filename=str(path), data_only=False, read_only=True)
    except Exception as exc:  # noqa: BLE001
        raise ParseError(f"无法打开 Excel 文档 {path.name}：{exc}") from exc

    sheets: list[SheetContent] = []
    try:
        for name in workbook.sheetnames:
            ws = workbook[name]
            cells: dict[str, str] = {}
            max_row = 0
            max_col = 0
            for row in ws.iter_rows():
                for cell in row:
                    value = _stringify(cell.value)
                    if value == "":
                        continue
                    row_idx = cell.row or 0
                    col_idx = cell.column or 0
                    max_row = max(max_row, row_idx)
                    max_col = max(max_col, col_idx)
                    cells[_addr(row_idx, col_idx)] = value
            sheets.append(SheetContent(name=name, cells=cells, max_row=max_row, max_col=max_col))
    finally:
        workbook.close()

    return ParsedDocument(
        path=str(path),
        kind=KIND_EXCEL,
        extension=path.suffix.lower(),
        sheets=sheets,
        parser_name="openpyxl",
    )


def _parse_xls(path: Path) -> ParsedDocument:
    try:
        import xlrd
    except ImportError as exc:
        raise ParseError("缺少 xlrd，无法解析 .xls 文档。") from exc
    try:
        book = xlrd.open_workbook(str(path))
    except Exception as exc:  # noqa: BLE001
        raise ParseError(f"无法打开 .xls 文档 {path.name}：{exc}") from exc

    sheets: list[SheetContent] = []
    for sheet in book.sheets():
        cells: dict[str, str] = {}
        for r in range(sheet.nrows):
            for c in range(sheet.ncols):
                value = _stringify(sheet.cell_value(r, c))
                if value == "":
                    continue
                cells[_addr(r + 1, c + 1)] = value
        sheets.append(
            SheetContent(
                name=sheet.name,
                cells=cells,
                max_row=sheet.nrows,
                max_col=sheet.ncols,
            )
        )
    return ParsedDocument(
        path=str(path),
        kind=KIND_EXCEL,
        extension=".xls",
        sheets=sheets,
        parser_name="xlrd",
    )


def _parse_xlsb(path: Path) -> ParsedDocument:
    try:
        from pyxlsb import open_workbook
    except ImportError as exc:
        raise ParseError("缺少 pyxlsb，无法解析 .xlsb 文档。") from exc
    sheets: list[SheetContent] = []
    try:
        with open_workbook(str(path)) as wb:
            for name in wb.sheets:
                cells: dict[str, str] = {}
                max_row = 0
                max_col = 0
                with wb.get_sheet(name) as sheet:
                    for row in sheet.rows():
                        for cell in row:
                            value = _stringify(cell.v)
                            if value == "":
                                continue
                            r = (cell.r or 0) + 1
                            c = (cell.c or 0) + 1
                            max_row = max(max_row, r)
                            max_col = max(max_col, c)
                            cells[_addr(r, c)] = value
                sheets.append(SheetContent(name=name, cells=cells, max_row=max_row, max_col=max_col))
    except ParseError:
        raise
    except Exception as exc:  # noqa: BLE001
        raise ParseError(f"无法打开 .xlsb 文档 {path.name}：{exc}") from exc
    return ParsedDocument(
        path=str(path),
        kind=KIND_EXCEL,
        extension=".xlsb",
        sheets=sheets,
        parser_name="pyxlsb",
    )


def _stringify(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()
