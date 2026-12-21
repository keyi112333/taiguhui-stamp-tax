#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把 PMP 的 PO 汇总报表写入印花税模板。

处理两步：
1. 下载文件的 Sheet2 按标题匹配写入 `PMS原始数据`（表头行与列位置动态定位）；
2. 按 `PMS费用类` A-E 的标题从 `PMS原始数据` 取值写入（不去重、不过滤），
   并逐行生成 `合同类型`（XLOOKUP 供应商表）与 `BU`（LEFT 账目编号 6 位）公式。
"""
import re
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.workbook.properties import CalcProperties

from config.config_loader import ConfigError
from log.loggingConfig import logger

PMS_RAW_SHEET = "PMS原始数据"
PMS_EXPENSE_SHEET = "PMS费用类"
SUPPLIER_SHEET = "供应商表&税率表"
EXPENSE_TITLES = ("PO编号", "PO描述", "供應商名稱", "账目编号", "PO每个账目编号的金额")
CONTRACT_TITLE = "合同类型"
BU_TITLE = "BU"
TEXT_TITLES = ("PO编号", "供應商名稱", "账目编号")
PMS_RAW_TABLE = "PMS原始明细"
HEADER_SCAN_ROWS = 40
CLEAR_CHUNK_ROWS = 2000


def _norm(value):
    """标题/文本规范化：去空白、统一大小写。"""
    if value is None:
        return ""
    return re.sub(r"\s+", "", str(value)).strip().lower()


def _col(columns, title):
    """按规范化标题取列号。"""
    key = _norm(title)
    for name, column in columns.items():
        if _norm(name) == key:
            return column
    raise ConfigError(f"未找到标题：{title}")


def read_pmp_report(path):
    """读取 PMP 报表的 Sheet2，返回 (标题->列号, 数据行列表)。"""
    path = Path(path)
    if not path.is_file():
        raise ConfigError(f"PMP 报表不存在：{path}")
    book = openpyxl.load_workbook(path, data_only=True)
    try:
        sheet = book.worksheets[1] if len(book.worksheets) > 1 else book.worksheets[0]
        logger.info(f"PMP 报表使用工作表：{sheet.title}（共 {len(book.worksheets)} 张）")
        header_row, columns = _locate_header(sheet, EXPENSE_TITLES)
        po_column = _col(columns, "PO编号")
        rows = []
        for row in range(header_row + 1, sheet.max_row + 1):
            value = sheet.cell(row, po_column).value
            if value is None or not str(value).strip():
                continue
            rows.append([sheet.cell(row, col).value for col in range(1, sheet.max_column + 1)])
        if not rows:
            raise ConfigError(f"PMP 报表没有数据行：{path}")
        logger.info(f"PMP 报表读取 {len(rows)} 行数据，标题行第 {header_row} 行")
        return columns, rows
    finally:
        book.close()


def _locate_header(sheet, required):
    """在前若干行中找出包含全部必需标题的表头行；同名标题取最左侧一列。"""
    required_norm = {_norm(title) for title in required}
    for row in range(1, min(sheet.max_row, HEADER_SCAN_ROWS) + 1):
        columns = {}
        for col in range(1, sheet.max_column + 1):
            value = sheet.cell(row, col).value
            if value is None or not str(value).strip():
                continue
            columns.setdefault(str(value).strip(), col)
        if required_norm <= {_norm(title) for title in columns}:
            return row, columns
    raise ConfigError(f"PMP 报表未找到包含 {'、'.join(required)} 的表头行")


def apply(session, destination, pmp_path):
    """把 PMP 报表写入生成表；session 为空时按 openpyxl 降级写入。"""
    source_columns, rows = read_pmp_report(pmp_path)
    if session is not None:
        _write_raw_with_com(session, source_columns, rows)
        _fill_expense_with_com(session, source_columns, rows)
        session.calculate()
        session.save()
        logger.info("PMS原始数据、PMS费用类 已写入并重算保存")
        return
    _apply_with_openpyxl(Path(destination), source_columns, rows)


def _find_header_com(sheet, required):
    """在 Excel 工作表已使用区域内按文字定位表头行。"""
    used = sheet.UsedRange
    first_row = int(used.Row)
    last_row = int(used.Row + used.Rows.Count - 1)
    first_col = int(used.Column)
    last_col = int(used.Column + used.Columns.Count - 1)
    required_norm = {_norm(title) for title in required}
    for row in range(first_row, min(last_row, first_row + HEADER_SCAN_ROWS) + 1):
        columns = {}
        for col in range(first_col, last_col + 1):
            value = sheet.Cells(row, col).Value
            if value is None or not str(value).strip():
                continue
            columns.setdefault(str(value).strip(), col)
        if required_norm <= {_norm(title) for title in columns}:
            return row, columns
    raise ConfigError(f"{sheet.Name} 未找到包含 {'、'.join(required)} 的表头行")


def _used_last_row(sheet):
    used = sheet.UsedRange
    return int(used.Row + used.Rows.Count - 1)


def _clear_block_com(session, sheet, header_row, last_row, last_col=None):
    if last_row <= header_row:
        return
    if last_col is None:
        last_col = int(sheet.UsedRange.Column + sheet.UsedRange.Columns.Count - 1)
    for start in range(header_row + 1, last_row + 1, CLEAR_CHUNK_ROWS):
        end = min(start + CLEAR_CHUNK_ROWS - 1, last_row)
        sheet.Range(sheet.Cells(start, 1), sheet.Cells(end, last_col)).ClearContents()


def _write_raw_with_com(session, source_columns, rows):
    sheet = session.sheet(PMS_RAW_SHEET)
    header_row, target_columns = _find_header_com(sheet, EXPENSE_TITLES)
    target_by_norm = {_norm(title): column for title, column in target_columns.items()}
    pairs = []
    for title, source_col in source_columns.items():
        target_col = target_by_norm.get(_norm(title))
        if target_col is None:
            continue
        pairs.append((int(target_col), int(source_col)))
    if not pairs:
        raise ConfigError(f"{PMS_RAW_SHEET} 与 PMP 报表没有可匹配的标题")
    # 先整体清空数据区，避免报表没有的列残留旧数据。
    _clear_block_com(session, sheet, header_row, max(_used_last_row(sheet), header_row + len(rows)))
    session.write_ledger(PMS_RAW_SHEET, header_row, pairs, rows)
    _resize_table(sheet, header_row, header_row + len(rows))


def _resize_table(sheet, header_row, last_row):
    """裸 Excel 表格（如太古物业模板的 PMS原始明细）随数据行数扩展或收缩。"""
    try:
        for index in range(1, int(sheet.ListObjects.Count) + 1):
            table = sheet.ListObjects(index)
            if table.Name != PMS_RAW_TABLE:
                continue
            first_col = int(table.Range.Column)
            last_col = first_col + int(table.Range.Columns.Count) - 1
            table.Resize(sheet.Range(sheet.Cells(header_row, first_col),
                                    sheet.Cells(last_row, last_col)))
            logger.info(f"{PMS_RAW_SHEET} 表格 {PMS_RAW_TABLE} 已调整到第 {last_row} 行")
    except Exception as exc:
        logger.warning(f"{PMS_RAW_SHEET} 表格范围调整失败：{exc}")


def _supplier_last_row(session):
    sheet = session.sheet(SUPPLIER_SHEET)
    return max(2, _used_last_row(sheet))


def _fill_expense_with_com(session, source_columns, rows):
    sheet = session.sheet(PMS_EXPENSE_SHEET)
    header_row, columns = _find_header_com(
        sheet, EXPENSE_TITLES + (CONTRACT_TITLE, BU_TITLE))
    first_row = header_row + 1
    last_row = first_row + len(rows) - 1
    data_columns = [_col(columns, title) for title in EXPENSE_TITLES + (CONTRACT_TITLE, BU_TITLE)]
    # 只清 A-G 数据区，J-N 的汇总公式保持不动。
    _clear_block_com(session, sheet, header_row,
                     max(_used_last_row(sheet), last_row), max(data_columns))

    for title in EXPENSE_TITLES:
        source_col = _col(source_columns, title)
        target_col = _col(columns, title)
        values = [row[source_col - 1] if source_col - 1 < len(row) else None for row in rows]
        target = sheet.Range(sheet.Cells(first_row, target_col), sheet.Cells(last_row, target_col))
        if title in TEXT_TITLES:
            target.NumberFormat = "@"
        target.Value = [[value] for value in values]
    logger.info(f"{PMS_EXPENSE_SHEET} 已写入 A-E 共 {len(rows)} 行")

    supplier_last = _supplier_last_row(session)
    supplier = get_column_letter(_col(columns, "供應商名稱"))
    account = get_column_letter(_col(columns, "账目编号"))
    contract_col = _col(columns, CONTRACT_TITLE)
    bu_col = _col(columns, BU_TITLE)
    for offset in range(len(rows)):
        row = first_row + offset
        formula = (
            f"=IFERROR(XLOOKUP({supplier}{row},'{SUPPLIER_SHEET}'!$A$2:$A${supplier_last},"
            f"IF('{SUPPLIER_SHEET}'!$B$2:$B${supplier_last}=\"\",\"待核实\","
            f"'{SUPPLIER_SHEET}'!$B$2:$B${supplier_last}),\"待核实\"),\"待核实\")"
        )
        sheet.Cells(row, contract_col).FormulaArray = formula
        sheet.Cells(row, bu_col).Formula = f"=LEFT({account}{row},6)"
    logger.info(f"{PMS_EXPENSE_SHEET} 已生成 {len(rows)} 行“合同类型/BU”公式")


def _apply_with_openpyxl(destination, source_columns, rows):
    """无 Excel 时的降级写入：值照写，公式按 XLOOKUP 写入等待打开时重算。"""
    from workflows.jde_flow import excel_com

    links = excel_com.external_link_parts(destination)
    book = openpyxl.load_workbook(
        destination, keep_vba=Path(destination).suffix.lower() == ".xlsm")
    try:
        raw = book[PMS_RAW_SHEET]
        header_row, target_columns = _locate_header(raw, EXPENSE_TITLES)
        target_by_norm = {_norm(title): column for title, column in target_columns.items()}
        _clear_block_openpyxl(raw, header_row, header_row + len(rows), raw.max_column)
        for title, source_col in source_columns.items():
            target_col = target_by_norm.get(_norm(title))
            if target_col is None:
                continue
            _write_column_openpyxl(raw, header_row, target_col, title, source_col, rows)
        _resize_table_openpyxl(raw, header_row, header_row + len(rows))

        expense = book[PMS_EXPENSE_SHEET]
        header_row, columns = _locate_header(expense, EXPENSE_TITLES + (CONTRACT_TITLE, BU_TITLE))
        last_col = max(_col(columns, title) for title in EXPENSE_TITLES + (CONTRACT_TITLE, BU_TITLE))
        _clear_block_openpyxl(expense, header_row, header_row + len(rows), last_col)
        for title in EXPENSE_TITLES:
            _write_column_openpyxl(expense, header_row, _col(columns, title), title,
                                   _col(source_columns, title), rows)

        supplier_last = max(2, book[SUPPLIER_SHEET].max_row)
        supplier = get_column_letter(_col(columns, "供應商名稱"))
        account = get_column_letter(_col(columns, "账目编号"))
        for offset in range(len(rows)):
            row = header_row + 1 + offset
            expense.cell(row, _col(columns, CONTRACT_TITLE)).value = (
                f"=IFERROR(_xlfn.XLOOKUP({supplier}{row},'{SUPPLIER_SHEET}'!$A$2:$A${supplier_last},"
                f"IF('{SUPPLIER_SHEET}'!$B$2:$B${supplier_last}=\"\",\"待核实\","
                f"'{SUPPLIER_SHEET}'!$B$2:$B${supplier_last}),\"待核实\"),\"待核实\")"
            )
            expense.cell(row, _col(columns, BU_TITLE)).value = f"=LEFT({account}{row},6)"
        book.calculation = CalcProperties(fullCalcOnLoad=True, forceFullCalc=True)
        excel_com._save_with_openpyxl(book, destination, links)
        logger.info("PMS原始数据、PMS费用类 已按 openpyxl 写入，公式待打开时重算")
    finally:
        book.close()


def _write_column_openpyxl(sheet, header_row, target_col, title, source_col, rows):
    for offset, row in enumerate(rows, 1):
        cell = sheet.cell(header_row + offset, target_col)
        cell.value = row[source_col - 1] if source_col - 1 < len(row) else None
        if title in TEXT_TITLES and cell.value is not None:
            cell.data_type = "s"


def _resize_table_openpyxl(sheet, header_row, last_row):
    """openpyxl 降级路径同步调整裸 Excel 表格范围。"""
    from openpyxl.utils.cell import range_boundaries

    for name in list(sheet.tables.keys()):
        if name != PMS_RAW_TABLE:
            continue
        table = sheet.tables[name]
        min_col, _, max_col, _ = range_boundaries(table.ref)
        table.ref = (f"{get_column_letter(min_col)}{header_row}:"
                     f"{get_column_letter(max_col)}{last_row}")
        logger.info(f"{PMS_RAW_SHEET} 表格 {PMS_RAW_TABLE} 已调整到第 {last_row} 行")


def _clear_block_openpyxl(sheet, header_row, new_last_row, last_col):
    last_row = max(sheet.max_row, new_last_row)
    for row in range(header_row + 1, last_row + 1):
        for col in range(1, last_col + 1):
            sheet.cell(row, col).value = None