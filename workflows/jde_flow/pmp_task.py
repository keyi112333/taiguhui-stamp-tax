#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""PMP 下载子任务：读取模板筛选条件，用持久化浏览器下载 PO 汇总报表。"""
import getpass
import os
import re
from datetime import date, datetime
from pathlib import Path

import openpyxl

from config.config_loader import ConfigError
from log.loggingConfig import logger
from utils.browser_utils import BrowserType, start_browser_with_playwright
from web.PMP.pmp_function import PMP_HOME_URL, download_po_commitment_report

SETTING_SHEETS = ("下载图片", "需求（机器人）")
LABELS = {
    "成本中心": "cost_centers",
    "采购订单状态": "statuses",
    "采购订单审批日期从": "approval_from",
    "采购订单审批日期至": "approval_to",
    "采购订单日期从": "order_from",
    "采购订单日期至": "order_to",
    "报表排序方式": "sort",
    "账户报表排序方式": "sort",
    "文件格式": "file_format",
}
LIST_KEYS = ("cost_centers", "statuses")
# 成本中心前缀，用于校验模板里复制粘贴错的清单。
COMPANY_PREFIX = {"太古汇": "TH", "堡泉": "SM", "太古物业": "TM"}

# 模板「下载图片」页只有截图时使用，取值与截图一致。
DEFAULT_FILTERS = {
    "太古汇": {
        "cost_centers": ["THAC", "THBM", "THGM", "THGT", "THHR", "THIT",
                         "THMK", "THMO", "THPJ", "THSY", "THTS"],
        "statuses": [],
        "approval_from": "23-10-2026",
        "approval_to": "24-11-2026",
    },
    "堡泉": {
        "cost_centers": ["SMAC", "SMBM", "SMHR", "SMIT", "SMMK", "SMMO", "SMTS"],
        "statuses": ["草案", "待审批人审批", "待最终审批人审批", "已批准", "已关闭"],
        "approval_from": "23-10-2026",
        "approval_to": "24-11-2026",
    },
    "太古物业": {
        "cost_centers": ["TMTS", "TMPJ", "TMMO", "TMHR", "TMMK", "TMGM", "TMBM", "TMAC"],
        "statuses": [],
        "approval_from": "23-10-2026",
        "approval_to": "24-11-2026",
    },
}


def load_pmp_settings(template, company):
    """读取模板「下载图片」/「需求（机器人）」页的筛选条件，缺项按截图默认值补齐。

    模板里的「采购订单日期从/至」按本次要求改作「采购订单审批日期」使用，
    采购订单日期本身在运行时清空。
    """
    settings = dict(DEFAULT_FILTERS.get(company, {}))
    settings.setdefault("statuses", [])
    settings.setdefault("sort", "原始数据")
    settings.setdefault("file_format", "Excel")
    found = _read_template_settings(template)
    prefix = COMPANY_PREFIX.get(company)
    if found.get("cost_centers") and prefix and not all(
            str(item).upper().startswith(prefix) for item in found["cost_centers"]):
        logger.warning(
            f"模板「下载图片」页的成本中心与公司 {company} 前缀 {prefix} 不一致，"
            f"改用按截图维护的清单"
        )
        found.pop("cost_centers")
    settings.update(found)
    if not settings.get("approval_from") and found.get("order_from"):
        settings["approval_from"] = found["order_from"]
    if not settings.get("approval_to") and found.get("order_to"):
        settings["approval_to"] = found["order_to"]
    missing = [key for key in ("cost_centers", "approval_from", "approval_to")
               if not settings.get(key)]
    if missing:
        raise ConfigError(
            f"模板 {Path(template).name} 的「下载图片」页未提供 PMP 筛选条件："
            f"{'、'.join(missing)}；请按“成本中心 / 采购订单审批日期从 / 至”文字写入"
        )
    logger.info(
        f"PMP 筛选条件（模板文字优先，缺失用截图默认值）："
        f"成本中心 {'、'.join(settings['cost_centers'])}；"
        f"状态 {'、'.join(settings['statuses']) or '全部状态'}；"
        f"审批日期 {settings['approval_from']} ~ {settings['approval_to']}"
    )
    return settings


def _read_template_settings(template):
    """把标签右侧（或同一单元格冒号后）的文字读成筛选条件。"""
    path = Path(template)
    if not path.is_file():
        raise ConfigError(f"模板不存在，无法读取 PMP 筛选条件：{path}")
    book = openpyxl.load_workbook(path, data_only=True)
    try:
        for name in SETTING_SHEETS:
            if name not in book.sheetnames:
                continue
            sheet = book[name]
            found = {}
            for row in sheet.iter_rows():
                for cell in row:
                    if not isinstance(cell.value, str):
                        continue
                    key = LABELS.get(_clean_label(cell.value))
                    if key is None or key in found:
                        continue
                    value = _right_value(sheet, cell)
                    if value is None:
                        continue
                    found[key] = _convert(key, value)
            if found:
                return found
    finally:
        book.close()
    return {}


def _clean_label(text):
    return re.sub(r"[：:*\s]+$", "", text.strip())


def _right_value(sheet, cell):
    """取标签同一单元格冒号后的内容，否则取右侧最近的非空单元格。"""
    text = str(cell.value)
    if "：" in text or ":" in text:
        tail = re.split(r"[：:]", text, maxsplit=1)[-1].strip()
        if tail:
            return tail
    for col in range(cell.column + 1, min(sheet.max_column, cell.column + 4) + 1):
        value = sheet.cell(cell.row, col).value
        if value is not None and str(value).strip():
            return value
    return None


def _convert(key, value):
    if key in LIST_KEYS:
        if isinstance(value, (list, tuple)):
            items = value
        else:
            items = re.split(r"[,，、;；\s]+", str(value).strip())
        return [str(item).strip() for item in items if str(item).strip()]
    if key in ("approval_from", "approval_to"):
        return _normalize_date(value)
    return str(value).strip()


def _normalize_date(value):
    """统一成 PMP 日期框接受的 dd-mm-yyyy。"""
    if isinstance(value, datetime):
        return value.strftime("%d-%m-%Y")
    if isinstance(value, date):
        return value.strftime("%d-%m-%Y")
    text = str(value).strip()
    parts = re.split(r"[-/.]", text)
    if len(parts) == 3 and all(part.isdigit() for part in parts):
        if len(parts[0]) == 4:
            year, month, day = parts
        else:
            day, month, year = parts
        return f"{int(day):02d}-{int(month):02d}-{int(year):04d}"
    return text


def _browser_type(value):
    text = str(value or "msedge").strip().lower()
    if text in ("msedge", "edge"):
        return BrowserType.EDGE
    if text == "chrome":
        return BrowserType.CHROME
    if text == "chromium":
        return BrowserType.CHROMIUM
    raise ConfigError(f"印花税配置.PMP浏览器 只支持 msedge / chrome / chromium，当前：{value}")


def _default_user_data_dir():
    try:
        user = os.getlogin()
    except OSError:
        user = getpass.getuser()
    return fr"C:\Users\{user}\AppData\Local\Microsoft\Edge\User Data 1"


def download_pmp_report(context, template, company, data_dir):
    """启动 PMP 专用持久化浏览器，下载 PO 汇总报表并返回文件路径。"""
    config = context.config
    settings = load_pmp_settings(template, company)
    url = str(config.get("印花税配置.PMP地址", "") or PMP_HOME_URL).strip()
    user_data_dir = str(config.get("印花税配置.PMP用户数据目录", "") or "").strip()
    if not user_data_dir:
        user_data_dir = _default_user_data_dir()
    browser_type = _browser_type(config.get("印花税配置.PMP浏览器", "msedge"))
    logger.info(f"启动 PMP 浏览器：{browser_type.value}，配置目录：{user_data_dir}")

    browser = start_browser_with_playwright(
        browser_type=browser_type, user_data_dir=user_data_dir, bank_code="ICBC")
    try:
        page = browser.page
        return download_po_commitment_report(page, url, settings, data_dir)
    finally:
        browser.close()