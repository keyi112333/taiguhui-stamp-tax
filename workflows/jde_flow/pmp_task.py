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
from playwright.sync_api import sync_playwright
from web.PMP.pmp_function import PMP_HOME_URL, download_po_commitment_report

# 新模板为「下载条件」页；旧模板页名保留兼容，实际页名由 _ordered_setting_sheets 动态识别
SETTING_SHEETS = ("下载条件", "下载图片", "需求（机器人）")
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
DATE_KEYS = ("approval_from", "approval_to", "order_from", "order_to")
DATE_PAIRS = (("approval_from", "approval_to"), ("order_from", "order_to"))


def load_pmp_settings(template, company):
    """从模板「下载条件」页（兼容旧模板「下载图片」/「需求（机器人）」页）读取 PMP 筛选条件。

    条件页由 _ordered_setting_sheets 动态定位；只取模板里的值，不做公司前缀校正；
    「采购订单审批日期」与「采购订单日期」各自独立读取，运行时只按模板实际填写的那一组做筛选。
    """
    settings, sheet_name = _read_template_settings(template)
    if sheet_name is None:
        raise ConfigError(
            f"模板 {Path(template).name} 未找到「下载条件」页"
            "（或旧版「下载图片」/「需求（机器人）」页），无法读取 PMP 筛选条件"
        )
    page = f"「{sheet_name}」页"
    for key_from, key_to in DATE_PAIRS:
        if bool(settings.get(key_from)) != bool(settings.get(key_to)):
            raise ConfigError(
                f"模板 {Path(template).name} 的{page}日期区间不完整："
                f"{key_from}/{key_to} 只填了一个；请补全后再运行"
            )
    kind = _date_kind(settings)
    if not settings.get("cost_centers") or kind is None:
        raise ConfigError(
            f"模板 {Path(template).name} 的{page}缺少 PMP 筛选条件："
            "成本中心，以及采购订单审批日期或采购订单日期（从/至）；"
            "请在模板中按标签填写后再运行"
        )
    settings.setdefault("statuses", [])
    for key in ("sort", "file_format"):
        if not settings.get(key):
            logger.warning(f"模板{page}未填写 {key}，按默认值执行")
    settings.setdefault("sort", "原始数据")
    settings.setdefault("file_format", "Excel")
    logger.info(
        f"PMP 筛选条件（来自模板 {company} 的{page}）："
        f"成本中心 {'、'.join(settings['cost_centers'])}；"
        f"状态 {'、'.join(settings['statuses']) or '全部状态'}；"
        f"{_date_summary(settings, kind)}；"
        f"排序 {settings['sort']}；格式 {settings['file_format']}"
    )
    return settings


def _date_kind(settings):
    """模板填的是哪一组日期：approval / order / both；都没填返回 None。"""
    approval = bool(settings.get("approval_from") and settings.get("approval_to"))
    order = bool(settings.get("order_from") and settings.get("order_to"))
    if approval and order:
        return "both"
    if approval:
        return "approval"
    if order:
        return "order"
    return None


def _date_summary(settings, kind):
    parts = []
    if kind in ("approval", "both"):
        parts.append(f"审批日期 {settings['approval_from']} ~ {settings['approval_to']}")
    if kind in ("order", "both"):
        parts.append(f"订单日期 {settings['order_from']} ~ {settings['order_to']}")
    return "；".join(parts)


def _norm_sheet_name(name):
    """页名比较用：去空白并统一全/半角括号。"""
    return re.sub(r"\s+", "", str(name)).replace("(", "（").replace(")", "）")


def _sheet_has_setting_label(sheet):
    """内容兜底识别：前 60 行内出现任一筛选条件标签即视为条件页。"""
    for row in sheet.iter_rows(max_row=60, max_col=30):
        for cell in row:
            if isinstance(cell.value, str) and _clean_label(cell.value) in LABELS:
                return True
    return False


def _ordered_setting_sheets(book):
    """动态定位下载条件页：新模板「下载条件」优先，兼容旧页名，最后按内容兜底。"""
    names = list(book.sheetnames)
    ordered = []
    for candidate in SETTING_SHEETS:
        key = _norm_sheet_name(candidate)
        for name in names:
            if name not in ordered and _norm_sheet_name(name) == key:
                ordered.append(name)
    for name in names:
        if name not in ordered and _sheet_has_setting_label(book[name]):
            ordered.append(name)
    return ordered


def _read_template_settings(template):
    """动态找到条件页并读取，返回 (筛选条件字典, 实际页名)；未找到时返回 ({}, None)。"""
    path = Path(template)
    if not path.is_file():
        raise ConfigError(f"模板不存在，无法读取 PMP 筛选条件：{path}")
    book = openpyxl.load_workbook(path, data_only=True)
    try:
        for name in _ordered_setting_sheets(book):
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
                logger.info(f"模板 {path.name} 使用「{name}」页读取 PMP 下载条件")
                return found, name
    finally:
        book.close()
    return {}, None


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
    if key in DATE_KEYS:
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
    """返回 Playwright 的 channel 名称：msedge / chrome / chromium。"""
    text = str(value or "msedge").strip().lower()
    if text in ("msedge", "edge"):
        return "msedge"
    if text == "chrome":
        return "chrome"
    if text == "chromium":
        return "chromium"
    raise ConfigError(f"印花税配置.PMP浏览器 只支持 msedge / chrome / chromium，当前：{value}")


def _default_user_data_dir():
    try:
        user = os.getlogin()
    except OSError:
        user = getpass.getuser()
    return fr"C:\Users\{user}\AppData\Local\Microsoft\Edge\User Data 1"


def download_pmp_report(context, template, company, data_dir):
    """启动 PMP 专用持久化浏览器，下载 PO 汇总报表并返回文件路径。

    这里直接拉起独立的 Playwright 实例，不走 browser_utils.start_browser_with_playwright，
    因为那里会 taskkill 掉系统里所有 msedge/playwright 进程，会误伤同时运行的 JDE 浏览器。
    下载完立即关闭，JDE 流程在之后才开始。
    """
    config = context.config
    settings = load_pmp_settings(template, company)
    url = str(config.get("印花税配置.PMP地址", "") or PMP_HOME_URL).strip()
    user_data_dir = str(config.get("印花税配置.PMP用户数据目录", "") or "").strip()
    if not user_data_dir:
        user_data_dir = _default_user_data_dir()
    channel = _browser_type(config.get("印花税配置.PMP浏览器", "msedge"))
    logger.info(f"启动 PMP 浏览器：{channel}，配置目录：{user_data_dir}")

    playwright = sync_playwright().start()
    browser = None
    try:
        browser = playwright.chromium.launch_persistent_context(
            user_data_dir=user_data_dir,
            headless=False,
            viewport=None,
            no_viewport=True,
            channel=None if channel == "chromium" else channel,
            args=["--start-maximized"],
            ignore_default_args=["--disable-extensions", "--enable-automation"],
        )
        page = browser.pages[0] if browser.pages else browser.new_page()
        return download_po_commitment_report(page, url, settings, data_dir)
    finally:
        if browser is not None:
            try:
                browser.close()
            except Exception as exc:
                logger.warning(f"关闭 PMP 浏览器时出现警告：{exc}")
        try:
            playwright.stop()
        except Exception as exc:
            logger.warning(f"停止 PMP Playwright 时出现警告：{exc}")
        logger.info("PMP 浏览器已关闭，开始 JDE 流程")