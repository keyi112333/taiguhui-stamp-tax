"""PMP（物业营运管理平台）PO 汇总报表下载。

页面操作顺序与录制脚本一致：
进入采购-报表 → 展开成本中心并逐个勾选 → 展开采购订单状态并逐个勾选 →
填写采购订单审批日期 → 清空采购订单日期 → 排序方式/文件格式 → 下载 →
在报表列表点刷新，等最新一条变为“已完成”后再下载文件。
"""
import re
import time
from pathlib import Path

from playwright.sync_api import TimeoutError as PlaywrightTimeoutError

from log.loggingConfig import logger
from utils.helpers import ensure_dir, get_timestamp

PMP_HOME_URL = "https://pmp.swireproperties.com.cn/home/"
COST_CENTER_FIELD = "成本中心arrow_drop_down"
COST_CENTER_MENU = "#q-portal--menu--3"
STATUS_FIELD = "采购订单状态arrow_drop_down"
STATUS_MENU = "#q-portal--menu--4"
REPORT_MENU_SEARCH = "#q-portal--menu--2"
REFRESH_SELECTOR = ".btn-refresh > .svg-icon"
DIALOG_CLOSE_SELECTOR = ".body-section > .title-section > .btn-close > .svg-icon"
REPORT_ROW_KEY = "Purchase Order Commitment"
REPORT_FILE_PATTERN = re.compile(r"Purchase Order Commitment Report.*?\.xlsx", re.I)
STATUS_DONE = "已完成"
STATUS_FAILED = ("失败", "错误", "Error")
REPORT_DATETIME = re.compile(r"(\d{1,2})-(\d{1,2})-(\d{4})\s+(\d{1,2}):(\d{2})")


def open_report_page(page, url=PMP_HOME_URL, timeout=60000):
    """打开 PMP 并进入 PO 汇总报表页面。"""
    page.goto(url, wait_until="domcontentloaded", timeout=timeout)
    try:
        page.get_by_text("简").click(timeout=3000)
    except Exception:
        logger.info("PMP 登录页未出现语言切换按钮，按已登录处理")
    try:
        page.get_by_text("使用SPROPS AD登录").click(timeout=8000)
        logger.info("PMP 已点击“使用SPROPS AD登录”")
        page.wait_for_timeout(2000)
    except Exception:
        logger.info("PMP 未出现 AD 登录入口，可能仍处于登录态")

    logger.info("PMP 等待首页加载")
    try:
        page.get_by_text("采购", exact=True).first.wait_for(state="visible", timeout=15000)
    except PlaywrightTimeoutError:
        page.goto(url, wait_until="domcontentloaded", timeout=timeout)
        page.get_by_text("采购", exact=True).first.wait_for(state="visible", timeout=timeout)

    try:
        page.locator("img").first.click(timeout=5000)
    except Exception:
        logger.info("PMP 首页图片入口未出现，跳过")
    page.get_by_text("采购", exact=True).first.click()
    page.get_by_text("报表").first.click()
    _open_report_form(page, timeout)


def _open_report_form(page, timeout):
    """等待筛选表单出现；没有直达时在报表菜单里搜索 PO 汇总报表。"""
    field = page.get_by_text(COST_CENTER_FIELD)
    try:
        field.first.wait_for(state="visible", timeout=min(timeout // 2, 20000))
        return
    except PlaywrightTimeoutError:
        logger.info("未直接进入 PO 汇总报表，尝试在报表菜单中搜索")
    search = page.locator(REPORT_MENU_SEARCH).get_by_placeholder("搜索")
    if search.count():
        search.first.click()
        search.first.fill("PO")
        page.get_by_text("PO汇总报表").first.click()
    field.first.wait_for(state="visible", timeout=timeout)


def _open_menu(page, field_text, menu_selector):
    """展开下拉（CapsLock 切换）；已经展开时不再按键。"""
    field = page.get_by_text(field_text).first
    field.wait_for(state="visible", timeout=20000)
    menu = page.locator(menu_selector).first
    if not menu.is_visible():
        try:
            field.press("CapsLock")
        except Exception:
            field.click()
        menu.wait_for(state="visible", timeout=15000)
    return field, menu


def _reset_options(page, menu, search):
    """输入前只重置一次：点下拉里的“重置”清空历史勾选，再清空搜索框。"""
    reset = menu.get_by_text("重置").first
    if reset.count() == 0:
        reset = page.get_by_text("重置").first
    reset.wait_for(state="visible", timeout=10000)
    reset.click()
    search.fill("")
    logger.info("PMP 已点击“重置”清空下拉历史选项")


def _select_options(page, field_text, menu_selector, values, timeout=20000):
    """开头点“重置”一次，之后按“搜索 → 勾选 → 清空搜索框”循环。"""
    if not values:
        return
    field, menu = _open_menu(page, field_text, menu_selector)
    search = menu.get_by_placeholder("搜索").first
    search.wait_for(state="visible", timeout=timeout)
    _reset_options(page, menu, search)
    for value in values:
        search.click()
        search.fill(str(value))
        page.wait_for_timeout(400)
        option = page.get_by_role("checkbox", name=str(value)).first
        option.wait_for(state="visible", timeout=timeout)
        option.click()
        search.fill("")
        logger.info(f"PMP 已勾选“{value}”")
    page.wait_for_timeout(300)
    if menu.is_visible():
        field.press("CapsLock")


def _fill_date(page, label, value):
    box = page.get_by_role("textbox", name=label).first
    box.wait_for(state="visible", timeout=20000)
    box.click()
    box.fill(str(value))
    box.press("Tab")
    page.wait_for_timeout(300)
    logger.info(f"PMP 已填写“{label}”：{value}")


def fill_approval_dates(page, date_from, date_to):
    """采购订单审批日期从/至。"""
    _fill_date(page, "采购订单审批日期从", date_from)
    _fill_date(page, "采购订单审批日期至", date_to)


def clear_order_dates(page):
    """清空采购订单日期从/至（必须在审批日期填写之后）。"""
    for label in ("采购订单日期从", "采购订单日期至"):
        box = page.get_by_role("textbox", name=label).first
        box.wait_for(state="visible", timeout=20000)
        box.click()
        box.fill("")
        box.press("Tab")
        logger.info(f"PMP 已清空“{label}”")


def _choose_option(page, pattern, value):
    field = page.get_by_text(re.compile(pattern)).first
    if field.count() == 0:
        raise RuntimeError(f"PMP 页面未找到下拉：{pattern}")
    field.click()
    option = page.get_by_role("option", name=str(value), exact=True).first
    option.wait_for(state="visible", timeout=15000)
    option.click()
    logger.info(f"PMP 已选择“{value}”")


def choose_sort_and_format(page, sort_name, file_format):
    _choose_option(page, r"报表排序方式.*arrow_drop_down", sort_name)
    _choose_option(page, r"文件格式.*arrow_drop_down", file_format)


def _report_dialog(page):
    dialogs = page.locator("[role='dialog'], .q-dialog")
    for index in range(dialogs.count()):
        dialog = dialogs.nth(index)
        try:
            if "报表日期" in dialog.inner_text(timeout=2000):
                return dialog
        except Exception:
            continue
    return None


def _report_rows(dialog):
    rows = dialog.get_by_role("row")
    if rows.count():
        return [rows.nth(index) for index in range(rows.count())]
    trs = dialog.locator("tr")
    return [trs.nth(index) for index in range(trs.count())]


def _latest_report_row(dialog):
    """报表列表里最新一条 PO 汇总报表行（按报表日期时间取最大）。"""
    best = None
    for row in _report_rows(dialog):
        try:
            text = " ".join(row.inner_text(timeout=2000).split())
        except Exception:
            continue
        if REPORT_ROW_KEY not in text:
            continue
        match = REPORT_DATETIME.search(text)
        key = tuple(int(part) for part in match.groups()) if match else ()
        if best is None or key > best[0]:
            best = (key, row, text)
    if best is None:
        return None, ""
    return best[1], best[2]


def _refresh(page):
    refresh = page.locator(REFRESH_SELECTOR).first
    try:
        if refresh.count() and refresh.is_visible():
            refresh.click()
            logger.info("PMP 已点击报表列表刷新")
    except Exception as exc:
        logger.warning(f"PMP 刷新按钮点击失败：{exc}")


def _save_download(page, link, destination_dir, download_timeout):
    with page.expect_download(timeout=download_timeout) as download_info:
        link.click()
    download = download_info.value
    name = download.suggested_filename or f"PMP PO汇总报表 {get_timestamp()}.xlsx"
    target = Path(destination_dir) / name
    if target.exists():
        target = target.with_name(f"{target.stem}_{get_timestamp()}{target.suffix}")
    ensure_dir(target.parent)
    download.save_as(str(target))
    logger.info(f"PMP 报表已下载：{target}")
    return target


def _close_report_dialog(page):
    try:
        close = page.locator(DIALOG_CLOSE_SELECTOR).first
        if close.count():
            close.click()
    except Exception:
        logger.info("PMP 报表列表关闭按钮未找到，忽略")
    try:
        back = page.get_by_role("button", name="返回").first
        if back.count() and back.is_visible():
            back.click()
    except Exception:
        logger.info("PMP 返回按钮未处理，忽略")


def wait_and_download(page, destination_dir, timeout=600000,
                      download_timeout=180000, poll_seconds=5):
    """点刷新轮询报表列表，最新一条“已完成”后下载文件。"""
    deadline = time.monotonic() + timeout / 1000
    while True:
        dialog = _report_dialog(page)
        row, text = _latest_report_row(dialog) if dialog is not None else (None, "")
        if row is not None:
            if STATUS_DONE in text:
                link = row.get_by_text(REPORT_FILE_PATTERN).first
                path = _save_download(page, link, destination_dir, download_timeout)
                _close_report_dialog(page)
                return path
            if any(keyword in text for keyword in STATUS_FAILED):
                raise RuntimeError(f"PMP 报表生成失败：{text}")
            logger.info(f"PMP 报表尚未完成：{text}")
        if time.monotonic() >= deadline:
            raise PlaywrightTimeoutError(
                f"PMP 报表在 {timeout / 1000:.0f} 秒内未生成完成，最后状态：{text or '无记录'}"
            )
        page.wait_for_timeout(poll_seconds * 1000)
        _refresh(page)


def download_po_commitment_report(page, url, settings, destination_dir,
                                  timeout=60000, download_timeout=180000):
    """按模板筛选条件下载 PO 汇总报表，返回保存路径。"""
    open_report_page(page, url=url, timeout=timeout)
    _select_options(page, COST_CENTER_FIELD, COST_CENTER_MENU, settings["cost_centers"])
    _select_options(page, STATUS_FIELD, STATUS_MENU, settings["statuses"])
    fill_approval_dates(page, settings["approval_from"], settings["approval_to"])
    clear_order_dates(page)
    choose_sort_and_format(page, settings["sort"], settings["file_format"])
    page.get_by_role("button", name="下载").first.click()
    logger.info("PMP 已点击下载，等待报表生成")
    return wait_and_download(page, destination_dir, download_timeout=download_timeout)