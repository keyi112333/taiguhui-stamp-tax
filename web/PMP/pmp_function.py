"""PMP（物业营运管理平台）PO 汇总报表下载。

页面操作顺序与录制脚本一致：
进入采购-报表 → 展开成本中心并逐个勾选 → 展开采购订单状态并逐个勾选 →
按模板填写的日期类型处理日期区间（见 apply_date_filters）→ 排序方式/文件格式 → 下载 →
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
STATUS_FIELD = "采购订单状态arrow_drop_down"
APPROVAL_LABELS = ("采购订单审批日期从", "采购订单审批日期至")
ORDER_LABELS = ("采购订单日期从", "采购订单日期至")
REPORT_MENU_SEARCH = "#q-portal--menu--2"
REFRESH_SELECTOR = ".btn-refresh > .svg-icon"
POPUP_SELECTOR = "[id^='q-portal--menu--'], [role='menu']"
RESET_TEXT = "重置"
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

    # 登录后不再 goto 首页，否则会退回登录页
    logger.info("PMP 等待首页加载")
    home_timeout = max(timeout, 120000)
    entry = page.locator("img").first
    buyer_menu = page.get_by_text("采购", exact=True).first
    # 入口图片可能还没渲染完，点不到采购菜单就再点一次，最多 3 次
    for attempt in range(1, 4):
        entry.wait_for(state="visible", timeout=home_timeout)
        page.wait_for_timeout(1000)
        try:
            entry.click(timeout=10000)
            logger.info(f"PMP 已点击首页入口图片（第 {attempt} 次）")
        except Exception as exc:
            logger.warning(f"PMP 首页入口图片点击失败：{exc}")
        try:
            buyer_menu.wait_for(state="visible", timeout=20000)
            break
        except PlaywrightTimeoutError:
            logger.info("PMP 暂未出现“采购”菜单，重试点击入口图片")
    else:
        buyer_menu.wait_for(state="visible", timeout=home_timeout)

    buyer_menu.click()
    page.get_by_text("报表").first.click()
    _open_report_form(page, timeout)


def _open_report_form(page, timeout):
    """进入「PO 汇总报表」：报表菜单里点报表名，再收起菜单。"""
    field = page.get_by_text(COST_CENTER_FIELD).first
    try:
        field.wait_for(state="visible", timeout=8000)
        return
    except PlaywrightTimeoutError:
        logger.info("PMP 未直接进入 PO 汇总报表，点击“PO 汇总报表”")
    page.get_by_text(re.compile(r"PO\s*汇总报表")).first.click()
    try:
        search = page.locator(REPORT_MENU_SEARCH).get_by_placeholder("搜索")
        if search.count() and search.first.is_visible():
            search.first.click()
    except Exception:
        logger.info("PMP 报表菜单搜索框未出现，跳过收起菜单")
    field.wait_for(state="visible", timeout=timeout)


def _visible_popup(page):
    """当前展开的下拉弹层：可见且内部含“重置”的菜单，取最后一个。"""
    popups = page.locator(POPUP_SELECTOR)
    found = None
    for index in range(popups.count()):
        popup = popups.nth(index)
        try:
            if not popup.is_visible():
                continue
            if popup.get_by_text(RESET_TEXT, exact=True).count():
                found = popup
        except Exception:
            continue
    return found


def _reset_button(page):
    """页面上可见的“重置”按钮，用作下拉已展开的标志。"""
    resets = page.get_by_text(RESET_TEXT, exact=True)
    for index in range(resets.count()):
        reset = resets.nth(index)
        try:
            if reset.is_visible():
                return reset
        except Exception:
            continue
    return None


def _menu_is_open(page):
    """用“重置”按钮是否出现来判断下拉有没有展开。"""
    return _reset_button(page) is not None or _visible_popup(page) is not None


def _log_page_state(page):
    """展开失败时打印可见菜单与“重置”数量，便于定位。"""
    menus = page.locator(POPUP_SELECTOR)
    details = []
    for index in range(menus.count()):
        menu = menus.nth(index)
        try:
            if menu.is_visible():
                text = " ".join(menu.inner_text(timeout=1000).split())[:40]
                details.append(f"{menu.get_attribute('id')}({text})")
        except Exception:
            continue
    logger.info(f"PMP 当前可见菜单：{details or '无'}；可见“重置”按钮：{page.get_by_text(RESET_TEXT, exact=True).count()}")


def _open_menu(page, field_text, attempts=3, wait_ms=15000):
    """点击字段展开下拉；已展开时不再点击，避免点一下把它合上。"""
    field = page.get_by_text(field_text).first
    field.wait_for(state="visible", timeout=20000)
    if _menu_is_open(page):
        logger.info(f"PMP「{field_text}」下拉已展开，直接使用")
        return field
    for attempt in range(1, attempts + 1):
        field.click()
        logger.info(f"PMP 点击「{field_text}」展开下拉（第 {attempt} 次）")
        waited = 0
        while waited < wait_ms:
            page.wait_for_timeout(300)
            waited += 300
            if _menu_is_open(page):
                logger.info(f"PMP「{field_text}」下拉已展开")
                page.wait_for_timeout(300)
                return field
        _log_page_state(page)
    raise RuntimeError(f"PMP 下拉「{field_text}」连续 {attempts} 次点击仍未展开")


def _dropdown_search(page, field_text, timeout=20000):
    """取当前展开下拉里的搜索框，未展开时先展开。"""
    if not _menu_is_open(page):
        _open_menu(page, field_text)
    popup = _visible_popup(page) or page
    search = popup.get_by_placeholder("搜索").first
    search.wait_for(state="visible", timeout=timeout)
    return search


def _reset_options(page, field_text):
    """输入前重置一次：点下拉里的“重置”清空历史勾选，再清空搜索框。"""
    page.wait_for_timeout(300)
    reset = _reset_button(page)
    if reset is None:
        logger.info("PMP 未找到“重置”按钮，跳过历史勾选重置")
    else:
        reset.click()
        logger.info("PMP 已点击“重置”清空下拉历史选项")
        page.wait_for_timeout(500)
    search = _dropdown_search(page, field_text)
    search.fill("")
    return search


def _select_options(page, field_text, values, timeout=20000):
    """开头点“重置”一次，之后按“搜索 → 勾选 → 清空搜索框”循环。"""
    if not values:
        return
    _open_menu(page, field_text)
    search = _reset_options(page, field_text)
    for value in values:
        if not _menu_is_open(page):
            logger.info("PMP 下拉被收起，重新展开")
            search = _dropdown_search(page, field_text)
        search.click()
        search.fill(str(value))
        page.wait_for_timeout(400)
        option = page.get_by_role("checkbox", name=str(value)).first
        option.wait_for(state="visible", timeout=timeout)
        option.click()
        search.fill("")
        logger.info(f"PMP 已勾选“{value}”")
    page.wait_for_timeout(300)
    if _menu_is_open(page):
        page.keyboard.press("Escape")
        page.wait_for_timeout(300)


def _fill_date(page, label, value):
    box = page.get_by_role("textbox", name=label).first
    box.wait_for(state="visible", timeout=20000)
    box.click()
    box.fill(str(value))
    box.press("Tab")
    page.wait_for_timeout(300)
    logger.info(f"PMP 已填写“{label}”：{value}")


def _fill_dates(page, from_label, to_label, date_from, date_to):
    _fill_date(page, from_label, date_from)
    _fill_date(page, to_label, date_to)


def _clear_dates(page, labels):
    for label in labels:
        box = page.get_by_role("textbox", name=label).first
        box.wait_for(state="visible", timeout=20000)
        box.click()
        box.fill("")
        box.press("Tab")
        logger.info(f"PMP 已清空“{label}”")


def fill_approval_dates(page, date_from, date_to):
    """采购订单审批日期从/至。"""
    _fill_dates(page, *APPROVAL_LABELS, date_from, date_to)


def fill_order_dates(page, date_from, date_to):
    """采购订单日期从/至。"""
    _fill_dates(page, *ORDER_LABELS, date_from, date_to)


def clear_order_dates(page):
    """清空采购订单日期从/至（必须在审批日期填写之后）。"""
    _clear_dates(page, ORDER_LABELS)


def clear_approval_dates(page):
    """清空采购订单审批日期从/至（必须在采购订单日期填写之后）。"""
    _clear_dates(page, APPROVAL_LABELS)


def apply_date_filters(page, settings):
    """按模板填写的日期类型决定填写/清空的先后。

    只填审批日期：先填审批日期，再清空订单日期；
    只填订单日期：先填订单日期，再清空审批日期；
    两组都填：都填上，先后无所谓。
    """
    approval = bool(settings.get("approval_from") and settings.get("approval_to"))
    order = bool(settings.get("order_from") and settings.get("order_to"))
    if approval:
        fill_approval_dates(page, settings["approval_from"], settings["approval_to"])
    if order:
        fill_order_dates(page, settings["order_from"], settings["order_to"])
    if approval and not order:
        clear_order_dates(page)
    elif order and not approval:
        clear_approval_dates(page)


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
    _select_options(page, COST_CENTER_FIELD, settings["cost_centers"])
    _select_options(page, STATUS_FIELD, settings["statuses"])
    apply_date_filters(page, settings)
    choose_sort_and_format(page, settings["sort"], settings["file_format"])
    page.get_by_role("button", name="下载").first.click()
    logger.info("PMP 已点击下载，等待报表生成")
    return wait_and_download(page, destination_dir, download_timeout=download_timeout)