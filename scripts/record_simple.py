#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""精简录制脚本：启动 Chrome -> 获取 page -> 打开网址 -> 开始录制。"""
from pathlib import Path

from playwright.sync_api import Page, sync_playwright

# 默认值
CHROME_EXE = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
PROFILE_DIR = r"C:\Users\evalin\AppData\Local\Google\Chrome\User Data\Default"
DEFAULT_URL = "https://pmp.swireproperties.com.cn/"

_pw = None


# def get_page(executable_path: str = CHROME_EXE, profile_dir: str = PROFILE_DIR) -> Page:
#     """传入 exe 和资料目录，启动 Chrome 并返回 page。"""
#     global _pw
#     if _pw is None:
#         _pw = sync_playwright().start()
#     profile = Path(profile_dir)
#     context = _pw.chromium.launch_persistent_context(
#         str(profile.parent),  # Playwright 要 User Data 根目录，配置名用 --profile-directory 指定
#         executable_path=executable_path,
#         headless=False,
#         no_viewport=True,
#         args=[f"--profile-directory={profile.name}", "--start-maximized"],
#     )
#     return context.pages[0] if context.pages else context.new_page()


def open_url(page: Page, url: str = DEFAULT_URL) -> Page:
    """用传入的 page 打开网址。"""
    page.goto(url, wait_until="domcontentloaded")
    page.bring_to_front()
    return page


def start_record(page: Page) -> None:
    """打开 Playwright Inspector 开始录制（点击 Record）。"""
    page.pause()


if __name__ == "__main__":
    import sys
    from pathlib import Path

    sys.path.append(str(Path(__file__).parent.parent))

    from browser_utils import start_browser_with_playwright
    playwright_browser = start_browser_with_playwright(
            user_data_dir=fr"C:\Users\{os.getlogin()}\AppData\Local\Microsoft\Edge\User Data 1", bank_code="ICBC")
    page = playwright_browser.page
    open_url(page, DEFAULT_URL)
    start_record(page)
