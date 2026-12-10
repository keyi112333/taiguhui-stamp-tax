#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""复用 Chrome 用户目录：先定位到已存在的 page，再打开指定网址。

用法：
    python scripts/open_page.py                      # 默认网址
    python scripts/open_page.py https://xxx.com      # 指定网址
    python scripts/open_page.py --user-data-dir "D:\\profile"
"""
import argparse
import os
import sys
from pathlib import Path

from playwright.sync_api import sync_playwright

DEFAULT_URL = "https://pmp.swireproperties.com.cn"


def chrome_user_data_dir():
    """读取当前用户的 Chrome 用户数据目录。"""
    override = os.environ.get("CHROME_USER_DATA")
    if override:
        return Path(override)
    local_appdata = os.environ.get("LOCALAPPDATA")
    if not local_appdata:
        raise RuntimeError("未读取到 LOCALAPPDATA，无法定位 Chrome 用户数据目录")
    return Path(local_appdata) / "Google" / "Chrome" / "User Data"


def pick_page(context):
    """指定到对应的 page：优先复用已存在的页面，没有则新建。"""
    pages = [page for page in context.pages if not page.is_closed()]
    if pages:
        return pages[-1]
    return context.new_page()


def main():
    parser = argparse.ArgumentParser(description="用 Chrome 用户目录打开网址")
    parser.add_argument("url", nargs="?", default=DEFAULT_URL, help=f"要打开的网址，默认 {DEFAULT_URL}")
    parser.add_argument("--user-data-dir", default=None, help="Chrome 用户数据目录，默认取当前用户目录")
    parser.add_argument("--headless", action="store_true", help="无界面运行")
    args = parser.parse_args()

    user_data_dir = Path(args.user_data_dir) if args.user_data_dir else chrome_user_data_dir()
    if not user_data_dir.exists():
        print(f"[错误] 未找到 Chrome 用户数据目录：{user_data_dir}")
        return 1
    print(f"Chrome 用户数据目录：{user_data_dir}")

    with sync_playwright() as playwright:
        try:
            context = playwright.chromium.launch_persistent_context(
                str(user_data_dir),
                channel="chrome",
                headless=args.headless,
                no_viewport=True,
            )
        except Exception as exc:
            print(f"[错误] 启动浏览器失败：{exc}")
            print("        如果提示用户数据目录被占用，请先关闭所有 Chrome 窗口。")
            return 1

        page = pick_page(context)
        print(f"当前 page 数量：{len(context.pages)}，使用：{page.url}")
        page.goto(args.url, wait_until="domcontentloaded")
        print(f"已打开网址：{page.url}")

        if not args.headless:
            try:
                input("按回车结束并关闭浏览器...")
            except EOFError:
                pass
        context.close()
    return 0


if __name__ == "__main__":
    sys.exit(main())