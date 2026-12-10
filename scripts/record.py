#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""录制脚本：读取 Chrome 用户目录 -> 用该目录启动 Chrome -> 获取页面 -> 打开网址 -> 开始录制。

流程：
1. 读取 Chrome 用户目录（参数 / 环境变量 / 系统默认位置），并检查目录是否被占用；
2. 用该目录启动带登录态的 Chrome；
3. 先拿到浏览器里的页面对象，再由页面打开目标网址（避免会话恢复把目标页替换/关闭导致网址打不开）；
4. 调用 page.pause() 打开 Playwright Inspector，点击 Record 即可录制操作生成代码。

注意：Chrome 顶部“您使用的是不受支持的命令行标记: --no-sandbox”只是提示条，
不是网址打不开的原因（以管理员权限运行时 Chrome 会显示该提示），不影响录制。

用法示例：
    python scripts/record.py
    python scripts/record.py https://pmp.swireproperties.com.cn/
    python scripts/record.py --user-data-dir "C:/Users/xxx/AppData/Local/Google/Chrome/User Data"
"""
from __future__ import annotations

import argparse
import os
import time
from pathlib import Path

from playwright.sync_api import Error as PlaywrightError
from playwright.sync_api import Page, sync_playwright

# 项目根目录（scripts 的上一级），相对路径都按项目根目录解析
PROJECT_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_URL = "https://pmp.swireproperties.com.cn/"
LOCK_FILES = ("SingletonLock", "SingletonCookie", "SingletonSocket")
BLANK_URLS = ("about:blank", "chrome://newtab/", "chrome://new-tab-page/")


def read_user_data_dir(explicit: str | None) -> Path:
    """读取 Chrome 用户目录，按参数、环境变量、系统默认位置的顺序查找。"""
    candidates = []
    if explicit:
        candidates.append(Path(explicit))
    env_value = os.environ.get("CHROME_USER_DATA")
    if env_value:
        candidates.append(Path(env_value))
    local_appdata = os.environ.get("LOCALAPPDATA")
    if local_appdata:
        candidates.append(Path(local_appdata) / "Google" / "Chrome" / "User Data")

    tried = []
    for candidate in candidates:
        path = candidate.expanduser().resolve()
        tried.append(str(path))
        if path.is_dir():
            return path
    raise SystemExit(
        "未找到 Chrome 用户目录，请用 --user-data-dir 或 CHROME_USER_DATA 指定。\n"
        f"已尝试：{', '.join(tried) or '（无候选路径）'}"
    )


def ensure_profile_free(user_data_dir: Path) -> None:
    """Chrome 正在使用该目录时无法再启动，先提示关闭。"""
    locked = [name for name in LOCK_FILES if (user_data_dir / name).exists()]
    if locked:
        raise SystemExit(
            f"用户目录被占用（存在 {', '.join(locked)}）：{user_data_dir}\n"
            "请先完全退出 Chrome（含托盘/后台进程）后重试；"
            "若 Chrome 已退出仍是该提示，可删除上述 Singleton* 文件。"
        )


def pick_page(context) -> Page:
    """获取浏览器中可用的页面：优先复用空白页，不抢占用户恢复出来的标签页。"""
    deadline = time.monotonic() + 5
    while time.monotonic() < deadline:
        for page in context.pages:
            if page.url in BLANK_URLS:
                return page
        if context.pages:
            break
        time.sleep(0.2)
    return context.new_page()


def open_url(context, url: str, timeout_ms: int = 60000) -> Page:
    """拿到页面后再打开网址；页面被会话恢复关闭时重新取页重试。"""
    last_error: Exception | None = None
    for attempt in range(2):
        page = pick_page(context)
        try:
            page.goto(url, wait_until="domcontentloaded", timeout=timeout_ms)
            page.bring_to_front()
            return page
        except PlaywrightError as exc:
            last_error = exc
            print(f"打开网址失败（第 {attempt + 1} 次）：{exc}")
    raise SystemExit(f"打开网址失败：{url}\n{last_error}")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="用 Chrome 用户目录打开网址并录制 Playwright 操作")
    parser.add_argument("url", nargs="?", default=DEFAULT_URL, help=f"要打开并录制的网址，默认 {DEFAULT_URL}")
    parser.add_argument("--user-data-dir", help="Chrome 用户目录；不填则读环境变量 CHROME_USER_DATA 或系统默认位置")
    parser.add_argument("--channel", default="chrome", help="浏览器通道，默认 chrome（本机安装的 Chrome）")
    parser.add_argument("--timeout", type=int, default=60000, help="打开网址的超时毫秒数，默认 60000")
    args = parser.parse_args(argv)

    user_data_dir = read_user_data_dir(args.user_data_dir)
    ensure_profile_free(user_data_dir)
    print(f"用户目录：{user_data_dir}")
    print(f"录制网址：{args.url}")

    with sync_playwright() as p:
        try:
            context = p.chromium.launch_persistent_context(
                user_data_dir=str(user_data_dir),
                channel=args.channel,
                headless=False,
                no_viewport=True,
                args=["--start-maximized"],
            )
        except PlaywrightError as exc:
            raise SystemExit(f"启动 Chrome 失败：{exc}") from exc

        try:
            page = open_url(context, args.url, args.timeout)
            print(f"已打开：{page.url}")
            try:
                print(f"页面标题：{page.title()}")
            except PlaywrightError:
                pass
            print("Inspector 已打开：点击 Record 开始录制，操作会生成 Playwright 代码（可复制）；"
                  "完成后关闭 Inspector/浏览器结束。")
            try:
                page.pause()
            except PlaywrightError as exc:
                print(f"录制结束：{exc}")
        finally:
            try:
                context.close()
            except PlaywrightError:
                pass
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
