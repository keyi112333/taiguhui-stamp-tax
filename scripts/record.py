#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""录制脚本：读取 Chrome 用户目录 -> 用该目录启动 Chrome -> 获取页面 -> 打开网址 -> 开始录制。

流程：
1. 读取 Chrome 用户目录（参数 / 环境变量 / 系统默认位置），并检查目录是否被占用；
2. 用该目录启动带登录态的 Chrome；
3. 浏览器启动后新开一个页面，再由该页面打开目标网址
   （不复用会话恢复出来的空白页，避免页面被 Chrome 会话恢复替换，最终停在 about:blank）；
4. 调用 page.pause() 打开 Playwright Inspector，点击 Record 即可录制操作生成代码。

说明：默认使用下方 DEFAULT_EXECUTABLE 与 DEFAULT_PROFILE（换机器时改这两处即可），
命令行 --executable-path / --user-data-dir 优先于默认值。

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
from pathlib import Path

from playwright.sync_api import Error as PlaywrightError
from playwright.sync_api import Page, sync_playwright

# 项目根目录（scripts 的上一级），相对路径都按项目根目录解析
PROJECT_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_URL = "https://pmp.swireproperties.com.cn/"
# 默认浏览器程序路径
DEFAULT_EXECUTABLE = Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe")
# 默认资料（配置）路径；指向 User Data\Default 时会自动上溯到 User Data 并指定该配置
DEFAULT_PROFILE = Path(r"C:\Users\evalin\AppData\Local\Google\Chrome\User Data\Default")
LOCK_FILES = ("SingletonLock", "SingletonCookie", "SingletonSocket")
BLANK_URLS = ("about:blank", "chrome://newtab/", "chrome://new-tab-page/")


def read_user_data_dir(explicit: str | None) -> Path:
    """读取 Chrome 用户目录：参数 -> 环境变量 -> 默认资料路径 -> 系统默认位置。"""
    candidates = []
    if explicit:
        candidates.append(Path(explicit))
    env_value = os.environ.get("CHROME_USER_DATA")
    if env_value:
        candidates.append(Path(env_value))
    candidates.append(DEFAULT_PROFILE)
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


def resolve_profile(path: Path) -> tuple[Path, str | None]:
    """用户目录若指向 User Data\\Default 这类配置目录，则上溯到 User Data 并返回配置名。

    Playwright 的 user_data_dir 要求是 User Data 根目录，直接传 Default 子目录会另建配置。
    """
    if path.name.lower() == "default" and (path.parent / "Local State").is_file():
        return path.parent, path.name
    return path, None


def pick_executable(explicit: str | None) -> Path | None:
    """选择浏览器程序：参数优先，其次默认路径；都不存在时返回 None（改用 channel）。"""
    if explicit:
        executable = Path(explicit).expanduser().resolve()
        if not executable.is_file():
            raise SystemExit(f"浏览器可执行文件不存在：{executable}")
        return executable
    default = DEFAULT_EXECUTABLE.expanduser()
    return default if default.is_file() else None


def ensure_profile_free(user_data_dir: Path) -> None:
    """Chrome 正在使用该目录时无法再启动，先提示关闭。"""
    locked = [name for name in LOCK_FILES if (user_data_dir / name).exists()]
    if locked:
        raise SystemExit(
            f"用户目录被占用（存在 {', '.join(locked)}）：{user_data_dir}\n"
            "请先完全退出 Chrome（含托盘/后台进程）后重试；"
            "若 Chrome 已退出仍是该提示，可删除上述 Singleton* 文件。"
        )


def open_url(context, url: str, timeout_ms: int = 60000, attempts: int = 2) -> Page:
    """新开页面打开网址；页面若被会话恢复替换/关闭，则重建页面重试。

    先用 wait_until="commit" 确认导航已提交，再尽力等待 domcontentloaded，
    避免内网页面个别资源加载慢导致整体超时而误判失败。
    """
    last_error: Exception | None = None
    for attempt in range(attempts):
        page = context.new_page()
        try:
            page.goto(url, wait_until="commit", timeout=timeout_ms)
            try:
                page.wait_for_load_state("domcontentloaded", timeout=timeout_ms)
            except PlaywrightError:
                pass
            page.bring_to_front()
            if page.url in BLANK_URLS:
                raise PlaywrightError(f"导航后仍是空白页：{page.url}")
            return page
        except PlaywrightError as exc:
            last_error = exc
            print(f"打开网址失败（第 {attempt + 1}/{attempts} 次）：{str(exc).splitlines()[0]}")
            try:
                page.close()
            except PlaywrightError:
                pass
    pages = "、".join(p.url for p in context.pages) or "无"
    raise PlaywrightError(
        f"打开网址失败：{url}\n"
        f"最后一次错误：{last_error}\n"
        f"当前已打开页面：{pages}"
    )


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="用 Chrome 用户目录打开网址并录制 Playwright 操作")
    parser.add_argument("url", nargs="?", default=DEFAULT_URL, help=f"要打开并录制的网址，默认 {DEFAULT_URL}")
    parser.add_argument("--user-data-dir", help="Chrome 用户目录；不填则读环境变量 CHROME_USER_DATA 或系统默认位置")
    parser.add_argument("--channel", default="chrome", help="浏览器通道，默认 chrome（本机安装的 Chrome）")
    parser.add_argument("--executable-path", help="浏览器可执行文件路径；指定后不再使用 --channel，"
                                                  "适用于便携版 Chrome / Edge 等非标准安装")
    parser.add_argument("--timeout", type=int, default=60000, help="打开网址的超时毫秒数，默认 60000")
    args = parser.parse_args(argv)

    user_data_dir = read_user_data_dir(args.user_data_dir)
    user_data_dir, profile_dir = resolve_profile(user_data_dir)
    ensure_profile_free(user_data_dir)
    print(f"用户目录：{user_data_dir}")
    if profile_dir:
        print(f"配置目录：{profile_dir}")
    print(f"录制网址：{args.url}")

    launch_args = ["--start-maximized"]
    if profile_dir:
        launch_args.append(f"--profile-directory={profile_dir}")
    launch_options = {
        "user_data_dir": str(user_data_dir),
        "headless": False,
        "no_viewport": True,
        "args": launch_args,
    }
    executable = pick_executable(args.executable_path)
    if executable:
        launch_options["executable_path"] = str(executable)
        print(f"浏览器程序：{executable}")
    else:
        launch_options["channel"] = args.channel
        print(f"浏览器通道：{args.channel}（默认程序路径不存在，按已安装的 Chrome 启动）")

    with sync_playwright() as p:
        try:
            context = p.chromium.launch_persistent_context(**launch_options)
        except PlaywrightError as exc:
            raise SystemExit(
                f"启动浏览器失败：{exc}\n"
                "请确认已安装 Chrome（或可用 --executable-path 指定 chrome.exe / msedge.exe 的完整路径）"
            ) from exc

        print(f"浏览器已打开，当前标签页：{'、'.join(p.url for p in context.pages) or '无'}")
        try:
            page = open_url(context, args.url, args.timeout)
            print(f"已打开：{page.url}")
            try:
                print(f"页面标题：{page.title()}")
            except PlaywrightError:
                pass
        except PlaywrightError as exc:
            # 打不开网址也继续进入录制，方便手动打开页面并取证（控制台已打印具体错误）
            print(exc)
            print("自动打开网址失败：浏览器保持打开，请在窗口里手动打开该网址，录制窗口仍会弹出。")
            page = next((item for item in context.pages if item.url not in BLANK_URLS), None)
            if page is None:
                page = context.pages[0] if context.pages else context.new_page()
            try:
                page.bring_to_front()
            except PlaywrightError:
                page = context.new_page()

        print("正在打开 Playwright 录制窗口（Inspector，可能在其他窗口/任务栏）："
              "点击 Record 开始录制，操作会生成 Playwright 代码；完成后关闭窗口结束。")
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
