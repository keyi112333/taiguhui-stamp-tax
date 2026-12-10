#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""录制脚本：读取 Chrome 用户目录 -> 启动前清理 -> 复制完整配置 -> 启动 Chrome -> 打开网址 -> 开始录制。

为什么要复制配置：
Chrome 136 起，--remote-debugging-port / --remote-debugging-pipe 在默认数据目录
（...\\User Data）下会被直接忽略，Playwright 无法连接浏览器，表现为浏览器停在
about:blank。复制到非默认目录后可正常调试，同时保留登录态。

流程：
1. 读取 Chrome 用户目录（参数 / 环境变量 / 默认值）；
2. 启动前清理：可加 --close-chrome 关闭当前用户的 Chrome，并删除残留的 Singleton* 锁文件；
3. 完整复制 Local State + 配置目录（Cookies、Local Storage、Session Storage、IndexedDB、
   Login Data、扩展数据等全部保留，仅跳过锁文件、会话恢复文件和纯缓存），并检查登录数据；
4. 用副本启动 Chrome，先取到 page，再用该 page 打开目标网址；
5. page.pause() 打开 Playwright 录制窗口（Inspector），点击 Record 开始录制。

说明：换机器时改 DEFAULT_EXECUTABLE / DEFAULT_PROFILE 两处即可，命令行参数优先；
record() 函数可直接传参调用，便于其他脚本复用。

注意：Chrome 顶部“您使用的是不受支持的命令行标记: --no-sandbox”只是提示条，
不是网址打不开的原因（以管理员权限运行时 Chrome 会显示该提示），不影响录制。

用法示例：
    python scripts/record.py
    python scripts/record.py https://pmp.swireproperties.com.cn/
    python scripts/record.py --close-chrome
    python scripts/record.py --user-data-dir "C:/Users/xxx/AppData/Local/Google/Chrome/User Data"
"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import tempfile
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
# 复制时只跳过锁文件、会话恢复文件和纯缓存，其余（含登录信息）全部复制
COPY_IGNORE = (
    "SingletonLock", "SingletonCookie", "SingletonSocket",
    "Current Session", "Current Tabs", "Last Session", "Last Tabs", "Sessions",
    "Cache", "Code Cache", "GPUCache", "Media Cache", "DawnCache", "DawnGraphiteCache",
    "GrShaderCache", "ShaderCache", "GraphiteDawnCache", "CacheStorage",
)
# 登录相关数据检查分组（任一存在即视为已复制）
LOGIN_ITEMS = {
    "Cookies": ("Network/Cookies", "Cookies"),
    "Local Storage": ("Local Storage",),
    "Session Storage": ("Session Storage",),
    "IndexedDB": ("IndexedDB",),
    "Login Data": ("Login Data",),
    "Preferences": ("Preferences",),
    "扩展数据": ("Local Extension Settings", "Sync Extension Settings", "Extensions"),
}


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
    """解析出 User Data 根目录和配置名（如 Default）。

    传入 User Data\\Default 时上溯到 User Data；传入 User Data 根目录时，
    按 Local State 里的 last_used 或 Default 目录确定配置。
    """
    if path.name.lower() == "default" and (path.parent / "Local State").is_file():
        return path.parent, path.name
    local_state = path / "Local State"
    if local_state.is_file():
        try:
            data = json.loads(local_state.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            data = {}
        last_used = (data.get("profile") or {}).get("last_used")
        if last_used and (path / last_used).is_dir():
            return path, last_used
    if (path / "Default").is_dir():
        return path, "Default"
    return path, None


def _current_username() -> str:
    try:
        import psutil
        return psutil.Process(os.getpid()).username()
    except Exception:
        return ""


def _chrome_processes() -> list:
    """当前用户的 chrome.exe 进程列表（其他用户的进程不处理）。"""
    try:
        import psutil
    except ImportError:
        return []
    current = _current_username()
    result = []
    for proc in psutil.process_iter(["name", "username"]):
        if (proc.info.get("name") or "").lower() != "chrome.exe":
            continue
        owner = proc.info.get("username") or ""
        if current and owner and owner.lower() != current.lower():
            continue
        result.append(proc)
    return result


def close_chrome_processes() -> None:
    """关闭当前用户的 Chrome 进程（--close-chrome），避免配置被占用、复制不完整。"""
    targets = _chrome_processes()
    if not targets:
        return
    print(f"正在关闭 {len(targets)} 个 Chrome 进程...")
    for proc in targets:
        try:
            proc.terminate()
        except Exception:
            continue
    try:
        import psutil
        _, alive = psutil.wait_procs(targets, timeout=5)
        for proc in alive:
            try:
                proc.kill()
            except Exception:
                pass
    except ImportError:
        pass


def ensure_chrome_closed() -> None:
    """录制前需要 Chrome 退出：复制配置时 Cookies 等文件不能被占用。"""
    pids = [proc.pid for proc in _chrome_processes()]
    if pids:
        raise SystemExit(
            f"检测到 Chrome 正在运行（PID：{', '.join(map(str, pids))}），"
            "请完全退出 Chrome 后再运行，或加 --close-chrome 由脚本自动关闭。"
        )


def ensure_profile_free(user_data_dir: Path) -> None:
    """兜底检查：目录里残留锁文件说明仍有进程占用。"""
    locked = [name for name in LOCK_FILES if (user_data_dir / name).exists()]
    if locked:
        raise SystemExit(
            f"用户目录被占用（存在 {', '.join(locked)}）：{user_data_dir}\n"
            "请先完全退出 Chrome 后重试；若 Chrome 已退出仍是该提示，可删除上述 Singleton* 文件。"
        )


def remove_stale_locks(user_data_dir: Path) -> None:
    """运行前清理：删除上次异常退出残留的 Singleton* 锁文件。"""
    removed = []
    for name in LOCK_FILES:
        path = user_data_dir / name
        try:
            if path.is_file() or path.is_symlink():
                path.unlink()
                removed.append(name)
        except OSError:
            continue
    if removed:
        print(f"已清理残留锁文件：{', '.join(removed)}")


def copy_profile(user_data_dir: Path, profile_dir: str | None, destination: Path) -> None:
    """复制 Local State 与整个配置目录，保留全部登录信息，仅跳过缓存和会话恢复文件。"""
    if destination.exists():
        shutil.rmtree(destination, ignore_errors=True)
    destination.mkdir(parents=True, exist_ok=True)
    local_state = user_data_dir / "Local State"
    if local_state.is_file():
        shutil.copy2(local_state, destination / "Local State")
    if profile_dir:
        source = user_data_dir / profile_dir
        if not source.is_dir():
            raise SystemExit(f"配置目录不存在：{source}")
        shutil.copytree(
            source,
            destination / profile_dir,
            ignore=shutil.ignore_patterns(*COPY_IGNORE),
        )


def report_login_data(profile_copy: Path, profile_dir: str | None) -> None:
    """检查副本里的登录相关数据是否齐全，便于确认没有漏复制。"""
    base = profile_copy / profile_dir if profile_dir else profile_copy
    found = [label for label, names in LOGIN_ITEMS.items()
             if any((base / name).exists() for name in names)]
    print(f"已复制登录相关数据：{'、'.join(found) if found else '无'}")
    if "Cookies" not in found:
        print("警告：副本中未找到 Cookies，确认是否登录成功；若源目录本身没有，请先正常登录一次。")


def pick_executable(explicit: str | None) -> Path | None:
    """选择浏览器程序：参数优先，其次默认路径；都不存在时返回 None（改用 channel）。"""
    if explicit:
        executable = Path(explicit).expanduser().resolve()
        if not executable.is_file():
            raise SystemExit(f"浏览器可执行文件不存在：{executable}")
        return executable
    default = DEFAULT_EXECUTABLE.expanduser()
    return default if default.is_file() else None


def get_page(context) -> Page:
    """获取浏览器已有页面：优先复用启动时的空白页，没有再新建，避免多余标签页。"""
    for page in context.pages:
        if not page.is_closed() and page.url in BLANK_URLS:
            return page
    return context.new_page()


def open_url(context, url: str, timeout_ms: int = 60000, attempts: int = 2) -> Page:
    """先拿到 page，再用该 page 打开网址；commit 确认导航提交后尽力等待加载完成。"""
    last_error: Exception | None = None
    for attempt in range(attempts):
        page = get_page(context)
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


def record(url: str = DEFAULT_URL, user_data_dir: str | None = None,
           executable_path: str | None = None, channel: str = "chrome",
           timeout_ms: int = 60000, close_chrome: bool = False) -> int:
    """启动带用户配置的 Chrome，用取到的 page 打开网址，然后进入 Inspector 录制。

    参数可直接传入，便于被其他脚本调用；返回 0 表示正常结束。
    """
    data_dir = read_user_data_dir(user_data_dir)
    data_dir, profile_dir = resolve_profile(data_dir)
    if close_chrome:
        close_chrome_processes()
    ensure_chrome_closed()
    remove_stale_locks(data_dir)
    ensure_profile_free(data_dir)
    print(f"用户目录：{data_dir}")
    print(f"配置目录：{profile_dir or '（未识别，按默认配置启动）'}")
    print(f"录制网址：{url}")

    # 复制到非默认目录再启动：Chrome 136+ 不允许在默认数据目录上开启远程调试
    profile_copy = Path(tempfile.gettempdir()) / f"playwright-record-profile-{os.getpid()}"
    print(f"正在完整复制用户配置（含登录信息，文件较多时稍慢）：{profile_copy}")
    try:
        copy_profile(data_dir, profile_dir, profile_copy)
    except OSError as exc:
        raise SystemExit(f"复制用户配置失败：{exc}\n请确认 Chrome 已完全退出后重试") from exc
    report_login_data(profile_copy, profile_dir)

    try:
        launch_args = ["--start-maximized"]
        if profile_dir:
            launch_args.append(f"--profile-directory={profile_dir}")
        launch_options = {
            "user_data_dir": str(profile_copy),
            "headless": False,
            "no_viewport": True,
            "args": launch_args,
            # 去掉 Playwright 默认的自动化标记与禁用扩展参数，尽量贴近人工打开的 Chrome
            "ignore_default_args": ["--enable-automation", "--disable-extensions"],
        }
        executable = pick_executable(executable_path)
        if executable:
            launch_options["executable_path"] = str(executable)
            print(f"浏览器程序：{executable}")
        else:
            launch_options["channel"] = channel
            print(f"浏览器通道：{channel}（默认程序路径不存在，按已安装的 Chrome 启动）")

        with sync_playwright() as p:
            try:
                context = p.chromium.launch_persistent_context(**launch_options)
            except PlaywrightError as exc:
                raise SystemExit(
                    f"启动浏览器失败：{exc}\n"
                    "请确认 Chrome 已退出，或用 --executable-path 指定 chrome.exe 的完整路径"
                ) from exc

            print(f"浏览器已打开，当前标签页：{'、'.join(p.url for p in context.pages) or '无'}")
            try:
                cookie_count = len(context.cookies())
                print(f"已加载 Cookies：{cookie_count} 条")
                if cookie_count == 0:
                    print("提示：未读取到 Cookies，登录态可能丢失。请确认 Chrome 已完全退出，"
                          "且脚本与日常 Chrome 使用同一个 Windows 用户运行。")
            except PlaywrightError:
                pass
            try:
                page = open_url(context, url, timeout_ms)
                print(f"已打开：{page.url}")
                try:
                    print(f"页面标题：{page.title()}")
                except PlaywrightError:
                    pass
            except PlaywrightError as exc:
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
    finally:
        shutil.rmtree(profile_copy, ignore_errors=True)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="用 Chrome 用户目录打开网址并录制 Playwright 操作")
    parser.add_argument("url", nargs="?", default=DEFAULT_URL, help=f"要打开并录制的网址，默认 {DEFAULT_URL}")
    parser.add_argument("--user-data-dir", help="Chrome 用户目录；不填则读环境变量 CHROME_USER_DATA 或默认值")
    parser.add_argument("--channel", default="chrome", help="浏览器通道，默认 chrome（本机安装的 Chrome）")
    parser.add_argument("--executable-path", help="浏览器可执行文件路径；指定后不再使用 --channel")
    parser.add_argument("--timeout", type=int, default=60000, help="打开网址的超时毫秒数，默认 60000")
    parser.add_argument("--close-chrome", action="store_true",
                        help="启动前自动关闭当前用户的 Chrome 进程（会丢失未保存的页面）")
    args = parser.parse_args(argv)
    return record(
        url=args.url,
        user_data_dir=args.user_data_dir,
        executable_path=args.executable_path,
        channel=args.channel,
        timeout_ms=args.timeout,
        close_chrome=args.close_chrome,
    )


if __name__ == "__main__":
    raise SystemExit(main())
