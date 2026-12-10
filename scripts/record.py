#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""录制脚本：读取 Chrome 用户目录 -> 用该目录启动 Chrome -> 打开网址 -> 录制操作。

录制由 playwright codegen 完成，用户在浏览器里的点击、输入会实时生成
Playwright Python 代码，退出录制后保存到 -o 指定的文件。

用法示例：
    python scripts/record.py
    python scripts/record.py https://pmp.swireproperties.com.cn/ -o scripts/record_demo.py
    python scripts/record.py --user-data-dir "C:/Users/xxx/AppData/Local/Google/Chrome/User Data"

用户目录读取顺序：--user-data-dir 参数 -> CHROME_USER_DATA 环境变量 -> 系统默认 Chrome 目录。
"""
from __future__ import annotations

import argparse
import os
import subprocess
import sys
from pathlib import Path

# 项目根目录（scripts 的上一级），相对路径都按项目根目录解析
PROJECT_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_URL = "https://pmp.swireproperties.com.cn/"
DEFAULT_OUTPUT = "scripts/record_demo.py"
LOCK_FILES = ("SingletonLock", "SingletonCookie", "SingletonSocket")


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


def build_command(args: argparse.Namespace, user_data_dir: Path, output: Path) -> list[str]:
    """组装 playwright codegen 录制命令。"""
    return [
        sys.executable, "-m", "playwright", "codegen",
        "--channel", args.channel,
        "--user-data-dir", str(user_data_dir),
        "--target", args.target,
        "-o", str(output),
        args.url,
    ]


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="用 Chrome 用户目录打开网址并录制 Playwright 脚本")
    parser.add_argument("url", nargs="?", default=DEFAULT_URL, help=f"要打开并录制的网址，默认 {DEFAULT_URL}")
    parser.add_argument("-o", "--output", default=DEFAULT_OUTPUT,
                        help=f"录制生成的脚本路径（相对项目根目录），默认 {DEFAULT_OUTPUT}")
    parser.add_argument("--user-data-dir", help="Chrome 用户目录；不填则读环境变量 CHROME_USER_DATA 或系统默认位置")
    parser.add_argument("--channel", default="chrome", help="浏览器通道，默认 chrome（本机安装的 Chrome）")
    parser.add_argument("--target", default="python", help="生成代码语言，默认 python")
    parser.add_argument("--dry-run", action="store_true", help="只打印命令不启动浏览器，便于检查路径")
    args = parser.parse_args(argv)

    user_data_dir = read_user_data_dir(args.user_data_dir)
    output = Path(args.output)
    if not output.is_absolute():
        output = PROJECT_ROOT / output
    output.parent.mkdir(parents=True, exist_ok=True)

    ensure_profile_free(user_data_dir)

    command = build_command(args, user_data_dir, output)
    print(f"用户目录：{user_data_dir}")
    print(f"录制网址：{args.url}")
    print(f"输出脚本：{output}")
    if args.dry_run:
        print("命令：" + subprocess.list2cmdline(command))
        return 0

    print("正在启动录制，浏览器中操作即可生成代码；关闭浏览器或停止命令结束录制。")
    try:
        return subprocess.run(command).returncode
    except KeyboardInterrupt:
        print("已停止录制。")
        return 130


if __name__ == "__main__":
    sys.exit(main())
