"""报告数据根解析：路径跟机器绑定，不要写死在脚本里。

数据盘在 Windows 上是 E:\\10 经营分析报告，在 macOS 上是 ~/Data/10 经营分析报告。
优先环境变量 REPORT_DATA_ROOT，两台机器各设各的。
"""
from __future__ import annotations

import os
import sys

DEFAULT_ROOT = (r"E:\10 经营分析报告" if sys.platform == "win32"
                else "/Users/yimingxu/Data/10 经营分析报告")


def report_root() -> str:
    """报告数据根目录（环境变量 REPORT_DATA_ROOT 优先）。"""
    return os.environ.get("REPORT_DATA_ROOT") or DEFAULT_ROOT


def report_file(*parts: str) -> str:
    """拼报告数据下的文件路径，如 report_file("7月报告", "底稿.xlsx")。"""
    return os.path.join(report_root(), *parts)
