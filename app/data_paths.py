"""报告数据根解析：路径跟机器绑定，不要写死在脚本里。

数据盘在 Windows 上是 E:\\10 经营分析报告，在 macOS 上是 ~/Data/10 经营分析报告。
优先环境变量 REPORT_DATA_ROOT，两台机器各设各的。
"""
from __future__ import annotations

import os
import sys

DEFAULT_ROOT = (r"E:\10 经营分析报告" if sys.platform == "win32"
                else os.path.expanduser("~/Data/10 经营分析报告"))


def report_root() -> str:
    """报告数据根目录（环境变量 REPORT_DATA_ROOT 优先）。"""
    return os.environ.get("REPORT_DATA_ROOT") or DEFAULT_ROOT


def report_file(*parts: str) -> str:
    """拼报告数据下的文件路径，如 report_file("7月报告", "底稿.xlsx")。

    路径不存在时按文件名兜底：迁移到 macOS 后部分底稿被收进当月的「其它/」子目录
    （如 7月报告/其它/…（规划2）-副本.xlsx），Windows 时期它们直接放在月份目录下。
    """
    p = os.path.join(report_root(), *parts)
    if os.path.exists(p) or len(parts) < 2:
        return p
    base, name = os.path.join(report_root(), *parts[:-1]), parts[-1]
    if not os.path.isdir(base):
        return p
    preferred = os.path.join(base, "其它", name)
    if os.path.exists(preferred):
        return preferred
    for dirpath, dirnames, filenames in os.walk(base):
        dirnames.sort()
        if name in filenames:
            return os.path.join(dirpath, name)
    return p
