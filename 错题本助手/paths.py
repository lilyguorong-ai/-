# -*- coding: utf-8 -*-
"""路径管理：Windows 走绿色便携（exe 旁边），macOS 走 ~/Documents，避免写进 .app 包内。"""

import os
import sys
from pathlib import Path

APP_NAME = "错题本助手"


def is_frozen() -> bool:
    return bool(getattr(sys, "frozen", False))


def app_dir() -> Path:
    """程序所在目录（打包后是 exe / .app 内可执行文件目录，未打包时是源码目录）。"""
    if is_frozen():
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def _writable(folder: Path) -> bool:
    try:
        folder.mkdir(parents=True, exist_ok=True)
        probe = folder / ".write_probe"
        probe.write_text("ok", encoding="utf-8")
        probe.unlink()
        return True
    except Exception:
        return False


def _docs_dir() -> Path:
    return Path.home() / "Documents" / APP_NAME


def data_dir() -> Path:
    """数据根目录。

    - 可用环境变量 CUOTI_DATA_DIR 指定（比如放到 iCloud / 坚果云里同步）
    - macOS 打包成 .app 后放进 ~/Documents/错题本助手（.app 是签名包，不该往里写）
    - Windows 优先放在 exe 同级目录（绿色便携），不可写时退回「文档」
    """
    custom = os.environ.get("CUOTI_DATA_DIR", "").strip()
    if custom:
        p = Path(custom).expanduser()
        if _writable(p):
            return p

    if sys.platform == "darwin":
        # mac 上源码运行和 .app 用同一个目录，数据不会因为换了启动方式而“消失”
        fallback = _docs_dir()
        fallback.mkdir(parents=True, exist_ok=True)
        return fallback

    preferred = app_dir() / "错题数据"
    if _writable(preferred):
        return preferred
    fallback = _docs_dir()
    fallback.mkdir(parents=True, exist_ok=True)
    return fallback


def photo_dir() -> Path:
    d = data_dir() / "图片"
    d.mkdir(parents=True, exist_ok=True)
    return d


def default_output_dir() -> Path:
    d = data_dir() / "导出文档"
    d.mkdir(parents=True, exist_ok=True)
    return d


def resource_path(relative: str) -> Path:
    """兼容 PyInstaller 打包后的资源路径。"""
    base = getattr(sys, "_MEIPASS", None)
    if base:
        return Path(base) / relative
    return app_dir() / relative
