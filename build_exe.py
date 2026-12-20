#!/usr/bin/env python3
# -*- coding: utf-8 -*-
r"""
把图形界面打包成免安装的单文件 exe（双击即可运行，目标电脑无需装 Python）

用法（在本文件夹打开命令行）：
    python build_exe.py

产物：.\exe\一键Word公文格式规范.exe
说明：exe 采用 --onefile --noconsole；首次运行会自解压到临时目录，启动稍慢属正常现象。
"""

from __future__ import annotations

import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
EXE_NAME = "一键Word公文格式规范"

# exe 文件属性里的版本/版权信息（右键 → 属性 → 详细信息 可见）
VERSION_FILE = """VSVersionInfo(
  ffi=FixedFileInfo(filevers=(1,0,0,0), prodvers=(1,0,0,0), mask=0x3f, flags=0x0,
                    OS=0x40004, fileType=0x1, subtype=0x0, date=(0,0)),
  kids=[
    StringFileInfo([StringTable('080404B0', [
        StringStruct('CompanyName', '不了的传说'),
        StringStruct('FileDescription', '一键Word公文格式规范'),
        StringStruct('FileVersion', '1.0.0.0'),
        StringStruct('InternalName', 'GongwenFormatTool'),
        StringStruct('LegalCopyright', '版权所有 (C) 2025 不了的传说  Apache-2.0 开源许可，可自由使用、传播及商业使用'),
        StringStruct('OriginalFilename', '一键Word公文格式规范.exe'),
        StringStruct('ProductName', '一键Word公文格式规范'),
        StringStruct('ProductVersion', '1.0.0.0'),
        StringStruct('Comments', '作者：不了的传说  Apache-2.0 许可  更多信息见抖音号 dyrkfcbeufuj、微信号 cn_sbl')])]),
    VarFileInfo([VarStruct('Translation', [2052, 1200])])
  ]
)
"""


def main() -> int:
    try:
        import PyInstaller  # noqa: F401
    except ImportError:
        print("未安装 PyInstaller，正在安装…")
        r = subprocess.run([sys.executable, "-m", "pip", "install", "pyinstaller"])
        if r.returncode != 0:
            print("PyInstaller 安装失败，请检查网络。")
            return r.returncode
    build_tmp = HERE / "build_tmp"
    build_tmp.mkdir(parents=True, exist_ok=True)
    vfile = build_tmp / "version.txt"
    vfile.write_text(VERSION_FILE, encoding="utf-8")
    cmd = [sys.executable, "-m", "PyInstaller",
           "--noconfirm", "--clean", "--onefile", "--noconsole",
           "--name", EXE_NAME,
           "--version-file", str(vfile),
           "--distpath", str(HERE / "exe"),
           "--workpath", str(build_tmp),
           "--specpath", str(build_tmp),
           str(HERE / "gui.py")]
    print("执行：", " ".join(cmd))
    r = subprocess.run(cmd, cwd=str(HERE))
    if r.returncode == 0:
        exe = HERE / "exe" / f"{EXE_NAME}.exe"
        print(f"\n打包完成：{exe}")
        print(f"大小：{exe.stat().st_size / 1024 / 1024:.1f} MB")
        print("把 exe 复制到任何 Windows 电脑双击即可使用（无需安装 Python）。")
    return r.returncode


if __name__ == "__main__":
    raise SystemExit(main())
