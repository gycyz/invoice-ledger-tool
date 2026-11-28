# -*- coding: utf-8 -*-
"""把 gui.py 打包成单文件 exe（窗口版，无控制台）。

用法（在项目根目录）：
    python build_exe.py

产出：
    dist\\发票台账工具.exe         单文件，含 Python 运行时与 pandas/openpyxl
    _日志\\pyinstaller\\           中间产物，可随时删

注意：入口是 gui.py（窗口版）。命令行版仍是 脚本\\invoice_ledger.py，
      源码环境下 `python 脚本\\invoice_ledger.py <导出表>` 照旧可用。
"""
from __future__ import annotations

import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
ENTRY = ROOT / "gui.py"
APP_NAME = "发票台账工具"
VERSION = "1.2.0"

VERSION_INFO = f"""VSVersionInfo(
  ffi=FixedFileInfo(
    filevers=(1, 2, 0, 0),
    prodvers=(1, 2, 0, 0),
    mask=0x3f,
    flags=0x0,
    OS=0x40004,
    fileType=0x1,
    subtype=0x0,
    date=(0, 0)
  ),
  kids=[
    StringFileInfo([
      StringTable('080404B0', [
        StringStruct('CompanyName', '郭游畅'),
        StringStruct('FileDescription', '进项发票核对与台账工具（窗口版）'),
        StringStruct('FileVersion', '{VERSION}'),
        StringStruct('InternalName', 'invoice_ledger_gui'),
        StringStruct('LegalCopyright', ''),
        StringStruct('OriginalFilename', '{APP_NAME}.exe'),
        StringStruct('ProductName', '{APP_NAME}'),
        StringStruct('ProductVersion', '{VERSION}')
      ])
    ]),
    VarFileInfo([VarStruct('Translation', [2052, 1200])])
  ]
)
"""


def main() -> int:
    work = ROOT / "_日志" / "pyinstaller"
    work.mkdir(parents=True, exist_ok=True)
    version_file = work / "version_info.txt"
    version_file.write_text(VERSION_INFO, encoding="utf-8")

    if not ENTRY.exists():
        print(f"找不到入口脚本：{ENTRY}")
        return 1

    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm", "--clean",
        "--onefile", "--windowed",
        "--name", APP_NAME,
        "--distpath", str(ROOT / "dist"),
        "--workpath", str(work),
        "--specpath", str(work),
        "--version-file", str(version_file),
        # 核心模块是运行时 import 的，静态分析看不到，必须显式带上
        "--hidden-import", "invoice_ledger",
        "--paths", str(ROOT / "脚本"),
        # pandas 的可选依赖会被静态分析漏掉，显式收全
        "--collect-submodules", "openpyxl",
        # 拖入支持：tkinterdnd2 自带 tkdnd 二进制，必须整包收
        "--collect-all", "tkinterdnd2",
        "--hidden-import", "pandas._libs.tslibs.timedeltas",
        str(ENTRY),
    ]
    print(" ".join(cmd))
    rc = subprocess.call(cmd, cwd=ROOT)
    if rc != 0:
        print(f"打包失败，退出码 {rc}")
        return rc

    exe = ROOT / "dist" / f"{APP_NAME}.exe"
    size_mb = exe.stat().st_size / 1024 / 1024
    print(f"打包完成：{exe}（{size_mb:.1f} MB）")

    # 顺手清掉 PyInstaller 留下的 build 缓存
    for junk in (ROOT / "build",):
        if junk.exists():
            shutil.rmtree(junk, ignore_errors=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
