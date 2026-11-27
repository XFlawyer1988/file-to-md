#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""launcher_ui.py — 「开始按钮」双击启动的界面层。

双击后直接弹出 Windows 系统文件选择对话框（可多选），选完即转换，无需输入路径；
若对话框不可用（非 Windows / 缺少 comdlg32），自动退回到手动粘贴路径。

职责：
1. 调用 Win32 通用对话框（comdlg32!GetOpenFileNameW）选择文件；
2. 中文提示由 Python 输出，不受批处理编码与代码页影响；
3. 调用 file_to_md.main() 完成转换，并把退出码原样带回给批处理。
"""

from __future__ import annotations

import ctypes
import os
import re
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
CONVERTER = SCRIPT_DIR / "file_to_md.py"

BANNER = "=" * 60
HINT_CLOSE = "\n按回车键关闭窗口 ……"
DIALOG_TITLE = "选择要转换为 Markdown 的文件（可按住 Ctrl 多选）"
FOLDER_TITLE = "选择要批量转换的文件夹（含子文件夹）"

# Win32 通用对话框标志位
OFN_HIDEREADONLY = 0x00000004
OFN_NOCHANGEDIR = 0x00000008
OFN_ALLOWMULTISELECT = 0x00000200
OFN_PATHMUSTEXIST = 0x00000800
OFN_FILEMUSTEXIST = 0x00001000
OFN_EXPLORER = 0x00080000

#: 过滤器：显示名 + 通配符（多个扩展名用分号分隔）
FILE_FILTERS = [
    ("支持的文档", "*.pdf;*.png;*.jpg;*.jpeg;*.bmp;*.tif;*.tiff;*.webp;*.docx;*.doc;*.xlsx;*.xls;*.pptx;*.ppt"),
    ("PDF 文件", "*.pdf"),
    ("图片", "*.png;*.jpg;*.jpeg;*.bmp;*.tif;*.tiff;*.webp"),
    ("Word 文档", "*.docx;*.doc"),
    ("Excel 表格", "*.xlsx;*.xls"),
    ("PowerPoint", "*.pptx;*.ppt"),
    ("所有文件", "*.*"),
]


def _initial_dir() -> str:
    """对话框默认打开位置：桌面优先。"""
    for candidate in (Path.home() / "Desktop", Path.home() / "桌面", Path.home()):
        if candidate.is_dir():
            return str(candidate)
    return str(SCRIPT_DIR)


def pick_files_dialog() -> list[str] | None:
    """弹出系统文件选择对话框。

    返回：文件路径列表；用户取消返回 []；对话框不可用返回 None。
    """
    if sys.platform != "win32":
        return None
    try:
        from ctypes import wintypes
    except Exception:
        return None

    class OPENFILENAMEW(ctypes.Structure):
        _fields_ = [
            ("lStructSize", wintypes.DWORD),
            ("hwndOwner", wintypes.HWND),
            ("hInstance", wintypes.HINSTANCE),
            ("lpstrFilter", wintypes.LPCWSTR),
            ("lpstrCustomFilter", wintypes.LPWSTR),
            ("nMaxCustFilter", wintypes.DWORD),
            ("nFilterIndex", wintypes.DWORD),
            ("lpstrFile", wintypes.LPWSTR),
            ("nMaxFile", wintypes.DWORD),
            ("lpstrFileTitle", wintypes.LPWSTR),
            ("nMaxFileTitle", wintypes.DWORD),
            ("lpstrInitialDir", wintypes.LPCWSTR),
            ("lpstrTitle", wintypes.LPCWSTR),
            ("Flags", wintypes.DWORD),
            ("nFileOffset", wintypes.WORD),
            ("nFileExtension", wintypes.WORD),
            ("lpstrDefExt", wintypes.LPCWSTR),
            ("lCustData", wintypes.LPARAM),
            ("lpfnHook", ctypes.c_void_p),
            ("lpTemplateName", wintypes.LPCWSTR),
            ("pvReserved", ctypes.c_void_p),
            ("dwReserved", wintypes.DWORD),
            ("FlagsEx", wintypes.DWORD),
        ]

    filter_str = "".join(f"{name}\0{pattern}\0" for name, pattern in FILE_FILTERS) + "\0"
    buffer = ctypes.create_unicode_buffer(65536)

    ofn = OPENFILENAMEW()
    ofn.lStructSize = ctypes.sizeof(OPENFILENAMEW)
    ofn.hwndOwner = ctypes.windll.kernel32.GetConsoleWindow()
    ofn.lpstrFilter = filter_str
    ofn.nFilterIndex = 1
    ofn.lpstrFile = ctypes.cast(buffer, wintypes.LPWSTR)
    ofn.nMaxFile = len(buffer)
    ofn.lpstrInitialDir = _initial_dir()
    ofn.lpstrTitle = DIALOG_TITLE
    ofn.Flags = (
        OFN_EXPLORER
        | OFN_FILEMUSTEXIST
        | OFN_PATHMUSTEXIST
        | OFN_ALLOWMULTISELECT
        | OFN_NOCHANGEDIR
        | OFN_HIDEREADONLY
    )

    try:
        accepted = ctypes.windll.comdlg32.GetOpenFileNameW(ctypes.byref(ofn))
    except Exception:
        return None

    if not accepted:
        error_code = ctypes.windll.comdlg32.CommDlgExtendedError()
        if error_code:
            raise RuntimeError(f"系统对话框返回错误码 0x{error_code:04X}")
        return []  # 用户点了取消

    parts = [chunk for chunk in buffer[:].split("\0") if chunk]
    if not parts:
        return []
    if len(parts) == 1:
        return [parts[0]]
    # 多选时格式为：目录 \0 文件名1 \0 文件名2 \0 \0
    folder = parts[0]
    return [os.path.join(folder, name) for name in parts[1:]]


def pick_folder_dialog() -> str | None:
    """弹出系统文件夹选择框（SHBrowseForFolderW）。

    返回：文件夹路径；用户取消返回 ""；不可用返回 None。
    """
    if sys.platform != "win32":
        return None
    try:
        from ctypes import wintypes

        class BROWSEINFOW(ctypes.Structure):
            _fields_ = [
                ("hwndOwner", wintypes.HWND),
                ("pidlRoot", ctypes.c_void_p),
                ("pszDisplayName", wintypes.LPWSTR),
                ("lpszTitle", wintypes.LPCWSTR),
                ("ulFlags", wintypes.UINT),
                ("lpfn", ctypes.c_void_p),
                ("lParam", wintypes.LPARAM),
                ("iImage", ctypes.c_int),
            ]

        BIF_RETURNONLYFSDIRS = 0x0001
        BIF_NEWDIALOGSTYLE = 0x0040

        ole32 = ctypes.windll.ole32
        shell32 = ctypes.windll.shell32
        shell32.SHBrowseForFolderW.restype = ctypes.c_void_p
        shell32.SHBrowseForFolderW.argtypes = [ctypes.POINTER(BROWSEINFOW)]
        shell32.SHGetPathFromIDListW.argtypes = [ctypes.c_void_p, wintypes.LPWSTR]
        ole32.CoTaskMemFree.argtypes = [ctypes.c_void_p]

        ole32.CoInitialize(None)
        try:
            display = ctypes.create_unicode_buffer(260)
            browse = BROWSEINFOW()
            browse.hwndOwner = ctypes.windll.kernel32.GetConsoleWindow()
            browse.pszDisplayName = ctypes.cast(display, wintypes.LPWSTR)
            browse.lpszTitle = FOLDER_TITLE
            browse.ulFlags = BIF_RETURNONLYFSDIRS | BIF_NEWDIALOGSTYLE

            pidl = shell32.SHBrowseForFolderW(ctypes.byref(browse))
            if not pidl:
                return ""  # 取消
            try:
                path_buf = ctypes.create_unicode_buffer(1024)
                if not shell32.SHGetPathFromIDListW(pidl, path_buf):
                    return ""
                return path_buf.value
            finally:
                ole32.CoTaskMemFree(pidl)
        finally:
            ole32.CoUninitialize()
    except Exception:
        return None


def parse_paths(text: str) -> list[str]:
    """按空格拆分路径，英文双引号内的空格保留。"""
    tokens = re.findall(r'"([^"]*)"|(\S+)', text)
    return [quoted or bare for quoted, bare in tokens if (quoted or bare).strip()]


def ask_paths() -> list[str]:
    print("请粘贴要转换的文件路径：")
    print("  多个路径用空格分隔，含空格的路径请用英文双引号包裹")
    print('  示例："D:\\案件\\起诉状.pdf" "D:\\案件\\票据.jpg"')
    print("  直接回车 = 取消")
    print()
    try:
        entered = input("路径> ").strip()
    except (EOFError, KeyboardInterrupt):
        print()
        return []
    return parse_paths(entered)


def wait_close() -> None:
    try:
        input(HINT_CLOSE)
    except (EOFError, KeyboardInterrupt):
        pass


def main() -> int:
    print(BANNER)
    print("  MinerU 文档转 Markdown")
    print(BANNER)
    print()

    if not CONVERTER.exists():
        print(f"[错误] 同目录下未找到 file_to_md.py：{SCRIPT_DIR}")
        wait_close()
        return 1

    os.chdir(SCRIPT_DIR)
    sys.path.insert(0, str(SCRIPT_DIR))

    try:
        import file_to_md
    except Exception as exc:  # 导入失败通常是脚本被改动
        print(f"[错误] 载入转换脚本失败：{type(exc).__name__}: {exc}")
        wait_close()
        return 1

    raw_args = sys.argv[1:]
    manual = "--manual" in raw_args
    folder_mode = "--folder" in raw_args
    args = [a for a in raw_args if a not in {"--manual", "--folder"}]

    if not args:
        if manual:
            args = ask_paths()
        elif folder_mode:
            picked_folder: str | None
            try:
                picked_folder = pick_folder_dialog()
            except RuntimeError as exc:
                print(f"[提示] 文件夹选择窗口不可用（{exc}），改为手动输入路径。")
                picked_folder = None

            if picked_folder is None:
                args = ask_paths()
            elif picked_folder == "":
                args = []
            else:
                args = [picked_folder]
        else:
            picked: list[str] | None
            try:
                picked = pick_files_dialog()
            except RuntimeError as exc:
                print(f"[提示] 文件选择窗口不可用（{exc}），改为手动输入路径。")
                picked = None

            if picked is None:
                args = ask_paths()
            else:
                args = picked

        if not args:
            print("未选择文件，已取消。")
            wait_close()
            return 0

    paths_only = [a for a in args if not a.startswith("-")]
    if len(paths_only) == 1 and Path(paths_only[0]).is_dir():
        print(f"已选择文件夹：{paths_only[0]}")
        print("  将递归处理其中所有支持的文件，输出保留原有子目录结构。")
        print()
    elif paths_only:
        print(f"已选择 {len(paths_only)} 个文件：")
        for item in paths_only:
            print(f"  - {item}")
        print()

    # 默认参数：批处理通过 FM_DEFAULT_ARGS 注入（可在 开始按钮.bat 中修改）；
    # 直接运行本文件时退回内置默认值，避免 Office 格式因缺 LibreOffice 而失败。
    # 若显式把 FM_DEFAULT_ARGS 设为空字符串，则表示不附加任何默认参数。
    defaults = [a for a in os.environ.get("FM_DEFAULT_ARGS", "--native-fallback").split() if a]
    for item in defaults:
        if item not in args:
            args.append(item)

    try:
        rc = file_to_md.main(args)
    except SystemExit as exc:  # argparse 的 --help / --version
        rc = int(exc.code or 0)
    except KeyboardInterrupt:
        print("\n已中断。")
        rc = 130
    except Exception as exc:
        print(f"\n[错误] 运行期异常：{type(exc).__name__}: {exc}")
        rc = 2

    print()
    if rc == 0:
        print("[完成] 全部转换成功，结果路径见上方“产出”。")
    elif rc == 1:
        print("[部分失败] 有文件未能转换，请查看上方说明。")
    elif rc == 130:
        print("[已中断] 用户终止了转换。")
    else:
        print(f"[失败] 转换未完成，退出码 {rc}，请查看上方错误信息。")

    wait_close()
    return rc


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        sys.exit(130)
