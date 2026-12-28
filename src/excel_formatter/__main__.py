"""PyInstaller 打包入口。

双击运行进入图形界面；带命令行参数时按命令行模式工作，便于脚本调用。
"""

from __future__ import annotations

import sys


def _attach_parent_console() -> None:
    """让无控制台的 GUI 程序在命令行调用时也能正常输出。

    打包成 windowed 程序后，进程本身没有控制台，sys.stdout/stderr 为 None，
    任何 print 都会炸。这里挂到父进程（cmd/PowerShell）的控制台上并重开流，
    是 Windows 上 GUI+CLI 双用途程序的标准做法。
    """
    if sys.platform != "win32":
        return
    if sys.stdout is not None and sys.stderr is not None:
        return

    try:
        import ctypes

        ATTACH_PARENT_PROCESS = -1
        if not ctypes.windll.kernel32.AttachConsole(ATTACH_PARENT_PROCESS):
            return  # 没有父控制台（比如从资源管理器双击），保持无输出即可

        # 按控制台自身的代码页输出。中文 Windows 是 936(GBK)，若硬写 UTF-8
        # 会显示成乱码；65001 时直接用 utf-8。
        codepage = ctypes.windll.kernel32.GetConsoleOutputCP() or 0
        encoding = "utf-8" if codepage == 65001 else ("cp%d" % codepage if codepage else "utf-8")

        for name, stream in (("stdout", sys.stdout), ("stderr", sys.stderr)):
            if stream is not None:
                continue
            try:
                handle = open(
                    "CONOUT$", "w", encoding=encoding, errors="replace", buffering=1
                )
            except (OSError, LookupError):
                handle = open("CONOUT$", "w", encoding="utf-8", errors="replace", buffering=1)
            setattr(sys, name, handle)
    except Exception:
        pass


def main() -> int:
    # 命令行模式：传了参数就走 CLI，不弹窗。
    if len(sys.argv) > 1:
        _attach_parent_console()
        # 用绝对导入：PyInstaller 把本文件当顶层脚本执行，相对导入会失败。
        from excel_formatter.cli import main as cli_main

        return cli_main(sys.argv[1:])

    from excel_formatter.gui import main as gui_main

    return gui_main()


if __name__ == "__main__":
    raise SystemExit(main())
