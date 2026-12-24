"""Start the portable server without creating a Windows console window."""

import ctypes
import os
import subprocess
import sys


def main():
    root = os.path.dirname(
        sys.executable if getattr(sys, 'frozen', False) else os.path.abspath(__file__))
    executable = os.path.join(root, 'runtime', 'print_server2.6.exe')
    try:
        if not os.path.isfile(executable):
            raise FileNotFoundError(
                '没有找到程序文件。请完整解压压缩包，并将 runtime 文件夹与 LanPrinting.exe 放在一起。')
        subprocess.Popen(
            [executable, '--background'] + sys.argv[1:],
            cwd=os.path.dirname(executable),
            creationflags=subprocess.CREATE_NO_WINDOW,
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            close_fds=True,
        )
        return 0
    except OSError as error:
        ctypes.windll.user32.MessageBoxW(
            None,
            'LanPrinting 无法启动。\n\n{}\n\n可运行同目录的 debug.cmd 查看详细信息。'.format(error),
            'LanPrinting',
            0x10,
        )
        return 1


if __name__ == '__main__':
    sys.exit(main())
