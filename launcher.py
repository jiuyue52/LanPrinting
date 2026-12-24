"""Start the portable server without creating a Windows console window."""

import ctypes
import os
import subprocess
import sys


def _windows_module_path():
    """Get the path of this running launcher, including on older Windows."""
    if os.name != 'nt':
        return ''
    try:
        buffer = ctypes.create_unicode_buffer(32768)
        length = ctypes.windll.kernel32.GetModuleFileNameW(
            None, buffer, len(buffer))
        if 0 < length < len(buffer):
            return buffer.value
    except (AttributeError, OSError, TypeError, ValueError):
        pass
    return ''


def find_server_executable(launcher_paths):
    """Find the bundled server beside any plausible launcher path."""
    checked = []
    seen = set()
    for launcher_path in launcher_paths:
        if not launcher_path:
            continue
        root = os.path.dirname(os.path.abspath(launcher_path))
        candidate = os.path.normpath(os.path.join(
            root, 'runtime', 'print_server2.6.exe'))
        key = os.path.normcase(candidate)
        if key in seen:
            continue
        seen.add(key)
        checked.append(candidate)
        if os.path.isfile(candidate):
            return candidate, checked
    return None, checked


def main():
    launcher_paths = [_windows_module_path()]
    if getattr(sys, 'frozen', False):
        launcher_paths.append(sys.executable)
    launcher_paths.append(sys.argv[0] if sys.argv else '')
    if not getattr(sys, 'frozen', False):
        launcher_paths.append(os.path.abspath(__file__))
    executable, checked = find_server_executable(launcher_paths)
    try:
        if executable is None:
            checked_paths = '\n'.join('  - ' + path for path in checked)
            raise FileNotFoundError(
                '没有找到 runtime\\print_server2.6.exe。请确认完整解压后，'
                'LanPrinting.exe 与 runtime 文件夹位于同一目录。'
                '\n实际检查的位置：\n{}'.format(checked_paths or '  （无法确定启动器所在目录）'))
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
