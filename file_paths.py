"""Small path helpers for filenames received from browser requests."""

import os
import re


_WINDOWS_INVALID_CHARS = re.compile(r'[\x00-\x1f<>:"/\\|?*]')
_WINDOWS_RESERVED_NAMES = {
    'CON', 'PRN', 'AUX', 'NUL',
    *(('COM%d' % i) for i in range(1, 10)),
    *(('LPT%d' % i) for i in range(1, 10)),
}


def _utf16_length(value):
    return len(value.encode('utf-16-le')) // 2


def _truncate_utf16(value, max_length):
    encoded = value.encode('utf-16-le')[:max_length * 2]
    return encoded.decode('utf-16-le', errors='ignore')


def max_upload_filename_length(root_path, collision_suffix='_100',
                               max_path_length=259):
    """Return a filename budget that stays within legacy Windows MAX_PATH."""
    root_length = _utf16_length(
        os.path.realpath(os.path.abspath(root_path)))
    suffix_length = _utf16_length(collision_suffix)
    return max_path_length - root_length - 1 - suffix_length


def safe_upload_filename(raw_name, max_length=220):
    """Return a single Windows-safe filename while preserving Chinese text.

    Directory components are rejected instead of silently stripped so the
    displayed name and the stored name cannot diverge unexpectedly.
    ``max_length`` counts UTF-16 code units to match Windows path limits.
    """
    if not isinstance(raw_name, str):
        return None
    try:
        max_length = int(max_length)
    except (TypeError, ValueError):
        return None
    if max_length < 1:
        return None

    name = raw_name.strip()
    if (not name or name in ('.', '..') or '/' in name or '\\' in name
            or '\x00' in name):
        return None

    name = _WINDOWS_INVALID_CHARS.sub('_', name).rstrip(' .')
    if not name or name in ('.', '..'):
        return None

    stem = os.path.splitext(name)[0].upper()
    if stem in _WINDOWS_RESERVED_NAMES:
        name = '_' + name

    if _utf16_length(name) > max_length:
        stem, extension = os.path.splitext(name)
        extension_length = _utf16_length(extension)
        if extension and extension_length < max_length:
            name = _truncate_utf16(stem, max_length - extension_length) + extension
        else:
            name = _truncate_utf16(name, max_length)
        name = name.rstrip(' .')

    return name or None


def safe_child_path(root, filename):
    """Resolve a single filename and ensure it stays inside ``root``.

    The explicit separator and drive checks also protect Linux-side tests and
    future ports where Windows path syntax is not interpreted by os.path.
    """
    if not isinstance(filename, str) or not filename:
        return None
    if (filename in ('.', '..') or '/' in filename or '\\' in filename
            or ':' in filename or '\x00' in filename):
        return None

    root_path = os.path.realpath(os.path.abspath(root))
    candidate = os.path.realpath(os.path.join(root_path, filename))
    try:
        common_path = os.path.commonpath([root_path, candidate])
    except (ValueError, OSError):
        return None

    if os.path.normcase(common_path) != os.path.normcase(root_path):
        return None
    if os.path.normcase(candidate) == os.path.normcase(root_path):
        return None
    return candidate
