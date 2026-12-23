import os
import tempfile
import unittest

from file_paths import (
    max_upload_filename_length,
    safe_child_path,
    safe_upload_filename,
)


class SafeUploadFilenameTests(unittest.TestCase):
    def test_preserves_chinese_and_normalizes_windows_invalid_characters(self):
        self.assertEqual(
            safe_upload_filename('合同:扫描?.pdf'),
            '合同_扫描_.pdf',
        )

    def test_rejects_path_components_and_empty_names(self):
        for name in ('', ' ', '.', '..', '../secret.pdf', '..\\secret.pdf',
                     'C:\\secret.pdf', 'folder/file.pdf'):
            with self.subTest(name=name):
                self.assertIsNone(safe_upload_filename(name))

    def test_avoids_reserved_windows_device_names(self):
        self.assertEqual(safe_upload_filename('CON.txt'), '_CON.txt')

    def test_truncates_to_utf16_budget_and_preserves_extension(self):
        self.assertEqual(
            safe_upload_filename('😀' * 20 + '.pdf', max_length=12),
            '😀' * 4 + '.pdf',
        )
        self.assertIsNone(safe_upload_filename('file.pdf', max_length=0))

    def test_upload_name_budget_includes_root_and_collision_suffix(self):
        root = os.path.abspath(os.path.join('temporary', '上传目录'))
        budget = max_upload_filename_length(root, collision_suffix='_100')
        root_units = len(root.encode('utf-16-le')) // 2
        self.assertEqual(root_units + 1 + budget + len('_100'), 259)


class SafeChildPathTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.mkdtemp()

    def tearDown(self):
        try:
            os.rmdir(self.temp_dir)
        except OSError:
            pass

    def test_resolves_a_regular_child(self):
        self.assertEqual(
            safe_child_path(self.temp_dir, '合同.pdf'),
            os.path.realpath(os.path.join(self.temp_dir, '合同.pdf')),
        )

    def test_rejects_windows_and_posix_traversal_forms(self):
        for name in ('../secret.txt', '..\\secret.txt', 'C:\\secret.txt',
                     '\\\\server\\share\\secret.txt', 'file.txt:stream',
                     '.', '..', ''):
            with self.subTest(name=name):
                self.assertIsNone(safe_child_path(self.temp_dir, name))

    def test_upload_budget_uses_real_directory_path(self):
        with tempfile.TemporaryDirectory() as root:
            target = os.path.join(root, 'nested-target', 'deeper')
            os.makedirs(target)
            link = os.path.join(root, 'short-link')
            try:
                os.symlink(target, link, target_is_directory=True)
            except (AttributeError, NotImplementedError, OSError):
                self.skipTest(
                    'Directory symlinks are unavailable in this environment')

            self.assertEqual(
                max_upload_filename_length(link),
                max_upload_filename_length(target),
            )

    def test_resolves_existing_symlink_before_containment_check(self):
        outside = tempfile.mkdtemp()
        link = os.path.join(self.temp_dir, 'outside')
        try:
            try:
                os.symlink(outside, link)
            except (AttributeError, NotImplementedError, OSError):
                self.skipTest('Symbolic links are unavailable in this environment')
            self.assertIsNone(safe_child_path(self.temp_dir, 'outside'))
        finally:
            try:
                os.rmdir(outside)
            except OSError:
                pass


if __name__ == '__main__':
    unittest.main()
