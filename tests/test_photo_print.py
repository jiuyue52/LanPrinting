import os
import sys
import tempfile
import unittest
from unittest.mock import patch

if sys.platform != 'win32':
    raise unittest.SkipTest('图片打印使用 Windows GDI')

import win32con as con
import win32gui
from PIL import Image

import photo_print


class PhotoRenderingTests(unittest.TestCase):
    def test_phone_orientation_and_transparent_background(self):
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, '照片.png')
            image = Image.new('RGBA', (3, 2), (0, 0, 0, 0))
            image.putpixel((0, 0), (255, 0, 0, 128))
            exif = image.getexif()
            exif[274] = 6
            image.save(path, exif=exif)
            result = photo_print._load_photo(path)
        self.assertEqual(result.size, (2, 3))
        self.assertEqual(result.getpixel((0, 0)), (255, 255, 255))
        self.assertEqual(result.getpixel((1, 0)), (255, 127, 127))

    def test_physical_square_on_asymmetric_dpi_and_no_software_upscale(self):
        image = Image.new('RGB', (240, 240))
        with patch.object(photo_print.win32print, 'GetDeviceCaps',
                          side_effect=[4800, 3000, 600, 300]):
            page, _ = photo_print._prepare_page(image, 1)
        self.assertEqual(page[0], (0, 300, 4800, 2400))
        self.assertEqual(page[1], (240, 240))

    def test_rotate_to_actual_printable_page_and_downsample(self):
        image = Image.new('RGB', (400, 200))
        with patch.object(photo_print.win32print, 'GetDeviceCaps',
                          side_effect=[120, 200, 300, 300]):
            page, _ = photo_print._prepare_page(image, 1)
        self.assertEqual(page[0], (10, 0, 100, 200))
        self.assertEqual(page[1], (100, 200))

    def test_real_gdi_pixels_on_memory_bitmap(self):
        # 用内存位图验证 BGR、行补齐、上下方向及 64 位 HDC；不访问打印机。
        image = Image.new('RGB', (3, 2), 'red')
        image.putpixel((1, 1), (0, 255, 0))
        dc = win32gui.CreateCompatibleDC(0)
        self.addCleanup(win32gui.DeleteDC, dc)
        screen = win32gui.GetDC(0)
        self.addCleanup(win32gui.ReleaseDC, 0, screen)
        bitmap = win32gui.CreateCompatibleBitmap(screen, 3, 2)
        self.addCleanup(win32gui.DeleteObject, bitmap)
        old = win32gui.SelectObject(dc, bitmap)
        self.addCleanup(win32gui.SelectObject, dc, old)
        with patch.object(photo_print.win32print, 'GetDeviceCaps',
                          side_effect=[3, 2, 600, 600]):
            page, _ = photo_print._prepare_page(image, dc)
        photo_print._draw_page(dc, *page)
        self.assertEqual(win32gui.GetPixel(dc, 1, 1), 0x00ff00)
        self.assertEqual(win32gui.GetPixel(dc, 1, 0), 0x0000ff)


class PhotoSpoolingTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.path = os.path.join(directory.name, '照片.png')
        Image.new('RGB', (4, 2), 'blue').save(self.path)
        for name in ('win32print', 'win32gui', '_draw_page'):
            mocked = patch.object(photo_print, name, autospec=True)
            setattr(self, name, mocked.start())
            self.addCleanup(mocked.stop)
        self.win32print.DocumentProperties.side_effect = [320, con.IDOK, con.IDOK]
        self.win32print.GetDeviceCaps.side_effect = [4200, 3300, 600, 600]
        self.win32print.StartDoc.return_value = 73
        self.win32gui.CreateDC.return_value = 125

    def test_one_named_job_no_default_changes_no_copy_multiplication(self):
        success, message, job = photo_print.print_photo(
            self.path, '前台', 3, 1, '8', '600x1200')
        self.assertTrue(success, message)
        self.assertEqual(job, 73)
        driver, name, mode = self.win32gui.CreateDC.call_args[0]
        self.assertEqual((driver, name), ('WINSPOOL', '前台'))
        self.assertEqual((mode.PaperSize, mode.Orientation, mode.Copies), (8, 2, 1))
        self.assertEqual((mode.PrintQuality, mode.YResolution), (600, 1200))
        self.win32print.StartDoc.assert_called_once_with(125, ('照片.png', None, None, 0))
        self.assertEqual(self._draw_page.call_count, 3)
        self.assertEqual(self.win32print.EndPage.call_count, 3)
        self.win32print.EndDoc.assert_called_once_with(125)
        self.win32print.SetDefaultPrinter.assert_not_called()
        self.win32print.SetPrinter.assert_not_called()
        self.win32gui.DeleteDC.assert_called_once_with(125)

    def test_duplex_copies_do_not_share_a_sheet(self):
        result = photo_print.print_photo(self.path, '前台', 2, 2)
        self.assertTrue(result[0], result)
        self.assertEqual(self._draw_page.call_count, 2)
        self.assertEqual(self.win32print.EndPage.call_count, 3)

    def test_driver_rejection_blocks_start(self):
        self.win32print.DocumentProperties.side_effect = [320, con.IDOK, con.IDCANCEL]
        result = photo_print.print_photo(self.path, '前台')
        self.assertFalse(result[0])
        self.win32print.ClosePrinter.assert_called_once()
        self.win32gui.CreateDC.assert_not_called()
        self.win32print.StartDoc.assert_not_called()

    def test_mid_job_error_aborts_without_retry(self):
        self._draw_page.side_effect = [None, OSError('失败')]
        result = photo_print.print_photo(self.path, '前台', 3)
        self.assertFalse(result[0])
        self.assertIsNone(result[2])
        self.assertIn('73', result[1])
        self.win32print.StartDoc.assert_called_once()
        self.win32print.AbortDoc.assert_called_once_with(125)
        self.win32print.EndDoc.assert_not_called()
        self.win32gui.DeleteDC.assert_called_once_with(125)

    def test_uncertain_end_doc_is_not_retried(self):
        self.win32print.EndDoc.side_effect = OSError('驱动异常')
        result = photo_print.print_photo(self.path, '前台')
        self.assertFalse(result[0])
        self.assertIn('核对打印队列', result[1])
        self.win32print.StartDoc.assert_called_once()
        self.win32print.AbortDoc.assert_called_once_with(125)

    def test_after_commit_cleanup_error_does_not_report_print_failure(self):
        self.win32gui.DeleteDC.side_effect = OSError()
        result = photo_print.print_photo(self.path, '前台')
        self.assertTrue(result[0], result)
        self.assertEqual(result[2], 73)
        self.win32print.AbortDoc.assert_not_called()
