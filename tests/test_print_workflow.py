"""Exercise the upload, receipt and cleanup routes without using a real printer."""
import importlib.util
import io
import sys
import tempfile
import unittest
from datetime import datetime, timedelta
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch

if sys.platform != 'win32':
    raise unittest.SkipTest('The print server requires Windows')

import print_tasks
from PIL import Image


class PrintWorkflowTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        source = Path(__file__).resolve().parents[1] / 'print_server2.6.py'
        spec = importlib.util.spec_from_file_location('test_print_server', source)
        cls.server = importlib.util.module_from_spec(spec)
        # PathManager resolves its data directories from __file__ at import time.
        with tempfile.TemporaryDirectory() as root, redirect_stdout(io.StringIO()), \
                patch('win32print.EnumPrinters', return_value=[(0, '', '前台')]), \
                patch('win32print.GetDefaultPrinter', return_value='前台'):
            cls.server.__file__ = str(Path(root) / source.name)
            spec.loader.exec_module(cls.server)
        cls.server.app.testing = True
        buf = io.BytesIO()
        Image.new('RGB', (3, 2), 'red').save(buf, 'PNG')
        cls.photo = buf.getvalue()

    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.folder = Path(directory.name)
        self.server.UPLOAD_FOLDER = directory.name
        self.server.PRINT_TASKS = print_tasks.PrintTasks()
        self.server.PRINT_TASKS._running = True
        self.client = self.server.app.test_client()
        self.path = self.folder / '照片.png'
        self.server.VERBOSE_LOG = False
        self.server.print_photo = self.print_photo = unittest.mock.Mock(
            return_value=(True, '已提交', 42))
        # Drive queue polling explicitly without a background thread.
        output = redirect_stdout(io.StringIO())
        output.__enter__()
        self.addCleanup(output.__exit__, None, None, None)

    def upload(self):
        return self.client.post('/', headers={'Accept': 'application/json'}, data={
            'file': (io.BytesIO(self.photo), self.path.name), 'device_name': '手机',
            'printer': '前台', 'copies': 'custom', 'custom_copies': '3',
            'duplex': '2', 'papersize': '8', 'quality': '600x1200'})

    def poll(self, token, jobs):
        with patch.object(print_tasks, 'read_queue', side_effect=[jobs]):
            self.server.PRINT_TASKS._refresh('前台', [token])
        return self.client.get('/api/print_tasks', query_string={'token': token}).json['tasks'][0]

    def test_refresh_filters_onenote_variants_and_allows_scanning_without_printers(self):
        virtual = ['OneNote（桌面版）', '发送到 OneNote 2016', 'OneNote for Windows 10',
                   'Send To OneNote 2013', 'Microsoft Print to PDF']
        physical = ['前台', '研发 OneNote 组', 'OneNotebook', 'HP 传真一体机']
        devices = [(0, '', name) for name in virtual]
        with patch.multiple(self.server, printer_cache=self.server.PrinterCache(),
                            ALL_PRINTERS=[], PRINTERS=[], DEBUG_MODE=False), \
                patch('win32print.EnumPrinters', return_value=devices), \
                patch('win32print.GetDefaultPrinter', return_value=virtual[0]):
            empty = self.client.get('/api/refresh_printers').json
            self.assertEqual(empty['printers'], [])
            self.assertIsNone(empty['default_printer'])
            page = self.client.get('/').get_data(as_text=True)
            self.assertIn('未检测到实体打印机', page)
            self.assertRegex(page, r'id="printButton"\s+disabled')
            self.assertIn('id="scanTabBtn"', page)
            self.assertEqual(self.upload().status_code, 400)
            self.print_photo.assert_not_called()
            devices.extend((0, '', name) for name in physical)
            restored = self.client.get('/api/refresh_printers').json
            self.assertEqual(restored['printers'], physical)
            self.assertEqual(restored['default_printer'], physical[0])
            self.server.DEBUG_MODE = True
            self.assertEqual(self.client.get('/api/refresh_printers').json['printers'],
                             virtual + physical)

    def test_driver_duplex_flag_does_not_change_requested_flip_edge(self):
        for flag in (0, 1):
            def capability(name, port, field, mode):
                return flag if field == 7 else 0

            with self.subTest(flag=flag), patch('win32print.OpenPrinter', return_value=1), \
                    patch('win32print.GetPrinter', return_value={'pPortName': 'USB001'}), \
                    patch('win32print.ClosePrinter'), \
                    patch('win32print.DeviceCapabilities', side_effect=capability):
                caps = self.server.get_printer_capabilities('前台')
                self.assertEqual(caps['duplex_support'], bool(flag))
                self.assertEqual(caps['duplex_modes'], ['long_edge', 'short_edge'] if flag else [])
                for requested in (1, 2, 3):
                    self.assertEqual(self.server.validate_duplex_setting('前台', requested),
                                     requested if flag else 1)

    def test_tray_log_page_is_loopback_only_and_cancel_or_invalid_post_is_safe(self):
        self.server.LOG_FILE = str(self.folder / 'print_log.txt')
        self.path = Path(self.server.LOG_FILE)
        old = (datetime.now() - timedelta(days=8)).strftime('%Y-%m-%d %H:%M:%S') + ' old\n'
        current = datetime.now().strftime('%Y-%m-%d %H:%M:%S') + ' current\n'
        self.path.write_text(old + current, encoding='utf-8')
        page = self.client.get('/settings/logs')
        self.assertEqual(page.status_code, 200)
        self.assertIn('old', page.get_data(as_text=True))
        self.assertEqual(self.client.get('/settings/logs', headers={
            'Host': 'print.example'}).status_code, 403)
        self.assertEqual(self.client.post('/settings/logs', data={
            'token': 'wrong', 'mode': 'date'}).status_code, 403)
        self.assertEqual(self.path.read_text(encoding='utf-8'), old + current)
        token = self.server.LOG_SETTINGS_TOKEN
        self.assertEqual(self.client.post('/settings/logs', data={
            'token': token, 'mode': 'other'}).status_code, 400)
        self.assertEqual(self.path.read_text(encoding='utf-8'), old + current)
        cleaned = self.client.post('/settings/logs', data={
            'token': token, 'mode': 'date'})
        self.assertEqual(cleaned.status_code, 200)
        self.assertNotIn('old', self.path.read_text(encoding='utf-8'))
        self.assertIn('current', self.path.read_text(encoding='utf-8'))

    def test_manual_log_cleanup_keeps_only_requested_records(self):
        self.server.LOG_FILE = str(self.folder / 'print_log.txt')
        entries = ['{:04d} record\n'.format(i) for i in range(1001)]
        Path(self.server.LOG_FILE).write_text(''.join(entries), encoding='utf-8')
        self.assertEqual(self.server.clean_print_log('count'), 1)
        remaining = Path(self.server.LOG_FILE).read_text(encoding='utf-8').splitlines()
        self.assertEqual(len(remaining), 1000)
        self.assertEqual(remaining[0], '0001 record')
        self.assertEqual(remaining[-1], '1000 record')

    def test_tray_log_and_network_actions_do_not_show_modal_dialogs(self):
        icon = unittest.mock.Mock()
        with patch('webbrowser.open') as open_page, \
                patch.object(self.server, 'show_message_box') as message_box:
            self.server.on_clean_logs(icon, None)
            self.server.on_view_log_info(icon, None)
            self.assertEqual(open_page.call_count, 2)
            self.assertTrue(all(call.args[0].endswith('/settings/logs')
                                for call in open_page.call_args_list))
            message_box.assert_not_called()

        with patch.object(self.server.subprocess, 'Popen') as launch, \
                patch.object(self.server, 'show_message_box') as message_box:
            self.server.on_set_current_ip_static(icon, None)
            launch.assert_called_once()
            self.assertEqual(launch.call_args.args[0][-1], 'ncpa.cpl')
            message_box.assert_not_called()

    def test_submission_deletes_only_its_copy_and_tracks_driver_status(self):
        self.path.write_bytes(b'older upload')
        result = self.upload().json
        self.assertEqual(result['count'], 1)
        self.assertEqual(self.path.read_bytes(), b'older upload')
        self.assertEqual(list(self.folder.iterdir()), [self.path])
        self.print_photo.assert_called_once()
        self.assertEqual(Path(self.print_photo.call_args.args[0]).name, '照片_1.png')
        self.assertEqual(self.print_photo.call_args.args[1:],
                         ('前台', 3, 2, '8', '600x1200'))
        task, = result['tasks']
        self.assertEqual(task['job_id'], 42)
        self.assertEqual(self.client.get('/api/print_tasks').json['tasks'], [])
        job = dict(job_id=42, document='照片_1.png', status=0x10)
        active = self.poll(task['token'], [job])
        self.assertTrue(active['started'])
        self.assertFalse(active['done'])
        self.assertFalse(self.poll(task['token'], [dict(job, status=0x1000)])['done'])
        printed = self.poll(task['token'], [dict(job, status=0x80)])
        self.assertTrue(printed['done'])
        self.assertIn('驱动报告已打印', printed['description'])

    def test_queue_failure_and_unrelated_jobs_are_not_print_confirmation(self):
        token = self.upload().json['tasks'][0]['token']
        other = dict(job_id=42, document='别人的照片.png', status=0x80)
        self.assertFalse(self.poll(token, [other, dict(other, job_id=99)])['done'])
        error = self.poll(token, OSError('offline'))
        self.assertFalse(error['done'])
        self.assertIn('重试', error['description'])
        self.assertFalse(self.poll(token, [])['done'])
        departed = self.poll(token, [])
        self.assertTrue(departed['done'])
        self.assertIn('请确认出纸', departed['description'])
        self.assertNotIn('已打印', departed['description'])

    def test_failed_submission_preserves_original_and_cleanup_only_removes_files(self):
        self.print_photo.return_value = False, '打印驱动拒绝', None
        result = self.upload().json
        self.assertFalse(result['success'])
        self.assertEqual(result['tasks'], [])
        self.assertEqual(self.path.read_bytes(), self.photo)
        self.assertFalse(self.server.DEVICE_STATUS['is_printing'])
        with patch('win32print.OpenPrinter') as opened, patch('win32print.SetJob') as cancel:
            removed = self.client.post('/api/delete_file', json={'filename': self.path.name})
            self.assertTrue(removed.json['success'])
            self.assertFalse(self.path.exists())
            self.path.write_bytes(self.photo)
            self.assertEqual(self.client.post('/api/delete_all_files').json['count'], 1)
            self.assertFalse(self.path.exists())
            opened.assert_not_called()
            cancel.assert_not_called()

    def test_busy_requests_cannot_release_another_job_or_delete_in_use_photo(self):
        self.path.write_bytes(self.photo)
        for kind in ('print', 'scan'):
            self.assertTrue(self.server.claim_device(kind, '另一台手机'))
            try:
                owner = self.server.DEVICE_STATUS.copy()
                self.assertEqual(self.upload().status_code, 409)
                self.assertEqual(self.server.DEVICE_STATUS, owner)
                self.print_photo.assert_not_called()
                if kind == 'print':
                    for url in ('/api/delete_file', '/api/delete_all_files'):
                        response = self.client.post(url, json={'filename': self.path.name})
                        self.assertEqual(response.status_code, 409)
                        self.assertEqual(self.path.read_bytes(), self.photo)
            finally:
                self.server.release_device(kind)
