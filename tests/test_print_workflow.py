"""Exercise the upload, receipt and cleanup routes without using a real printer."""
import importlib.util
import io
import json
import os
import sys
import tempfile
import time
import unittest
from datetime import datetime, timedelta
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch

if sys.platform != 'win32':
    raise unittest.SkipTest('The print server requires Windows')

import launcher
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
        config_directory = tempfile.TemporaryDirectory()
        self.addCleanup(config_directory.cleanup)
        self.server.CONFIG_FILE = str(Path(config_directory.name) / 'config.json')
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

    def test_refresh_keeps_virtual_printers_and_allows_scanning_without_printers(self):
        virtual = ['OneNote（桌面版）', '发送到 OneNote 2016', 'OneNote for Windows 10',
                   'Send To OneNote 2013', 'Microsoft Print to PDF']
        physical = ['前台', '研发 OneNote 组', 'OneNotebook', 'HP 传真一体机']
        devices = [(0, '', name) for name in virtual]
        with patch.multiple(self.server, printer_cache=self.server.PrinterCache(),
                            ALL_PRINTERS=[], PRINTERS=[]), \
                patch('win32print.EnumPrinters', return_value=devices), \
                patch('win32print.GetDefaultPrinter', return_value=virtual[0]):
            restored_virtual = self.client.get('/api/refresh_printers').json
            self.assertEqual(restored_virtual['printers'], virtual)
            self.assertEqual(restored_virtual['default_printer'], virtual[0])
            page = self.client.get('/').get_data(as_text=True)
            self.assertIn('Microsoft Print to PDF', page)
            self.assertIn('OneNote（桌面版）', page)

            with patch('win32print.EnumPrinters', return_value=[]), \
                    patch('win32print.GetDefaultPrinter', side_effect=OSError('no printer')):
                empty = self.client.get('/api/refresh_printers').json
            self.assertEqual(empty['printers'], [])
            self.assertIsNone(empty['default_printer'])
            page = self.client.get('/').get_data(as_text=True)
            self.assertIn('未检测到打印机', page)
            self.assertRegex(page, r'id="printButton"\s+disabled')
            self.assertIn('id="scanTabBtn"', page)
            self.assertEqual(self.upload().status_code, 400)
            self.print_photo.assert_not_called()

            devices.extend((0, '', name) for name in physical)
            restored = self.client.get('/api/refresh_printers').json
            self.assertEqual(restored['printers'], virtual + physical)
            self.assertEqual(restored['default_printer'], virtual[0])
            for name, duplex in ((virtual[-1], False), (physical[0], True)):
                caps = {'duplex_support': duplex, 'duplex_modes':
                        ['long_edge', 'short_edge'] if duplex else []}
                with patch.object(self.server, 'get_printer_capabilities',
                                  return_value=caps) as query:
                    response = self.client.get('/api/printer_info',
                                               query_string={'printer': name}).json
                query.assert_called_once_with(name)
                self.assertEqual(response['capabilities']['duplex_support'], duplex)
                self.assertEqual(response['capabilities']['duplex_modes'],
                                 caps['duplex_modes'])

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

    def test_log_page_is_private_lan_available_and_rejects_public_or_bad_host(self):
        self.server.LOG_FILE = str(self.folder / 'print_log.txt')
        self.path = Path(self.server.LOG_FILE)
        old = (datetime.now() - timedelta(days=8)).strftime('%Y-%m-%d %H:%M:%S') + ' old\n'
        current = datetime.now().strftime('%Y-%m-%d %H:%M:%S') + ' current\n'
        self.path.write_text(old + current, encoding='utf-8')
        page = self.client.get('/settings/logs')
        self.assertEqual(page.status_code, 200)
        self.assertIn('no-store', page.headers['Cache-Control'])
        self.assertIn('old', page.get_data(as_text=True))
        self.assertIn('返回打印与扫描', page.get_data(as_text=True))
        self.assertEqual(self.client.get('/settings/logs', headers={
            'Host': 'print.example'}, environ_overrides={
                'REMOTE_ADDR': '192.168.1.55'}).status_code, 403)
        self.assertEqual(self.client.get('/settings/logs', headers={
            'Host': '192.168.1.10:5000'}, environ_overrides={
                'REMOTE_ADDR': '8.8.8.8',
                'HTTP_X_FORWARDED_FOR': '192.168.1.55'}).status_code, 403)
        phone_home = self.client.get('/', headers={
            'Host': '192.168.1.10:5000'}, environ_overrides={
                'REMOTE_ADDR': '192.168.1.55'})
        self.assertIn('href="/settings/logs"', phone_home.get_data(as_text=True))
        self.assertEqual(self.client.get('/settings/port', headers={
            'Host': '192.168.1.10:5000'}, environ_overrides={
                'REMOTE_ADDR': '192.168.1.55'}).status_code, 403)

        self.assertEqual(self.client.post('/settings/logs', data={
            'token': 'wrong', 'mode': 'date'}, headers={
                'Host': '192.168.1.10:5000'}, environ_overrides={
                    'REMOTE_ADDR': '192.168.1.55'}).status_code, 403)
        self.assertEqual(self.path.read_text(encoding='utf-8'), old + current)
        token = self.server.LOG_SETTINGS_TOKEN
        self.assertEqual(self.client.post('/settings/logs', data={
            'token': token, 'mode': 'other'}, headers={
                'Host': '192.168.1.10:5000'}, environ_overrides={
                    'REMOTE_ADDR': '172.20.0.8'}).status_code, 400)
        self.assertEqual(self.path.read_text(encoding='utf-8'), old + current)
        cleaned = self.client.post('/settings/logs', data={
            'token': token, 'mode': 'date'}, headers={
                'Host': '192.168.1.10:5000'}, environ_overrides={
                    'REMOTE_ADDR': '10.3.4.5'})
        self.assertEqual(cleaned.status_code, 200)
        self.assertNotIn('old', self.path.read_text(encoding='utf-8'))
        self.assertIn('current', self.path.read_text(encoding='utf-8'))

    def test_log_private_network_ranges_are_explicit(self):
        for address in ('172.16.0.1', '172.31.255.254', '10.8.0.2',
                        '192.168.1.2', '127.0.0.1', '::1', 'fd12:3456::2',
                        'fe80::1%12'):
            with self.subTest(address=address):
                self.assertTrue(self.server._is_log_lan_address(address))
        for address in ('172.15.255.255', '172.32.0.1', '100.64.0.1',
                        '192.0.2.1', '8.8.8.8'):
            with self.subTest(address=address):
                self.assertFalse(self.server._is_log_lan_address(address))

    def test_missing_config_creates_documented_defaults_and_preserves_user_values(self):
        self.server.CONFIG_FILE = str(self.folder / 'config.json')
        self.server._CONFIG_WRITE_NOTICE_SHOWN = False
        config = self.server.load_config()
        template = Path(__file__).resolve().parents[1] / 'config.default.json'
        defaults = json.loads(template.read_text(encoding='utf-8'))
        self.assertEqual(config, defaults)
        self.assertEqual(json.loads(Path(self.server.CONFIG_FILE).read_text(encoding='utf-8')),
                         config)
        self.assertEqual(self.server.load_config(), config)
        Path(self.server.CONFIG_FILE).write_text(
            '{"port": 8123, "scan_retention_days": 30, "future_option": true}',
            encoding='utf-8')
        loaded = self.server.load_config()
        self.assertEqual(loaded['port'], 8123)
        self.assertEqual(loaded['scan_retention_days'], 30)
        self.assertTrue(loaded['future_option'])
        self.assertTrue(self.server.save_port_config(8124))
        self.assertEqual(self.server.load_config()['scan_retention_days'], 30)
        self.assertEqual(self.server.load_config()['future_option'], True)

    def test_portable_layout_keeps_data_outside_runtime_and_autostart_uses_launcher(self):
        root = self.folder / '打印工具 with spaces'
        runtime = root / 'runtime'
        runtime.mkdir(parents=True)
        executable = runtime / 'print_server2.6.exe'
        launcher = root / 'LanPrinting.exe'
        executable.touch()
        launcher.touch()
        marker = runtime / 'config.default.json'
        with patch.object(sys, '_MEIPASS', str(runtime), create=True), \
                patch.object(sys, 'executable', str(executable)):
            standalone = self.server.PathManager()
            self.assertEqual(Path(standalone.get_scan_dir()), runtime / 'scanned_files')
            marker.write_text('{}', encoding='utf-8')
            portable = self.server.PathManager()
            self.assertEqual(Path(portable.get_scan_dir()), root / 'scanned_files')
            self.assertEqual(Path(portable.get_config_path()), root / 'config.json')
            self.assertEqual(Path(portable.get_resource_path('logo.ico')), runtime / 'logo.ico')
            with patch.object(self.server, 'path_manager', portable), \
                    patch.object(self.server.winreg, 'OpenKey'), \
                    patch.object(self.server.winreg, 'SetValueEx') as save_registry:
                self.assertEqual(self.server.get_launch_command(['--background', '--port=8123']),
                                 [str(launcher), '--port=8123'])
                self.server.set_autostart(True)
                self.assertEqual(save_registry.call_args.args[-1],
                                 self.server.subprocess.list2cmdline([str(launcher)]))

    def test_launcher_finds_runtime_beside_fallback_launcher_path(self):
        stale_root = self.folder / 'old shortcut target'
        active_root = self.folder / 'LanPrinting'
        runtime = active_root / 'runtime'
        runtime.mkdir(parents=True)
        server = runtime / 'print_server2.6.exe'
        server.touch()
        found, checked = launcher.find_server_executable([
            str(stale_root / 'LanPrinting.exe'),
            str(active_root / 'LanPrinting.exe'),
        ])
        self.assertEqual(found, str(server))
        self.assertEqual(len(checked), 2)

    def test_launcher_can_read_current_windows_executable_path(self):
        module_path = launcher._windows_module_path()
        self.assertTrue(os.path.isabs(module_path))
        self.assertTrue(os.path.isfile(module_path))

    def test_home_shows_enabled_optional_links_and_warns_about_invalid_config(self):
        config = self.server.load_config()
        page = self.client.get('/').get_data(as_text=True)
        self.assertNotIn('href="/shared"', page)
        self.assertNotIn('href="/templates"', page)
        self.assertNotIn('配置文件无法读取或创建', page)

        config.update(file_transfer_enabled=True, templates_enabled=True)
        self.assertTrue(self.server.save_config(config))
        page = self.client.get('/').get_data(as_text=True)
        self.assertIn('href="/shared"', page)
        self.assertIn('href="/templates"', page)
        self.assertIn('utility-links', page)
        self.assertNotIn('配置文件无法读取或创建', page)

        Path(self.server.CONFIG_FILE).write_text(
            r'{"poppler_path":"C:\Users\print\poppler\bin"}',
            encoding='utf-8')
        page = self.client.get('/').get_data(as_text=True)
        self.assertIn('配置文件无法读取或创建', page)
        self.assertIn('config-warning', page)
        self.assertNotIn('href="/shared"', page)
        self.assertNotIn('href="/templates"', page)

    def test_poppler_config_requires_explicit_enable_and_valid_bin(self):
        self.server.CONFIG_FILE = str(self.folder / 'config.json')
        poppler = self.folder / 'poppler' / 'bin'
        poppler.mkdir(parents=True)
        (poppler / 'pdftoppm.exe').touch()
        (poppler / 'pdfinfo.exe').touch()
        with patch.dict('os.environ', {'POPPLER_PATH': ''}):
            self.server.save_config({
                'port': 5000, 'poppler_enabled': False,
                'poppler_path': str(poppler)})
            self.assertNotEqual(self.server.get_poppler_path(), str(poppler))
            self.server.save_config({
                'port': 5000, 'poppler_enabled': True,
                'poppler_path': str(poppler)})
            self.assertEqual(self.server.get_poppler_path(), str(poppler))

    def test_optional_shared_files_and_templates_are_disabled_by_default_and_private_lan_only(self):
        self.server.CONFIG_FILE = str(self.folder / 'config.json')
        shared = self.folder / 'shared_files'
        templates = self.folder / 'templates'
        with patch.object(self.server.path_manager, 'get_shared_files_dir',
                          return_value=str(shared)), \
                patch.object(self.server.path_manager, 'get_templates_dir',
                             return_value=str(templates)):
            self.assertEqual(self.client.get('/shared').status_code, 404)
            self.assertEqual(self.client.get('/templates').status_code, 404)
            config = self.server.load_config()
            config.update(file_transfer_enabled=True, templates_enabled=True)
            self.server.save_config(config)
            home = self.client.get('/').get_data(as_text=True)
            self.assertIn('文件中转', home)
            self.assertIn('模板库', home)
            self.assertLess(home.index('href="/shared"'),
                            home.index('href="/templates"'))
            self.assertLess(home.index('href="/templates"'),
                            home.index('href="/settings/logs"'))
            uploaded = self.client.post('/shared', data={
                'token': self.server.SHARED_FILES_TOKEN,
                'files': (io.BytesIO(b'office file'), '会议资料.txt'),
            }, content_type='multipart/form-data')
            self.assertEqual(uploaded.status_code, 200)
            self.assertIn('会议资料.txt', uploaded.get_data(as_text=True))
            self.assertIn('drop-zone', uploaded.get_data(as_text=True))
            self.assertIn('转存到模板库', uploaded.get_data(as_text=True))
            with patch.object(self.server, 'PRINTERS', []):
                no_printer_page = self.client.get('/shared').get_data(as_text=True)
            self.assertIn('未检测到可用打印机', no_printer_page)
            self.assertIn('class="action-button print" type="submit" disabled',
                          no_printer_page)
            downloaded = self.client.get('/shared/download/会议资料.txt')
            self.assertEqual(downloaded.status_code, 200)
            self.assertEqual(downloaded.data, b'office file')
            downloaded.close()

            templates.mkdir(parents=True, exist_ok=True)
            (templates / '常用表格.xlsx').write_bytes(b'template')
            page = self.client.get('/templates')
            self.assertEqual(page.status_code, 200)
            self.assertIn('常用表格.xlsx', page.get_data(as_text=True))
            self.assertIn('action-button delete', page.get_data(as_text=True))
            self.assertIn('action-button print', page.get_data(as_text=True))
            response = self.client.get('/templates/download/常用表格.xlsx')
            self.assertEqual(response.data, b'template')
            response.close()

            bad_delete = self.client.post(
                '/api/managed-files/shared/会议资料.txt/delete',
                data={'token': 'invalid'})
            self.assertEqual(bad_delete.status_code, 403)
            self.assertTrue((shared / '会议资料.txt').exists())

            collision = templates / '会议资料.txt'
            collision.write_bytes(b'existing template')
            moved = self.client.post(
                '/api/managed-files/shared/会议资料.txt/move',
                data={'token': self.server.SHARED_FILES_TOKEN})
            self.assertEqual(moved.status_code, 302)
            self.assertFalse((shared / '会议资料.txt').exists())
            self.assertEqual(collision.read_bytes(), b'existing template')
            self.assertEqual((templates / '会议资料_1.txt').read_bytes(), b'office file')

            with patch.object(self.server, 'print_photo',
                              return_value=(True, '已发送到打印机', 123)) as print_photo, \
                    patch.object(self.server, 'log_print'):
                printable = shared / '留在中转区.png'
                printable.write_bytes(self.photo)
                printed = self.client.post(
                    '/api/managed-files/shared/留在中转区.png/print',
                    data={'token': self.server.SHARED_FILES_TOKEN,
                          'printer': '前台', 'copies': '2'})
            self.assertEqual(printed.status_code, 302)
            print_photo.assert_called_once()
            self.assertTrue(os.path.samefile(
                print_photo.call_args.args[0], str(printable)))
            self.assertEqual(print_photo.call_args.args[2], 2)
            self.assertTrue(printable.exists())

            deleted = self.client.post(
                '/api/managed-files/templates/常用表格.xlsx/delete',
                data={'token': self.server.SHARED_FILES_TOKEN})
            self.assertEqual(deleted.status_code, 302)
            self.assertFalse((templates / '常用表格.xlsx').exists())

            config['templates_enabled'] = False
            self.server.save_config(config)
            unavailable = self.client.post(
                '/api/managed-files/shared/留在中转区.png/move',
                data={'token': self.server.SHARED_FILES_TOKEN})
            self.assertEqual(unavailable.status_code, 404)
            self.assertTrue((shared / '留在中转区.png').exists())

            denied = self.client.get('/shared', headers={
                'Host': '192.168.1.10:5000'}, environ_overrides={
                    'REMOTE_ADDR': '8.8.8.8'})
            self.assertEqual(denied.status_code, 403)
            bad_token = self.client.post('/shared', data={
                'token': 'invalid',
                'files': (io.BytesIO(b'should not save'), 'blocked.txt'),
            }, content_type='multipart/form-data')
            self.assertEqual(bad_token.status_code, 403)

            def fail_during_save(file_storage, destination):
                destination.write(b'partial')
                raise OSError('disk full')

            with patch('werkzeug.datastructures.FileStorage.save', new=fail_during_save):
                incomplete = self.client.post('/shared', data={
                    'token': self.server.SHARED_FILES_TOKEN,
                    'files': (io.BytesIO(b'will not finish'), 'incomplete.txt'),
                }, content_type='multipart/form-data')
            self.assertIn('保存失败', incomplete.get_data(as_text=True))
            self.assertFalse((shared / 'incomplete.txt').exists())

    def test_optional_storage_cleanup_respects_retention_and_disabled_cleanup(self):
        folder = self.folder / 'shared_files'
        folder.mkdir()
        old_file = folder / 'old.txt'
        recent_file = folder / 'recent.txt'
        old_file.write_text('old', encoding='utf-8')
        recent_file.write_text('recent', encoding='utf-8')
        old_time = time.time() - (9 * 86400)
        os.utime(str(old_file), (old_time, old_time))
        self.assertEqual(self.server._cleanup_managed_folder(str(folder), 7), 1)
        self.assertFalse(old_file.exists())
        self.assertTrue(recent_file.exists())
        self.assertEqual(self.server._cleanup_managed_folder(str(folder), 0), 0)
        self.assertTrue(recent_file.exists())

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
