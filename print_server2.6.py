#!/usr/bin/env python
# -*- coding: utf-8 -*-
#仓库地址：https://github.com/jiuyue52/LanPrinting

import os
import html
import hmac
import ipaddress
import urllib.parse
import secrets
from flask import Flask, request, render_template_string, send_from_directory, send_file, redirect, url_for, flash, jsonify, after_this_request
# 打印相关
import win32print
import win32api
import win32con
import subprocess
import time
import requests
from datetime import datetime
from PIL import Image, ImageDraw, ImageFont, ImageFilter
from pdf2image import convert_from_path
# 扫描相关
import comtypes.client as cc
import win32com.client as win32com_client
# 托盘相关
import threading
import sys
for _stream_name in ('stdout', 'stderr'):
    if getattr(sys, _stream_name) is None:
        setattr(sys, _stream_name, open(os.devnull, 'w', encoding='utf-8'))
for _stream in (sys.stdout, sys.stderr):
    if _stream is not None and hasattr(_stream, 'reconfigure'):
        try:
            _stream.reconfigure(errors='backslashreplace')
        except Exception:
            pass
import pystray
from PIL import Image, ImageDraw
PIL_LANCZOS = getattr(getattr(Image, 'Resampling', Image), 'LANCZOS')
import socket
import winreg
import json
import math
import io
import hashlib
import random
import re
import zipfile
from concurrent.futures import ThreadPoolExecutor
#编码相关
import ctypes
import locale
import chardet
#系统相关
import platform
import wmi
import werkzeug

# 扫描图像后处理（空白页剔除 / 灰底裁剪 / A4 校正）
# 便携版 Python 从 bat 启动时，sys.path[0] 有时不含脚本目录，
# 导致同目录的 scan_image_utils.py 无法导入。这里显式注入脚本目录。
try:
    _script_dir = os.path.dirname(os.path.abspath(__file__))
    if _script_dir and _script_dir not in sys.path:
        sys.path.insert(0, _script_dir)
except Exception:
    pass
from photo_print import print_photo
from print_tasks import PrintTasks, describe, read_queue
from file_paths import (
    max_upload_filename_length,
    safe_child_path,
    safe_upload_filename,
)
try:
    import scan_image_utils
except ImportError as _scan_utils_import_error:
    scan_image_utils = None
    print(f"[WARN] 扫描图像后处理模块加载失败: {_scan_utils_import_error}")

# 扫描默认参数：DPI 决定 A4 输出像素尺寸；双面为默认扫描方式
# 默认DPI=150：真机双面探测(duplex_probe_result.log)证实 M3260 在 150dpi 下
# FEEDER|DUPLEX 能稳定出正反两页（配置B/G均2页）；200dpi 未通过双面验证。
# 后处理 _fit_to_a4 仍会按 A4 比例输出，150dpi 采集不影响 A4 版面。
SCAN_DPI = 150
SCAN_DUPLEX_DEFAULT = True
SCAN_FORMAT_DEFAULT = 'JPEG'
SCAN_JPEG_MAX_BYTES = 2 * 1024 * 1024  # 单页JPEG输出上限约2MB
# ADF双面连续扫描页数上限：仅作为异常兜底，正常情况靠驱动"无纸"异常自然结束。
# 默认设为足够大(9999)，确保"扫到送纸器无纸"为止；可用 LAN_PRINT_MAX_PAGES 覆盖。
SCAN_DUPLEX_MAX_PAGES = int(os.environ.get('LAN_PRINT_MAX_PAGES', '9999'))
if SCAN_DUPLEX_MAX_PAGES < 1:
    SCAN_DUPLEX_MAX_PAGES = 9999

# 日志分级：仅由环境变量 LAN_PRINT_DEBUG=1 决定（由 debug 启动脚本设置）。
# - debug 模式：控制台实时显示详细日志、不隐藏控制台、输出 debug_log.txt 与 print_log.txt
# - 正常模式：隐藏控制台、不落盘任何日志文件（包括 print_log.txt）
VERBOSE_LOG = os.environ.get('LAN_PRINT_DEBUG', '0').strip() in ('1', 'true', 'True', 'yes')


_DEBUG_LOG_PATH = None


def _get_debug_log_path():
    """延迟解析 debug 日志文件路径（exe 所在目录下的 debug_log.txt）。

    path_manager 在模块后部才定义，故不能在 debug_log 定义处直接引用。
    """
    global _DEBUG_LOG_PATH
    if _DEBUG_LOG_PATH is None:
        try:
            _DEBUG_LOG_PATH = path_manager.get_data_path('debug_log.txt')
        except Exception:
            # 兜底：脚本/exe 同目录
            try:
                base = os.path.dirname(sys.executable) if getattr(sys, 'frozen', False) \
                    else os.path.dirname(os.path.abspath(__file__))
                _DEBUG_LOG_PATH = os.path.join(base, 'debug_log.txt')
            except Exception:
                _DEBUG_LOG_PATH = os.path.join(os.getcwd(), 'debug_log.txt')
    return _DEBUG_LOG_PATH


def debug_log(*args, **kwargs):
    """调试日志：仅 VERBOSE_LOG 开启时输出，同时写入 debug_log.txt。

    - 控制台：实时显示（双击 debug bat 的黑窗口）
    - 文件：exe 同目录 debug_log.txt，便于事后分析
    """
    if not VERBOSE_LOG:
        return
    print(*args, **kwargs)
    try:
        sys.stdout.flush()
    except Exception:
        pass
    try:
        msg = ' '.join(str(a) for a in args)
        if kwargs:
            msg += ' ' + ' '.join('%s=%s' % (k, v) for k, v in kwargs.items())
        ts = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        with open(_get_debug_log_path(), 'a', encoding='utf-8') as f:
            f.write('[%s] %s\n' % (ts, msg))
    except Exception:
        pass  # 日志写入失败不应影响主流程


# ---- 扫描流程结构化日志（仅 debug 模式，不影响扫描行为）----
# 覆盖：扫描开始/逐页进度/剩余纸张/停止·暂停·取消/异常·超时/状态切换。
# 统一字段：时间戳、事件、页码、已采页数、剩余纸状态、触发原因、上下文。
_WIA_DPS_DOCUMENT_HANDLING_STATUS = 3087  # 只读：送纸器/平板/双面器当前状态


def _read_feeder_status(device, item):
    """只读探测 WIA 送纸器状态(3087)，返回 (原始值, 可读标记串)。

    依据 wiadef.h / WIA_DPS_DOCUMENT_HANDLING_STATUS：
    FEED_READY=送纸器有纸、DUP_READY=双面器就绪、FLAT_READY=平板就绪、
    PAPER_JAM=卡纸、PATH_COVER_UP=纸路盖打开、MULTIPLE_FEED=多页进纸、
    DEVICE_ATTENTION=需人工干预、LAMP_ERR=灯故障。
    仅读取，不写入，不改变扫描行为。
    """
    flags = [
        (0x00000001, 'DUP_READY'), (0x00000002, 'FEED_READY'),
        (0x00000004, 'FLAT_READY'), (0x00000008, 'FLAT_COVER_UP'),
        (0x00000010, 'PATH_COVER_UP'), (0x00000020, 'PAPER_JAM'),
        (0x00000040, 'DEVICE_ATTENTION'), (0x00000080, 'LAMP_ERR'),
        (0x00000100, 'MULTIPLE_FEED'),
    ]
    for target in (device, item):
        prop = _get_wia_property(target, property_id=_WIA_DPS_DOCUMENT_HANDLING_STATUS)
        if prop is None:
            continue
        try:
            val = int(prop.Value)
            names = [n for bit, n in flags if val & bit]
            return val, ('|'.join(names) if names else 'NONE')
        except Exception:
            continue
    return None, 'UNAVAILABLE'


def _classify_wia_error(exc):
    """按异常文本与 WIA 错误码分类 Transfer 失败原因（仅用于日志）。

    返回 (类别标识, 是否异常终止)。区分"无纸正常结束"与"卡纸/需要人工干预"，
    后者意味着扫描仪内可能仍有纸张未处理完，需显式告警。
    """
    text = str(exc)
    low = text.lower()
    # WIA 卡纸错误码 0x800A03C4 附近：日志实测 -2145320958 = 0x800A03C2
    codes = ''
    try:
        codes = ' '.join(str(x) for x in exc.args if isinstance(x, (int,)))
        if exc.args and isinstance(exc.args[2], (tuple, list)):
            codes += ' ' + ' '.join(str(x) for x in exc.args[2] if isinstance(x, int))
    except Exception:
        pass
    jam_words = ('卡纸', '卡住', 'jam', 'multifeed', 'multiple feed', '多页进纸',
                 '100300', '-2145320958', '-21453203')
    empty_words = ('无纸', '没有纸', '空', 'no paper', 'no document', 'empty',
                   'not ready', '送纸机中无', 'feeder is empty', 'no more pages',
                   'no more page', '无更多页面')
    if any(w in text or w in low or w in codes for w in jam_words):
        return 'PAPER_JAM', True
    if any(w in text or w in low for w in empty_words):
        return 'NO_PAPER', False
    return 'OTHER_ERROR', True


def scan_event(event, page=None, pages_done=None, pages_total=None,
               feeder=None, reason=None, **context):
    """扫描流程结构化调试日志。仅 VERBOSE_LOG 开启时输出。

    feeder 可传 (raw_value, flag_string) 二元组；也接受字符串。
    所有参数最终写入 debug_log（控制台 + debug_log.txt）。
    """
    if not VERBOSE_LOG:
        return
    feeder_val, feeder_txt = '', ''
    if isinstance(feeder, (tuple, list)) and len(feeder) >= 2:
        feeder_val, feeder_txt = feeder[0], feeder[1]
    elif feeder is not None:
        feeder_txt = str(feeder)
    parts = [
        '[SCAN] event=%s' % event,
        'ts=%s' % datetime.now().strftime('%Y-%m-%d %H:%M:%S.%f')[:-3],
    ]
    if page is not None:
        parts.append('page=%s' % page)
    if pages_done is not None:
        parts.append('pages_done=%s' % pages_done)
    if pages_total is not None:
        parts.append('pages_total=%s' % pages_total)
    if feeder_txt:
        parts.append('feeder=%s' % feeder_txt)
        if feeder_val != '':
            parts.append('feeder_raw=%s' % feeder_val)
    if reason:
        parts.append('reason=%s' % reason)
    for k, v in context.items():
        parts.append('%s=%s' % (k, v))
    debug_log(' '.join(parts))


# Windows DeviceCapabilities 常量
DC_DUPLEX = 7
DC_COLORDEVICE = 32
DC_PAPERS = 2
DC_PAPERNAMES = 16
DC_ENUMRESOLUTIONS = 13
DC_ORIENTATION = 17
DC_COPIES = 18
DC_TRUETYPE = 28
DC_DRIVER = 11

# 控制台窗口相关全局变量
CONSOLE_WINDOW = None
CONSOLE_VISIBLE = True

# 打印和扫描互斥状态管理
PRINT_TASKS = PrintTasks()
DEVICE_LOCK = threading.Lock()
DEVICE_STATUS = {
    'is_printing': False,
    'is_scanning': False,
    'print_start_time': None,
    'scan_start_time': None,
    'print_client': '',
    'scan_client': ''
}

# 异步扫描任务状态：task_id -> {status, pages_total, pages_done, pages[], error, ...}
# 每页 Transfer 并处理后即时更新，供前端轮询实时展示进度与已处理文件。
SCAN_TASKS = {}
SCAN_TASKS_LOCK = threading.Lock()


def claim_device(kind, client):
    with DEVICE_LOCK:
        if DEVICE_STATUS['is_printing'] or DEVICE_STATUS['is_scanning']:
            return False
        DEVICE_STATUS['is_printing' if kind == 'print' else 'is_scanning'] = True
        DEVICE_STATUS[kind + '_start_time'] = time.time()
        DEVICE_STATUS[kind + '_client'] = client
        return True


def release_device(kind):
    with DEVICE_LOCK:
        DEVICE_STATUS['is_printing' if kind == 'print' else 'is_scanning'] = False
        DEVICE_STATUS[kind + '_start_time'] = None
        DEVICE_STATUS[kind + '_client'] = ''


def _scan_task_init(task_id, total_hint):
    with SCAN_TASKS_LOCK:
        SCAN_TASKS[task_id] = {
            'status': 'running',        # running / done / error / cancelled
            'pages_total': total_hint,  # 预期页数（双面为上限，实际以无纸结束为准）
            'captured': 0,              # 已采集页数（Transfer 完成，后处理可能仍在进行）
            'pages_done': 0,            # 已处理后页面数（前端据此实时展示）
            'pages': [],                # 已处理页: [{page, filename, size, created, message}]
            'error': '',
            'message': '',
            'started_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'finished_at': '',
        }


def _scan_task_update(task_id, **fields):
    with SCAN_TASKS_LOCK:
        t = SCAN_TASKS.get(task_id)
        if t is not None:
            t.update(fields)


def _scan_task_add_page(task_id, page_index, filename, size, message=''):
    with SCAN_TASKS_LOCK:
        t = SCAN_TASKS.get(task_id)
        if t is None:
            return
        t['pages'].append({
            'page': page_index,
            'filename': filename,
            'size': size,
            'created': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'message': message,
        })
        t['pages_done'] = len(t['pages'])


def _scan_task_get(task_id):
    with SCAN_TASKS_LOCK:
        t = SCAN_TASKS.get(task_id)
        return dict(t) if t is not None else None


# Windows纸张大小常量
DMPAPER_LETTER = 1
DMPAPER_A4 = 9
DMPAPER_A3 = 8
DMPAPER_A5 = 11
DMPAPER_B4 = 12
DMPAPER_B5 = 13
DMPAPER_LEGAL = 5
DMPAPER_EXECUTIVE = 7
DMPAPER_TABLOID = 3

# 纸张名称映射
PAPER_NAMES = {
    1: "Letter (8.5 x 11 in)",
    3: "Tabloid (11 x 17 in)",
    5: "Legal (8.5 x 14 in)",
    7: "Executive (7.25 x 10.5 in)",
    8: "A3 (297 x 420 mm)",
    9: "A4 (210 x 297 mm)",
    11: "A5 (148 x 210 mm)",
    12: "B4 (250 x 354 mm)",
    13: "B5 (182 x 257 mm)",
}


def ensure_printer_connection(pr_name):
    """确保对 UNC 网络共享打印机建立临时连接。
    对以 \\ 开头的 printer 名称尝试 AddPrinterConnection，若失败则使用 printui 作为备用。
    返回 True 表示已尝试连接（不保证打印机会可用），False 表示发生异常。
    """
    """确保对 UNC 网络共享打印机建立临时连接"""
    if not pr_name:
        return False
    pn = pr_name.strip()
    if pn.startswith('\\'):
        try:
            import win32print
            print(f"尝试连接网络共享打印机: {pn}")
            try:
                win32print.AddPrinterConnection(pn)
                print(f"已添加打印机连接: {pn}")
            except Exception as e:
                print(f"AddPrinterConnection 失败: {e}")
                try:
                    import subprocess
                    cmd = ['rundll32.exe', 'printui.dll,PrintUIEntry', '/in', '/n', pn]
                    subprocess.run(cmd, creationflags=subprocess.CREATE_NO_WINDOW)
                    print(f"已尝试通过 printui 添加打印机: {pn}")
                except Exception as e2:
                    print(f"通过 printui 添加打印机失败: {e2}")
            if 'printer_cache' in globals():
                try:
                    printer_cache.refresh_cache()
                    print("打印机缓存已刷新")
                except Exception:
                    pass
        except Exception as e:
            print(f"ensure_printer_connection 内部错误: {e}")
            return False
    return True


class PathManager:
    """统一路径管理器"""
    
    def __init__(self):
        self._is_packaged = hasattr(sys, '_MEIPASS')
        if self._is_packaged:
            self._resource_dir = sys._MEIPASS
            self._app_dir = os.path.dirname(sys.executable)
            self._data_dir = self._app_dir
            # The portable release keeps the untouched runtime beside its marker.
            if (os.path.basename(self._app_dir).lower() == 'runtime'
                    and os.path.isfile(os.path.join(self._app_dir, 'config.default.json'))):
                self._data_dir = os.path.dirname(self._app_dir)
        else:
            script_dir = os.path.dirname(os.path.abspath(__file__))
            self._resource_dir = script_dir
            self._app_dir = script_dir
            self._data_dir = script_dir
    
    @property
    def is_packaged(self):
        return self._is_packaged
    @property
    def app_dir(self):
        return self._app_dir
    
    def get_resource_path(self, relative_path):
        return os.path.join(self._resource_dir, relative_path)
    def get_data_path(self, relative_path):
        return os.path.join(self._data_dir, relative_path)
    def get_config_path(self):
        return self.get_data_path('config.json')
    def get_log_path(self):
        return self.get_data_path('print_log.txt')
    def get_upload_dir(self):
        return self.get_data_path('uploads')
    def get_scan_dir(self):
        return self.get_data_path('scanned_files')
    def get_shared_files_dir(self):
        return self.get_data_path('shared_files')
    def get_templates_dir(self):
        return self.get_data_path('templates')
    def get_executable_name(self):
        return os.path.basename(sys.executable) if self._is_packaged else os.path.basename(sys.argv[0])
    def ensure_data_dirs(self):
        try:
            os.makedirs(self.get_upload_dir(), exist_ok=True)
            os.makedirs(self.get_scan_dir(), exist_ok=True)
            config = load_config()
            if config.get('file_transfer_enabled') is True:
                os.makedirs(self.get_shared_files_dir(), exist_ok=True)
            if config.get('templates_enabled') is True:
                os.makedirs(self.get_templates_dir(), exist_ok=True)
            return True
        except Exception as e:
            print(f"创建数据目录失败: {e}")
            return False

# 创建全局路径管理器实例
path_manager = PathManager()


def get_launch_command(arguments=None):
    """Use the visible release entry point for startup and restart."""
    arguments = list(arguments or [])
    launcher = path_manager.get_data_path('LanPrinting.exe')
    if path_manager.is_packaged and os.path.isfile(launcher):
        return [launcher] + [arg for arg in arguments if arg != '--background']
    if path_manager.is_packaged:
        return [sys.executable] + arguments
    return [sys.executable, os.path.abspath(__file__)] + arguments


def get_poppler_path():
    """确定用于 pdf2image 的 poppler 可执行文件路径。
    优先级：环境变量 `POPPLER_PATH` -> 启用时的 config.json 路径 ->
    打包内置目录 -> 项目相对 `third_party/poppler`。
    返回 None 表示使用系统 PATH 查找。
    """
    try:
        # 1. 环境变量覆盖
        env_path = os.environ.get('POPPLER_PATH')
        if env_path and os.path.isdir(env_path):
            return env_path

        # 2. Only use a manually configured Poppler directory when enabled.
        config_loader = globals().get('load_config')
        config = config_loader() if callable(config_loader) else {}
        if config.get('poppler_enabled') is True:
            configured_path = config.get('poppler_path', '')
            if isinstance(configured_path, str) and configured_path.strip():
                configured_path = os.path.expandvars(
                    os.path.expanduser(configured_path.strip()))
                if (os.path.isdir(configured_path)
                        and os.path.isfile(os.path.join(configured_path, 'pdftoppm.exe'))
                        and os.path.isfile(os.path.join(configured_path, 'pdfinfo.exe'))):
                    return configured_path

        # 3. PyInstaller 打包时资源会解压到 sys._MEIPASS
        base = None
        if getattr(sys, '_MEIPASS', None):
            base = sys._MEIPASS
        else:
            base = os.path.abspath(os.path.dirname(__file__))

        # 不要写死路径；检查若干常见位置，包括仓库根目录下的 `poppler` 文件夹
        candidates = [
            os.path.join(base, 'poppler_bin'),
            os.path.join(base, 'third_party', 'poppler', 'Library', 'bin'),
            os.path.join(base, 'third_party', 'poppler', 'bin'),
            os.path.join(base, 'poppler', 'Library', 'bin'),
            os.path.join(base, 'poppler', 'bin'),
            os.path.join(base, 'poppler'),
        ]

        for c in candidates:
            if os.path.isdir(c):
                return c

    except Exception:
        pass
    return None


# 其他启动时诊断信息，便于快速确认运行环境
def _safe_console_text(value):
    encoding = getattr(sys.stdout, 'encoding', None) or 'ascii'
    return str(value).encode(encoding, 'backslashreplace').decode(encoding)


try:
    print(f"Python executable: {sys.executable}")
    print(f"Working directory: {os.getcwd()}")
    # pdf2image 可用性
    try:
        import pdf2image
        print("pdf2image available")
    except Exception as _e:
        print(f"pdf2image not available: {_e}")

    # 检查默认打印机（如果 win32print 可用）
    try:
        import win32print
        try:
            default_pr = win32print.GetDefaultPrinter()
            print(f"Default printer: {_safe_console_text(default_pr)}")
        except Exception:
            print("Default printer: unavailable")
    except Exception:
        print("win32print not available; skipped default printer check")
except Exception as _e:
    print(f"Startup diagnostic error: {_safe_console_text(_e)}")

# 全局服务状态管理
class ServiceManager:
    """服务管理器，用于管理Flask服务和程序重启 - 优化稳定性版本"""
    def __init__(self):
        self.flask_thread = None
        self.cleaner_thread = None
        self.monitor_thread = None
        self.should_restart = False
        self.restart_port = None
        self.service_running = False
        self.last_health_check = time.time()
        self.health_check_interval = 600  # 10分钟检查一次
        self.health_fail_count = 0  # 健康检查失败计数
        self.start_time = None  # 服务启动时间
        
        # 根据Windows版本优化参数
        self._optimize_for_windows_version()
        
        self.is_shutting_down = False  # 是否正在关闭
    
    def _optimize_for_windows_version(self):
        """统一服务管理参数，不再区分Windows版本"""
        # 统一参数设置
        self.health_check_interval = 600  # 10分钟检查一次
        self.max_restart_attempts = 5     # 最多重启5次
        self.restart_cooldown = 300       # 5分钟冷却
        self.restart_count = 0
        self.last_restart_time = 0
        print(_safe_console_text(
            "服务管理参数已统一设置：检查间隔600秒，最多重启5次，冷却300秒"))
    
    def set_restart(self, port):
        """设置重启标志和新端口"""
        self.should_restart = True
        self.restart_port = port
    
    def is_restart_requested(self):
        """检查是否需要重启"""
        return self.should_restart
    
    def get_restart_port(self):
        """获取重启端口"""
        return self.restart_port
    
    def clear_restart(self):
        """清除重启标志"""
        self.should_restart = False
        self.restart_port = None
    
    def mark_service_running(self):
        """标记服务运行状态"""
        self.service_running = True
        self.last_health_check = time.time()
        if self.start_time is None:  # 只在第一次启动时设置
            self.start_time = time.time()
        self.health_fail_count = 0  # 重置失败计数
    
    def mark_service_stopped(self):
        """标记服务停止状态"""
        self.service_running = False
    
    def is_service_healthy(self):
        """检查服务健康状态"""
        if not self.service_running:
            return False
        # 检查Flask线程是否仍然活跃
        if self.flask_thread and not self.flask_thread.is_alive():
            return False
        return True
    
    def update_health_check(self):
        """更新健康检查时间"""
        self.last_health_check = time.time()
    
    def restart_flask_service(self):
        """重启Flask服务 - 增强稳定性版本"""
        current_time = time.time()
        
        # 检查是否正在关闭
        if self.is_shutting_down:
            print("程序正在关闭，跳过服务重启")
            return False
        
        # 检查重启冷却时间
        if current_time - self.last_restart_time < self.restart_cooldown:
            remaining = self.restart_cooldown - (current_time - self.last_restart_time)
            print(f"重启冷却中，还需等待 {remaining:.1f} 秒")
            return False
        
        # 检查重启次数限制
        if self.restart_count >= self.max_restart_attempts:
            print(f"已达到最大重启次数 ({self.max_restart_attempts})，停止重启")
            return False
        
        try:
            self.restart_count += 1
            self.last_restart_time = current_time
            
            print(f"检测到服务异常，正在重启Flask服务... (第{self.restart_count}次)")
            
            # 标记停止状态
            self.mark_service_stopped()
            
            # 等待旧线程结束
            if self.flask_thread and self.flask_thread.is_alive():
                print("等待旧服务线程结束...")
                self.flask_thread.join(timeout=10)  # 最多等10秒
                if self.flask_thread.is_alive():
                    print("️旧服务线程未能及时结束")
            
            # 短暂延迟，让端口完全释放
            time.sleep(2)
            
            # 启动新服务
            port = getattr(app, 'current_port', 5000)
            app.current_port = port
            
            if os.environ.get('USE_WSGI', '').lower() == 'true':
                self.flask_thread = threading.Thread(target=run_wsgi, daemon=True, name="FlaskWSGI")
            else:
                self.flask_thread = threading.Thread(target=run_flask, daemon=True, name="FlaskDev")
            
            self.flask_thread.start()
            
            # 等待服务启动
            time.sleep(3)
            
            if self.flask_thread.is_alive():
                self.mark_service_running()
                print(f" Flask服务重启成功 (第{self.restart_count}次)")
                
                # 重启成功后重置部分计数
                if self.restart_count >= 3:
                    print(" 连续重启成功，重置重启计数")
                    self.restart_count = max(0, self.restart_count - 2)
                
                return True
            else:
                print(f" Flask服务重启失败，线程未能启动")
                return False
            
        except Exception as e:
            print(f"Flask服务重启异常: {e}")
            return False

service_manager = ServiceManager()

def clean_old_files(folder=None, expire_seconds=3600):
    """定期清理指定目录下超过expire_seconds的文件，并启动日志清理 - 优化I/O版本"""
    if folder is None:
        folder = path_manager.get_upload_dir()
    
    # 启动日志清理线程（只启动一次）
    if not hasattr(clean_old_files, 'log_cleanup_started'):
        import threading
        log_cleanup_thread = threading.Thread(target=periodic_log_cleanup, daemon=True)
        log_cleanup_thread.start()
        clean_old_files.log_cleanup_started = True
        print("日志自动清理功能已启动")
    
    # 启动扫描文件清理线程（只启动一次）
    if not hasattr(clean_old_files, 'scan_cleanup_started'):
        import threading
        scan_cleanup_thread = threading.Thread(target=periodic_scan_cleanup, daemon=True)
        scan_cleanup_thread.start()
        clean_old_files.scan_cleanup_started = True
        print("扫描文件自动清理功能已启动（按托盘设置的保留时长，默认%d天）" % get_scan_retention_days())
    
    last_cleanup_time = 0
    cleanup_interval = 300  # 5分钟检查一次，降低频率
    files_to_check = []
    
    while True:
        current_time = time.time()
        
        # 降低检查频率
        if current_time - last_cleanup_time < cleanup_interval:
            time.sleep(30)
            continue
            
        try:
            # 批量获取文件列表，减少系统调用
            if os.path.exists(folder):
                files_to_check = []
                try:
                    for fname in os.listdir(folder):
                        fpath = os.path.join(folder, fname)
                        if os.path.isfile(fpath):
                            files_to_check.append((fpath, fname))
                except (OSError, PermissionError) as e:
                    print(f"️ 扫描上传目录失败: {e}")
                    time.sleep(60)
                    continue
                
                # 批量检查和删除过期文件
                deleted_count = 0
                for fpath, fname in files_to_check:
                    try:
                        with DEVICE_LOCK:
                            if not DEVICE_STATUS['is_printing'] and current_time - os.path.getmtime(fpath) > 600:
                                os.remove(fpath)
                                deleted_count += 1
                    except (OSError, FileNotFoundError):
                        # 文件可能已被其他进程删除，忽略错误
                        continue
                    except Exception as e:
                        # 记录其他异常但继续执行
                        print(f"️ 删除文件 {fname} 失败: {e}")
                
                if deleted_count > 0:
                    print(f"文件清理: 删除了 {deleted_count} 个过期文件")
                
                last_cleanup_time = current_time
            else:
                # 上传目录不存在，尝试创建
                try:
                    os.makedirs(folder, exist_ok=True)
                except Exception as e:
                    print(f"️ 创建上传目录失败: {e}")
                    
        except Exception as e:
            print(f"文件清理异常: {e}")
            
        # 动态调整清理间隔，长时间稳定后降低清理频率
        uptime = current_time - (service_manager.start_time or current_time)
        if uptime > 7200:  # 2小时后
            cleanup_interval = 600  # 10分钟检查一次
        elif uptime > 3600:  # 1小时后
            cleanup_interval = 450  # 7.5分钟检查一次
        
        time.sleep(cleanup_interval)

# 扫描文件自动清理：保留时长选项（托盘菜单可切换）
SCAN_RETENTION_OPTIONS = [
    ('1天', 1), ('3天', 3), ('1周', 7), ('2周', 14),
    ('1月', 30), ('3月', 90), ('6月', 180), ('1年', 365),
]
SCAN_RETENTION_DEFAULT_DAYS = 7  # 默认保留1周


def get_scan_retention_days():
    """从配置读取扫描文件保留天数（默认7天）。"""
    try:
        cfg = load_config() or {}
        v = cfg.get('scan_retention_days', SCAN_RETENTION_DEFAULT_DAYS)
        v = int(v)
        return v if v > 0 else SCAN_RETENTION_DEFAULT_DAYS
    except Exception:
        return SCAN_RETENTION_DEFAULT_DAYS


def set_scan_retention_days(days):
    """持久化扫描文件保留天数到配置。"""
    cfg = load_config() or {}
    cfg['scan_retention_days'] = int(days)
    if not save_config(cfg):
        raise OSError('无法保存配置，请检查程序目录的写入权限')
    return int(days)


def cleanup_scan_files_by_retention(days=None):
    """按保留天数清理扫描文件，返回删除数量。供后台线程与托盘手动调用共用。"""
    if days is None:
        days = get_scan_retention_days()
    expire_seconds = int(days) * 86400
    scan_folder = path_manager.get_scan_dir()
    deleted = 0
    if not os.path.exists(scan_folder):
        return 0
    try:
        for fname in os.listdir(scan_folder):
            fpath = os.path.join(scan_folder, fname)
            if not os.path.isfile(fpath):
                continue
            try:
                if time.time() - os.path.getmtime(fpath) > expire_seconds:
                    os.remove(fpath)
                    deleted += 1
            except (OSError, FileNotFoundError):
                continue
    except Exception as e:
        print(f"[WARN] 扫描文件清理异常: {e}")
    if deleted:
        print(f"[清理] 扫描文件自动清理：按保留{days}天策略删除了 {deleted} 个文件")
    return deleted


def periodic_scan_cleanup():
    """后台按配置策略定期清理扫描文件（默认每30分钟检查一次）。"""
    while True:
        try:
            cleanup_scan_files_by_retention()
        except Exception as e:
            print(f"扫描文件清理异常: {e}")
        time.sleep(1800)  # 每30分钟检查一次


def periodic_optional_storage_cleanup():
    """按配置清理可选的文件传输区和模板目录。"""
    while True:
        try:
            config = load_config()
            if config.get('file_transfer_enabled') is True:
                _cleanup_managed_folder(
                    path_manager.get_shared_files_dir(),
                    config.get('file_transfer_retention_days', 7))
            if config.get('templates_enabled') is True:
                _cleanup_managed_folder(
                    path_manager.get_templates_dir(),
                    config.get('template_retention_days', 0))
        except Exception as exc:
            print("可选文件目录清理失败: {}".format(exc))
        time.sleep(1800)


def start_optional_storage_cleanup():
    if getattr(start_optional_storage_cleanup, '_started', False):
        return
    threading.Thread(target=periodic_optional_storage_cleanup, daemon=True).start()
    start_optional_storage_cleanup._started = True


def monitor_service_health():
    """监控服务健康状态，发现异常时自动重启 - 优化性能版本"""
    
    startup_message_shown = False
    last_check_time = 0
    while True:
        try:
            current_time = time.time()
            # 动态调整检查间隔
            if hasattr(service_manager, 'start_time') and service_manager.start_time:
                uptime = current_time - service_manager.start_time
                if uptime > 3600:
                    check_interval = 1800
                elif uptime > 1800:
                    check_interval = 900
                else:
                    check_interval = service_manager.health_check_interval
            else:
                check_interval = service_manager.health_check_interval
            if current_time - last_check_time < check_interval:
                time.sleep(30)
                continue
            last_check_time = current_time
            if not service_manager.is_service_healthy():
                print("️ 检测到Flask服务异常")
                service_manager.restart_flask_service()
                startup_message_shown = False
                continue
            if service_manager.start_time and (current_time - service_manager.start_time) < 10:
                if not startup_message_shown:
                    print(" 服务启动中，健康检查暂停10秒...")
                    startup_message_shown = True
                continue
            # 轻量级socket检查
            try:
                import socket
                port = getattr(app, 'current_port', 5000)
                sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
                sock.settimeout(2)
                result = sock.connect_ex(('127.0.0.1', port))
                sock.close()
                if result == 0:
                    service_manager.update_health_check()
                    if hasattr(service_manager, 'health_fail_count'):
                        service_manager.health_fail_count = 0
                else:
                    if not hasattr(service_manager, 'health_fail_count'):
                        service_manager.health_fail_count = 0
                    service_manager.health_fail_count += 1
                    if service_manager.health_fail_count >= 2:
                        print(f"️ Socket健康检查失败: {service_manager.health_fail_count}/2")
                    if service_manager.health_fail_count >= 2:
                        print(" 连续Socket检查失败，重启服务")
                        service_manager.restart_flask_service()
                        service_manager.health_fail_count = 0
            except Exception as e:
                print(f"️ Socket健康检查异常: {e}")
                service_manager.health_fail_count = getattr(service_manager, 'health_fail_count', 0) + 1
                if service_manager.health_fail_count >= 2:
                    service_manager.restart_flask_service()
                    service_manager.health_fail_count = 0
        except Exception as e:
            print(f"服务监控异常: {e}")
            time.sleep(30)

# 使用路径管理器获取配置文件路径
CONFIG_FILE = path_manager.get_config_path()
DEFAULT_CONFIG = {
    'port': 5000,
    'scan_retention_days': 7,
    'poppler_enabled': False,
    'poppler_path': '',
    'file_transfer_enabled': False,
    'file_transfer_retention_days': 7,
    'templates_enabled': False,
    'template_retention_days': 0,
}
_CONFIG_WRITE_NOTICE_SHOWN = False
_CONFIG_LOAD_ERROR = None

def load_config():
    """Load user settings or create defaults once without overwriting a file."""
    global _CONFIG_LOAD_ERROR, _CONFIG_WRITE_NOTICE_SHOWN
    _CONFIG_LOAD_ERROR = None
    try:
        if not os.path.exists(CONFIG_FILE):
            try:
                with open(CONFIG_FILE, 'x', encoding='utf-8') as f:
                    json.dump(DEFAULT_CONFIG, f, ensure_ascii=False, indent=2)
                print("已创建默认配置文件: {}".format(CONFIG_FILE))
            except FileExistsError:
                pass
            except OSError as e:
                _CONFIG_LOAD_ERROR = str(e)
                if not _CONFIG_WRITE_NOTICE_SHOWN:
                    print("无法创建配置文件，暂用默认设置: {}".format(e))
                    _CONFIG_WRITE_NOTICE_SHOWN = True
                return dict(DEFAULT_CONFIG)
        with open(CONFIG_FILE, 'r', encoding='utf-8') as f:
            config = json.load(f)
        if not isinstance(config, dict):
            raise ValueError('配置文件内容必须是 JSON 对象')
        return dict(DEFAULT_CONFIG, **config)
    except Exception as e:
        _CONFIG_LOAD_ERROR = str(e)
        print(f"配置文件加载失败: {e}，使用默认配置")
        return dict(DEFAULT_CONFIG)

def save_config(config):
    """保存配置文件"""
    try:
        os.makedirs(os.path.dirname(CONFIG_FILE), exist_ok=True)
        with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
            json.dump(config, f, ensure_ascii=False, indent=2)
        print(f"配置已保存到: {CONFIG_FILE}")
        return True
    except Exception as e:
        print(f"配置保存失败: {e}")
        return False

def get_config_port():
    """从配置文件获取端口号"""
    config = load_config()
    return config.get('port', 5000)  # 默认端口5000

def save_port_config(port):
    """保存端口配置"""
    config = load_config()
    config['port'] = port
    return save_config(config)

# ================== 扫描功能相关代码 ==================

def get_available_scanners():
    """获取系统中可用的扫描仪列表 - 简化版本，不依赖PowerShell"""
    scanners = []
    try:
        # 简单缓存，避免频繁枚举设备
        if not hasattr(get_available_scanners, '_cache'):
            get_available_scanners._cache = {'time': 0, 'scanners': []}
            get_available_scanners._cache_timeout = 60  # 60秒缓存
        
        import time
        if time.time() - get_available_scanners._cache['time'] < get_available_scanners._cache_timeout:
            return list(get_available_scanners._cache['scanners'])

        # 方法1: 使用 WIA COM 直接枚举（最通用，所有Windows都有）
        try:
            import threading
            wia_scanners = []
            
            def try_wia():
                try:
                    import win32com.client
                    import ctypes
                    # 子线程使用 COM 前必须初始化，否则报"尚未调用 CoInitialize"
                    ctypes.windll.ole32.CoInitialize(None)
                    dm = win32com.client.Dispatch('WIA.DeviceManager')
                    for i in range(1, min(dm.DeviceInfos.Count + 1, 10)):  # 最多检查10个设备
                        try:
                            dev = dm.DeviceInfos.Item(i)
                            name = dev.Properties('Name').Value
                            dev_id = dev.Properties('DeviceID').Value
                            wia_scanners.append({
                                'name': name,
                                'id': dev_id,
                                'type': 'WIA',
                                'available': True
                            })
                            print(f"检测到扫描仪: {name}")
                        except:
                            pass
                except Exception as e:
                    print(f"WIA枚举失败: {e}")
                finally:
                    try:
                        import ctypes
                        ctypes.windll.ole32.CoUninitialize()
                    except Exception:
                        pass
            
            # 用线程执行WIA，设置超时防止卡死
            thread = threading.Thread(target=try_wia, daemon=True)
            thread.start()
            thread.join(timeout=5)
            
            if wia_scanners:
                scanners.extend(wia_scanners)
        except Exception as e:
            print(f"WIA 检测异常: {e}")

        # 方法2: 如果WIA未找到，尝试 WMIC 查询（Windows Management Instrumentation Command）
        if not scanners:
            try:
                import subprocess
                # WMIC 是所有Windows都有的，不需要PowerShell
                cmd = 'wmic logicaldisk get name'
                result = subprocess.run([cmd], shell=True, capture_output=True, text=True,
                                      encoding='gbk', errors='replace',
                                      timeout=5, creationflags=subprocess.CREATE_NO_WINDOW)
                
                # 简单的WMIC查询不一定能找到扫描仪，但至少验证cmd可用
                # 如果需要详细信息，可以尝试其他WMI查询
                if result.returncode == 0:
                    print("✓ WMIC 可用，继续使用WIA枚举")
            except Exception as e:
                print(f"WMIC 检测失败: {e}")

        # 方法3: 基于打印机推断扫描设备（许多多功能设备同时支持打印和扫描）
        try:
            printers = globals().get('PRINTERS') or []
            scan_keywords = ['scan', '扫描', 'mfp', 'multi', 'all-in-one', 'all in one', '多功能']
            
            for p in list(printers)[:30]:
                pname = str(p)
                lname = pname.lower()
                
                # 如果打印机名称包含扫描相关关键词，作为候选扫描仪
                if any(k in lname for k in scan_keywords):
                    if not any(s['name'] == pname for s in scanners):
                        scanners.append({
                            'name': pname,
                            'id': f'PRINTER_{pname}',
                            'type': 'Multifunction',
                            'available': True
                        })
                        print(f"检测到多功能设备: {pname}")
        except Exception as e:
            print(f"多功能设备推断失败: {e}")

        # 如果仍未找到扫描仪，添加默认项
        if not scanners:
            scanners.append({
                'name': '通用扫描（系统窗口）',
                'id': 'default',
                'type': 'Generic',
                'available': True
            })
            print("未检测到具体扫描仪，已添加通用选项")

        # 更新缓存
        try:
            get_available_scanners._cache['time'] = time.time()
            get_available_scanners._cache['scanners'] = list(scanners)
        except:
            pass
        
        return scanners
    
    except Exception as e:
        print(f"扫描仪检测出错: {e}")
        return [{
            'name': '通用扫描（系统窗口）',
            'id': 'default',
            'type': 'Generic',
            'available': True
        }]

def restart_wia_service():
    """Restart WIA without terminating other processes or port connections."""
    try:
        print("[CLEANUP] 重启WIA服务；保留所有其他进程和端口连接...")

        # 垃圾回收不会释放其他进程的socket，但可回收本进程中的无引用对象。
        try:
            import gc
            gc.collect()
        except:
            pass
        
        # Windows Image Acquisition (WIA) 服务的服务名为 stisvc。
        try:
            print("[WIA] 停止WIA服务...")
            result = subprocess.run(
                ['sc', 'stop', 'stisvc'],
                capture_output=True,
                timeout=10,
                creationflags=subprocess.CREATE_NO_WINDOW
            )
            if result.returncode == 0:
                print("[WIA] WIA服务已停止")
                import time
                time.sleep(1)
            else:
                print(f"[WARN] WIA服务停止返回码: {result.returncode}")
        except Exception as e:
            print(f"[WARN] 停止WIA服务异常: {e}")
        
        try:
            print("[WIA] 启动WIA服务...")
            result = subprocess.run(
                ['sc', 'start', 'stisvc'],
                capture_output=True,
                timeout=10,
                creationflags=subprocess.CREATE_NO_WINDOW
            )
            if result.returncode == 0:
                print("[WIA] WIA服务已启动")
                return True
            print(f"[WARN] WIA服务启动返回码: {result.returncode}")
        except Exception as e:
            print(f"[WARN] 启动WIA服务异常: {e}")
        
        return False
        
    except Exception as e:
        print(f"[ERROR] 重启WIA服务失败: {e}")
        return False

def force_release_wia_device():
    """尝试重启WIA服务并回收本进程对象，不强制结束系统进程。"""
    try:
        return restart_wia_service()
    except Exception as e:
        print(f"强制释放WIA设备异常: {e}")
        print("WIA设备释放失败")
        return False

def _sanitize_batch_name(raw):
    """清洗用户输入的批次名称：去路径/非法字符，限制长度。

    留空时返回 ''，由调用方生成默认 scan_YYYYMMDD。
    """
    if raw is None:
        return ''
    name = str(raw).strip()
    if not name:
        return ''
    # 去掉路径分隔符与 Windows 非法字符
    for ch in ('/', '\\', ':', '*', '?', '"', '<', '>', '|'):
        name = name.replace(ch, '_')
    name = name.strip(' .')
    return name[:64]


def _default_batch_name():
    """默认批次前缀：scan_YYYYMMDD"""
    return 'scan_' + datetime.now().strftime('%Y%m%d')


def _parse_dpi(value, default=None):
    try:
        v = int(value)
        return v if 50 <= v <= 600 else (default or SCAN_DPI)
    except Exception:
        return default or SCAN_DPI


def _parse_jpeg_quality(value, default=85):
    try:
        v = int(value)
        return v if 30 <= v <= 100 else default
    except Exception:
        return default


def _parse_duplex(value):
    """将前端传入的单双面参数解析为布尔值，默认双面。

    接受: 'double'/'duplex'/'true'/'1'/'双面' -> True
          'single'/'false'/'0'/'单面'        -> False
    """
    if value is None:
        return SCAN_DUPLEX_DEFAULT
    if isinstance(value, bool):
        return value
    v = str(value).strip().lower()
    if v in ('single', 'false', '0', 'no', '单面', 'off'):
        return False
    if v in ('double', 'duplex', 'true', '1', 'yes', '双面', 'on', '2'):
        return True
    return SCAN_DUPLEX_DEFAULT


def _inline_compress_scan(filepath, max_bytes=None):
    """scan_image_utils 缺失时的兜底：把 JPEG 压到目标大小以内。

    避免后处理模块未随增量包一起部署时输出十几 MB 的扫描件。
    返回说明文本；失败时返回空串。
    """
    if max_bytes is None:
        max_bytes = SCAN_JPEG_MAX_BYTES
    if not filepath or not os.path.exists(filepath):
        return ''
    if os.path.splitext(filepath)[1].lower() not in ('.jpg', '.jpeg'):
        return ''
    try:
        with Image.open(filepath) as im:
            img = im.convert('RGB')
        original = os.path.getsize(filepath)
        quality = 90
        buf = io.BytesIO()
        while quality >= 50:
            buf.seek(0)
            buf.truncate()
            img.save(buf, format='JPEG', quality=quality, optimize=True)
            if buf.tell() <= max_bytes:
                break
            quality -= 5
        if buf.tell() > max_bytes:
            scale = 0.85
            while scale >= 0.4:
                small = img.resize(
                    (int(img.width * scale), int(img.height * scale)),
                    PIL_LANCZOS)
                buf = io.BytesIO()
                small.save(buf, format='JPEG', quality=75, optimize=True)
                if buf.tell() <= max_bytes:
                    break
                scale -= 0.1
        with open(filepath, 'wb') as fh:
            fh.write(buf.getvalue())
        return '已压缩JPEG(%dKB→%dKB)' % (
            original // 1024, os.path.getsize(filepath) // 1024)
    except Exception as exc:
        print(f"[WARN] 内联压缩失败: {exc}")
        return ''


def _postprocess_scanned_file(filepath, scan_path=None, dpi=None, jpeg_quality=None):
    """对单张扫描结果执行：剔除空白页 + 裁剪灰底 + A4 校正。

    扫描结果保持原始方向（auto_rotate=False，不做转正/倾斜矫正），
    仅裁剪灰底、剔除空白页并校正为 A4。返回 (是否保留, 说明文本)。
    dpi/jpeg_quality 由用户在扫描页选择，分别决定 A4 输出像素与 JPEG 品质上限。
    """
    eff_dpi = dpi or SCAN_DPI
    if filepath and os.path.exists(filepath) and scan_image_utils is None:
        note = _inline_compress_scan(filepath)
        return True, note
    if scan_image_utils is None or not filepath or not os.path.exists(filepath):
        return True, ''
    try:
        res = scan_image_utils.process_scan_image(
            filepath, dpi=eff_dpi,
            compress_jpeg=True,
            jpeg_max_bytes=SCAN_JPEG_MAX_BYTES,
            auto_rotate=False,   # 保持原始方向，不做自动转正/倾斜矫正
            auto_landscape=True,  # 按原始宽高比决定 A4 横竖版
            jpeg_quality=jpeg_quality)
        if res.get('blank') and res.get('success') is False:
            # 空白页且未写出：删除原文件
            try:
                os.remove(filepath)
            except OSError:
                pass
            return False, res.get('message', '空白页已剔除')
        if not res.get('success'):
            print(f"[WARN] 扫描后处理未成功: {res.get('message')}")
            return True, ''
        return True, res.get('message', '')
    except Exception as e:
        print(f"[WARN] 扫描后处理异常: {e}")
        return True, ''


# WIA 文档处理属性常量（见 wiadef.h / WIA_IPS_DOCUMENT_HANDLING_SELECT）
_WIA_DOCUMENT_HANDLING_SELECT = 3088
_WIA_DPS_PAGES = 3096  # WIA_DPS_PAGES：一次扫描作业采集的页数；0=连续到无纸
_WIA_FEEDER = 0x01
_WIA_FLATBED = 0x02
_WIA_DUPLEX = 0x04
_WIA_FRONT_FIRST = 0x08
_WIA_BACK_FIRST = 0x10
_WIA_FRONT_ONLY = 0x20
_WIA_BACK_ONLY = 0x40


def _get_wia_property(target, property_id=None, name_keywords=None):
    """从 WIA 设备/扫描项中查找属性。

    重要：当调用方给出 property_id 时，必须严格按 PropertyID 匹配，绝不能用
    名称关键词抢先命中别的属性。M3260 同时存在 3086/3087/3088 三个名字都含
    "Document Handling" 的属性，旧实现先按名称匹配会返回 3086，导致把双面
    设置写到错误属性上（3088 始终不变），这正是双面失效的深层原因之一。
    """
    if target is None:
        return None
    keywords = tuple(k.lower() for k in (name_keywords or ()))
    try:
        props = list(target.Properties)
    except Exception:
        return None

    # 第一轮：严格按 PropertyID 精确匹配（给出 ID 时只认 ID）
    if property_id is not None:
        for prop in props:
            try:
                if getattr(prop, 'PropertyID', None) == property_id:
                    return prop
            except Exception:
                continue
        return None

    # 第二轮：仅在未给出 ID 时按名称关键词匹配
    for prop in props:
        try:
            name = str(getattr(prop, 'Name', '') or '').lower()
            if keywords and any(k in name for k in keywords):
                return prop
        except Exception:
            continue
    return None


def _get_wia_item_name(item):
    """读取扫描项名称，辅助识别 ADF/Feeder 项。"""
    prop = _get_wia_property(item, property_id=4098, name_keywords=('item name',))
    if prop is None:
        return ''
    try:
        return str(prop.Value or '')
    except Exception:
        return ''


def _select_wia_scan_item(device, duplex=True):
    """优先选择 ADF/Feeder 扫描项；返回 (item, 是否为送纸器项)。

    双面扫描必须走 ADF。多数多功能一体机同时暴露平板项与送纸器项，
    Items(1) 往往是平板，直接 Transfer 只会得到单面。

    注意（WinMage M3260 实测）：部分一体机只有 1 个名为 "Scan" 的扫描项，
    文档处理属性 3088/3096 全挂在 Device(Root) 上而非扫描项上。
    此时不能因扫描项缺少 3088 就判定为平板，否则双面会被错误降级。
    """
    # 先探测设备级文档处理能力：有 FEEDER 即可视为支持 ADF
    device_feeder_capable = False
    try:
        cap_prop = _get_wia_property(
            device, property_id=3086,
            name_keywords=('document handling capabilities',))
        if cap_prop is not None:
            device_feeder_capable = bool(int(cap_prop.Value) & _WIA_FEEDER)
    except Exception:
        pass
    try:
        sel_prop = _get_wia_property(
            device, property_id=_WIA_DOCUMENT_HANDLING_SELECT,
            name_keywords=('document handling',))
        if sel_prop is not None:
            device_feeder_capable = True
    except Exception:
        pass

    try:
        items = device.Items
        count = int(items.Count)
    except Exception:
        try:
            return device.Items(1), device_feeder_capable
        except Exception:
            return None, False

    candidates = []
    feeder_keywords = ('feeder', 'adf', '送纸', '进纸', '自动进稿')
    flatbed_keywords = ('flatbed', 'platen', '平板')

    for index in range(1, count + 1):
        try:
            item = items(index)
        except Exception:
            continue

        has_handling = _get_wia_property(
            item,
            property_id=_WIA_DOCUMENT_HANDLING_SELECT,
            name_keywords=('document handling', 'documenthandling'),
        ) is not None
        item_name = _get_wia_item_name(item)
        lower_name = item_name.lower()
        has_feeder_kw = any(k in lower_name for k in feeder_keywords)
        is_feeder = has_feeder_kw or has_handling or (
            device_feeder_capable and not any(k in lower_name for k in flatbed_keywords))
        is_flatbed = any(k in lower_name for k in flatbed_keywords)

        score = 0
        if has_handling:
            score += 20
        if has_feeder_kw:
            score += 15
        # 设备级具备 ADF 能力，且扫描项未明确标注平板 → 视作送纸器项
        if device_feeder_capable and not is_flatbed:
            score += 18
        if is_flatbed:
            score -= 10
        if duplex and is_feeder:
            score += 5
        candidates.append((score, index, item, is_feeder, item_name))

    if not candidates:
        try:
            return device.Items(1), device_feeder_capable
        except Exception:
            return None, False

    candidates.sort(key=lambda x: x[0], reverse=True)
    _, _, item, is_feeder, item_name = candidates[0]
    debug_log(f"WIA扫描项: {item_name or '未命名'}，送纸器={is_feeder}，"
              f"设备支持ADF={device_feeder_capable}")
    return item, is_feeder


def _configure_wia_duplex(device, item, duplex):
    """在 WIA 设备/扫描项上配置单双面（针对 WinMage M3260 实测修正）。

    诊断日志关键事实（scan_wia_diag.log）：
      - M3260 硬件能力 3086 = FEEDER|DUPLEX，支持硬件双面 ADF；
      - 文档处理属性 3088 / 页数属性 3096 只挂在 Device(Root)，扫描项上没有；
      - 原实现把 3088 写成 FEEDER|DUPLEX|FRONT_FIRST(1|4|8=13)，
        其中 FRONT_FIRST(0x08) 不被该驱动接受，导致写入失败；
      - 且驱动 Pages(3096) 默认为 1，一次只扫 1 页，第二页直接报"送纸机无纸"。

    正确做法：
      - 3088 双面只写 FEEDER|DUPLEX(=5)，不写 FRONT_FIRST；
      - 3096 双面设为 0（连续到送纸器无纸），驱动不接受 0 时回退为 2；
      - 单面 3088 写 FEEDER(=1)，3096 写 1。
    """
    configured = []
    if duplex is None:
        duplex = SCAN_DUPLEX_DEFAULT

    # 设备级属性优先（M3260 的真实位置）；扫描项作为兼容兜底
    targets = []
    if device is not None:
        targets.append(('device', device))
    if item is not None:
        targets.append(('item', item))

    for label, target in targets:
        prop = _get_wia_property(
            target,
            property_id=_WIA_DOCUMENT_HANDLING_SELECT,
            name_keywords=('document handling', 'documenthandling'),
        )
        if prop is None:
            continue

        try:
            current = int(prop.Value)
        except Exception:
            current = 0

        # 双面只置 FEEDER|DUPLEX=5；FRONT_FIRST 会触发该驱动拒绝写入
        value = (_WIA_FEEDER | _WIA_DUPLEX) if duplex else _WIA_FEEDER
        write_ok = False
        try:
            prop.Value = value
            write_ok = True
        except Exception as exc:
            # 某些驱动只对特定组合开放写入；逐一尝试更保守的组合
            for fallback in ([_WIA_FEEDER | _WIA_DUPLEX, _WIA_DUPLEX, _WIA_FEEDER]
                             if duplex else [_WIA_FEEDER, _WIA_FLATBED]):
                if fallback == value:
                    continue
                try:
                    prop.Value = fallback
                    value = fallback
                    write_ok = True
                    break
                except Exception:
                    continue
            if not write_ok:
                print(f"WIA {label} 文档处理属性写入失败: {exc}")

        try:
            current_now = int(prop.Value)
        except Exception:
            current_now = None
        if write_ok:
            configured.append(label)
            debug_log(f"WIA {label} 文档处理设置: {current} -> {current_now} "
                      f"({'双面' if duplex else '单面'})")
        elif duplex and current_now is not None and (current_now & _WIA_DUPLEX):
            configured.append(label + '(驱动已配双面)')
            debug_log(f"WIA {label} 属性只读，但驱动当前值={current_now} 已启用双面")
        else:
            debug_log(f"WIA {label} 双面设置未生效，当前值={current_now}，"
                      f"仍尝试连续Transfer采集正反面")

        # 重要（M3260 实测）：不要改动 Pages(3096)！
        # 该驱动 Pages 默认=1，写 0 或 2 都能"成功"写入，但随后 Transfer 必抛
        # E_INVALIDARG(0x80070057 参数错误)，一张图都出不来（见 scan_debug-2/3.log）。
        # 双面靠 3088=DUPLEX 标志 + 连续 Transfer 实现，Pages 保持驱动默认即可。
        # 单面模式同样不动 Pages，避免触发同类参数错误。
        pages_prop = _get_wia_property(target, property_id=_WIA_DPS_PAGES)
        if pages_prop is not None:
            try:
                pages_now = int(pages_prop.Value)
            except Exception:
                pages_now = None
            debug_log(f"WIA {label} Pages(3096)保持驱动默认: {pages_now}（不改写，避免参数错误）")
    return configured


def _image_fingerprint(filepath):
    """计算图像内容指纹，用于识别平板重复扫描的同一页。"""
    try:
        with Image.open(filepath) as im:
            gray = im.convert('L')
            gray.thumbnail((64, 64))
            return hashlib.md5(gray.tobytes()).hexdigest()
    except Exception:
        return None


def _transfer_wia_images(item, duplex, feeder_selected, scan_path,
                         scan_format, dpi, timestamp, page_callback=None,
                         batch_name=None):
    """执行一次或多次 WIA Transfer，返回保存后的文件路径列表。

    双面扫描不依赖驱动是否暴露送纸器属性：部分一体机（如 HP M3260）在
    Windows 扫描配置文件中已设定双面，但 WIA 属性为只读，程序无法改写。
    因此选择双面时一律连续 Transfer，靠内容指纹去重处理平板重复扫描。

    page_callback(filepath, page_index) 可选：每页保存后同步调用，用于异步
    场景下"每扫完一张就立即处理后处理并让前端可见"。回调不改变 Transfer
    循环与返回结果，仅在保存后多一次通知。
    """
    if item is None:
        return []

    ext = (scan_format or SCAN_FORMAT_DEFAULT).lower()
    if ext == 'jpeg':
        ext = 'jpg'

    # 双面强制多页采集；单面仍只取一页
    multi_page = bool(duplex)
    max_pages = SCAN_DUPLEX_MAX_PAGES if multi_page else 1
    saved_paths = []
    last_fingerprint = None
    session_id = timestamp  # 与文件名一致，便于跨页关联
    scan_event('TRANSFER_BEGIN', pages_total=max_pages,
               session=session_id, mode=('双面' if multi_page else '单面'),
               feeder=('ADF' if feeder_selected else '平板'),
               fmt=ext, dpi=dpi, reason='开始批量Transfer')

    for page_index in range(1, max_pages + 1):
        feeder_status = _read_feeder_status(None, item)
        scan_event('PAGE_TRANSFER_START', page=page_index,
                   pages_done=len(saved_paths), pages_total=max_pages,
                   feeder=feeder_status, session=session_id,
                   reason='发起第%d页Transfer' % page_index)
        try:
            image = item.Transfer()
        except Exception as exc:
            # 关键：区分"无纸正常结束"与"卡纸/异常终止"；记录结束瞬间剩余纸状态
            feeder_end = _read_feeder_status(None, item)
            err_kind, is_abnormal = _classify_wia_error(exc)
            if not saved_paths:
                scan_event('TRANSFER_ERROR', page=page_index, pages_done=0,
                           feeder=feeder_end, session=session_id,
                           reason='首页即失败(%s)' % err_kind, error=str(exc))
                raise
            event_name = 'TRANSFER_ABNORMAL' if is_abnormal else 'TRANSFER_END'
            if err_kind == 'PAPER_JAM':
                reason_text = ('卡纸！扫描仪内可能仍有纸张未处理完（已取%d页）'
                               % len(saved_paths))
            elif err_kind == 'NO_PAPER':
                reason_text = '无纸，正常结束（已取%d页）' % len(saved_paths)
            else:
                reason_text = 'Transfer异常终止(%s)，可能仍有纸张（已取%d页）' % (
                    err_kind, len(saved_paths))
            scan_event(event_name, page=page_index, pages_done=len(saved_paths),
                       pages_total=max_pages, feeder=feeder_end, session=session_id,
                       reason=reason_text, error=str(exc))
            debug_log(f"WIA传输结束，第{page_index}页无更多页面: {exc}")
            break
        if image is None:
            feeder_end = _read_feeder_status(None, item)
            if not saved_paths:
                scan_event('TRANSFER_ERROR', page=page_index, pages_done=0,
                           feeder=feeder_end, session=session_id,
                           reason='Transfer返回None', error='image is None')
                raise RuntimeError('WIA Transfer 未返回图像')
            scan_event('TRANSFER_END', page=page_index, pages_done=len(saved_paths),
                       feeder=feeder_end, session=session_id,
                       reason='Transfer返回None', error='image is None')
            break

        # 文件名统一为「批次名_序号」：默认 scan_YYYYMMDD_001，
        # 自定义批次名如「合同」则 合同_001。单页也带序号，便于分组批量下载。
        prefix = batch_name or ('scan_' + str(timestamp).split('_')[0])
        filename = f"{prefix}_{page_index:03d}.{ext}"
        filepath = os.path.join(scan_path, filename)
        image.SaveFile(filepath)

        # 指纹去重仅用于平板：平板第二次 Transfer 会返回同一张图。
        # ADF(送纸器)双面时正反面内容可能相同（如两张相同的纸），
        # 不能据此丢弃，否则双面会被误删成单面。ADF 靠驱动"无纸"异常结束。
        # 性能：_image_fingerprint 需重新打开刚保存的 BMP(约8MB)、转灰度、缩略、算MD5，
        # 每页固定开销明显。ADF 模式完全用不到指纹，跳过以消除每页停顿。
        if not feeder_selected:
            fingerprint = _image_fingerprint(filepath)
            if fingerprint is not None and fingerprint == last_fingerprint:
                debug_log(f"WIA第{page_index}页与上一页内容相同，判定平板重复扫描，已丢弃")
                scan_event('PAGE_ABORTED', page=page_index, pages_done=len(saved_paths),
                           feeder=feeder_status, session=session_id,
                           reason='平板重复内容(与上一页指纹相同)', file=filename)
                try:
                    os.remove(filepath)
                except OSError:
                    pass
                try:
                    image = None
                except Exception:
                    pass
                break
            last_fingerprint = fingerprint

        saved_paths.append(filepath)
        debug_log(f"WIA采集完成: {filename}")
        scan_event('PAGE_SAVED', page=page_index, pages_done=len(saved_paths),
                   pages_total=max_pages, feeder=feeder_status, session=session_id,
                   reason='Transfer图像已保存', file=filename,
                   bytes=os.path.getsize(filepath) if os.path.exists(filepath) else 0)
        # 异步回调：每页保存后立即通知外部（后处理 + 前端可见 + 进度更新）
        if page_callback:
            try:
                page_callback(filepath, page_index)
            except Exception as _cb_exc:
                debug_log(f"[WARN] 页面回调异常(不影响扫描): {_cb_exc}")
        try:
            image = None
        except Exception:
            pass

        if not multi_page:
            scan_event('TRANSFER_END', page=page_index, pages_done=len(saved_paths),
                       feeder=_read_feeder_status(None, item), session=session_id,
                       reason='单面扫描完成(仅取1页)')
            break

    else:
        # for 循环未被 break 打断 = 达到 max_pages 上限。
        # 这正是"扫描中途停止但送纸器仍有剩余纸"的典型场景，必须显式告警。
        feeder_end = _read_feeder_status(None, item)
        scan_event('TRANSFER_LIMIT_REACHED', pages_done=len(saved_paths),
                   pages_total=max_pages, feeder=feeder_end, session=session_id,
                   reason=('达到单批最大页数上限%d页，可能仍有剩余纸张未扫描' % max_pages))

    return saved_paths


def _postprocess_scanned_files(filepaths, scan_path=None, dpi=None, jpeg_quality=None):
    """批量执行扫描后处理，返回 (保留文件列表, 说明文本)。"""
    kept, notes = [], []
    for path in filepaths or []:
        keep, note = _postprocess_scanned_file(path, scan_path, dpi=dpi, jpeg_quality=jpeg_quality)
        if keep:
            kept.append(path)
        if note:
            notes.append(note)
    return kept, '；'.join(n for n in notes if n)


def _scan_success_message(paths, note=''):
    """统一扫描成功提示，兼容单页与多页。"""
    paths = list(paths or [])
    if not paths:
        return '扫描成功，但未生成文件'
    names = [os.path.basename(p) for p in paths]
    if len(names) == 1:
        message = f"扫描成功！文件已保存到: {names[0]}"
    else:
        message = f"扫描成功！共保存{len(names)}个文件: {', '.join(names)}"
    if note:
        message += f"；{note}"
    return message


def start_scan_silent(scanner_id, scanner_name, scan_format=SCAN_FORMAT_DEFAULT, scan_path=None,
                      duplex=None, dpi=None, task_id=None, page_callback=None, scheme='auto',
                      batch_name=None, jpeg_quality=None):
    """扫描功能 - 全程静默扫描，不打开任何窗口或文件夹。

    duplex: True=双面(默认)，False=单面
    dpi:    扫描/输出分辨率，决定 A4 输出像素尺寸，默认 SCAN_DPI
    task_id/page_callback: 异步进度支持。task_id 用于更新 SCAN_TASKS；
        page_callback 在每页保存后立即调用（后处理+前端可见）。
    scheme: 扫描方案。auto=自动依次尝试(默认，保持原行为)；
        wia=仅WIA静默扫描；scanimage=仅SANE scanimage；vbs=仅VBS兼容方案。
        用于换电脑/扫描仪时手动切换兼容方案。
    """
    import subprocess
    import datetime
    import time
    import threading
    import winreg

    if duplex is None:
        duplex = SCAN_DUPLEX_DEFAULT
    if dpi is None:
        dpi = SCAN_DPI
    if not batch_name:
        batch_name = _default_batch_name()
    if jpeg_quality is None:
        jpeg_quality = 85
    # 扫描方案开关：auto 保持原有"WIA→重试→scanimage/VBS"顺序兜底
    scheme = (scheme or 'auto').lower()
    _scheme_map = {
        'auto':      {'wia': True, 'scanimage': True, 'vbs': True},
        'wia':       {'wia': True, 'scanimage': False, 'vbs': False},
        'scanimage': {'wia': False, 'scanimage': True, 'vbs': False},
        'vbs':       {'wia': False, 'scanimage': False, 'vbs': True},
    }
    allow = _scheme_map.get(scheme, _scheme_map['auto'])
    allow_wia, allow_scanimage, allow_vbs = allow['wia'], allow['scanimage'], allow['vbs']
    scan_event('SCHEME_SELECTED', reason='扫描方案选择', scheme=scheme,
               allow_wia=allow_wia, allow_scanimage=allow_scanimage, allow_vbs=allow_vbs)

    try:
        print(f"启动扫描: {scanner_name} ({scanner_id}), 双面={duplex}, DPI={dpi}, 方案={scheme}")
        scan_event('SCAN_START', pages_total=(SCAN_DUPLEX_MAX_PAGES if duplex else 1),
                   session=datetime.datetime.now().strftime('%Y%m%d_%H%M%S_%f')[:-3],
                   scanner=scanner_name, scanner_id=scanner_id,
                   duplex=duplex, dpi=dpi, fmt=scan_format,
                   client=DEVICE_STATUS.get('scan_client', ''),
                   reason='收到扫描请求')

        if scan_path is None:
            # 创建扫描文件专用目录 - 统一使用PathManager管理
            scan_path = path_manager.get_scan_dir()
            if not os.path.exists(scan_path):
                os.makedirs(scan_path)
        
        # 获取开始时扫描目录中的文件
        try:
            initial_files = set(os.listdir(scan_path)) if os.path.exists(scan_path) else set()
        except:
            initial_files = set()
        
        # 保存和禁用自动打开文件夹的功能
        original_auto_open = None
        
        def disable_auto_open_folder():
            """禁用Windows自动打开扫描完成后的文件夹"""
            try:
                key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE,
                                    r"SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\AutoplayHandlers",
                                    0, winreg.KEY_READ)
                winreg.CloseKey(key)
                
                # 禁用USB设备自动运行
                try:
                    key = winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                                        r"Software\Microsoft\Windows\CurrentVersion\Policies\Explorer",
                                        0, winreg.KEY_WRITE)
                    original_auto_open = winreg.QueryValueEx(key, 'NoDriveTypeAutorun')[0]
                    winreg.SetValueEx(key, 'NoDriveTypeAutorun', 0, winreg.REG_DWORD, 255)
                    winreg.CloseKey(key)
                except:
                    pass
            except Exception as e:
                print(f"禁用自动打开失败: {e}")
        
        def restore_auto_open_folder():
            """恢复自动打开文件夹功能"""
            try:
                if original_auto_open is not None:
                    key = winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                                        r"Software\Microsoft\Windows\CurrentVersion\Policies\Explorer",
                                        0, winreg.KEY_WRITE)
                    winreg.SetValueEx(key, 'NoDriveTypeAutorun', 0, winreg.REG_DWORD, original_auto_open)
                    winreg.CloseKey(key)
            except:
                pass
        
        disable_auto_open_folder()
        print("正在进行静默扫描，请在扫描仪上操作...")
        
        try:
            # 方案1: 使用WIA COM对象进行直接的静默扫描（无窗口）
            def silent_wia_scan():
                if not allow_wia:
                    scan_event('SCHEME_SKIP', reason='当前方案未启用WIA，跳过', scheme=scheme)
                    return False, None
                device_manager = None
                device = None
                item = None
                image = None
                try:
                    import win32com.client
                    import ctypes
                    import gc
                    
                    # 初始化COM环境
                    try:
                        ctypes.windll.ole32.CoInitialize(None)
                    except:
                        pass
                    
                    try:
                        # 初始化WIA设备管理器
                        device_manager = win32com.client.Dispatch("WIA.DeviceManager")
                        devices = device_manager.DeviceInfos
                        
                        if len(devices) > 0:
                            # 使用第一个扫描仪设备
                            device_info = devices(1)
                            device = device_info.Connect()
                            
                            # 选择扫描项：双面必须走ADF/Feeder，不能固定用Items(1)
                            item, feeder_selected = _select_wia_scan_item(device, duplex)
                            if item is None:
                                raise RuntimeError('未找到可扫描的WIA项目')
                            scanner_item = item

                            scan_event('SESSION_BEGIN', pages_total=(
                                SCAN_DUPLEX_MAX_PAGES if duplex else 1),
                                feeder=_read_feeder_status(device, item),
                                session=datetime.datetime.now().strftime('%Y%m%d_%H%M%S_%f')[:-3],
                                scanner=scanner_name, duplex=duplex, dpi=dpi,
                                reason='WIA设备已连接并开始静默扫描')

                            # 配置扫描设置（颜色、分辨率等）
                            # 注意：M3260 的分辨率属性是 LIST 类型(SubType=2)，
                            # 若驱动不支持 200 而强写，会触发 E_INVALIDARG(0x80070057)
                            # "参数错误"导致后续 Transfer 全部失败。因此仅在写入成功时
                            # 才采用目标 dpi，失败则保留驱动默认值并打印提示。
                            def _try_set_prop(target_prop, wanted, label):
                                try:
                                    original = target_prop.Value
                                except Exception:
                                    original = None
                                try:
                                    target_prop.Value = wanted
                                    actual = target_prop.Value
                                    if int(actual) != int(wanted):
                                        debug_log(f"WIA {label}: 目标{wanted}不被接受，"
                                                  f"实际={actual}（使用驱动值）")
                                    else:
                                        debug_log(f"WIA {label}: {original} -> {actual}")
                                except Exception as exc:
                                    debug_log(f"WIA {label}写入{wanted}失败({exc})，"
                                              f"保留驱动值={original}")

                            for prop in scanner_item.Properties:
                                if prop.Name in ('Horizontal Resolution',
                                                 'Vertical Resolution'):
                                    _try_set_prop(prop, dpi, prop.Name)
                                elif prop.Name == 'Color Mode':
                                    try:
                                        prop.Value = 1  # 彩色
                                    except Exception:
                                        pass

                            # 配置单/双面：WIA_IPS_DOCUMENT_HANDLING_SELECT(3088)
                            configured = _configure_wia_duplex(device, item, duplex)
                            if duplex and not configured:
                                print('[INFO] 驱动双面属性不可写，已按连续Transfer方式采集正反面；'
                                      '如需驱动级双面，请在扫描仪配置文件中设为双面')

                            # 执行扫描；双面ADF时连续Transfer正反面
                            timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:-3]
                            try:
                                result_path = _transfer_wia_images(
                                    scanner_item, duplex, feeder_selected,
                                    scan_path, scan_format, dpi, timestamp,
                                    page_callback=page_callback,
                                    batch_name=batch_name)
                            except Exception as _transfer_exc:
                                # 部分驱动（如 M3260）不接受 Pages=2，Transfer 会抛
                                # E_INVALIDARG(0x80070057)。降级：把 Pages 设回 1，
                                # 保留 3088=DUPLEX 标志后重试，至少保证能出图。
                                # win32com 的 com_error：args = (hr_disp, '发生意外。',
                                #   (scode, source, desc, helpfile, helpid, hr_real), None)
                                # 真实错误码在 args[2][5]，args[0] 只是 DISP_E_EXCEPTION。
                                def _extract_hr(exc):
                                    codes = []
                                    try:
                                        codes.append(exc.args[0])
                                    except Exception:
                                        pass
                                    try:
                                        inner = exc.args[2]
                                        if isinstance(inner, (tuple, list)):
                                            codes.extend([v for v in inner if isinstance(v, int)])
                                    except Exception:
                                        pass
                                    return codes

                                _codes = _extract_hr(_transfer_exc)
                                _is_param_error = (-2147024809 in _codes or
                                                   0x80070057 in _codes)
                                if duplex and _is_param_error:
                                    print(f"WIA双面Transfer参数错误(码={_codes})，"
                                          f"自动降级：关闭双面标志、恢复单页后重试...")
                                    # 降级：把 3088 改回仅 FEEDER（关闭 DUPLEX），
                                    # 避免驱动双面模式与 Pages 组合触发参数错误。
                                    _sp = _get_wia_property(
                                        device, property_id=_WIA_DOCUMENT_HANDLING_SELECT)
                                    if _sp is not None:
                                        try:
                                            _sp.Value = _WIA_FEEDER
                                            print("WIA device 3088降级为仅FEEDER(关闭双面)")
                                        except Exception as _e:
                                            print(f"WIA 3088降级写入失败: {_e}")
                                    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:-3]
                                    result_path = _transfer_wia_images(
                                        scanner_item, False, feeder_selected,
                                        scan_path, scan_format, dpi, timestamp,
                                        page_callback=page_callback,
                                        batch_name=batch_name)
                                else:
                                    raise

                            debug_log(f"WIA静默扫描完成: 共{len(result_path)}页")
                            
                            # 立即释放COM对象，不与其他用户冲突
                            try:
                                if image is not None:
                                    image = None
                                if item is not None:
                                    item = None
                                if scanner_item is not None:
                                    scanner_item = None
                                if device_info is not None:
                                    device_info = None
                                if device is not None:
                                    device = None
                                if device_manager is not None:
                                    device_manager = None
                                gc.collect()
                            except:
                                pass
                            
                            # 释放COM环境
                            try:
                                ctypes.windll.ole32.CoUninitialize()
                            except:
                                pass
                            
                            return True, result_path
                    finally:
                        # 最终安全检查：确保所有对象都被释放
                        try:
                            if image is not None:
                                image = None
                            if item is not None:
                                item = None
                            if device is not None:
                                device = None
                            if device_manager is not None:
                                device_manager = None
                        except:
                            pass
                        
                        # 释放COM环境
                        try:
                            ctypes.windll.ole32.CoUninitialize()
                        except:
                            pass

                    # 未找到WIA设备时显式返回，避免隐式返回None导致外层解包崩溃
                    return False, None

                except Exception as e:
                    print(f"WIA扫描失败: {e}")
                    scan_event('SESSION_ERROR', reason='WIA静默扫描异常',
                               error=str(e), pages_done=0)
                    return False, None
            
            # 尝试WIA静默扫描
            success, result = silent_wia_scan()
            if success and result:
                paths = result if isinstance(result, (list, tuple)) else [result]
                if page_callback:
                    # 异步模式：每页已在 callback 中后处理并更新进度，此处跳过批量后处理
                    kept_paths = [p for p in paths if p and os.path.exists(p)]
                    note = ''
                else:
                    kept_paths, note = _postprocess_scanned_files(paths, scan_path, dpi=dpi, jpeg_quality=jpeg_quality)
                if not kept_paths:
                    return True, '空白页，已自动剔除'
                for kept_path in kept_paths:
                    debug_log(f"扫描完成: {os.path.basename(kept_path)} "
                              f"({os.path.getsize(kept_path)} 字节)")
                debug_log("设备已释放")
                import sys
                sys.stdout.flush()
                restore_auto_open_folder()
                scan_event('SESSION_END', pages_done=len(kept_paths),
                           pages_total=(SCAN_DUPLEX_MAX_PAGES if duplex else 1),
                           reason='扫描成功完成', files=','.join(
                               os.path.basename(p) for p in kept_paths))
                return True, _scan_success_message(kept_paths, note)
            
            # 如果WIA扫描失败，检查是否是设备被锁定导致的
            print("WIA直接扫描未成功，尝试强制释放设备...")
            force_release_wia_device()
            import time
            time.sleep(2)  # 等待设备释放
            
            # 再次尝试WIA静默扫描
            print("重新尝试WIA扫描...")
            success, result = silent_wia_scan()
            if success and result:
                paths = result if isinstance(result, (list, tuple)) else [result]
                if page_callback:
                    # 异步模式：每页已在 callback 中后处理并更新进度，此处跳过批量后处理
                    kept_paths = [p for p in paths if p and os.path.exists(p)]
                    note = ''
                else:
                    kept_paths, note = _postprocess_scanned_files(paths, scan_path, dpi=dpi, jpeg_quality=jpeg_quality)
                if not kept_paths:
                    return True, '空白页，已自动剔除'
                for kept_path in kept_paths:
                    debug_log(f"扫描完成: {os.path.basename(kept_path)} "
                              f"({os.path.getsize(kept_path)} 字节)")
                debug_log("释放后扫描成功")
                import sys
                sys.stdout.flush()
                restore_auto_open_folder()
                scan_event('SESSION_END', pages_done=len(kept_paths),
                           pages_total=(SCAN_DUPLEX_MAX_PAGES if duplex else 1),
                           reason='扫描成功完成', files=','.join(
                               os.path.basename(p) for p in kept_paths))
                return True, _scan_success_message(kept_paths, note)
            
            # 方案3: 使用scanimage命令行工具进行静默扫描（如果已安装）或使用更简单的WIA方法
            print("使用静默扫描命令...")
            vbs_success = False
            
            try:
                # 生成扫描文件名（双面兜底路径会生成 _F/_B 两个文件）
                timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:-3]
                scan_prefix = f"scan_{timestamp}"
                scan_filename = f"{scan_prefix}.jpg"
                scan_filepath = os.path.join(scan_path, scan_filename)
                scan_filepath_front = os.path.join(scan_path, f"{scan_prefix}_F.jpg")
                scan_filepath_back = os.path.join(scan_path, f"{scan_prefix}_B.jpg")
                
                # 尝试方案A: 使用scanimage（SANE - 如果已安装）
                if not allow_scanimage:
                    scan_event('SCHEME_SKIP', reason='当前方案未启用scanimage，跳过', scheme=scheme)
                try:
                    if not allow_scanimage:
                        raise FileNotFoundError('scanimage disabled by scheme')
                    scanimage_cmd = ['scanimage', '--scan-mode', 'Color', '--resolution', str(dpi)]
                    if duplex:
                        scanimage_cmd.append('--duplex')
                    scanimage_cmd += ['-o', scan_filepath]
                    result = subprocess.run(scanimage_cmd,
                                          capture_output=True,
                                          creationflags=subprocess.CREATE_NO_WINDOW,
                                          timeout=60)
                    if result.returncode == 0 and os.path.exists(scan_filepath):
                        keep, note = _postprocess_scanned_file(scan_filepath, scan_path,
                                                               dpi=dpi, jpeg_quality=jpeg_quality)
                        if not keep:
                            return True, '空白页，已自动剔除'
                        print(f"scanimage扫描成功: {scan_filename}")
                        restore_auto_open_folder()
                        return True, f"扫描成功！文件已保存到: {scan_filename}"
                except:
                    pass
                
                # 方案B: 使用Windows WIA COM自动化 - 改进版本（移除类型检查）
                duplex_vbs_value = 1 if duplex else 0
                vbs_script = f"""
Dim objScanner, objDevice, objItem, objImage, objDeviceInfo, fso
Dim deviceCount, i, objProp, objCandidate, hasHandling
Dim scanIdx, maxTransfers, savePath, curValue, baseValue, newValue
On Error Resume Next

Set fso = CreateObject("Scripting.FileSystemObject")
If fso.FileExists("{scan_filepath_front}") Then
    fso.DeleteFile("{scan_filepath_front}")
End If
If fso.FileExists("{scan_filepath_back}") Then
    fso.DeleteFile("{scan_filepath_back}")
End If
If fso.FileExists("{scan_filepath}") Then
    fso.DeleteFile("{scan_filepath}")
End If

Set objScanner = CreateObject("WIA.DeviceManager")
If Err.Number <> 0 Then
    WScript.Echo "Error 1: Cannot create WIA.DeviceManager - " & Err.Description
    WScript.Quit 1
End If

' 检查设备数量
deviceCount = objScanner.DeviceInfos.Count
If deviceCount = 0 Then
    WScript.Echo "Error 2: No device found"
    WScript.Quit 2
End If

WScript.Echo "Found " & deviceCount & " device(s)"

' 尝试找到可用设备（不检查类型）
Set objDevice = Nothing
For i = 1 To deviceCount
    Err.Clear
    Set objDeviceInfo = objScanner.DeviceInfos(i)
    WScript.Echo "Device " & i & ": " & objDeviceInfo.Name
    
    Set objDevice = objDeviceInfo.Connect()
    If Err.Number = 0 Then
        WScript.Echo "Successfully connected to device: " & objDeviceInfo.Name
        Exit For
    Else
        WScript.Echo "Failed to connect to device " & i & ": " & Err.Description
    End If
    Set objDevice = Nothing
Next

If objDevice Is Nothing Then
    WScript.Echo "Error 3: Cannot connect to any device"
    WScript.Quit 3
End If

' 获取扫描项：优先选择带 Document Handling Select 的送纸器项
Err.Clear
Set objItem = Nothing
For i = 1 To objDevice.Items.Count
    Err.Clear
    Set objCandidate = objDevice.Items(i)
    hasHandling = False
    For Each objProp In objCandidate.Properties
        If objProp.PropertyID = 3088 Then
            hasHandling = True
        End If
    Next
    If hasHandling Then
        Set objItem = objCandidate
        Exit For
    End If
    If objItem Is Nothing Then
        Set objItem = objCandidate
    End If
Next
If objItem Is Nothing Then
    WScript.Echo "Error 4: Cannot get device item: " & Err.Description
    WScript.Quit 4
End If

' 配置单双面：WIA_IPS_DOCUMENT_HANDLING_SELECT=3088, FEEDER=1, DUPLEX=4
For Each objProp In objItem.Properties
    If objProp.PropertyID = 3088 Then
        curValue = CLng(objProp.Value)
        baseValue = curValue And Not (1 Or 2 Or 4 Or 8 Or 16 Or 32 Or 64)
        If {duplex_vbs_value} = 1 Then
            newValue = baseValue Or 1 Or 4 Or 8
        Else
            newValue = baseValue Or 1 Or 32
        End If
        objProp.Value = newValue
        WScript.Echo "DocumentHandlingSelect: " & curValue & " -> " & newValue
    End If
Next
For Each objProp In objDevice.Properties
    If objProp.PropertyID = 3088 Then
        curValue = CLng(objProp.Value)
        baseValue = curValue And Not (1 Or 2 Or 4 Or 8 Or 16 Or 32 Or 64)
        If {duplex_vbs_value} = 1 Then
            newValue = baseValue Or 1 Or 4 Or 8
        Else
            newValue = baseValue Or 1 Or 32
        End If
        objProp.Value = newValue
        WScript.Echo "Device DocumentHandlingSelect: " & curValue & " -> " & newValue
    End If
Next
Err.Clear

' 执行扫描并保存：双面ADF连续Transfer正面和背面
maxTransfers = 1
If {duplex_vbs_value} = 1 Then
    maxTransfers = 2
End If
For scanIdx = 1 To maxTransfers
    Err.Clear
    Set objImage = objItem.Transfer()
    If Err.Number <> 0 Then
        If scanIdx = 1 Then
            WScript.Echo "Error 5: Scan transfer failed: " & Err.Description
            WScript.Quit 5
        Else
            WScript.Echo "Back side transfer ended: " & Err.Description
            Exit For
        End If
    End If

    If maxTransfers = 1 Then
        savePath = "{scan_filepath}"
    ElseIf scanIdx = 1 Then
        savePath = "{scan_filepath_front}"
    Else
        savePath = "{scan_filepath_back}"
    End If

    Err.Clear
    objImage.SaveFile savePath
    If Err.Number <> 0 Then
        WScript.Echo "Error 6: Cannot save file " & savePath & ": " & Err.Description
        Set objImage = Nothing
        Set objItem = Nothing
        Set objDevice = Nothing
        Set objDeviceInfo = Nothing
        Set objScanner = Nothing
        Set fso = Nothing
        WScript.Quit 6
    Else
        WScript.Echo "Scan success: " & savePath
    End If
    Set objImage = Nothing
Next
Err.Clear

' 立即清理COM对象引用，不与其他用户冲突
Set objImage = Nothing
Set objItem = Nothing
Set objDeviceInfo = Nothing
Set objDevice = Nothing
Set objScanner = Nothing
Set fso = Nothing

' 扫描完成，返回成功状态
WScript.Quit 0
"""
                
                # 写入临时VBS文件
                vbs_path = os.path.join(path_manager.app_dir, 'temp_scan.vbs')
                # 在Windows上，cscript更喜欢由于ANSI/GBK编码的脚本
                try:
                    with open(vbs_path, 'w', encoding='gbk', errors='ignore') as f:
                        f.write(vbs_script)
                except:
                    with open(vbs_path, 'w', encoding='utf-8') as f:
                        f.write(vbs_script)
                
                if not allow_vbs:
                    scan_event('SCHEME_SKIP', reason='当前方案未启用VBS，跳过', scheme=scheme)
                    raise RuntimeError('VBS disabled by scheme')
                print(f"执行VBS扫描脚本...")
                result = subprocess.run(['cscript.exe', '//Nologo', vbs_path],
                                      capture_output=True,
                                      creationflags=subprocess.CREATE_NO_WINDOW,
                                      timeout=60)
                
                # 获取输出信息
                def decode_output(output_bytes):
                    if not output_bytes: return ""
                    for enc in ['gbk', 'utf-8', 'utf-16']:
                        try:
                            return output_bytes.decode(enc).strip()
                        except:
                            continue
                    return output_bytes.decode('utf-8', errors='ignore').strip()

                stdout_str = decode_output(result.stdout)
                stderr_str = decode_output(result.stderr)
                
                if stdout_str:
                    print(f"VBS输出: {stdout_str}")
                if stderr_str:
                    print(f"VBS错误: {stderr_str}")
                
                print(f"VBS返回码: {result.returncode}")
                
                # 删除临时VBS文件
                try:
                    os.remove(vbs_path)
                except:
                    pass
                
                # 检查扫描文件是否生成（双面兜底路径可能生成 _F/_B 两个文件）
                time.sleep(1)
                generated = [
                    p for p in (scan_filepath_front, scan_filepath_back, scan_filepath)
                    if os.path.exists(p) and os.path.getsize(p) > 0
                ]
                if generated:
                    kept_paths, note = _postprocess_scanned_files(generated, scan_path, dpi=dpi, jpeg_quality=jpeg_quality)
                    if not kept_paths:
                        return True, '空白页，已自动剔除'
                    for kept_path in kept_paths:
                        print(f"VBS扫描成功: {os.path.basename(kept_path)} "
                              f"({os.path.getsize(kept_path)} 字节)")
                    restore_auto_open_folder()
                    scan_event('SESSION_END', pages_done=len(kept_paths),
                               pages_total=(SCAN_DUPLEX_MAX_PAGES if duplex else 1),
                               reason='VBS兜底扫描成功完成', files=','.join(
                                   os.path.basename(p) for p in kept_paths))
                    return True, _scan_success_message(kept_paths, note)
                else:
                    print("扫描未生成有效文件")
                    
            except subprocess.TimeoutExpired:
                print("扫描超时")
                scan_event('TIMEOUT', reason='VBS兜底扫描子进程超时',
                           pages_done=0)
            except Exception as e:
                print(f"扫描执行异常: {e}")
                scan_event('SESSION_ERROR', reason='VBS兜底扫描执行异常',
                           error=str(e), pages_done=0)
            
            # 扫描失败
            scan_event('SESSION_END', reason='所有扫描方案均失败', pages_done=0)
            restore_auto_open_folder()
            return False, "扫描执行失败。请确保扫描仪已连接。"
        
        except Exception as e:
            print(f"扫描异常: {e}")
            scan_event('SESSION_ERROR', reason='扫描流程异常(内层)', error=str(e))
            restore_auto_open_folder()
            return False, f"扫描异常: {str(e)}"
    
    except Exception as e:
        print(f"扫描功能异常: {e}")
        scan_event('SESSION_ERROR', reason='扫描功能异常(外层)', error=str(e))
        return False, f"扫描异常: {str(e)}"


# 网络多功能打印机发现已禁用 - 使用更稳定的扫描方案

 
# 获取本机局域网IP
def get_local_ip():
    """Ask Windows for the outgoing interface without sending data to the internet."""
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as sock:
            sock.connect(('192.0.2.1', 80))
            ip = sock.getsockname()[0]
            if not ip.startswith(('127.', '169.254.')):
                return ip
    except OSError:
        pass
    try:
        for ip in socket.gethostbyname_ex(socket.gethostname())[2]:
            if not ip.startswith(('127.', '169.254.')):
                return ip
    except OSError:
        pass
    return '127.0.0.1'


def get_current_ip_config():
    """Return the selected local address without guessing adapter settings."""
    current_ip = get_local_ip()
    if not current_ip or current_ip == '127.0.0.1':
        return {}
    return {'ip': current_ip, 'dhcp_enabled': None}
 
def detect_remote_desktop():
    """检测是否在远程桌面环境中运行"""
    try:
        # 方法1: 检查SESSIONNAME环境变量
        session_name = os.environ.get('SESSIONNAME', '')
        if session_name.startswith('RDP-Tcp'):
            return True
        
        # 方法2: 检查CLIENTNAME环境变量
        client_name = os.environ.get('CLIENTNAME', '')
        if client_name and client_name != os.environ.get('COMPUTERNAME', ''):
            return True
        
        # 方法3: 检查TS_SESSION_ID环境变量
        ts_session = os.environ.get('TS_SESSION_ID', '')
        if ts_session and ts_session != '0':
            return True
            
        # 方法4: 通过Windows API检查
        try:
            import ctypes
            from ctypes import wintypes
            
            # GetSystemMetrics(SM_REMOTESESSION)
            SM_REMOTESESSION = 0x1000
            user32 = ctypes.windll.user32
            is_remote = user32.GetSystemMetrics(SM_REMOTESESSION)
            if is_remote:
                return True
        except Exception:
            pass
            
        return False
    except Exception as e:
        print(f"检测远程桌面环境失败: {e}")
        return False

def set_autostart(enable=True):
    command = subprocess.list2cmdline(get_launch_command())
    key = r'Software\\Microsoft\\Windows\\CurrentVersion\\Run'
    name = 'PrintServerApp'
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key, 0, winreg.KEY_ALL_ACCESS) as regkey:
        if enable:
            winreg.SetValueEx(regkey, name, 0, winreg.REG_SZ, command)
        else:
            try:
                winreg.DeleteValue(regkey, name)
            except FileNotFoundError:
                pass
 
def get_autostart():
    key = r'Software\\Microsoft\\Windows\\CurrentVersion\\Run'
    name = 'PrintServerApp'
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key, 0, winreg.KEY_READ) as regkey:
            val, _ = winreg.QueryValueEx(regkey, name)
            return bool(val)
    except FileNotFoundError:
        return False
 
app = Flask(__name__, static_folder=None)
app.secret_key = secrets.token_bytes(32)
PORT_SETTINGS_TOKEN = secrets.token_hex(32)
LOG_SETTINGS_TOKEN = secrets.token_hex(32)
SHARED_FILES_TOKEN = secrets.token_hex(32)

# 配置静态文件路由 - 用于提供本地 Bootstrap 文件
@app.route('/static/<path:filename>')
def serve_static(filename):
    """提供静态文件服务 - Bootstrap CSS 和 JS"""
    import os
    from flask import send_file, abort
    
    # 安全文件名检查 - 防止路径遍历攻击
    if '..' in filename or filename.startswith('/'):
        abort(403)
    
    # 定义允许的静态文件类型
    allowed_files = {
        'bootstrap.min.css',
        'bootstrap.bundle.min.js'
    }
    
    if filename not in allowed_files:
        abort(403)
    
    # 获取文件的完整路径 - 使用路径管理器支持打包后的路径
    file_path = path_manager.get_resource_path(filename)
    
    # 验证文件存在
    if not os.path.exists(file_path):
        print(f"静态文件未找到: {file_path}")
        # 尝试备用路径 - 当前工作目录
        file_path = os.path.join(os.getcwd(), filename)
        if not os.path.exists(file_path):
            print(f"静态文件备用路径也未找到: {file_path}")
            abort(404)
    
    try:
        # 发送文件 - 带有适当的 MIME 类型
        response = None
        if filename.endswith('.css'):
            response = send_file(file_path, mimetype='text/css')
        elif filename.endswith('.js'):
            response = send_file(file_path, mimetype='application/javascript')
        else:
            response = send_file(file_path)
        
        # 添加缓存头
        if response:
            response.cache_control.max_age = 3600
        return response
    except Exception as e:
        print(f"静态文件服务错误 ({filename}): {e}")
        abort(500)

# Flask统一配置 - 所有Windows版本通用
def get_flask_config():
    """统一的Flask配置 - 所有Windows版本都使用相同配置"""
    return {
        'MAX_CONTENT_LENGTH': 100 * 1024 * 1024,      # 100MB 最大上传文件大小
        'PERMANENT_SESSION_LIFETIME': 3600,            # 1小时会话时长
        'TEMPLATES_AUTO_RELOAD': False,                # 禁用模板自动重载（生产环境）
        'JSON_AS_ASCII': False,                        # 允许 JSON 中的非 ASCII 字符
        'JSONIFY_PRETTYPRINT_REGULAR': False,          # JSON 响应不美化（减少体积）
        'SEND_FILE_MAX_AGE_DEFAULT': 300,              # 5分钟缓存静态文件
    }

app.config.update(get_flask_config())

# 兼容PyInstaller打包的路径处理
# 使用路径管理器配置文件夹和文件路径
UPLOAD_FOLDER = path_manager.get_upload_dir()
LOG_FILE = path_manager.get_log_path()
LOG_LOCK = threading.Lock()
path_manager.ensure_data_dirs()


def log_file_write(line):
    """写入 print_log.txt：仅 DEBUG 模式落盘。

    正常模式（VERBOSE_LOG=False）完全不写任何日志文件，包括 print_log.txt。
    """
    if not VERBOSE_LOG:
        return
    try:
        with LOG_LOCK, open(LOG_FILE, 'a', encoding='utf-8') as f:
            f.write(line or '')
    except Exception:
        pass

# 添加请求后钩子，进行资源清理
@app.after_request
def after_request(response):
    """请求处理后的清理工作 - 优化内存管理"""
    try:
        # 优化请求计数管理
        if not hasattr(app, 'request_count'):
            app.request_count = 0
        app.request_count += 1
        
        # 降低垃圾回收频率，减少性能影响
        if app.request_count % 500 == 0:  # 从100改为500
            import gc
            collected = gc.collect()
            if collected > 0:
                print(f"内存清理: 回收了 {collected} 个对象")
            
            # 重置计数器防止溢出
            if app.request_count > 10000:
                app.request_count = 0
        
        # 优化响应头设置
        response.headers.update({
            'Cache-Control': 'no-cache, no-store, must-revalidate',
            'Pragma': 'no-cache',
            'Expires': '0',
            'X-Content-Type-Options': 'nosniff',
            'X-Frame-Options': 'DENY'
        })
        
        # 只在需要时关闭连接
        if request.method in ['POST', 'PUT', 'DELETE']:
            response.headers['Connection'] = 'close'
        
    except Exception as e:
        print(f"️ 请求后清理异常: {e}")
        
    return response

# 添加错误处理器
@app.errorhandler(500)
def internal_error(error):
    """内部服务器错误处理"""
    print(f"️ 内部服务器错误: {error}")
    return jsonify({
        'error': '服务器内部错误',
        'message': '请稍后重试，如果问题持续请重启服务'
    }), 500

@app.errorhandler(413)
def too_large(error):
    """请求实体过大错误处理"""
    return jsonify({
        'error': '文件过大',
        'message': '上传文件大小不能超过100MB'
    }), 413



# 健康检查端点，便于内网穿透监控
@app.route('/health', methods=['GET'])
def health():
    try:
        status = {
            'status': 'ok',
            'time': int(time.time()),
            'service_running': getattr(service_manager, 'service_running', False),
            'uptime': int(time.time() - service_manager.start_time) if getattr(service_manager, 'start_time', None) else 0
        }
        resp = jsonify(status)
        resp.headers['Access-Control-Allow-Origin'] = '*'
        return resp
    except Exception as e:
        return jsonify({'status': 'error', 'error': str(e)}), 500



# API: 列出扫描仪（JSON），便于远程调用与内网穿透场景
@app.route('/api/scanners', methods=['GET', 'OPTIONS'])
def api_list_scanners():
    """获取可用扫描仪列表 - 支持内网穿透跨域请求"""
    # 处理 CORS 预检请求
    if request.method == 'OPTIONS':
        resp = app.make_default_options_response()
        resp.headers['Access-Control-Allow-Origin'] = '*'
        resp.headers['Access-Control-Allow-Methods'] = 'GET, OPTIONS'
        resp.headers['Access-Control-Allow-Headers'] = 'Content-Type'
        resp.headers['Access-Control-Max-Age'] = '3600'
        return resp
    
    try:
        scanners = get_available_scanners()
        out = [{
            'name': str(s.get('name')),
            'id': str(s.get('id')),
            'type': str(s.get('type')),
            'available': bool(s.get('available', False))
        } for s in scanners]
        resp = jsonify({
            'status': 'success',
            'count': len(out),
            'scanners': out,
            'timestamp': int(time.time())
        })
        # 内网穿透支持：允许所有跨域请求
        resp.headers['Access-Control-Allow-Origin'] = '*'
        resp.headers['Access-Control-Allow-Methods'] = 'GET, OPTIONS'
        resp.headers['Access-Control-Allow-Headers'] = 'Content-Type'
        resp.headers['Cache-Control'] = 'no-cache, no-store, must-revalidate'
        return resp
    except Exception as e:
        return jsonify({
            'status': 'error',
            'error': '扫描仪列表获取失败',
            'detail': str(e)
        }), 500


# API: 强制释放被锁定的扫描仪设备
@app.route('/api/release_scanner', methods=['POST', 'OPTIONS'])
def api_release_scanner():
    """强制释放被锁定的扫描仪设备"""
    global DEVICE_STATUS
    
    if request.method == 'OPTIONS':
        resp = app.make_default_options_response()
        resp.headers['Access-Control-Allow-Origin'] = '*'
        resp.headers['Access-Control-Allow-Methods'] = 'POST, OPTIONS'
        resp.headers['Access-Control-Allow-Headers'] = 'Content-Type'
        return resp
    
    try:
        print("执行强制释放扫描仪设备...")
        
        success = force_release_wia_device()
        
        # 同时重置扫描状态
        if DEVICE_STATUS['is_scanning']:
            print("重置扫描设备状态")
            scan_event('STATE_RESET', reason='强制释放WIA设备时重置扫描状态',
                       client=DEVICE_STATUS.get('scan_client', ''),
                       elapsed=(round(time.time() - DEVICE_STATUS['scan_start_time'], 1)
                                if DEVICE_STATUS.get('scan_start_time') else 0))
            release_device('scan')
        
        if success:
            print("[SUCCESS] 扫描仪设备已成功释放")
            return jsonify({
                'status': 'success',
                'message': '扫描仪设备已成功释放，请稍候后重试扫描',
                'timestamp': int(time.time())
            })
        else:
            return jsonify({
                'status': 'error',
                'error': '释放失败',
                'message': '无法释放扫描仪设备，请检查权限或手动重启设备'
            }), 500
    except Exception as e:
        print(f"释放扫描仪失败: {e}")
        return jsonify({
            'status': 'error',
            'error': '操作异常',
            'detail': str(e)
        }), 500


# API: 异步扫描（立即返回 task_id，后台逐页扫描并实时更新进度）
@app.route('/api/scan/async', methods=['POST', 'OPTIONS'])
def api_scan_async():
    """异步扫描：POST 后立即返回 task_id；后台线程逐页 Transfer，
    每页保存即后处理并更新进度，前端轮询 /api/scan/progress 实时展示。

    POST JSON 与 /api/scan 相同：scanner_id/scanner_name/format/duplex。
    """
    if request.method == 'OPTIONS':
        resp = app.make_default_options_response()
        resp.headers['Access-Control-Allow-Origin'] = '*'
        resp.headers['Access-Control-Allow-Methods'] = 'POST, OPTIONS'
        resp.headers['Access-Control-Allow-Headers'] = 'Content-Type'
        return resp

    try:
        data = request.get_json(silent=True) or {}
        scanner_id = data.get('scanner_id', 'default')
        scanner_name = data.get('scanner_name', '通用扫描')
        scan_format = data.get('format', SCAN_FORMAT_DEFAULT).upper()
        duplex = _parse_duplex(data.get('duplex', 'double'))
        scheme = data.get('scheme', 'auto') or 'auto'
        dpi_value = _parse_dpi(data.get('dpi'), SCAN_DPI)
        jpeg_quality = _parse_jpeg_quality(data.get('jpeg_quality'), 85)
        batch_name = _sanitize_batch_name(data.get('batch_name')) or _default_batch_name()
        client_ip = get_client_ip()

        task_id = datetime.now().strftime('%Y%m%d%H%M%S%f') + '_' + str(random.randint(100, 999))
        _scan_task_init(task_id, SCAN_DUPLEX_MAX_PAGES if duplex else 1)
        _scan_task_update(task_id, client=client_ip, scanner=scanner_name,
                          batch=batch_name, dpi=dpi_value, jpeg_quality=jpeg_quality)

        # 后处理线程池：Transfer 循环只管一张接一张采集，后处理在独立线程并行执行。
        # 这样消除"每扫完一页等后处理完才扫下一页"的停顿（Windows 扫描仪原生连续进纸）。
        executor = ThreadPoolExecutor(max_workers=2, thread_name_prefix='scanpost')
        pending = []  # 已提交的后处理 Future

        def _postprocess_one(filepath, page_index):
            """后台线程：对单页做后处理，完成后更新任务进度（前端实时可见）。"""
            filename = os.path.basename(filepath)
            try:
                keep, note = _postprocess_scanned_file(
                    filepath, path_manager.get_scan_dir(),
                    dpi=dpi_value, jpeg_quality=jpeg_quality)
                size = os.path.getsize(filepath) if os.path.exists(filepath) else 0
                if not keep or not os.path.exists(filepath):
                    _scan_task_add_page(task_id, page_index, filename, 0,
                                        message='空白页已剔除' if not keep else note)
                    scan_event('PAGE_DONE', page=page_index, reason='空白页剔除',
                               session=task_id, file=filename)
                else:
                    _scan_task_add_page(task_id, page_index, filename, size, message=note)
                    scan_event('PAGE_DONE', page=page_index, reason='后处理完成并实时可见',
                               session=task_id, file=filename, bytes=size)
            except Exception as pe:
                _scan_task_add_page(task_id, page_index, filename, 0,
                                    message='后处理异常，保留原图')
                scan_event('PAGE_ERROR', page=page_index, reason='单页后处理异常',
                           session=task_id, file=filename, error=str(pe))

        def _page_cb(filepath, page_index):
            # 快速回调：仅更新"已采集"计数并提交后处理，绝不阻塞 Transfer 循环
            with SCAN_TASKS_LOCK:
                t = SCAN_TASKS.get(task_id)
                if t is not None:
                    t['captured'] = t.get('captured', 0) + 1
            fut = executor.submit(_postprocess_one, filepath, page_index)
            pending.append(fut)
            scan_event('PAGE_CAPTURED', page=page_index,
                       captured=_scan_task_get(task_id).get('captured', 0),
                       session=task_id, reason='采集完成，后处理已排入后台')

        def _worker():
            try:
                scan_event('STATE_BUSY', client=client_ip, session=task_id,
                           reason='异步扫描线程启动')
                ok, message = start_scan_silent(
                    scanner_id, scanner_name, scan_format,
                    duplex=duplex, dpi=dpi_value, batch_name=batch_name,
                    jpeg_quality=jpeg_quality,
                    task_id=task_id, page_callback=_page_cb, scheme=scheme)
                # 等待所有后台后处理完成，再标记整体完成（前端此时已逐页可见）
                for fut in pending:
                    try:
                        fut.result()
                    except Exception as pe:
                        scan_event('PAGE_ERROR', session=task_id,
                                   reason='等待后处理完成时发现异常', error=str(pe))
                _scan_task_update(
                    task_id,
                    status='done' if ok else 'error',
                    message=message or '',
                    error='' if ok else (message or '扫描失败'),
                    finished_at=datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
                scan_event('SESSION_END', session=task_id, pages_done=_scan_task_get(task_id)['pages_done'],
                           reason='异步扫描完成' if ok else '异步扫描失败', status=('done' if ok else 'error'))
            except Exception as e:
                _scan_task_update(task_id, status='error', error=str(e),
                                  finished_at=datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
                scan_event('SESSION_ERROR', session=task_id, reason='异步扫描线程异常', error=str(e))
                print(f"[ERROR] 异步扫描线程异常: {e}")
            finally:
                executor.shutdown(wait=True)
                release_device('scan')
                scan_event('STATE_IDLE', session=task_id, reason='异步扫描线程结束')

        if not claim_device('scan', client_ip):
            executor.shutdown(wait=False)
            with SCAN_TASKS_LOCK:
                SCAN_TASKS.pop(task_id, None)
            return jsonify(status='error', error='设备忙，请稍后再试'), 409
        try:
            threading.Thread(target=_worker, daemon=True).start()
        except Exception:
            release_device('scan')
            raise
        resp = jsonify({'status': 'success', 'success': True, 'task_id': task_id,
                        'message': '扫描已开始，请查看实时进度', 'client_ip': client_ip})
        resp.headers['Access-Control-Allow-Origin'] = '*'
        return resp

    except Exception as e:
        return jsonify({'status': 'error', 'error': f'启动异步扫描失败: {str(e)}'}), 500


@app.route('/api/scan/progress', methods=['GET', 'OPTIONS'])
def api_scan_progress():
    """查询异步扫描进度：GET /api/scan/progress?task_id=xxx"""
    if request.method == 'OPTIONS':
        resp = app.make_default_options_response()
        resp.headers['Access-Control-Allow-Origin'] = '*'
        resp.headers['Access-Control-Allow-Methods'] = 'GET, OPTIONS'
        resp.headers['Access-Control-Allow-Headers'] = 'Content-Type'
        return resp
    task_id = request.args.get('task_id', '')
    if not task_id:
        return jsonify({'success': False, 'error': '缺少 task_id'}), 400
    info = _scan_task_get(task_id)
    if info is None:
        return jsonify({'success': False, 'error': '任务不存在或已过期'}), 404
    resp = jsonify({'success': True, **info})
    resp.headers['Access-Control-Allow-Origin'] = '*'
    resp.headers['Cache-Control'] = 'no-cache, no-store, must-revalidate'
    return resp


# API: 触发扫描（返回扫描结果信息或错误）- 支持内网穿透
@app.route('/api/scan', methods=['POST', 'OPTIONS'])
def api_trigger_scan():
    """触发扫描操作 - 支持内网穿透跨域请求
    
    POST JSON参数：
    {
        "scanner_id": "扫描仪ID（可选，默认为'default'）",
        "scanner_name": "扫描仪名称（用于显示）",
        "format": "扫描格式，如JPEG、PNG（可选，默认为JPEG并自动压缩至约2MB以内）",
        "duplex": "double=双面(默认)，single=单面"
    }
    
    返回示例 (成功)：
    {
        "status": "success",
        "success": true,
        "message": "扫描成功！文件已保存到: scan_20260107_120000.PNG",
        "scan_time": 15,
        "client_ip": "192.168.1.100"
    }
    
    返回示例 (警告)：
    {
        "status": "warning",
        "success": true,
        "message": "扫描窗口已打开。请注意：...",
        "scan_time": 30,
        "client_ip": "192.168.1.100"
    }
    """
    # 处理 CORS 预检请求（内网穿透必需）
    if request.method == 'OPTIONS':
        resp = app.make_default_options_response()
        resp.headers['Access-Control-Allow-Origin'] = '*'
        resp.headers['Access-Control-Allow-Methods'] = 'POST, OPTIONS'
        resp.headers['Access-Control-Allow-Headers'] = 'Content-Type'
        resp.headers['Access-Control-Max-Age'] = '3600'
        return resp
    
    try:
        data = request.get_json() or {}
        scanner_id = data.get('scanner_id', 'default')
        scanner_name = data.get('scanner_name', '通用扫描')
        scan_format = data.get('format', SCAN_FORMAT_DEFAULT).upper()
        duplex = _parse_duplex(data.get('duplex', 'double'))
        scheme = data.get('scheme', 'auto') or 'auto'
        dpi_value = _parse_dpi(data.get('dpi'), SCAN_DPI)
        jpeg_quality = _parse_jpeg_quality(data.get('jpeg_quality'), 85)
        batch_name = _sanitize_batch_name(data.get('batch_name')) or _default_batch_name()

        # 获取客户端IP（支持内网穿透的代理转发）
        client_ip = request.headers.get('X-Forwarded-For', '').split(',')[0].strip() or request.remote_addr
        
        # 验证扫描格式
        allowed_formats = ('PNG', 'JPG', 'JPEG', 'BMP', 'TIFF')
        if scan_format not in allowed_formats:
            return jsonify({
                'status': 'error',
                'error': '不支持的扫描格式',
                'detail': f'支持的格式: {", ".join(allowed_formats)}',
                'client_ip': client_ip
            }), 400
        
        if not claim_device('scan', client_ip):
            return jsonify(status='error', error='设备忙，请稍后再试'), 409
        scan_event('STATE_BUSY', reason='api_trigger_scan置位is_scanning',
                   client=client_ip, duplex=duplex, fmt=scan_format)

        try:
            # 执行扫描
            ok, message = start_scan_silent(
                scanner_id, scanner_name, scan_format, duplex=duplex, scheme=scheme,
                dpi=dpi_value, batch_name=batch_name, jpeg_quality=jpeg_quality)

            # 计算扫描耗时
            scan_time = int(time.time() - DEVICE_STATUS['scan_start_time'])
            
            # 返回结果
            resp = jsonify({
                'status': 'success' if ok else 'warning',
                'success': ok,
                'message': message,
                'scan_time': scan_time,
                'client_ip': client_ip,
                'timestamp': int(time.time())
            })
            # 内网穿透支持：允许所有跨域请求
            resp.headers['Access-Control-Allow-Origin'] = '*'
            resp.headers['Access-Control-Allow-Methods'] = 'POST, OPTIONS'
            resp.headers['Access-Control-Allow-Headers'] = 'Content-Type'
            resp.headers['Cache-Control'] = 'no-cache, no-store, must-revalidate'
            
            # HTTP状态码：200成功 206部分成功
            return resp, (200 if ok else 206)
        
        finally:
            # 标记扫描结束
            scan_event('STATE_IDLE', reason='api_trigger_scan扫描流程结束',
                       client=DEVICE_STATUS.get('scan_client', ''),
                       elapsed=(round(time.time() - DEVICE_STATUS['scan_start_time'], 1)
                                if DEVICE_STATUS.get('scan_start_time') else 0))
            release_device('scan')
    
    except Exception as e:
        error_msg = str(e)
        
        # 检测是否是WIA设备被占用的错误
        if 'WIA' in error_msg or 'busy' in error_msg.lower() or 'occupy' in error_msg.lower():
            print(f"[ERROR] 检测到WIA设备被占用错误，尝试自动释放: {error_msg}")
            try:
                force_release_wia_device()
                error_msg += "\n(已尝试自动释放设备，请重试)"
            except Exception as release_error:
                print(f"[WARN] 自动释放WIA设备失败: {release_error}")
        
        return jsonify({
            'status': 'error',
            'error': '触发扫描失败',
            'detail': error_msg,
            'client_ip': request.headers.get('X-Forwarded-For', '').split(',')[0].strip() or request.remote_addr
        }), 500

# 打印机缓存管理
class PrinterCache:
    def __init__(self):
        self.cache_time = 0
        self.all_printers = []
        self.printers = []
        self.default_printer = None
        self.cache_timeout = self._detect_cache_timeout()

    def _detect_cache_timeout(self):
        """根据Windows版本设置缓存超时"""
        import platform, sys
        try:
            windows_version = platform.release()
            windows_build = getattr(getattr(sys, 'getwindowsversion', lambda: None)(), 'build', None)
            if windows_version == "7":
                print(" Win7打印机缓存：3分钟")
                return 180
            elif windows_build and windows_build >= 22000:
                print(" Win11打印机缓存：10分钟")
                return 600
            else:
                print(" Win10打印机缓存：5分钟")
                return 300
        except Exception as e:
            print(f"打印机缓存配置失败，使用默认5分钟: {e}")
            return 300

    def is_cache_valid(self):
        import time
        return (time.time() - self.cache_time) < self.cache_timeout

    def refresh_cache(self):
        import win32print, time
        try:
            self.all_printers = [p[2] for p in win32print.EnumPrinters(win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS)]
            # Keep virtual devices such as OneNote and Print to PDF selectable.
            # Their own drivers determine capabilities such as duplex support.
            self.printers = list(self.all_printers)
            try:
                default = win32print.GetDefaultPrinter()
                self.default_printer = default if default in self.printers else (self.printers[0] if self.printers else None)
            except:
                self.default_printer = self.printers[0] if self.printers else None
            self.cache_time = time.time()
            return True
        except Exception as e:
            print(f"刷新打印机缓存失败: {e}")
            return False

    def get_printers(self):
        if not self.is_cache_valid():
            self.refresh_cache()
        return self.printers

    def get_default_printer(self):
        if not self.is_cache_valid():
            self.refresh_cache()
        return self.default_printer


# 创建全局打印机缓存并初始化
printer_cache = PrinterCache()
printer_cache.refresh_cache()
ALL_PRINTERS = printer_cache.all_printers
PRINTERS = printer_cache.printers

def get_default_printer():
    """获取系统默认打印机 - 使用缓存优化"""
    return printer_cache.get_default_printer()

def refresh_printer_list():
    """刷新打印机列表 - 使用缓存优化"""
    global ALL_PRINTERS, PRINTERS
    try:
        success = printer_cache.refresh_cache()
        if success:
            ALL_PRINTERS = printer_cache.all_printers
            PRINTERS = printer_cache.printers
            print(f"打印机列表已刷新，检测到 {len(PRINTERS)} 台打印机")
        return success
    except Exception as e:
        print(f"刷新打印机列表失败: {e}")
        return False

HTML = '''
<!doctype html>
<html lang="zh-cn" spellcheck="false">
<head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <title>内网打印及扫描服务</title>
    <!-- 内联favicon，避免浏览器请求 /favicon.ico 产生404 -->
    <link rel="icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64'%3E%3Crect width='64' height='64' rx='12' fill='%230d6efd'/%3E%3Cpath d='M18 20h28v10H18zm0 14h28v10H18z' fill='white'/%3E%3C/svg%3E">
    <!-- 使用本地 Bootstrap CSS -->
    <link href="/static/bootstrap.min.css" rel="stylesheet">
    <style>
        /* Bootstrap核心样式备用 */
        body { font-family: -apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,"Helvetica Neue",Arial,sans-serif; margin: 0; padding: 0; }
        .container { max-width: 800px; margin: 0 auto; padding: 20px; }
        
        /* 禁用所有拼写检查波浪线 */
        *, *::before, *::after {
            -webkit-text-decoration-skip: none;
            text-decoration-skip: none;
        }
        select, input, textarea {
            -webkit-text-decoration-line: none !important;
            text-decoration-line: none !important;
            -webkit-text-decoration: none !important;
            text-decoration: none !important;
        }
        .btn { display: inline-block; padding: 6px 12px; margin-bottom: 0; font-size: 14px; font-weight: 400; line-height: 1.42857143; text-align: center; white-space: nowrap; vertical-align: middle; cursor: pointer; border: 1px solid transparent; border-radius: 4px; text-decoration: none; }
        .btn-primary { color: #fff; background-color: #007bff; border-color: #007bff; }
        .btn-outline-secondary { color: #6c757d; border-color: #6c757d; background-color: transparent; }
        .btn-warning { color: #212529; background-color: #ffc107; border-color: #ffc107; }
        .form-control { display: block; width: 100%; padding: 6px 12px; font-size: 14px; line-height: 1.42857143; color: #555; background-color: #fff; border: 1px solid #ccc; border-radius: 4px; box-sizing: border-box; outline: none; transition: border-color 0.15s ease-in-out, box-shadow 0.15s ease-in-out; }
        .form-control:focus { border-color: #007bff; box-shadow: 0 0 0 0.2rem rgba(0, 123, 255, 0.25); }
        .form-select { background-image: url("data:image/svg+xml,%3csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 16 16'%3e%3cpath fill='none' stroke='%23343a40' stroke-linecap='round' stroke-linejoin='round' stroke-width='2' d='m1 6 7 7 7-7'/%3e%3c/svg%3e"); }
        .alert { padding: 15px; margin-bottom: 20px; border: 1px solid transparent; border-radius: 4px; }
        .alert-success { color: #155724; background-color: #d4edda; border-color: #c3e6cb; }
        .alert-danger { color: #721c24; background-color: #f8d7da; border-color: #f5c6cb; }
        .alert-warning { color: #856404; background-color: #fff3cd; border-color: #ffeaa7; }
        .alert-info { color: #0c5460; background-color: #d1ecf1; border-color: #bee5eb; }
        .table { width: 100%; margin-bottom: 20px; border-collapse: collapse; }
        .table th, .table td { padding: 8px; text-align: left; border-top: 1px solid #ddd; }
        .table-light th { background-color: #f8f9fa; }
        .nav { display: flex; flex-wrap: wrap; padding-left: 0; margin-bottom: 0; list-style: none; }
        .nav-pills .nav-link { border-radius: 0.25rem; }
        .nav-pills .nav-link.active { color: #fff; background-color: #007bff; }
        .nav-item { margin-right: 10px; }
        .nav-link { display: block; padding: 8px 16px; text-decoration: none; color: #007bff; cursor: pointer; border: 1px solid transparent; }
        .tab-content { margin-top: 20px; }
        .tab-pane { display: none; }
        .tab-pane.show.active { display: block; }
        .row { display: flex; flex-wrap: wrap; margin-right: -15px; margin-left: -15px; }
        .col-md-3, .col-md-4, .col-md-6, .col-md-8, .col-12 { position: relative; width: 100%; padding-right: 15px; padding-left: 15px; }
        @media (min-width: 768px) {
            .col-md-3 { flex: 0 0 25%; max-width: 25%; }
            .col-md-4 { flex: 0 0 33.333333%; max-width: 33.333333%; }
            .col-md-6 { flex: 0 0 50%; max-width: 50%; }
            .col-md-8 { flex: 0 0 66.666667%; max-width: 66.666667%; }
        }
        .card { position: relative; display: flex; flex-direction: column; background-color: #fff; border: 1px solid rgba(0,0,0,.125); border-radius: 0.25rem; }
        .card-header { padding: 0.75rem 1.25rem; background-color: rgba(0,0,0,.03); border-bottom: 1px solid rgba(0,0,0,.125); }
        .card-body { flex: 1 1 auto; padding: 1.25rem; }
        .form-text { margin-top: 0.25rem; font-size: 0.875em; color: #6c757d; }
        .badge { display: inline-block; padding: 0.25em 0.4em; font-size: 75%; font-weight: 700; line-height: 1; text-align: center; white-space: nowrap; vertical-align: baseline; border-radius: 0.25rem; }
        .bg-success { background-color: #28a745 !important; color: #fff; }
        .bg-primary { background-color: #007bff !important; color: #fff; }
        .list-group { display: flex; flex-direction: column; padding-left: 0; margin-bottom: 0; }
        .list-group-item { position: relative; display: block; padding: 0.75rem 1.25rem; background-color: #fff; border: 1px solid rgba(0,0,0,.125); }
        .g-3 > * { margin-bottom: 1rem; }
        .mb-3, .mb-4 { margin-bottom: 1.5rem; }
        .mt-4 { margin-top: 1.5rem; }
        .text-end { text-align: right; }
        .text-center { text-align: center; }
        .px-4 { padding-left: 1.5rem; padding-right: 1.5rem; }
        .justify-content-center { justify-content: center; }
        /* 原有的自定义样式 */
        body { background: #f8f9fa; }
        .container { max-width: 800px; margin-top: 40px; background: #fff; border-radius: 12px; box-shadow: 0 2px 12px #0001; padding: 32px; }
        h1 { font-size: 2rem; margin-bottom: 1.5rem; }
        .author-info { font-size: 1.2rem; color: #6c757d; font-weight: normal; }
        .form-label { font-weight: 500; }
        .copies-custom-wrap {
            display: none;
            margin-top: 0.5rem;
        }
        .table { background: #fff; }
        .log-list { max-height: 200px; overflow-y: auto; font-size: 0.95em; }
        .nav-pills .nav-link.active { background-color: #0d6efd; }
        .tab-content { margin-top: 20px; }
        .ip-status { padding: 15px; background: #f8f9fa; border-radius: 8px; margin-bottom: 20px; }
        .ip-status .badge { font-size: 0.9em; }
        
        /* 拖拽文件区域样式 */
        .file-drop-area {
            border: 2px dashed #ccc;
            border-radius: 8px;
            padding: 40px;
            text-align: center;
            background-color: #f9f9f9;
            transition: all 0.3s ease;
            margin-bottom: 20px;
            cursor: pointer;
        }
        
        .file-drop-area:hover {
            border-color: #007bff;
            background-color: #e3f2fd;
        }
        
        .file-drop-area.drag-over {
            border-color: #007bff;
            background-color: #e3f2fd;
            transform: scale(1.02);
        }
        
        .file-drop-area .drop-icon {
            font-size: 48px;
            color: #6c757d;
            margin-bottom: 15px;
        }
        
        .file-drop-area.drag-over .drop-icon {
            color: #007bff;
        }
        
        .file-list {
            max-height: 200px;
            overflow-y: auto;
            border: 1px solid #dee2e6;
            border-radius: 4px;
            padding: 10px;
            margin-top: 15px;
            background-color: #fff;
        }
        
        .file-item {
            display: flex;
            justify-content: space-between;
            align-items: center;
            padding: 8px 12px;
            border-bottom: 1px solid #eee;
            background-color: #f8f9fa;
            border-radius: 4px;
            margin-bottom: 5px;
        }
        
        .file-item:last-child {
            margin-bottom: 0;
        }
        
        .file-item .file-name {
            font-weight: 500;
            color: #495057;
            flex-grow: 1;
            margin-right: 10px;
        }
        
        .file-item .file-size {
            color: #6c757d;
            font-size: 0.9em;
            margin-right: 10px;
        }
        
        .file-item .remove-btn {
            background: none;
            border: none;
            color: #dc3545;
            cursor: pointer;
            font-size: 16px;
            padding: 2px 6px;
            border-radius: 3px;
        }
        
        .file-item .remove-btn:hover {
            background-color: #dc3545;
            color: white;
        }
        
        /* 队列表格样式 */
        .queue-table {
            background-color: #fff;
            border-radius: 8px;
            overflow: hidden;
            box-shadow: 0 2px 4px rgba(0,0,0,0.1);
        }
        
        .queue-table .file-name {
            font-weight: 500;
            color: #495057;
        }
        
        .queue-table .btn-group-sm .btn {
            padding: 0.25rem 0.5rem;
            font-size: 0.875rem;
        }
        
        /* 删除按钮样式 */
        .btn-outline-danger:hover {
            transform: scale(1.05);
            transition: transform 0.2s ease-in-out;
        }
        
        /* 空队列提示样式 */
        .empty-queue {
            padding: 2rem;
            text-align: center;
            color: #6c757d;
            background-color: #f8f9fa;
            border-radius: 8px;
            border: 2px dashed #dee2e6;
        }
        
        /* 文件类型徽章样式 */
        .file-type-badge {
            display: inline-block;
            padding: 0.25em 0.5em;
            font-size: 0.75em;
            font-weight: 500;
            line-height: 1;
            text-align: center;
            white-space: nowrap;
            vertical-align: baseline;
            border-radius: 0.25rem;
            text-transform: uppercase;
        }
        
        .file-type-pdf { background-color: #dc3545; color: white; }
        .file-type-doc, .file-type-docx { background-color: #2b579a; color: white; }
        .file-type-xls, .file-type-xlsx { background-color: #217346; color: white; }
        .file-type-ppt, .file-type-pptx { background-color: #d24726; color: white; }
        .file-type-txt { background-color: #6f42c1; color: white; }
        .file-type-jpg, .file-type-jpeg, .file-type-png { background-color: #fd7e14; color: white; }
        .file-type-unknown { background-color: #6c757d; color: white; }
        
        .inline-refresh-btn {
            border: none !important;
            background: transparent !important;
            color: #6c757d;
            padding: 0.1rem 0.35rem;
            margin-left: 0.35rem;
            box-shadow: none !important;
            line-height: 1.2;
            min-width: auto;
        }

        .inline-refresh-btn:hover,
        .inline-refresh-btn:focus,
        .inline-refresh-btn:active {
            border: none !important;
            background: rgba(13, 110, 253, 0.08) !important;
            color: #0d6efd;
            box-shadow: none !important;
        }

        .inline-refresh-btn:focus {
            outline: none;
        }

        .collapsible-help {
            border-radius: 8px;
            overflow: hidden;
        }

        .collapsible-help.collapsed {
            padding-top: 0.45rem;
            padding-bottom: 0.45rem;
        }

        .collapsible-help-header {
            display: flex;
            align-items: center;
            justify-content: space-between;
            cursor: pointer;
            user-select: none;
            padding: 0.9rem 1rem;
        }

        .collapsible-help.collapsed .collapsible-help-header {
            padding: 0.35rem 0.9rem;
        }

        .collapsible-help-header h6 {
            margin: 0;
        }

        .collapsible-help.collapsed .collapsible-help-header h6 {
            font-size: 0.98rem;
        }

        .collapsible-help-toggle {
            font-size: 0.9rem;
            color: #0c5460;
            white-space: nowrap;
        }

        .collapsible-help.collapsed .collapsible-help-toggle {
            font-size: 0.86rem;
        }

        .collapsible-help-body {
            display: block;
        }

        .collapsible-help.collapsed .collapsible-help-body {
            display: none;
        }

        .collapsible-help.collapsed .collapsible-help-toggle::after {
            content: '展开';
        }

        .collapsible-help:not(.collapsed) .collapsible-help-toggle::after {
            content: '收起';
        }
        
        /* 标签页内容淡入效果 */
        .tab-content {
            animation: fadeIn 0.3s ease-in-out;
        }
        
        @keyframes fadeIn {
            from { opacity: 0; transform: translateY(10px); }
            to { opacity: 1; transform: translateY(0); }
        }
        
        /* 统一界面层次：保留现有结构，用更清楚的留白和对比度提升可读性。 */
        body {
            background: #f1f5fb;
            color: #172033;
        }
        .container {
            max-width: 1040px;
            margin-top: 28px;
            border: 1px solid #e5eaf2;
            box-shadow: 0 14px 42px rgba(23, 32, 51, 0.08);
        }
        h1 { letter-spacing: -0.025em; }
        .card {
            border-color: #e5eaf2;
            border-radius: 12px;
            box-shadow: 0 5px 18px rgba(23, 32, 51, 0.055);
        }
        .card-header {
            border-radius: 12px 12px 0 0;
        }
        .btn {
            min-height: 38px;
            border-radius: 8px;
            transition: background-color .16s ease, box-shadow .16s ease, transform .16s ease;
        }
        .btn:focus, .form-control:focus, .form-select:focus {
            outline: 2px solid rgba(37, 99, 235, .24);
            outline-offset: 1px;
        }
        .file-drop-area {
            border-color: #c8d3e3;
            background: #f8faff;
        }
        .file-drop-area:hover, .file-drop-area.drag-over {
            border-color: #2563eb;
            background: #eff6ff;
        }
        .file-item .file-name, .queue-table .file-name {
            min-width: 0;
            overflow-wrap: anywhere;
            word-break: break-word;
        }
        #printForm[aria-busy="true"] .print-file-area {pointer-events:none; opacity:.7}
        .form-label, .upload-entry, #systemPrintQueueJobs, #printSubmitStatus {
            max-width:100%; overflow-wrap:anywhere; word-break:break-word;
        }
        .upload-entry {display:flex; gap:10px; align-items:center; justify-content:space-between;
                       padding:14px 0; border-bottom:1px solid #dfe7ef; flex-wrap:wrap}
        .upload-entry > div:first-child {flex:1 1 210px; min-width:0}
        .upload-entry small {display:block; color:#536780; margin-top:3px}
        .receipt {border-left:3px solid #2863cf; padding:6px 12px; margin:8px 0; background:#f2f7ff}
        .receipt.done {border-color:#64748b; background:#f6f8fa}
        .receipt strong {display:block; font-size:0.95rem}
        .receipt span {font-size:0.9rem; color:#334e68}
        .alert, .form-text, .small { overflow-wrap: anywhere; }
        .toast-alert {
            display: flex;
            align-items: flex-start;
            justify-content: space-between;
            gap: 12px;
        }
        .modal-title { min-width: 0; overflow-wrap: anywhere; word-break: break-word; }
        #scanButton {
            white-space: normal;
            overflow-wrap: anywhere;
            line-height: 1.35;
            min-height: 44px;
        }
        #scanTab .card-header.d-flex {
            flex-wrap: wrap;
            gap: .5rem;
        }
        .table-responsive {
            border-radius: 10px;
        }
        .mobile-scroll-hint { display: none; }
        #scannedFilesList .card-header > span {
            min-width: 0;
            max-width: 100%;
            overflow-wrap: anywhere;
            word-break: break-word;
        }
        #scannedFilesList .table td:nth-child(2) {
            overflow-wrap: anywhere;
            word-break: break-word;
        }

        @media (max-width: 575.98px) {
            .container {
                width: auto;
                max-width: none;
                margin: 12px;
                padding: 16px;
                border-radius: 14px;
            }
            h1 { font-size: 1.45rem; margin-bottom: 1rem; }
            .tab-switch-buttons { margin-bottom: 1rem; }
            .tab-switch-buttons .btn {
                margin: 0 .2rem;
                padding: .65rem 1rem;
            }
            .file-drop-area { padding: 20px 14px; }
            .file-list { max-height: none; overflow: visible; }
            .file-item {
                align-items: flex-start;
                flex-wrap: wrap;
                gap: 6px;
                padding: 10px;
            }
            .file-item .file-name { flex-basis: 100%; }
            .file-item .file-size { margin-left: 0; }
            .card-body { padding: 1rem; }

            .tab-switch-buttons .btn,
            #printTab .btn,
            #scanTab .btn {
                min-height: 44px;
            }
            .alert { padding: 12px; }
            .card-header.d-flex { align-items: flex-start; }
        }
        .app-head, .app-brand, .app-tools, .mode-bar {display:flex;align-items:center;gap:12px}
        .app-head {justify-content:space-between;flex-wrap:wrap;margin-bottom:24px}
        .app-tools {flex-wrap:wrap}
        .log-link {display:inline-flex;align-items:center;justify-content:center;gap:6px;min-height:44px;padding:8px 12px;border:1px solid #d5dfed;border-radius:10px;color:#456080;text-decoration:none;font-size:14px;font-weight:600}
        .utility-links {display:flex;align-items:center;flex-wrap:wrap;gap:8px}
        .log-link {background:#fff;transition:background-color .16s ease,border-color .16s ease,color .16s ease}
        .log-link:hover {background:#edf2fa;border-color:#bfcee2;color:#205cce}
        .log-link:focus-visible {outline:3px solid #86b7fe;outline-offset:2px}
        .log-link svg {flex:0 0 auto}
        .config-warning {margin:0 0 16px;padding:14px 16px;border:1px solid #f1cf8a;border-radius:12px;background:#fff9eb;color:#704b08;font-size:14px}
        .config-warning strong {display:block;margin-bottom:3px;color:#7b5000}
        .app-brand {text-decoration:none;color:#182f50}
        .app-brand h1 {margin:0;font-size:1.4rem;font-weight:700}
        .app-brand small {display:block;font-size:.8rem;color:#60728b;margin-top:2px}
        .mode-bar {gap:4px;padding:4px;background:#edf2fa;border-radius:12px}
        .mode-bar .btn {min-width:98px;padding:8px 15px;font-size:15px;border:0;font-weight:600}
        .mode-bar .btn-outline-primary {color:#456080;background:transparent}
        .mode-bar .btn-primary, #printButton, #scanButton.btn-primary {background:#205cce;border-color:#205cce;color:white}
        .form-select, .form-control {min-height:44px;border-radius:9px;border-color:#d5dfed;font-size:16px}
        .form-label {font-weight:600;color:#243f60;margin-bottom:7px;font-size:.94rem}
        /* 打印和扫描共用同一套设置网格，避免 Bootstrap 行负边距造成错位。 */
        .settings-grid {
            display:grid;
            grid-template-columns:repeat(12, minmax(0, 1fr));
            gap:16px;
            margin:0;
        }
        .settings-grid > [class*="col-"] {
            width:auto;
            max-width:none;
            padding:0;
            min-width:0;
        }
        .settings-grid > .col-md-2 {grid-column:span 2}
        .settings-grid > .col-md-3 {grid-column:span 3}
        .settings-grid > .col-md-4 {grid-column:span 4}
        .settings-grid > .col-md-5 {grid-column:span 5}
        .settings-grid > .col-md-6 {grid-column:span 6}
        .settings-grid > .col-12 {grid-column:1 / -1}
        .settings-grid .form-label {
            min-height:38px;
            display:flex;
            align-items:center;
            flex-wrap:wrap;
        }
        #printForm .print-field {min-width:0}
        #scanForm .settings-grid + .settings-grid {margin-top:14px}
        #scanForm .settings-grid .form-text {min-height:20px}
        .file-drop-area {padding:26px 14px;margin:0;border-radius:14px}
        .file-drop-area h5 {font-size:1rem;font-weight:600;color:#244b83}
        .file-drop-area svg {color:#2563cf;margin-bottom:9px}
        #printButton, #scanButton {font-size:16px;min-height:46px;font-weight:600}
        .collapsible-help {border:1px solid #dce4ef;background:#f8fafc;color:#3b5370;border-radius:10px;margin-bottom:8px;padding:13px}
        .collapsible-help-header h6 {font-size:14px;font-weight:600}
        .card-header.bg-light {background:#f7faff !important;border-color:#e1e7f1}
        .card-header h5, #systemPrintQueueTitle, #printTab h4 {font-size:1.05rem;font-weight:650}
        .card-header h5 {color:#213c5d}
        #scannedFilesList .table td:nth-child(2) {min-width:155px;max-width:360px}
        #scannedFilesList input[type=checkbox] {width:18px;height:18px;accent-color:#205cce}
        @media (max-width: 991.98px) {
            .app-head {margin-bottom:16px}
            .app-tools {width:100%;gap:8px}
            .app-tools .mode-bar {width:auto;flex:1}
            .app-tools .mode-bar .btn {min-width:64px;padding:8px 10px}
            .utility-links {flex:1}
            .mode-bar {width:100%}
            .mode-bar .btn {flex:1;min-height:44px}
            #printButton {width:100%}
            .settings-grid {grid-template-columns:repeat(2, minmax(0, 1fr));gap:14px}
            .settings-grid > [class*="col-"] {grid-column:span 1}
            .settings-grid > .col-12 {grid-column:1 / -1}
            .scan-settings-grid > .col-md-6,
            .scan-settings-grid > .col-md-5,
            .scan-settings-grid > .scan-scheme-field {grid-column:1 / -1}
            .settings-grid .form-label {min-height:44px}
            #printForm .form-select {padding-left:9px;padding-right:26px;background-position:right 6px center;font-size:16px}
            #scanTab .card-body, #scanTab .card-header {padding:12px}
            #scannedFilesList .table, #scannedFilesList tbody {display:block;width:100%}
            #scannedFilesList thead {display:none}
            #scannedFilesList tr {display:grid;grid-template-columns:24px auto minmax(0,1fr);align-items:start;gap:6px;padding:12px;border-bottom:1px solid #e2e8f0}
            #scannedFilesList td {border:0;padding:0;min-width:0;font-size:14px;overflow-wrap:anywhere}
            #scannedFilesList .table td:nth-child(2) {min-width:0;grid-column:2 / -1;max-width:none}
            #scannedFilesList td:nth-child(3) {grid-column:2}
            #scannedFilesList td:nth-child(5) {grid-column:2 / -1;font-size:13px}
            #scannedFilesList td:last-child {grid-column:1 / -1;margin-top:5px}
            #scannedFilesList .btn-group {width:100%;flex-wrap:wrap}
            #scannedFilesList .btn-group .btn {flex:1 1 auto;padding:6px 5px;font-size:13px}
            #scannedFilesList > .card {box-shadow:none}
            .file-drop-area {padding:18px 10px}
        }
        @media (max-width: 600px) {
            .app-tools {display:grid;grid-template-columns:minmax(0,1fr);gap:10px}
            .app-tools .mode-bar {width:100%;min-width:0}
            .utility-links {display:grid;grid-template-columns:repeat(auto-fit,minmax(132px,1fr));width:100%}
            .utility-links .log-link {width:100%;justify-content:flex-start}
            .config-warning {padding:12px}
        }
        @media (max-width: 420px) {
            .settings-grid {grid-template-columns:1fr}
            .settings-grid > [class*="col-"],
            .settings-grid > .col-12 {grid-column:1 / -1}
            .settings-grid .form-label {min-height:0}
        }
        @media (prefers-reduced-motion: reduce) { .tab-content {animation:none} }
    </style>
</head>
<body>
{% with messages = get_flashed_messages(with_categories=true) %}
    {% if messages %}
        <div class="container mt-3">
            {% for category, msg in messages %}
                <div class="alert alert-{{category}} alert-dismissible fade show" role="alert">
                    {{msg}}
                    <button type="button" class="btn-close" data-bs-dismiss="alert" aria-label="Close"></button>
                </div>
            {% endfor %}
        </div>
    {% endif %}
{% endwith %}
<div class="container">
    <header class="app-head">
        <a class="app-brand" href="https://github.com/jiuyue52/LanPrinting" target="_blank" rel="noopener">
            <svg width="46" height="46" viewBox="0 0 48 48" aria-hidden="true" fill="none">
                <rect width="48" height="48" rx="13" fill="#205cce"/>
                <path d="M15 17V9h18v8M15 33H9V19a2 2 0 0 1 2-2h26a2 2 0 0 1 2 2v14h-6" stroke="white" stroke-width="2.3" stroke-linejoin="round"/>
                <path d="M15 27h18v12H15z" fill="white"/><path d="M19 31h10m-10 4h6" stroke="#205cce" stroke-width="1.6"/><circle cx="33" cy="22" r="1.8" fill="#8ef0ca"/>
            </svg>
            <div><h1>LanPrinting</h1><small>局域网打印与扫描</small></div>
        </a>
        <div class="app-tools">
        <nav class="mode-bar" aria-label="功能切换">
            <button type="button" class="btn btn-outline-primary" id="printTabBtn" onclick="switchTab('print')">打印</button>
            <button type="button" class="btn btn-primary" id="scanTabBtn" onclick="switchTab('scan')">扫描</button>
        </nav>
        <nav class="utility-links" aria-label="实用功能">
        {% if file_transfer_enabled %}
        <a class="log-link" href="/shared">
            <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" aria-hidden="true"><path d="M12 16V4m0 0L8 8m4-4 4 4"/><path d="M5 13v6a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2v-6"/></svg>
            <span>文件中转</span>
        </a>
        {% endif %}
        {% if templates_enabled %}
        <a class="log-link" href="/templates">
            <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" aria-hidden="true"><path d="M4 5h6l2 2h8v12H4z"/><path d="M4 9h16"/></svg>
            <span>模板库</span>
        </a>
        {% endif %}
        {% if show_log_settings %}
        <a class="log-link" href="/settings/logs">
            <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" aria-hidden="true"><path d="M6 3h9l4 4v14H6z"/><path d="M14 3v5h5M9 12h7m-7 4h7"/></svg>
            <span>日志管理</span>
        </a>
        {% endif %}
        </nav>
        </div>
    </header>
    {% if config_error %}
    <section class="config-warning" role="alert">
        <strong>配置文件无法读取或创建</strong>
        当前使用默认设置，文件传输和模板入口可能因此隐藏。请检查程序根目录的 config.json 格式，以及程序目录是否有写入权限；Windows 路径可写成 C:/Tools/poppler/bin，或把反斜杠写成双反斜杠。修正后刷新页面即可。
    </section>
    {% endif %}

    <!-- 打印管理内容 -->
    <div class="tab-content" id="printTab" style="display: none;">
        <div class="main-content">
            <section class="card mb-4">
                <div class="card-header bg-light"><h5 class="mb-0">打印设置</h5></div>
                <div class="card-body">
            <form method="post" enctype="multipart/form-data" class="settings-grid" id="printForm">
                <input type="hidden" name="action" value="print">
                <input type="hidden" name="device_name" id="deviceNameField" value="">
                <div class="col-md-6 print-field">
                    <label class="form-label">选择打印机 
                            <button type="button" class="btn btn-sm inline-refresh-btn" onclick="refreshPrinterList()" title="刷新打印机列表">
                             刷新
                        </button>
                    </label>
                    <select name="printer" class="form-select" id="printerSelect" aria-describedby="printerHint" spellcheck="false" {% if not printers %}disabled{% endif %}>
                        {% if printers %}
                            {% for p in printers %}
                                <option value="{{p}}" {% if p == default_printer %}selected{% endif %}>{{p}}{% if p == default_printer %} (默认){% endif %}</option>
                            {% endfor %}
                        {% else %}
                            <option value="">未检测到打印机</option>
                        {% endif %}
                    </select>
                    <div id="printerHint" class="form-text text-muted" role="status">
                        <span id="printerReadyHint" {% if not printers %}hidden{% endif %}>请核对打印机名称，避免发到其他设备。</span>
                        <span id="printerMissingHint" {% if printers %}hidden{% endif %}>请检查打印机连接和驱动后点击刷新。仍可使用扫描功能。</span>
                    </div>
                </div>
                <div class="col-md-6 print-field">
                    <label class="form-label">打印份数</label>
                    <select name="copies" class="form-select" id="copiesSelect" spellcheck="false">
                        <option value="1" selected>1</option>
                        <option value="2">2</option>
                        <option value="3">3</option>
                        <option value="4">4</option>
                        <option value="5">5</option>
                        <option value="6">6</option>
                        <option value="7">7</option>
                        <option value="8">8</option>
                        <option value="9">9</option>
                        <option value="10">10</option>
                        <option value="custom">自定义</option>
                    </select>
                    <div class="copies-custom-wrap" id="copiesCustomWrap">
                        <input type="number" class="form-control" id="copiesCustomInput" name="custom_copies" min="1" max="9999" step="1" value="1" spellcheck="false">
                        <div class="form-text text-muted">输入自定义份数，提交时会自动使用该值</div>
                    </div>
                </div>
                <div class="col-md-4 print-field">
                    <label class="form-label" for="duplexSelect">单双面</label>
                    <select name="duplex" class="form-select" id="duplexSelect">
                        <option value="1">单面</option>
                        {% if printer_caps and printer_caps.get('duplex_support') %}
                        <option value="2">双面 · 长边</option>
                        <option value="3">双面 · 短边</option>
                        {% endif %}
                    </select>
                </div>
                <div class="col-md-4 print-field">
                    <label class="form-label">纸张大小</label>
                    <select name="papersize" class="form-select" id="paperSelect" spellcheck="false">
                        {% if printer_caps and printer_caps.get('papers') %}
                            {% for p in printer_caps.papers %}
                            <option value="{{p.id}}" {% if p.id == 9 %}selected{% endif %}>{{p.name}}</option>
                            {% endfor %}
                        {% else %}
                            <option value="9" selected>A4</option>
                        {% endif %}
                    </select>
                </div>
                <div class="col-md-4 print-field">
                    <label class="form-label">打印分辨率</label>
                    <select name="quality" class="form-select" id="qualitySelect" spellcheck="false">
                        {% if printer_caps and printer_caps.get('resolutions') %}
                            {% for r in printer_caps.resolutions %}
                            <option value="{{r}}">{{r}}</option>
                            {% endfor %}
                        {% else %}
                            <option value="600x600">600x600</option>
                        {% endif %}
                    </select>
                </div>
                <div class="col-12 print-file-area">
                    <label class="form-label" for="fileInput">选择文件</label>
                    
                    <!-- 拖拽上传区域 -->
                    <div class="file-drop-area" id="fileDropArea" role="button" tabindex="0">
                        <svg class="drop-icon" width="30" height="30" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 16V3m-5 5 5-5 5 5M3 15v4a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-4"/></svg>
                        <h5>点击选择文件，或拖到这里</h5>
                        <p class="text-muted small mb-0">可多选 · 支持 JPG、PNG、PDF、Word、Excel、PPT 和 TXT</p>
                        <input type="file" name="file" multiple class="form-control" id="fileInput" style="display: none;" spellcheck="false">
                    </div>
                    
                    <!-- 选中的文件列表 -->
                    <div class="file-list" id="fileList" style="display: none;">
                        <h6>已选择的文件：</h6>
                        <div id="selectedFiles"></div>
                    </div>
                </div>
                <div class="col-12 text-end print-submit-row">
                    <button type="submit" class="btn btn-primary w-100" id="printButton" {% if not printers %}disabled{% endif %}>上传并打印</button>
                </div>
                <div class="col-12">
                    <div id="printSubmitStatus" class="small text-muted" role="status" aria-live="polite"></div>
                </div>
            </form>
                </div>
            </section>

            <section class="card mb-4" aria-labelledby="systemPrintQueueTitle">
                <div class="card-body">
                    <div class="d-flex flex-wrap justify-content-between align-items-center gap-2">
                        <div>
                            <h5 class="card-title mb-1" id="systemPrintQueueTitle">本页照片打印进度</h5>
                            <div id="systemPrintQueueStatus" class="small text-muted" role="status" aria-live="polite">正在读取打印机状态…</div>
                        </div>
                        <button type="button" class="btn btn-outline-secondary btn-sm"
                                onclick="refreshSystemPrintQueue(true)">刷新状态</button>
                    </div>
                    <div id="systemPrintQueueJobs" class="mt-3">
                        <div class="small text-muted">正在读取…</div>
                    </div>
                    <small class="d-block text-muted mt-2">
                        状态由 Windows 驱动提供，请以实际出纸为准。PDF、办公文档和文本仅显示提交结果。
                    </small>
                </div>
            </section>

            <!-- 打印设置说明 -->
            <div class="alert alert-info collapsible-help collapsed" data-collapse-key="print-help">
                <div class="collapsible-help-header" role="button" tabindex="0" onclick="toggleHelpSection('print-help')" onkeydown="handleHelpToggleKey(event, 'print-help')">
                    <h6><i class="bi bi-info-circle"></i> 静默打印说明</h6>
                    <span class="collapsible-help-toggle"></span>
                </div>
                <div class="collapsible-help-body">
                <ul class="mb-0 small">
                    <li><strong>静默打印:</strong> 无需手动确认，文件会自动发送到选择的打印机</li>
                    <li><strong>PDF文件:</strong> 优先使用WPS、Office或Adobe Reader进行静默打印，自动选择最佳方案</li>
                    <li><strong>图片文件:</strong> 发送到所选打印机，按打印机可打印区域等比例排版，并请求所选纸张和分辨率</li>
                    <li><strong>Office文档:</strong> 支持DOC/DOCX、XLS/XLSX、PPT/PPTX，使用Office应用程序或COM对象</li>
                    <li><strong>文本文件:</strong> 支持TXT格式，直接发送到打印机</li>
                    <li><strong>打印参数:</strong> 图片打印会请求应用所选的纸张、分辨率和单双面设置；最终效果取决于打印驱动支持。PDF 和 Office 文件由各自的打印程序处理，部分参数可能不适用。</li>
                    <li><strong>图片清晰度:</strong> 上传图片不会被服务压缩；原图像素不足或已模糊时，提高打印机分辨率不能恢复丢失的细节。</li>
                </ul>
                </div>
            </div>
        </div>
        
        <!-- 环境状态提示（仅打印页面显示） -->
        {% if env_status %}
        <div class="alert alert-{{env_status.type}}">
            <h6><i class="bi bi-{{env_status.icon}}"></i> {{env_status.title}}</h6>
            <div class="small">{{env_status.message|safe}}</div>
        </div>
        {% endif %}
        
        <div class="alert alert-info collapsible-help collapsed" data-collapse-key="queue-help">
            <div class="collapsible-help-header" role="button" tabindex="0" onclick="toggleHelpSection('queue-help')" onkeydown="handleHelpToggleKey(event, 'queue-help')">
                <h6><i class="bi bi-lightbulb"></i> 队列管理功能</h6>
                <span class="collapsible-help-toggle"></span>
            </div>
            <div class="collapsible-help-body">
            <ul class="mb-0 small">
                <li>照片交给 Windows 后即清理服务器副本，手机原图不受影响。</li>
                <li>其他暂存文件满 10 分钟后由后台定期清理。清理文件不会取消打印。</li>
                <li>需要取消时，请在电脑的 Windows 打印队列中选择对应的作业号。</li>
            </ul>
            </div>
        </div>
        
        <div class="alert alert-warning collapsible-help collapsed" data-collapse-key="advanced-print-help">
            <div class="collapsible-help-header" role="button" tabindex="0" onclick="toggleHelpSection('advanced-print-help')" onkeydown="handleHelpToggleKey(event, 'advanced-print-help')">
                <h6><i class="bi bi-info-circle"></i> 高级打印功能提示</h6>
                <span class="collapsible-help-toggle"></span>
            </div>
            <div class="collapsible-help-body">
            <div class="small">
                如需使用<strong>横版打印</strong>、<strong>自定义页码范围</strong>、<strong>布局调整</strong>、<strong>黑白打印</strong>等功能，请先使用 <strong>Microsoft Office</strong> 或 <strong>WPS Office</strong> 等办公软件在本地进行编辑/设置后导出，再发送到此服务进行打印。 这样可以获得最佳的打印效果！
            </div>
            </div>
        </div>
        
        <div class="d-flex justify-content-between align-items-center mt-4">
            <h4 class="mb-0">服务器暂存文件</h4>
            <button type="button" id="clearUploads" class="btn btn-outline-danger btn-sm" onclick="deleteFile()" {% if not files %}hidden{% endif %}>清理全部</button>
        </div>
        <p class="small text-muted mt-2">照片提交成功后立即清理。其他文件满 10 分钟后定期清理，不影响 Windows 打印任务。</p>
        <div id="uploadList">
        {% for f in files %}
            <div class="upload-entry">
                <div><strong>{{f.name}}</strong><small>{{f.size_str}} · {{f.upload_time}}</small></div>
                <div class="btn-group">
                    <a class="btn btn-outline-primary btn-sm" href="{{url_for('preview_file', filename=f.name)}}" target="_blank" rel="noopener">预览</a>
                    <button type="button" class="btn btn-outline-danger btn-sm" data-queue-file="{{f.name}}" onclick='deleteFile({{f.name|tojson}})'>清理</button>
                </div>
            </div>
        {% else %}
            <div class="text-muted small">暂无暂存文件</div>
        {% endfor %}
        </div>

        {% if logs %}
        <h4 class="mt-4">打印日志</h4>
        <ul class="list-group log-list mb-0">
            {% for l in logs %}
                <li class="list-group-item">{{l}}</li>
            {% endfor %}
        </ul>
        {% endif %}
    </div>

    <!-- 扫描管理内容 -->
    <div class="tab-content" id="scanTab">
        <div class="main-content">
            <!-- 扫描区域 -->
            <div class="card mb-4" >
                <div class="card-header bg-light">
                    <h5 class="mb-0"><i class="bi bi-upc-scan"></i>  扫描功能</h5>
                </div>
                <div class="card-body">
                    <form id="scanForm">
                      <div class="settings-grid scan-settings-grid">
                        <div class="col-md-6">
                            <label class="form-label">选择扫描仪 
                                  <button type="button" class="btn btn-sm inline-refresh-btn" onclick="refreshScannerList()" title="刷新扫描仪列表">
                                     刷新
                                </button>
                            </label>
                            <select name="scanner_id" class="form-select" id="scannerSelect" spellcheck="false">
                                <option value="">正在检测扫描仪...</option>
                            </select>
                            <div class="form-text text-muted" id="scannerHelpText">
                                <small> 支持WIA兼容的扫描仪设备，包括多功能一体机</small>
                            </div>
                        </div>
                        <div class="col-md-3">
                            <label class="form-label">扫描格式</label>
                            <select name="format" class="form-select" id="formatSelect" spellcheck="false">
                                <option value="JPEG" selected>JPEG（自动压缩）</option>
                                <option value="PNG">PNG（无损）</option>
                            </select>
                        </div>
                        <div class="col-md-3">
                            <label class="form-label">单双面</label>
                            <select name="duplex" class="form-select" id="scanDuplexSelect" spellcheck="false">
                                <option value="double" selected>双面扫描（默认）</option>
                                <option value="single">单面扫描</option>
                            </select>
                        </div>
                    </div>
                    <div class="settings-grid scan-settings-grid">
                        <div class="col-md-3 scan-scheme-field">
                            <label class="form-label">扫描方案</label>
                            <select name="scheme" class="form-select" id="scanSchemeSelect" spellcheck="false">
                                <option value="auto" selected>自动（推荐）</option>
                                <option value="wia">WIA 静默（快速）</option>
                                <option value="vbs">VBS（兼容）</option>
                                <option value="scanimage">scanimage（SANE/Linux）</option>
                            </select>
                        </div>
                        <div class="col-md-2">
                            <label class="form-label">DPI</label>
                            <select name="dpi" class="form-select" id="scanDpiSelect" spellcheck="false">
                                <option value="100">100（快速）</option>
                                <option value="150" selected>150（默认）</option>
                                <option value="200">200（清晰）</option>
                                <option value="300">300（高精度）</option>
                            </select>
                        </div>
                        <div class="col-md-2">
                            <label class="form-label">JPEG品质</label>
                            <select name="jpeg_quality" class="form-select" id="scanJpegQualitySelect" spellcheck="false">
                                <option value="60">60（较小）</option>
                                <option value="75">75（均衡）</option>
                                <option value="85" selected>85（默认）</option>
                                <option value="95">95（清晰）</option>
                            </select>
                        </div>
                        <div class="col-md-5">
                            <label class="form-label" for="scanBatchNameInput">批次名称</label>
                            <input type="text" name="batch_name" class="form-control" id="scanBatchNameInput"
                                   placeholder="例如：合同、报销材料" spellcheck="false" maxlength="64">
                            <div class="form-text text-muted">留空时按日期与时间自动命名。</div>
                        </div>
                      </div>
                    </form>

                    <!-- 开始扫描按钮：独占一行，横向占满 -->
                    <div class="mt-3">
                        <button type="button" class="btn btn-primary w-100" id="scanButton"
                                onclick="startScan()">
                             开始扫描
                        </button>
                    </div>
                    
                    <!-- 设备状态提示 -->
                    <div id="deviceStatusAlert" class="alert alert-danger mt-2" style="display: none;">
                        <h6><i class="bi bi-exclamation-circle"></i> 设备忙碌中</h6>
                        <p id="deviceStatusMessage" class="mb-0"></p>
                    </div>
                    
                    <!-- 扫描状态显示区域 -->
                    <div id="scanStatusArea" class="mt-3" style="display: none;">
                        <div class="alert alert-success" id="scanSuccessAlert" style="display: none;">
                            <h6> 扫描成功</h6>
                            <p id="scanSuccessMessage"></p>
                        </div>
                        <div class="alert alert-danger" id="scanErrorAlert" style="display: none;">
                            <h6> 扫描失败</h6>
                            <p id="scanErrorMessage"></p>
                        </div>
                    </div>
                    
                    <div class="alert alert-info mt-3 collapsible-help collapsed" data-collapse-key="scan-help">
                        <div class="collapsible-help-header" role="button" tabindex="0" onclick="toggleHelpSection('scan-help')" onkeydown="handleHelpToggleKey(event, 'scan-help')">
                            <h6><i class="bi bi-info-circle"></i> 扫描说明（含扫描前确认事项）</h6>
                            <span class="collapsible-help-toggle"></span>
                        </div>
                        <div class="collapsible-help-body">
                        <ul class="mb-0 small">
                            <li><strong>扫描前请确认:</strong> 已放入要扫描的文件、文件位置和方向摆放正确、扫描仪盖子已完全盖好、扫描期间请勿使用打印功能</li>
                            <li><strong>静默扫描:</strong> 完全后台执行，无弹窗干扰，不会影响目标电脑的正常使用</li>
                            <li><strong>扫描仪检测:</strong> 自动检测WIA兼容的扫描仪和多功能一体机</li>
                            <li><strong>支持格式:</strong> 默认JPEG并自动压缩至约2MB以内；PNG为无损格式，文件较大</li>
                            <li><strong>自动设置:</strong> 默认150 DPI彩色扫描，双面ADF自动采集正反面</li>
                            <li><strong>自动处理:</strong> 保留原始方向，裁剪灰底并按 A4 比例排版</li>
                            <li><strong>自动保存:</strong> 扫描完成的文件会保存在【扫描文件】区域，支持预览、下载、打印、批量下载和删除</li>
                            <li><strong>自动清理:</strong> 在托盘图标右键菜单「扫描文件清理」中设置保留时长（默认1周），后台按策略自动清理</li>
                            <li><strong>兼容性:</strong> 兼容大多数品牌的扫描仪，如Canon、HP、Epson等</li>
                        </ul>
                        </div>
                    </div>
                </div>
            </div>
            
            <!-- 扫描文件管理区域 -->
            <div class="card mb-4" >
                <div class="card-header bg-light d-flex justify-content-between align-items-center">
                    <h5 class="mb-0"><i class="bi bi-folder-fill"></i>  扫描文件管理</h5>
                    <div class="btn-group btn-group-sm">
                        <button type="button" class="btn btn-outline-success" onclick="refreshScannedFiles()" title="刷新扫描文件列表">
                             刷新
                        </button>
                        <button type="button" class="btn btn-outline-danger" onclick="clearAllScannedFiles()" title="清空所有扫描文件">
                             清空扫描文件
                        </button>
                    </div>
                </div>
                <div class="card-body">
                    <!-- 扫描文件列表 -->
                    <div id="scannedFilesList">
                        <div class="text-center text-muted py-4">
                            <i class="bi bi-folder2-open" style="font-size: 2em;"></i>
                            <p class="mt-2">正在加载扫描文件...</p>
                        </div>
                    </div>
                    
                    <p class="small text-muted mt-3 mb-0">下载后服务器将清理对应的扫描文件，请及时保存到设备。</p>
                </div>
            </div>
        </div>
    </div>







    </div>
</div>
<!-- 使用本地 Bootstrap JS -->
<script src="/static/bootstrap.bundle.min.js"></script>
<script>
// 获取设备名并设置到请求头
function getDeviceName() {
    let deviceName = '';
    
    // 尝试多种方法获取设备名
    try {
        // 方法1: 尝试获取网络信息中的主机名 (某些浏览器支持)
        if (navigator.connection && navigator.connection.effectiveType) {
            // 现代浏览器可能提供网络信息
        }
        
        // 方法2: 从User Agent解析设备信息
        const ua = navigator.userAgent;
        
        // Android设备
        if (/Android/i.test(ua)) {
            const match = ua.match(/Android.*?;\s*([^)]+)/);
            if (match) {
                deviceName = match[1].trim();
            } else {
                deviceName = 'Android设备';
            }
        }
        // iOS设备
        else if (/iPhone/i.test(ua)) {
            deviceName = 'iPhone';
        }
        else if (/iPad/i.test(ua)) {
            deviceName = 'iPad';
        }
        // Windows设备
        else if (/Windows/i.test(ua)) {
            const winMatch = ua.match(/Windows NT ([\d.]+)/);
            if (winMatch) {
                const version = winMatch[1];
                const versionNames = {
                    '10.0': 'Win10/11电脑',
                    '6.3': 'Win8.1电脑',
                    '6.2': 'Win8电脑',
                    '6.1': 'Win7电脑'
                };
                deviceName = versionNames[version] || `Windows NT ${version}电脑`;
            } else {
                deviceName = 'Windows电脑';
            }
        }
        // Mac设备
        else if (/Mac|Macintosh/i.test(ua)) {
            const macMatch = ua.match(/Mac OS X ([\d_]+)/);
            if (macMatch) {
                const version = macMatch[1].replace(/_/g, '.');
                deviceName = `macOS ${version}`;
            } else {
                deviceName = 'Mac电脑';
            }
        }
        // Linux设备
        else if (/Linux/i.test(ua)) {
            deviceName = 'Linux电脑';
        }
        else {
            deviceName = '未知设备';
        }
    } catch (e) {
        deviceName = '设备信息获取失败';
    }
    
    return deviceName;
}

// 为AJAX请求添加设备名 (用于删除操作等)
function addDeviceNameToRequests() {
    const deviceName = encodeURIComponent(getDeviceName());
    
    // 拦截fetch请求
    const originalFetch = window.fetch;
    window.fetch = function(url, options = {}) {
        options.headers = options.headers || {};
        options.headers['X-Device-Name'] = deviceName;
        return originalFetch(url, options);
    };
}

// 简化的警告消息处理
document.addEventListener('DOMContentLoaded', function() {
    // 初始化AJAX请求拦截
    addDeviceNameToRequests();
    
    // 设置设备名到隐藏字段
    const deviceNameField = document.getElementById('deviceNameField');
    if (deviceNameField) {
        deviceNameField.value = getDeviceName();
    }
    
    // 为表单提交添加设备名
    const printForm = document.getElementById('printForm');
    if (printForm) {
        printForm.addEventListener('submit', function() {
            const deviceNameField = document.getElementById('deviceNameField');
            if (deviceNameField) {
                deviceNameField.value = getDeviceName();
            }
        });
    }
    
    // 警告消息自动关闭功能
    const alerts = document.querySelectorAll('.alert');
    alerts.forEach(alert => {
        const closeBtn = alert.querySelector('.btn-close');
        if (closeBtn) {
            closeBtn.addEventListener('click', function() {
                alert.style.display = 'none';
            });
        }
        
        // 5秒后自动关闭成功消息
        if (alert.classList.contains('alert-success')) {
            setTimeout(() => {
                alert.style.display = 'none';
            }, 5000);
        }
    });
});

// 根据所选打印机实时获取并填充分辨率与纸张列表
let printerInfoRequest = 0;
let printerInfoPending = false;
function refreshPrinterInfo() {
    const printerSelect = document.getElementById('printerSelect');
    const paperSelect = document.getElementById('paperSelect');
    const qualitySelect = document.getElementById('qualitySelect');
    if (!printerSelect) return;
    const selectedPrinter = printerSelect.value;
    const duplex = document.getElementById('duplexSelect');
    const printButton = document.getElementById('printButton');
    const requestId = ++printerInfoRequest;
    if (!selectedPrinter) {
        printerInfoPending = false;
        if (printButton) printButton.disabled = true;
        duplex.options.length = 1;
        paperSelect.options.length = qualitySelect.options.length = 0;
        paperSelect.add(new Option('A4', '9'));
        qualitySelect.add(new Option('600x600', '600x600'));
        return;
    }

    printerInfoPending = true;
    if (printButton) printButton.disabled = true;
    fetch('/api/printer_info?printer=' + encodeURIComponent(selectedPrinter))
        .then(r => r.json())
        .then(data => {
            if (requestId !== printerInfoRequest || printerSelect.value !== selectedPrinter) return;
            if (!data.success) {
                duplex.options.length = 1;
                if (paperSelect) paperSelect.innerHTML = '<option value="9">A4</option>';
                if (qualitySelect) qualitySelect.innerHTML = '<option value="600x600">600x600</option>';
                showAlert('warning', '无法读取打印机能力，已改用单面默认设置');
                return;
            }
            const caps = data.capabilities || {};
            const previous = duplex.value;
            duplex.options.length = 1;
            if (caps.duplex_support) {
                duplex.add(new Option('双面 · 长边', '2'));
                duplex.add(new Option('双面 · 短边', '3'));
                duplex.value = previous;
            }
            // 填充纸张
            if (paperSelect) {
                const prev = paperSelect.value;
                paperSelect.innerHTML = '';
                if (caps.papers && caps.papers.length) {
                    let a4Index = -1;
                    caps.papers.forEach((p, idx) => {
                        const opt = document.createElement('option');
                        opt.value = p.id;
                        opt.textContent = p.name;
                        paperSelect.appendChild(opt);
                        if (p.id === 9 || (typeof p.name === 'string' && p.name.toUpperCase().includes('A4'))) {
                            a4Index = idx;
                        }
                    });
                    // 优先恢复之前选择；否则默认选A4；否则选第一项
                    if (prev && Array.from(paperSelect.options).some(o => String(o.value) === String(prev))) {
                        paperSelect.value = prev;
                    } else if (a4Index >= 0) {
                        paperSelect.selectedIndex = a4Index;
                    } else {
                        paperSelect.selectedIndex = 0;
                    }
                } else {
                    const opt = document.createElement('option');
                    opt.value = '9'; // A4 ID
                    opt.textContent = 'A4';
                    paperSelect.appendChild(opt);
                }
            }
            // 填充分辨率
            if (qualitySelect) {
                qualitySelect.innerHTML = '';
                if (caps.resolutions && caps.resolutions.length) {
                    caps.resolutions.forEach(r => {
                        const opt = document.createElement('option');
                        opt.value = r;
                        opt.textContent = r;
                        qualitySelect.appendChild(opt);
                    });
                    if (caps.resolutions.includes('600x600')) qualitySelect.value = '600x600';
                } else {
                    const opt = document.createElement('option');
                    opt.value = '600x600';
                    opt.textContent = '600x600';
                    qualitySelect.appendChild(opt);
                }
            }
        })
        .catch(() => {
            if (requestId !== printerInfoRequest) return;
            duplex.options.length = 1;
            if (paperSelect) paperSelect.innerHTML = '<option value="9">A4</option>';
            if (qualitySelect) qualitySelect.innerHTML = '<option value="600x600">600x600</option>';
            showAlert('warning', '暂时无法读取打印机能力，已改用单面默认设置');
        })
        .finally(() => {
            if (requestId !== printerInfoRequest) return;
            printerInfoPending = false;
            if (printButton) printButton.disabled = !printerSelect.value;
        });
}



// 添加表单提交验证
document.addEventListener('DOMContentLoaded', function() {
    restoreHelpSections();

    const uploadForm = document.querySelector('form[enctype="multipart/form-data"]');
    const copiesSelect = document.getElementById('copiesSelect');
    const copiesCustomWrap = document.getElementById('copiesCustomWrap');
    const copiesCustomInput = document.getElementById('copiesCustomInput');

    function syncCopiesField() {
        if (!copiesSelect) return;
        const isCustom = copiesSelect.value === 'custom';
        if (copiesCustomWrap) {
            copiesCustomWrap.style.display = isCustom ? 'block' : 'none';
        }
        if (isCustom && copiesCustomInput && (!copiesCustomInput.value || parseInt(copiesCustomInput.value, 10) < 1)) {
            copiesCustomInput.value = '1';
        }
    }

    if (copiesSelect) {
        copiesSelect.addEventListener('change', syncCopiesField);
        syncCopiesField();
    }
    
    if (uploadForm) {
        uploadForm.addEventListener('submit', function(e) {
            const printerSelect = document.getElementById('printerSelect');
            const selectedPrinter = printerSelect ? printerSelect.value : '';
            const copiesField = document.getElementById('copiesSelect');
            const customCopiesInput = document.getElementById('copiesCustomInput');
            const copiesValue = copiesField ? copiesField.value : '1';

            if (copiesField && copiesValue === 'custom') {
                const customCopies = customCopiesInput ? parseInt(customCopiesInput.value, 10) : NaN;
                if (!customCopies || customCopies < 1) {
                    e.preventDefault();
                    alert('请输入有效的自定义份数，至少为 1');
                    return false;
                }

            }
            
            // 检查是否选择了有效的打印机
            if (!selectedPrinter || selectedPrinter === '' || selectedPrinter === '未检测到可用打印机') {
                e.preventDefault();
                alert('请先选择一个有效的打印机！\\n\\n如果没有看到打印机，请检查：\\n1. 打印机是否正确连接\\n2. 打印机驱动是否安装\\n3. 打印机是否处于联机状态');
                return false;
            }
            
            // 检查是否选择了文件
            const fileInput = document.querySelector('input[type="file"]');
            if (fileInput && fileInput.files.length === 0) {
                e.preventDefault();
                alert('请选择要打印的文件！\\n\\n您可以：\\n1. 点击拖拽区域选择文件\\n2. 直接拖拽文件到上传区域');
                return false;
            }
            
            return true;
        });
    }
});

// 刷新打印机列表的函数
function refreshPrinterList() {
    const refreshButton = document.querySelector('button[onclick="refreshPrinterList()"]');
    const printerSelect = document.getElementById('printerSelect');
    const printButton = document.getElementById('printButton');
    printButton.disabled = true;
    
    if (refreshButton) {
        refreshButton.disabled = true;
        refreshButton.innerHTML = ' 刷新中...';
    }
    
    // 发送刷新请求
    fetch('/api/refresh_printers')
        .then(response => response.json())
        .then(data => {
            if (data.success) {
                const previous = printerSelect.value;
                const available = data.printers && data.printers.length > 0;
                printerSelect.innerHTML = '';
                printerSelect.disabled = !available;
                document.getElementById('printerReadyHint').hidden = !available;
                document.getElementById('printerMissingHint').hidden = available;
                
                if (available) {
                    // 添加新的打印机选项
                    data.printers.forEach(printer => {
                        const option = document.createElement('option');
                        option.value = printer;
                        option.textContent = printer;
                        
                        // 如果是默认打印机，添加标记并选中
                        if (printer === data.default_printer) {
                            option.textContent += ' (默认)';
                            option.selected = true;
                        }
                        
                        printerSelect.appendChild(option);
                    });
                    
                    if (data.printers.includes(previous)) printerSelect.value = previous;
                    showAlert('success', data.message);
                } else {
                    printerSelect.add(new Option('未检测到打印机', ''));
                }
                refreshPrinterInfo();
            } else {
                showAlert('warning', '刷新失败: ' + data.error);
            }
        })
        .catch(error => {
            console.error('刷新打印机列表失败:', error);
            showAlert('warning', '刷新失败，请检查网络连接');
        })
        .finally(() => {
            // 恢复按钮状态
            printButton.disabled = !printerSelect.value || printerInfoPending;
            if (refreshButton) {
                refreshButton.disabled = false;
                refreshButton.innerHTML = ' 刷新';
            }
        });
}

// ============= 页面切换功能 =============

function switchTab(tabName) {
    // 获取标签页按钮
    const printTabBtn = document.getElementById('printTabBtn');
    const scanTabBtn = document.getElementById('scanTabBtn');
    
    // 获取标签页内容
    const printTab = document.getElementById('printTab');
    const scanTab = document.getElementById('scanTab');
    
    if (tabName === 'print') {
        // 显示打印标签页
        printTab.style.display = 'block';
        scanTab.style.display = 'none';
        
        // 更新按钮样式
        printTabBtn.className = 'btn btn-primary';
        scanTabBtn.className = 'btn btn-outline-primary';
        
        // 更新页面标题
        document.title = '内网打印及扫描服务 - 打印';
        
    } else if (tabName === 'scan') {
        // 显示扫描标签页
        printTab.style.display = 'none';
        scanTab.style.display = 'block';
        
        // 更新按钮样式
        printTabBtn.className = 'btn btn-outline-primary';
        scanTabBtn.className = 'btn btn-primary';
        
        // 更新页面标题
        document.title = '内网打印及扫描服务 - 扫描';
        
        // 如果是第一次切换到扫描标签，刷新扫描仪列表和扫描文件列表
        if (typeof refreshScannerList === 'function') {
            refreshScannerList();
        }
        if (typeof refreshScannedFiles === 'function') {
            refreshScannedFiles();
        }
    }
    
    printTabBtn.setAttribute('aria-pressed', String(tabName === 'print'));
    scanTabBtn.setAttribute('aria-pressed', String(tabName === 'scan'));
    // 保存当前标签页到localStorage
    try {
        localStorage.setItem('currentTab', tabName);
    } catch (e) {
        // 忽略localStorage错误
    }
}

// 页面加载时恢复上次选择的标签页；未选择过时默认进入扫描页
function restoreLastTab() {
    try {
        const lastTab = localStorage.getItem('currentTab');
        if (lastTab && (lastTab === 'print' || lastTab === 'scan')) {
            switchTab(lastTab);
        } else {
            switchTab('scan');
        }
    } catch (e) {
        switchTab('scan');
    }
}

function setHelpSectionState(sectionKey, isExpanded) {
    const section = document.querySelector('[data-collapse-key="' + sectionKey + '"]');
    if (!section) return;

    section.querySelector('.collapsible-help-header').setAttribute('aria-expanded', String(isExpanded));
    if (isExpanded) {
        section.classList.remove('collapsed');
    } else {
        section.classList.add('collapsed');
    }

    try {
        localStorage.setItem('helpSectionState:' + sectionKey, isExpanded ? 'expanded' : 'collapsed');
    } catch (e) {
        // 忽略localStorage错误
    }
}

function toggleHelpSection(sectionKey) {
    const section = document.querySelector('[data-collapse-key="' + sectionKey + '"]');
    if (!section) return;
    setHelpSectionState(sectionKey, section.classList.contains('collapsed'));
}

function handleHelpToggleKey(event, sectionKey) {
    if (event.key === 'Enter' || event.key === ' ') {
        event.preventDefault();
        toggleHelpSection(sectionKey);
    }
}

function restoreHelpSections() {
    const helpSections = document.querySelectorAll('[data-collapse-key]');
    helpSections.forEach(section => {
        const sectionKey = section.getAttribute('data-collapse-key');
        let isExpanded = false;
        try {
            const savedState = localStorage.getItem('helpSectionState:' + sectionKey);
            isExpanded = savedState === 'expanded';
        } catch (e) {
            // 忽略localStorage错误，使用上面的默认值
        }
        setHelpSectionState(sectionKey, isExpanded);
    });
}

// ============= 扫描功能JavaScript =============

// 刷新扫描仪列表
function refreshScannerList() {
    const scannerSelect = document.getElementById('scannerSelect');
    const refreshButton = document.querySelector('button[onclick="refreshScannerList()"]');
    const helpText = document.getElementById('scannerHelpText');
    
    if (refreshButton) {
        refreshButton.disabled = true;
        refreshButton.innerHTML = ' 检测中...';
    }
    
    // 显示加载状态
    scannerSelect.innerHTML = '<option value="">正在检测扫描仪...</option>';
    
    fetch('/api/scanners')
        .then(response => response.json())
        .then(data => {
            scannerSelect.innerHTML = '';
            
            if (data.status === 'success' && data.scanners && data.scanners.length > 0) {
                data.scanners.forEach(scanner => {
                    const option = document.createElement('option');
                    option.value = scanner.id;
                    option.textContent = scanner.name;
                    option.setAttribute('data-type', scanner.type);
                    option.setAttribute('data-available', scanner.available);
                    
                    if (!scanner.available) {
                        option.textContent += ' (不可用)';
                        option.disabled = true;
                    }
                    
                    scannerSelect.appendChild(option);
                });
                
                // 自动选择第一个可用的扫描仪
                const firstAvailable = data.scanners.find(s => s.available);
                if (firstAvailable) {
                    scannerSelect.value = firstAvailable.id;
                }
                
                // 检查是否只有默认选项（即未检测到真实扫描仪）
                const realScanners = data.scanners.filter(s => s.type !== 'Default');
                if (realScanners.length > 0) {
                    helpText.innerHTML = `<small> 检测到 ${realScanners.length} 台扫描设备</small>`;
                } else {
                    helpText.innerHTML = '<small>️ 未检测到扫描仪，将尝试使用系统默认设备，可尝试扫描</small>';
                }
                
                // 启用扫描按钮
                const scanButton = document.getElementById('scanButton');
                if (scanButton) {
                    scanButton.disabled = false;
                }
            } else {
                const option = document.createElement('option');
                option.value = 'default';
                option.textContent = '未检测到扫描仪';
                scannerSelect.appendChild(option);
                
                helpText.innerHTML = '<small>️ 未检测到扫描仪，将尝试使用系统默认设备，可尝试扫描</small>';
            }
        })
        .catch(error => {
            console.error('获取扫描仪列表失败:', error);
            scannerSelect.innerHTML = '<option value="default">未检测到扫描仪</option>';
            helpText.innerHTML = '<small> 扫描仪检测失败，将使用默认设备</small>';
        })
        .finally(() => {
            if (refreshButton) {
                refreshButton.disabled = false;
                refreshButton.innerHTML = ' 刷新';
            }
        });
}

// 开始扫描
function startScan() {
    const scannerSelect = document.getElementById('scannerSelect');
    const formatSelect = document.getElementById('formatSelect');
    const duplexSelect = document.getElementById('scanDuplexSelect');
    const scanButton = document.getElementById('scanButton');
    
    if (!scannerSelect.value) {
        alert('请先选择一个扫描仪！');
        return;
    }

    // 不再弹出确认对话框，点击后直接开始扫描
    performScan();
}

// 执行实际的扫描操作（异步：逐页实时展示）
function performScan() {
    const scannerSelect = document.getElementById('scannerSelect');
    const formatSelect = document.getElementById('formatSelect');
    const duplexSelect = document.getElementById('scanDuplexSelect');
    const scanButton = document.getElementById('scanButton');

    scanButton.disabled = true;
    scanButton.innerHTML = ' 扫描中... 请勿关闭';

    const schemeSelect = document.getElementById('scanSchemeSelect');
    const dpiSelect = document.getElementById('scanDpiSelect');
    const qualitySelect = document.getElementById('scanJpegQualitySelect');
    const batchInput = document.getElementById('scanBatchNameInput');
    const requestData = {
        scanner_id: scannerSelect.value,
        scanner_name: scannerSelect.options[scannerSelect.selectedIndex].text,
        format: formatSelect.value,
        duplex: duplexSelect ? duplexSelect.value : 'double',
        scheme: schemeSelect ? schemeSelect.value : 'auto',
        dpi: dpiSelect ? dpiSelect.value : '150',
        jpeg_quality: qualitySelect ? qualitySelect.value : '85',
        batch_name: batchInput ? batchInput.value.trim() : ''
    };

    fetch('/api/scan/async', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(requestData)
    })
    .then(response => response.json())
    .then(data => {
        if (data.status !== 'success' || !data.task_id) {
            scanButton.textContent = `扫描启动失败：${data.error || '未知错误'}`;
            scanButton.className = 'btn btn-danger w-100';
            scanButton.disabled = false;
            setTimeout(() => {
                scanButton.textContent = '开始扫描';
                scanButton.className = 'btn btn-primary w-100';
            }, 5000);
            return;
        }
        // 启动成功，开始轮询进度
        pollScanProgress(data.task_id, scanButton);
    })
    .catch(error => {
        console.error('扫描请求失败:', error);
        scanButton.textContent = `扫描请求失败：${error.message || error}`;
        scanButton.className = 'btn btn-danger w-100';
        scanButton.disabled = false;
        setTimeout(() => {
            scanButton.textContent = '开始扫描';
            scanButton.className = 'btn btn-primary w-100';
        }, 5000);
    });
}

// 轮询异步扫描进度：每页完成即时刷新列表，保留错误与整体完成状态
function pollScanProgress(taskId, scanButton) {
    // 所有进度与结果都只在按钮上显示，不使用弹窗提示
    const statusArea = document.getElementById('scanStatusArea');
    if (statusArea) statusArea.style.display = 'none';
    let lastPagesDone = -1;
    let pollCount = 0;

    function setBtn(text, kind) {
        scanButton.textContent = text;
        scanButton.className = 'btn w-100';
        if (kind === 'ok') scanButton.classList.add('btn-success');
        else if (kind === 'err') scanButton.classList.add('btn-danger');
        else scanButton.classList.add('btn-primary');
    }

    function finish(text, kind) {
        if (typeof refreshScannedFiles === 'function') refreshScannedFiles();
        setBtn(text, kind);
        scanButton.disabled = false;  // 结束即恢复可点击
        // 保留结果文字一段时间，之后恢复默认标签
        setTimeout(() => {
            if (!scanButton.disabled) {
                setBtn(' 开始扫描', 'primary');
            }
        }, 5000);
    }

    function poll() {
        fetch('/api/scan/progress?task_id=' + encodeURIComponent(taskId))
        .then(r => r.json())
        .then(info => {
            if (!info.success) {
                setBtn(' 进度查询失败: ' + (info.error || '未知错误'), 'err');
                scanButton.disabled = false;
                return;
            }
            const done = info.pages_done || 0;
            const captured = info.captured || 0;
            if (info.status === 'running') {
                setBtn(` 扫描中 ${done} 页（已采集 ${captured}）...`, 'primary');
                if (info.pages_done > lastPagesDone) {
                    lastPagesDone = info.pages_done;
                    if (typeof refreshScannedFiles === 'function') refreshScannedFiles();
                }
            } else if (info.status === 'done') {
                finish(` 扫描完成，共扫描 ${done} 张`, 'ok');
                return;
            } else if (info.status === 'error') {
                const err = info.error || info.message || '扫描失败';
                finish(` 扫描失败：${err}`, 'err');
                return;
            } else {
                finish(' 扫描已取消', 'err');
                return;
            }
            pollCount++;
            if (pollCount > 600) {
                finish(' 扫描进度查询超时，请刷新页面重试', 'err');
                return;
            }
            setTimeout(poll, 600);
        })
        .catch(err => {
            console.error('进度查询异常:', err);
            setBtn(' 连接中断，重试中...', 'primary');
            setTimeout(poll, 1200);
        });
    }
    poll();
}

// 显示扫描进行中的遮罩层


// 页面加载完成后的初始化
document.addEventListener('DOMContentLoaded', function() {
    // 恢复上次选择的标签页
    restoreLastTab();
    
    const printerSelect = document.getElementById('printerSelect');
    if (printerSelect) {
        refreshPrinterInfo();
        printerSelect.addEventListener('change', refreshPrinterInfo);
    }
    

    
    // 初始化拖拽文件功能
    initFileDragDrop();

    // 打印收据只跟踪本页提交的作业。
    initPrintSubmissionProgress();
    refreshSystemPrintQueue();
    window.setInterval(() => refreshSystemPrintQueue(false), 2000);
    
    // 注意：不在这里初始化扫描功能，而是在切换到扫描标签时才初始化
});

const printReceipts = new Map();
let pollingReceipts = false;
let receiptTokens = [];
try {
    const saved = JSON.parse(sessionStorage.getItem('photoReceipts') || '[]');
    if (Array.isArray(saved)) receiptTokens = saved.slice(-100);
} catch (_) {}

function renderReceipts() {
    const status = document.getElementById('systemPrintQueueStatus');
    const list = document.getElementById('systemPrintQueueJobs');
    const jobs = Array.from(printReceipts.values()).reverse();
    const active = jobs.filter(job => !job.done).length;
    status.textContent = active ? active + ' 个任务正在跟踪 · 自动刷新' :
        (jobs.length ? '最近 15 分钟的照片任务' : '提交照片后，可在这里查看进度');
    list.textContent = '';
    jobs.forEach(job => {
        const row = document.createElement('div');
        row.className = 'receipt' + (job.done ? ' done' : '');
        const name = document.createElement('strong');
        name.textContent = job.document;
        const detail = document.createElement('span');
        detail.textContent = job.printer + ' · #' + job.job_id + ' · ' + job.description;
        row.appendChild(name);
        row.appendChild(detail);
        list.appendChild(row);
    });
}

async function refreshSystemPrintQueue(manual) {
    if (pollingReceipts) return;
    if (!receiptTokens.length) { renderReceipts(); return; }
    if (!manual && document.hidden) return;
    if (!manual && receiptTokens.every(t => printReceipts.has(t) && printReceipts.get(t).done)) return;
    pollingReceipts = true;
    const tokens = receiptTokens.slice();
    try {
        const query = tokens.map(t => 'token=' + encodeURIComponent(t)).join('&');
        const response = await fetch('/api/print_tasks?' + query, {cache: 'no-store'});
        if (!response.ok) throw new Error('HTTP ' + response.status);
        const data = await response.json();
        const notices = [];
        data.tasks.forEach(job => {
            const previous = printReceipts.get(job.token);
            if (previous && previous.description !== job.description) {
                notices.push('#' + job.job_id + ' · ' + job.description);
            }
            printReceipts.set(job.token, job);
        });
        const returned = new Set(data.tasks.map(job => job.token));
        tokens.filter(t => !returned.has(t)).forEach(t => {
            const previous = printReceipts.get(t);
            if (previous && !previous.done) {
                previous.done = true;
                previous.description = '跟踪已结束，请核对实际出纸';
            } else printReceipts.delete(t);
        });
        receiptTokens = receiptTokens.filter(t => !tokens.includes(t) || returned.has(t));
        renderReceipts();
        if (notices.length) showAlert('info', notices.slice(0, 3).join('；'));
    } catch (_) {
        document.getElementById('systemPrintQueueStatus').textContent = '暂时无法更新进度，请检查网络';
    } finally {
        pollingReceipts = false;
    }
}

function initPrintSubmissionProgress() {
    const form = document.getElementById('printForm');
    const button = document.getElementById('printButton');
    const status = document.getElementById('printSubmitStatus');
    const input = document.getElementById('fileInput');
    if (!form || !button || !status || !window.XMLHttpRequest) return;
    form.addEventListener('submit', function(event) {
        if (event.defaultPrevented) return;
        event.preventDefault();
        if (button.disabled) return;
        const payload = new FormData(form);
        const submittedCount = payload.getAll('file').length;
        const controls = Array.from(form.elements).filter(field => !field.disabled);
        controls.forEach(field => field.disabled = true);
        form.setAttribute('aria-busy', 'true');
        button.textContent = '正在提交…';
        status.textContent = '正在上传文件…';
        const xhr = new XMLHttpRequest();
        xhr.open('POST', form.getAttribute('action') || window.location.pathname, true);
        xhr.setRequestHeader('Accept', 'application/json');
        xhr.responseType = 'json';
        xhr.upload.onprogress = event => {
            if (event.lengthComputable) status.textContent = '正在上传：' + Math.round(event.loaded * 100 / event.total) + '%';
        };
        xhr.upload.onload = () => status.textContent = '已上传，正在提交给打印机…';
        xhr.onerror = xhr.onabort = () => {
            status.textContent = '连接已中断，结果未知。请核对打印队列后再决定是否重印。';
        };
        xhr.onload = () => {
            const data = xhr.response;
            if (!data || !Array.isArray(data.messages)) {
                status.textContent = xhr.status === 413 ? '文件总大小超过服务器限制，请分批上传。' : '未能确认提交结果，请先核对打印队列。';
                return;
            }
            status.textContent = '';
            data.messages.forEach(([category, message]) => {
                const line = document.createElement('div');
                line.className = category === 'success' ? 'text-success' : 'text-danger';
                line.textContent = message;
                status.appendChild(line);
            });
            if (submittedCount > 0 && data.count === submittedCount) {
                input.dispatchEvent(new Event('submitted'));
            } else if (data.count > 0) {
                const reminder = document.createElement('div');
                reminder.className = 'text-warning';
                reminder.textContent = '部分文件已提交；文件仍留在选择列表。重试前请移除已成功的文件，避免重复打印。';
                status.appendChild(reminder);
            }
            data.tasks.forEach(job => {
                receiptTokens.push(job.token);
                printReceipts.set(job.token, job);
            });
            receiptTokens = receiptTokens.slice(-100);
            try { sessionStorage.setItem('photoReceipts', JSON.stringify(receiptTokens)); } catch (_) {}
            renderReceipts();
            refreshSystemPrintQueue(true);
            refreshUploads();
        };
        xhr.onloadend = () => {
            controls.forEach(field => field.disabled = false);
            form.removeAttribute('aria-busy');
            button.textContent = '上传并打印';
        };
        xhr.send(payload);
    });
}

// 拖拽文件功能
function initFileDragDrop() {
    const dropArea = document.getElementById('fileDropArea');
    const fileInput = document.getElementById('fileInput');
    const fileList = document.getElementById('fileList');
    const selectedFiles = document.getElementById('selectedFiles');
    
    if (!dropArea || !fileInput) return;
    
    let currentFiles = [];
    dropArea.addEventListener('keydown', event => {
        if (event.key === 'Enter' || event.key === ' ') {
            event.preventDefault();
            fileInput.click();
        }
    });
    fileInput.addEventListener('submitted', () => {
        currentFiles.forEach(file => {
            if (file._previewUrl) URL.revokeObjectURL(file._previewUrl);
            if (file._revokeTimer) clearTimeout(file._revokeTimer);
        });
        currentFiles = [];
        fileInput.value = '';
        selectedFiles.textContent = '';
        updateFileList();
    });
    
    // 支持的文件类型
    const allowedTypes = ['pdf', 'jpg', 'jpeg', 'png', 'txt', 'doc', 'docx', 'ppt', 'pptx', 'xls', 'xlsx'];
    
    // 点击区域触发文件选择
    dropArea.addEventListener('click', function(e) {
        // 只阻止链接跳转，不阻止点击事件
        if (e.target.tagName === 'A') {
            e.preventDefault();
        }
        fileInput.click();
    });
    
    // 文件输入框变化
    fileInput.addEventListener('change', function(e) {
        const files = Array.from(e.target.files);
        addFiles(files);
    });
    
    // 阻止默认的拖拽行为
    ['dragenter', 'dragover', 'dragleave', 'drop'].forEach(eventName => {
        dropArea.addEventListener(eventName, preventDefaults, false);
    });
    
    // 只在document上阻止拖拽，不影响点击
    ['dragenter', 'dragover'].forEach(eventName => {
        document.body.addEventListener(eventName, function(e) {
            if (e.target !== dropArea && !dropArea.contains(e.target)) {
                e.preventDefault();
                e.stopPropagation();
            }
        }, false);
    });
    
    // 高亮拖拽区域
    ['dragenter', 'dragover'].forEach(eventName => {
        dropArea.addEventListener(eventName, highlight, false);
    });
    
    ['dragleave', 'drop'].forEach(eventName => {
        dropArea.addEventListener(eventName, unhighlight, false);
    });
    
    // 处理拖拽文件
    dropArea.addEventListener('drop', handleDrop, false);
    
    function preventDefaults(e) {
        e.preventDefault();
        e.stopPropagation();
    }
    
    function highlight() {
        dropArea.classList.add('drag-over');
    }
    
    function unhighlight() {
        dropArea.classList.remove('drag-over');
    }
    
    function handleDrop(e) {
        if (fileInput.disabled) return;
        const dt = e.dataTransfer;
        const files = Array.from(dt.files);
        addFiles(files);
    }
    
    function addFiles(newFiles) {
        // 过滤允许的文件类型
        const validFiles = newFiles.filter(file => {
            const extension = file.name.split('.').pop().toLowerCase();
            return allowedTypes.includes(extension);
        });
        
        if (validFiles.length !== newFiles.length) {
            const invalidCount = newFiles.length - validFiles.length;
            alert(`有 ${invalidCount} 个文件格式不支持，已忽略。\\n支持的格式: ${allowedTypes.join(', ')}`);
        }
        
        // 添加有效文件到列表（避免重复）
        validFiles.forEach(file => {
            const exists = currentFiles.some(f => f.name === file.name && f.size === file.size);
            if (!exists) {
                currentFiles.push(file);
            }
        });
        
        updateFileList();
        updateFileInput();
    }
    
    function removeFile(index) {
        currentFiles.splice(index, 1);
        updateFileList();
        updateFileInput();
    }
    
    function updateFileList() {
        if (currentFiles.length === 0) {
            fileList.style.display = 'none';
            return;
        }
        
        fileList.style.display = 'block';
        selectedFiles.innerHTML = '';
        
        currentFiles.forEach((file, index) => {
            const fileItem = document.createElement('div');
            fileItem.className = 'file-item';
            const fileName = document.createElement('span');
            fileName.className = 'file-name';
            fileName.textContent = file.name;

            const fileSize = document.createElement('span');
            fileSize.className = 'file-size';
            fileSize.textContent = formatFileSize(file.size);

            const actions = document.createElement('div');
            actions.className = 'file-actions';
            actions.style.cssText = 'display:inline-block; margin-left:10px;';

            const previewButton = document.createElement('button');
            previewButton.type = 'button';
            previewButton.className = 'btn btn-sm btn-outline-secondary me-1';
            previewButton.title = '预览文件';
            previewButton.textContent = '预览';
            previewButton.addEventListener('click', function() {
                previewLocalFile(index);
            });

            const removeButton = document.createElement('button');
            removeButton.type = 'button';
            removeButton.className = 'remove-btn';
            removeButton.title = '移除文件';
            removeButton.textContent = '×';
            removeButton.addEventListener('click', function() {
                removeFileFromList(index);
            });

            actions.appendChild(previewButton);
            actions.appendChild(removeButton);
            fileItem.appendChild(fileName);
            fileItem.appendChild(fileSize);
            fileItem.appendChild(actions);
            selectedFiles.appendChild(fileItem);
        });
    }
    
    function updateFileInput() {
        // 创建新的文件列表
        const dt = new DataTransfer();
        currentFiles.forEach(file => {
            dt.items.add(file);
        });
        fileInput.files = dt.files;
    }
    
    function formatFileSize(bytes) {
        if (bytes === 0) return '0 B';
        const k = 1024;
        const sizes = ['B', 'KB', 'MB', 'GB'];
        const i = Math.floor(Math.log(bytes) / Math.log(k));
        return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
    }
    
    // 全局函数，供HTML调用
    window.removeFileFromList = function(index) {
        try {
            const file = currentFiles[index];
            if (file) {
                // 如果 file 上有临时预览 URL，则立即撤销并清理定时器
                try {
                    if (file._previewUrl) {
                        try { URL.revokeObjectURL(file._previewUrl); } catch (e) {}
                        file._previewUrl = null;
                    }
                    if (file._revokeTimer) {
                        clearTimeout(file._revokeTimer);
                        file._revokeTimer = null;
                    }
                } catch (e) {
                    // 忽略撤销错误
                }
            }

            currentFiles.splice(index, 1);
            updateFileList();
            updateFileInput();
        } catch (e) {
            console.error('removeFileFromList error:', e);
        }
    };

    // 全局函数：预览本地待上传文件（使用临时 Blob URL）
    window.previewLocalFile = function(index) {
        try {
            const file = currentFiles[index];
            if (!file) return;

            // 创建模态框容器（如果尚未创建）
            let modal = document.getElementById('localPreviewModal');
            if (!modal) {
                modal = document.createElement('div');
                modal.id = 'localPreviewModal';
                modal.className = 'modal fade';
                modal.innerHTML = `
                    <div class="modal-dialog modal-xl modal-dialog-centered">
                        <div class="modal-content">
                            <div class="modal-header">
                                <h5 class="modal-title">文件预览</h5>
                                <button type="button" class="btn-close" data-bs-dismiss="modal" aria-label="关闭"></button>
                            </div>
                            <div class="modal-body" style="max-height:80vh; overflow:auto;">
                                <div id="localPreviewContent"></div>
                            </div>
                            <div class="modal-footer">
                                <a id="localPreviewDownload" class="btn btn-sm btn-outline-secondary" href="#" download style="display:none;">⬇️ 下载</a>
                                <button type="button" class="btn btn-secondary" data-bs-dismiss="modal">关闭</button>
                            </div>
                        </div>
                    </div>`;
                document.body.appendChild(modal);

                // 当模态关闭时撤销任何临时 URL（如果 modal 关闭，说明用户结束预览）
                modal.addEventListener('hidden.bs.modal', function() {
                    try {
                        // 撤销所有文件上的 preview URL（保守清理）
                        currentFiles.forEach(f => {
                            try {
                                if (f && f._previewUrl) {
                                    try { URL.revokeObjectURL(f._previewUrl); } catch (e) {}
                                    f._previewUrl = null;
                                }
                                if (f && f._revokeTimer) {
                                    try { clearTimeout(f._revokeTimer); } catch (e) {}
                                    f._revokeTimer = null;
                                }
                            } catch (e) {}
                        });
                    } catch (e) {}
                });
            }

            const content = document.getElementById('localPreviewContent');
            const downloadLink = document.getElementById('localPreviewDownload');
            content.innerHTML = '';
            downloadLink.style.display = 'none';
            downloadLink.href = '#';

            const mime = file.type || '';
            const name = file.name || '文件';

            // 文本类型：使用 FileReader 直接读取并显示（避免使用 objectURL）
            if (mime.startsWith('text/') || /\.(txt|md|csv)$/i.test(name)) {
                const reader = new FileReader();
                reader.onload = function(e) {
                    const pre = document.createElement('pre');
                    pre.style.whiteSpace = 'pre-wrap';
                    pre.style.wordBreak = 'break-word';
                    pre.textContent = e.target.result;
                    content.appendChild(pre);
                };
                reader.onerror = function() {
                    content.innerHTML = '<div class="text-danger">无法读取文本内容</div>';
                };
                reader.readAsText(file, 'utf-8');
            }
            // 图片：使用 objectURL 嵌入 <img>
            else if (mime.startsWith('image/') || /\.(jpg|jpeg|png|gif|bmp|webp)$/i.test(name)) {
                let url = file._previewUrl;
                if (!url) {
                    url = URL.createObjectURL(file);
                    try { file._previewUrl = url; } catch (e) {}
                    try {
                        file._revokeTimer = setTimeout(() => {
                            try { URL.revokeObjectURL(url); } catch (e) {}
                            try { file._previewUrl = null; } catch (e) {}
                            try { file._revokeTimer = null; } catch (e) {}
                        }, 5 * 60 * 1000);
                    } catch (e) {}
                }
                const img = document.createElement('img');
                img.src = url;
                img.className = 'img-fluid';
                img.style.maxHeight = '70vh';
                content.appendChild(img);
                downloadLink.href = url;
                downloadLink.download = name;
                downloadLink.style.display = 'inline-block';
            }
            // PDF：使用 objectURL 嵌入 <iframe>
            else if (mime === 'application/pdf' || /\.pdf$/i.test(name)) {
                let url = file._previewUrl;
                if (!url) {
                    url = URL.createObjectURL(file);
                    try { file._previewUrl = url; } catch (e) {}
                    try {
                        file._revokeTimer = setTimeout(() => {
                            try { URL.revokeObjectURL(url); } catch (e) {}
                            try { file._previewUrl = null; } catch (e) {}
                            try { file._revokeTimer = null; } catch (e) {}
                        }, 5 * 60 * 1000);
                    } catch (e) {}
                }
                const iframe = document.createElement('iframe');
                iframe.src = url;
                iframe.style.width = '100%';
                iframe.style.height = '70vh';
                iframe.frameBorder = '0';
                content.appendChild(iframe);
                downloadLink.href = url;
                downloadLink.download = name;
                downloadLink.style.display = 'inline-block';
            }
            // 其他文件类型：提示并提供下载链接（不自动下载）
            else {
                let url = file._previewUrl;
                if (!url) {
                    url = URL.createObjectURL(file);
                    try { file._previewUrl = url; } catch (e) {}
                    try {
                        file._revokeTimer = setTimeout(() => {
                            try { URL.revokeObjectURL(url); } catch (e) {}
                            try { file._previewUrl = null; } catch (e) {}
                            try { file._revokeTimer = null; } catch (e) {}
                        }, 5 * 60 * 1000);
                    } catch (e) {}
                }
                content.innerHTML = `<div>此文件类型无法在浏览器内预览。您可以点击下方“下载”按钮在本地打开。</div>`;
                downloadLink.href = url;
                downloadLink.download = name;
                downloadLink.style.display = 'inline-block';
            }

            // 显示模态框
            const bsModal = new bootstrap.Modal(modal);
            bsModal.show();

        } catch (e) {
            alert('无法预览该文件: ' + (e && e.message ? e.message : e));
        }
    };

    // 页面卸载时撤销所有尚未撤销的 Blob URL
    window.addEventListener('beforeunload', function() {
        try {
            currentFiles.forEach(file => {
                try {
                    if (file && file._previewUrl) {
                        try { URL.revokeObjectURL(file._previewUrl); } catch (e) {}
                        file._previewUrl = null;
                    }
                    if (file && file._revokeTimer) {
                        try { clearTimeout(file._revokeTimer); } catch (e) {}
                        file._revokeTimer = null;
                    }
                } catch (e) {}
            });
        } catch (e) {}
    });
}

async function refreshUploads() {
    const list = document.getElementById('uploadList');
    try {
        const response = await fetch('/api/uploads', {cache:'no-store'});
        const {files} = await response.json();
        list.textContent = files.length ? '' : '暂无暂存文件';
        document.getElementById('clearUploads').hidden = !files.length;
        files.forEach(file => {
            const row = document.createElement('div');
            row.className = 'upload-entry';
            row.innerHTML = '<div><strong></strong><small></small></div><div class="btn-group"><a class="btn btn-outline-primary btn-sm" target="_blank" rel="noopener">预览</a><button type="button" class="btn btn-outline-danger btn-sm">清理</button></div>';
            row.querySelector('strong').textContent = file.name;
            row.querySelector('small').textContent = file.size_str + ' · ' + file.upload_time;
            row.querySelector('a').href = '/preview/' + encodeURIComponent(file.name);
            row.querySelector('button').onclick = () => deleteFile(file.name);
            list.appendChild(row);
        });
    } catch (_) { showAlert('warning', '暂存列表更新失败，请刷新页面'); }
}

async function deleteFile(filename) {
    const title = filename ? '“' + filename + '”' : '服务器上所有用户的上传文件';
    if (!confirm('确定清理' + title + '？清理后无法恢复，已提交的打印任务会继续。')) return;
    try {
        const response = await fetch(filename ? '/api/delete_file' : '/api/delete_all_files', {
            method: 'POST', headers: {'Content-Type':'application/json'},
            body: JSON.stringify({filename})
        });
        const data = await response.json();
        showAlert(data.success ? 'success' : 'danger', data.message || data.error);
        refreshUploads();
    } catch (_) { showAlert('warning', '无法确认清理结果，请刷新页面'); }
}

// 显示提示消息
function showAlert(type, message) {
    // 创建提示框
    const alertDiv = document.createElement('div');
    alertDiv.className = `alert alert-${type} toast-alert`;
    alertDiv.style.position = 'fixed';
    alertDiv.style.top = '12px';
    alertDiv.style.right = '12px';
    alertDiv.style.zIndex = '9999';
    alertDiv.style.maxWidth = 'min(420px, calc(100vw - 24px))';
    alertDiv.style.whiteSpace = 'pre-wrap';
    alertDiv.appendChild(document.createTextNode(String(message)));
    const closeButton = document.createElement('button');
    closeButton.type = 'button';
    closeButton.className = 'btn-close';
    closeButton.setAttribute('aria-label', 'Close');
    closeButton.style.flexShrink = '0';
    closeButton.addEventListener('click', () => alertDiv.remove());
    alertDiv.appendChild(closeButton);
    
    document.body.appendChild(alertDiv);
    
    // 3秒后自动消失
    setTimeout(() => {
        if (alertDiv.parentElement) {
            alertDiv.remove();
        }
    }, 3000);
}

// 清空所有扫描文件
function clearAllScannedFiles() {
    const filesList = document.getElementById('scannedFilesList');
    
    // 检查是否有文件
    if (!filesList.textContent.includes('个扫描文件')) {
        showAlert('info', '暂无扫描文件需要清空');
        return;
    }
    
    // 确认删除
    if (!confirm('确定要清空所有扫描文件吗？此操作不可恢复。')) {
        return;
    }
    
    const clearButton = document.querySelector('button[onclick="clearAllScannedFiles()"]');
    if (clearButton) {
        clearButton.disabled = true;
        clearButton.innerHTML = '清空中...';
    }
    
    fetch('/api/clear_scanned_files', {
        method: 'POST',
        headers: {
            'Content-Type': 'application/json'
        }
    })
    .then(response => response.json())
    .then(data => {
        if (data.status === 'success') {
            showAlert('success', `已清空 ${data.deleted_count} 个扫描文件`);
            refreshScannedFiles();
        } else {
            showAlert('danger', `清空失败: ${data.error || data.message}`);
        }
    })
    .catch(error => {
        console.error('清空扫描文件时发生错误:', error);
        showAlert('danger', `网络错误: ${error.message}`);
    })
    .finally(() => {
        if (clearButton) {
            clearButton.disabled = false;
            clearButton.innerHTML = ' 清空队列';
        }
    });
}

// ================== 扫描文件管理功能 ==================

// 刷新扫描文件列表
function refreshScannedFiles() {
    const refreshButton = document.querySelector('button[onclick="refreshScannedFiles()"]');
    const originalText = refreshButton ? refreshButton.innerHTML : '';
    
    if (refreshButton) {
        refreshButton.disabled = true;
        refreshButton.innerHTML = '刷新中...';
    }
    
    fetch('/api/scanned_files')
        .then(response => response.json())
        .then(data => {
            if (data.success) {
                displayScannedFiles(data.files);
            } else {
                console.error('获取扫描文件列表失败:', data.error);
                document.getElementById('scannedFilesList').innerHTML = 
                    `<div class="text-center text-danger py-4">
                        <i class="bi bi-exclamation-circle" style="font-size: 2em;"></i>
                        <p class="mt-2">获取扫描文件失败: ${escapeHtml(data.error || '未知错误')}</p>
                    </div>`;
            }
        })
        .catch(error => {
            console.error('获取扫描文件列表时发生错误:', error);
            document.getElementById('scannedFilesList').innerHTML = 
                `<div class="text-center text-danger py-4">
                    <i class="bi bi-wifi-off" style="font-size: 2em;"></i>
                    <p class="mt-2">网络错误: ${escapeHtml(error.message || error)}</p>
                </div>`;
        })
        .finally(() => {
            if (refreshButton) {
                refreshButton.disabled = false;
                refreshButton.innerHTML = originalText;
            }
        });
}

// 显示扫描文件列表（按批次成组，每组独立全选 + 批量下载）
function displayScannedFiles(files) {
    const filesList = document.getElementById('scannedFilesList');

    if (!files || files.length === 0) {
        filesList.innerHTML =
            `<div class="text-center text-muted py-4">
                <i class="bi bi-folder2-open" style="font-size: 2em;"></i>
                <p class="mt-2">暂无扫描文件</p>
                <small>扫描完成的文件会显示在这里</small>
            </div>`;
        return;
    }

    // 按 batch 字段分组，保持文件列表中的顺序
    const groups = Object.create(null);
    files.forEach(f => {
        const key = f.batch || '其它';
        if (!groups[key]) groups[key] = [];
        groups[key].push(f);
    });
    const keys = Object.keys(groups);
    let html = `<div class="mb-3 text-muted">共 ${files.length} 个扫描文件，${keys.length} 个批次</div>`;

    keys.forEach((batch, gi) => {
        const items = groups[batch];
        const gid = 'batch_' + gi;
        html += `
            <div class="card mb-3">
                <div class="card-header d-flex justify-content-between align-items-center flex-wrap">
                    <span><i class="bi bi-folder2-open"></i> <strong>${escapeHtml(batch)}</strong>
                        <span class="badge bg-secondary ms-2">${items.length} 张</span></span>
                    <div class="btn-group btn-group-sm">
                        <button type="button" class="btn btn-outline-secondary" onclick="toggleBatchFiles('${gid}')">全选/取消</button>
                        <button type="button" class="btn btn-success" data-batch-download="${escapeAttr(batch)}">下载本批 (ZIP)</button>
                    </div>
                </div>
                <div class="table-responsive">
                    <table class="table table-hover mb-0">
                        <thead class="table-light">
                            <tr><th>选择</th><th>文件名</th><th>类型</th><th>大小</th><th>创建时间</th><th>操作</th></tr>
                        </thead>
                        <tbody>
        `;
        items.forEach(file => {
            const typeIcon = getFileTypeIcon(file.type, file.extension);
            const canPreview = file.type === 'image';
            const fn = escapeHtml(file.filename);
            const fnAttr = escapeAttr(file.filename);
            const extension = escapeHtml(file.extension).toUpperCase();
            html += `
                <tr>
                    <td><input type="checkbox" class="scan-file-checkbox ${gid}" value="${fn}" data-batch="${escapeAttr(batch)}" aria-label="选择 ${fn}"></td>
                    <td>${typeIcon} ${canPreview ?
                        `<a href="#" data-file-action="preview" data-filename="${fnAttr}" class="text-decoration-none">${fn}</a>` : fn}</td>
                    <td><span class="badge bg-secondary">${extension}</span></td>
                    <td class="text-muted">${escapeHtml(file.size_str)}</td>
                    <td class="text-muted">${escapeHtml(file.created)}</td>
                    <td>
                        <div class="btn-group btn-group-sm">
                            ${canPreview ? `<button class="btn btn-outline-info" data-file-action="preview" data-filename="${fnAttr}">预览</button>` : ''}
                            <button class="btn btn-outline-success" data-file-action="download" data-filename="${fnAttr}">下载</button>
                            <button class="btn btn-outline-primary" data-file-action="print" data-filename="${fnAttr}">打印</button>
                            <button class="btn btn-outline-danger" data-file-action="delete" data-filename="${fnAttr}">删除</button>
                        </div>
                    </td>
                </tr>
            `;
        });
        html += `</tbody></table></div></div>`;
    });

    // 全局：跨批次勾选打包
    html += `
        <div class="mb-3 d-flex justify-content-between align-items-center flex-wrap">
            <span class="text-muted small">勾选多个文件可跨批次打包下载</span>
            <button type="button" class="btn btn-success" onclick="batchDownloadScannedFiles()">批量下载选中 (ZIP)</button>
        </div>
    `;
    filesList.innerHTML = html;
    filesList.querySelectorAll('[data-batch-download]').forEach(button => {
        button.addEventListener('click', function() {
            downloadBatchFiles(this.getAttribute('data-batch-download'));
        });
    });
    filesList.querySelectorAll('[data-file-action]').forEach(button => {
        button.addEventListener('click', function(event) {
            if (this.tagName === 'A') event.preventDefault();
            const filename = this.getAttribute('data-filename');
            const action = this.getAttribute('data-file-action');
            if (action === 'preview') previewScannedFile(filename);
            else if (action === 'download') downloadScannedFile(filename);
            else if (action === 'print') printScannedFile(filename);
            else if (action === 'delete') deleteScannedFile(filename);
        });
    });
}

// Escape untrusted file names and status text before inserting them into HTML.
function escapeHtml(s) {
    return String(s == null ? '' : s)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
}

function escapeAttr(s) {
    return escapeHtml(s);
}

// 全选/取消某个批次
function toggleBatchFiles(gid) {
    const boxes = document.querySelectorAll('.' + gid);
    if (!boxes.length) return;
    let allChecked = true;
    for (let i = 0; i < boxes.length; i++) { if (!boxes[i].checked) { allChecked = false; break; } }
    for (let i = 0; i < boxes.length; i++) { boxes[i].checked = !allChecked; }
}

// 下载某个批次的全部文件
function downloadBatchFiles(batch) {
    const boxes = document.querySelectorAll('.scan-file-checkbox[data-batch="' + batch + '"]');
    const files = [];
    for (let i = 0; i < boxes.length; i++) { files.push(boxes[i].value); }
    if (!files.length) { showAlert('warning', '该批次没有可下载的文件'); return; }
    fetch('/api/scanned_files/batch/download', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ files: files })
    })
    .then(r => { if (!r.ok) return r.json().then(d => { throw new Error(d.error || '下载失败'); }); return r.blob(); })
    .then(blob => {
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = '批次_' + batch + '.zip';
        document.body.appendChild(a); a.click(); document.body.removeChild(a);
        setTimeout(() => URL.revokeObjectURL(url), 5000);
        showAlert('success', ' 批次下载完成');
    })
    .catch(e => showAlert('danger', ' 下载失败: ' + (e.message || e)));
}

// 获取文件类型图标
function getFileTypeIcon(type, extension) {
    switch (type) {
        case 'image':
            return '️';
        case 'pdf':
            return '';
        default:
            return '';
    }
}

// 预览扫描文件
function previewScannedFile(filename) {
    const encodedFilename = encodeURIComponent(filename);
    const modal = document.createElement('div');
    modal.className = 'modal fade';
    modal.innerHTML = `
        <div class="modal-dialog modal-lg">
            <div class="modal-content">
                <div class="modal-header">
                    <h5 class="modal-title"> 扫描文件预览: ${escapeHtml(filename)}</h5>
                    <button type="button" class="btn-close" data-bs-dismiss="modal"></button>
                </div>
                <div class="modal-body text-center">
                    <img src="/api/scanned_files/${encodedFilename}/preview"
                         class="img-fluid" 
                         style="max-height: 70vh;" 
                         onerror="this.src='data:image/svg+xml;base64,PHN2ZyB3aWR0aD0iMjAwIiBoZWlnaHQ9IjIwMCIgeG1sbnM9Imh0dHA6Ly93d3cudzMub3JnLzIwMDAvc3ZnIj48cmVjdCB3aWR0aD0iMTAwJSIgaGVpZ2h0PSIxMDAlIiBmaWxsPSIjZGRkIi8+PHRleHQgeD0iNTAlIiB5PSI1MCUiIGZvbnQtc2l6ZT0iMTIiIHRleHQtYW5jaG9yPSJtaWRkbGUiIGR5PSIuM2VtIj7ml6Dms5XpooTop4g8L3RleHQ+PC9zdmc+'; this.alt='预览失败';"
                         alt="扫描文件预览">
                </div>
                <div class="modal-footer">
                    <button type="button" class="btn btn-success" data-file-action="download" data-filename="${escapeAttr(filename)}">
                         下载
                    </button>
                    <button type="button" class="btn btn-primary" data-file-action="print" data-filename="${escapeAttr(filename)}">
                        ️ 打印
                    </button>
                    <button type="button" class="btn btn-secondary" data-bs-dismiss="modal">关闭</button>
                </div>
            </div>
        </div>
    `;
    
    document.body.appendChild(modal);
    modal.querySelectorAll('[data-file-action]').forEach(button => {
        button.addEventListener('click', function() {
            const action = this.getAttribute('data-file-action');
            if (action === 'download') downloadScannedFile(filename);
            if (action === 'print') printScannedFile(filename);
        });
    });
    const bsModal = new bootstrap.Modal(modal);
    bsModal.show();
    
    // 模态框关闭后移除DOM元素
    modal.addEventListener('hidden.bs.modal', () => {
        document.body.removeChild(modal);
    });
}

// 下载扫描文件
function downloadScannedFile(filename) {
    const link = document.createElement('a');
    link.href = `/api/scanned_files/${encodeURIComponent(filename)}`;
    link.download = filename;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    
    showAlert('info', ` 正在下载: ${filename}`);
}

// 全选 / 取消全选扫描文件
function toggleAllScannedFiles() {
    const boxes = document.querySelectorAll('.scan-file-checkbox');
    if (!boxes.length) return;
    const allChecked = Array.from(boxes).every(b => b.checked);
    boxes.forEach(b => { b.checked = !allChecked; });
}

// 批量下载选中文件（未选中任何文件时打包全部）
function batchDownloadScannedFiles() {
    const selected = Array.from(document.querySelectorAll('.scan-file-checkbox:checked'))
        .map(b => b.value);
    const payload = selected.length ? { files: selected } : { files: [] };

    fetch('/api/scanned_files/batch/download', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload)
    })
    .then(response => {
        if (!response.ok) {
            return response.json().then(d => { throw new Error(d.error || '批量下载失败'); });
        }
        const count = response.headers.get('X-Files-Count') || '?';
        const disposition = response.headers.get('Content-Disposition') || '';
        let filename = `扫描文件_${Date.now()}.zip`;
        const m = disposition.match(/filename\*?=(?:UTF-8'' )?([^;]+)/i);
        if (m) {
            try { filename = decodeURIComponent(m[1].replace(/^"|"$/g, '')); } catch(e) {}
        }
        return response.blob().then(blob => ({ blob, filename, count }));
    })
    .then(({ blob, filename, count }) => {
        const url = URL.createObjectURL(blob);
        const link = document.createElement('a');
        link.href = url;
        link.download = filename;
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        setTimeout(() => URL.revokeObjectURL(url), 5000);
        showAlert('success', ` 批量下载完成，共 ${count} 个文件`);
    })
    .catch(error => {
        console.error('批量下载失败:', error);
        showAlert('danger', ` 批量下载失败: ${error.message || error}`);
    });
}

// 打印扫描文件
function printScannedFile(filename) {
    const printerSelect = document.getElementById('printerSelect');
    const copiesInput = document.getElementById('copiesInput');
    
    if (!printerSelect || !printerSelect.value) {
        showAlert('warning', '️ 请先选择打印机');
        return;
    }
    
    const printer = printerSelect.value;
    const copies = copiesInput ? parseInt(copiesInput.value) || 1 : 1;
    
    if (confirm(`确定要打印扫描文件 "${filename}" 吗？\\n\\n打印机: ${printer}\\n份数: ${copies}`)) {
        fetch(`/api/scanned_files/${encodeURIComponent(filename)}/print`, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json'
            },
            body: JSON.stringify({
                printer: printer,
                copies: copies
            })
        })
        .then(response => response.json())
        .then(data => {
            if (data.success) {
                showAlert('success', ` ${data.message}`);
            } else {
                showAlert('danger', ` 打印失败: ${data.error}`);
            }
        })
        .catch(error => {
            console.error('打印扫描文件时发生错误:', error);
            showAlert('danger', ` 打印时发生网络错误: ${error.message}`);
        });
    }
}

// 删除扫描文件
function deleteScannedFile(filename) {
    if (confirm(`确定要删除扫描文件 "${filename}" 吗？\\n\\n删除后无法恢复！`)) {
        fetch(`/api/scanned_files/${encodeURIComponent(filename)}/delete`, {
            method: 'DELETE'
        })
        .then(response => response.json())
        .then(data => {
            if (data.success) {
                showAlert('success', ` ${data.message}`);
                // 刷新扫描文件列表
                refreshScannedFiles();
            } else {
                showAlert('danger', ` 删除失败: ${data.error}`);
            }
        })
        .catch(error => {
            console.error('删除扫描文件时发生错误:', error);
            showAlert('danger', ` 删除时发生网络错误: ${error.message}`);
        });
    }
}

</script>
</body>
</html>
'''
 
# 允许的文件类型
ALLOWED_EXT = {'pdf', 'jpg', 'jpeg', 'png', 'txt', 'doc', 'docx', 'ppt', 'pptx', 'xls', 'xlsx'}
 
def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXT

def get_client_ip():
    """获取当前请求客户端IP（支持内网穿透的 X-Forwarded-For）。

    仅用于日志与扫描任务进度记录，不做任何文件隔离。
    """
    try:
        forwarded = request.headers.get('X-Forwarded-For', '')
        if forwarded:
            return forwarded.split(',')[0].strip() or (request.remote_addr or '未知IP')
        return request.remote_addr or '未知IP'
    except Exception:
        return '未知IP'


def get_client_info():
    """获取客户端设备信息"""
    try:
        # 获取客户端IP
        client_ip = request.remote_addr or '未知IP'
        
        # 尝试通过各种方式获取计算机名/设备名
        device_name = None
        
        # 方法0: 优先检查表单中的设备名 (最准确的方法)
        try:
            form_device = request.form.get('device_name') if hasattr(request, 'form') and request.form else None
            if form_device:
                device_name = form_device.strip()
        except Exception:
            # 如果无法访问表单数据（比如JSON请求），跳过
            pass
        
        # 方法0.5: 检查是否有自定义的设备名请求头 (客户端可以主动发送)
        if not device_name:
            custom_device = request.headers.get('X-Device-Name') or request.headers.get('Device-Name')
            if custom_device:
                try:
                    # 解码URL编码的设备名
                    import urllib.parse
                    device_name = urllib.parse.unquote(custom_device.strip())
                except Exception:
                    device_name = custom_device.strip()
        
        # 方法1: 检查HTTP请求头中的计算机名信息
        user_agent = request.headers.get('User-Agent', '')
        
        # 方法2: 尝试通过IP地址反向解析获取计算机名
        try:
            import socket
            if client_ip and client_ip != '127.0.0.1' and client_ip != 'localhost':
                try:
                    hostname = socket.gethostbyaddr(client_ip)[0]
                    if hostname and hostname != client_ip:
                        # 尝试处理中文计算机名
                        try:
                            # 如果是中文，尝试正确编码
                            if any(ord(c) > 127 for c in hostname):
                                # 检测到非ASCII字符（可能是中文）
                                hostname_safe = hostname.encode('utf-8', errors='ignore').decode('utf-8', errors='ignore')
                                if hostname_safe:
                                    device_name = hostname_safe
                                else:
                                    device_name = hostname
                                print(f"检测到中文计算机名: {hostname}")
                            else:
                                device_name = hostname
                        except Exception as e:
                            print(f"计算机名编码处理异常: {e}，使用原值")
                            device_name = hostname
                except socket.herror as e:
                    # DNS反向解析失败（正常情况，继续尝试其他方法）
                    print(f"无法通过DNS反向解析获取计算机名 (IP: {client_ip})")
                except UnicodeDecodeError as e:
                    # 可能是中文计算机名导致的解码错误
                    print(f"计算机名可能包含中文字符，解码失败: {e}")
                    print(f"  建议在系统设置中将计算机名改为英文")
                except Exception as e:
                    print(f"获取计算机名异常: {type(e).__name__}: {e}")
        except Exception as e:
            print(f"socket操作异常: {type(e).__name__}: {e}")
        
        # 方法3: 从User-Agent中提取更详细的设备信息
        if user_agent:
            import re
            
            # Android设备 - 提取具体型号
            if 'android' in user_agent.lower():
                # 尝试多种Android设备型号模式
                patterns = [
                    r'Android.*?;\s*([^)]+?)\s*Build/',  # 标准Android模式
                    r'Android.*?;\s*(.*?)\)',  # 备用模式
                    r'\(([^;]+);\s*wv\)',  # WebView模式
                ]
                for pattern in patterns:
                    match = re.search(pattern, user_agent)
                    if match:
                        model = match.group(1).strip()
                        # 清理一些常见的无用信息
                        model = re.sub(r'^\w+\s*', '', model)  # 移除开头的语言代码
                        if model and len(model) > 2 and model not in ['Mobile', 'Mobile Safari', 'Safari']:
                            device_name = model
                            break
            
            # iPhone设备 - 提取型号
            elif 'iphone' in user_agent.lower():
                iphone_match = re.search(r'iPhone\s*OS\s*[\d_]+.*?\)', user_agent)
                if iphone_match:
                    # 尝试提取更具体的iPhone型号信息
                    cpu_match = re.search(r'iPhone(\d+,\d+)', user_agent)
                    if cpu_match:
                        device_name = f"iPhone({cpu_match.group(1)})"
                    else:
                        device_name = "iPhone"
                else:
                    device_name = "iPhone"
            
            # iPad设备
            elif 'ipad' in user_agent.lower():
                ipad_match = re.search(r'iPad(\d+,\d+)', user_agent)
                if ipad_match:
                    device_name = f"iPad({ipad_match.group(1)})"
                else:
                    device_name = "iPad"
            
            # Windows设备 - 尝试提取Windows版本
            elif 'windows' in user_agent.lower():
                win_match = re.search(r'Windows NT ([\d.]+)', user_agent)
                if win_match:
                    version = win_match.group(1)
                    version_names = {
                        '10.0': 'Win10/11',
                        '6.3': 'Win8.1',
                        '6.2': 'Win8',
                        '6.1': 'Win7'
                    }
                    win_version = version_names.get(version, f'Windows NT {version}')
                    if not device_name:  # 如果没有通过DNS获取到计算机名
                        device_name = f"{win_version}电脑"
                else:
                    if not device_name:
                        device_name = "Windows电脑"
            
            # Mac设备
            elif 'mac' in user_agent.lower() or 'macintosh' in user_agent.lower():
                mac_match = re.search(r'Mac OS X ([\d_]+)', user_agent)
                if mac_match:
                    mac_version = mac_match.group(1).replace('_', '.')
                    if not device_name:
                        device_name = f"macOS {mac_version}"
                else:
                    if not device_name:
                        device_name = "Mac电脑"
            
            # Linux设备
            elif 'linux' in user_agent.lower():
                if not device_name:
                    device_name = "Linux电脑"
        
        # 如果所有方法都失败，使用默认值
        if not device_name:
            device_name = "未知设备"
        
        return f"{client_ip}({device_name})"
    except Exception as e:
        return f"未知客户端(获取信息失败: {e})"

def log_print(filename, printer, copies, duplex, papersize, quality, client_info=None):
    # 改进双面打印日志显示
    duplex_text = {
        1: "单面",
        2: "双面(长边翻转)",
        3: "双面(短边翻转)"
    }.get(int(duplex), f"未知({duplex})")
    
    # 如果没有提供客户端信息，尝试获取
    if client_info is None:
        try:
            client_info = get_client_info()
        except:
            client_info = "未知客户端"
    
    try:
        # 尝试确保所有字符串都能正确编码为UTF-8
        filename_safe = filename.encode('utf-8', errors='replace').decode('utf-8')
        printer_safe = printer.encode('utf-8', errors='replace').decode('utf-8')
        client_info_safe = client_info.encode('utf-8', errors='replace').decode('utf-8')
        
        log_file_write(f"{datetime.now()} 客户端: {client_info_safe} 打印: {filename_safe} 打印机: {printer_safe} 份数: {copies} 模式: {duplex_text} 纸张: {papersize} 质量: {quality}\n")
    except Exception as e:
        # 如果日志写入失败，至少输出错误提示
        try:
            print(f"日志写入失败: {e}")
            print(f"  → 可能原因: 文件路径或文件名包含非法字符")
            print(f"  → 日志文件路径: {LOG_FILE}")
            print(f"  → 建议检查计算机名和路径是否包含中文")
        except:
            pass

def log_scan(scanner_name, scan_format, client_info, message):
    """记录扫描操作日志"""
    try:
        log_file_write(f"{datetime.now()} 客户端: {client_info} 扫描: 扫描仪={scanner_name} 格式={scan_format} 结果={message}\n")
    except Exception as e:
        print(f"记录扫描日志失败: {e}")

def _file_batch_name(filename):
    """从文件名推断批次名，用于「扫描文件管理」按批次成组。

    新格式：合同_001.jpg / scan_20261215_001.jpg -> batch=合同 / scan_20261215
    旧格式：scan_20261215_191806_266_001.jpg -> batch=scan_20261215（按日期归组）
    """
    base = os.path.splitext(filename)[0]
    # 旧格式优先：scan_YYYYMMDD_HHMMSS_mmm_001 -> scan_YYYYMMDD
    m2 = re.match(r'^(scan_\d{8})_\d{6}_\d+_\d+$', base)
    if m2:
        return m2.group(1)
    # 新格式：末尾 _数字 去掉即为批次名（合同_001 / scan_20261215_001）
    m = re.match(r'^(.*)_\d+$', base)
    if m:
        return m.group(1)
    return base


def get_scanned_files():
    """获取扫描文件列表"""
    files = []
    try:
        # 确保扫描目录存在
        scan_folder = path_manager.get_scan_dir()
        if not os.path.exists(scan_folder):
            os.makedirs(scan_folder)
            return files
        
        # 获取所有扫描文件
        for filename in os.listdir(scan_folder):
            filepath = safe_child_path(scan_folder, filename)
            if filepath and os.path.isfile(filepath) and not filename.startswith('.'):
                try:
                    # 获取文件信息
                    stat_result = os.stat(filepath)
                    file_size = stat_result.st_size
                    created_time = datetime.fromtimestamp(stat_result.st_ctime)
                    
                    # 获取文件扩展名
                    file_ext = os.path.splitext(filename)[1].lower()
                    
                    # 确定文件类型
                    if file_ext in ['.jpg', '.jpeg', '.png', '.bmp', '.tiff', '.tif']:
                        file_type = 'image'
                    elif file_ext == '.pdf':
                        file_type = 'pdf'
                    else:
                        file_type = 'other'
                    
                    files.append({
                        'filename': filename,
                        'filepath': filepath,
                        'size': file_size,
                        'size_str': format_file_size(file_size),
                        'created': created_time.strftime('%Y-%m-%d %H:%M:%S'),
                        'type': file_type,
                        'extension': file_ext,
                        'batch': _file_batch_name(filename)
                    })
                    
                except Exception as e:
                    print(f"读取扫描文件 {filename} 信息失败: {e}")
                    continue
        
        # 按创建时间倒序排列
        files.sort(key=lambda x: x['created'], reverse=True)
        
    except Exception as e:
        print(f"获取扫描文件列表失败: {e}")
    
    return files

def format_file_size(size_bytes):
    """格式化文件大小"""
    if size_bytes == 0:
        return "0 B"
    size_names = ["B", "KB", "MB", "GB"]
    i = int(math.floor(math.log(size_bytes, 1024)))
    p = math.pow(1024, i)
    s = round(size_bytes / p, 2)
    return f"{s} {size_names[i]}"

def print_file_with_settings(filepath, printer_name, copies=1, duplex=1, papersize='A4', quality='normal'):
    """使用获取到的真实打印设置进行打印"""
    if os.path.splitext(filepath)[1].lower() in ('.jpg', '.jpeg', '.png', '.bmp', '.gif', '.tif', '.tiff'):
        return print_photo(filepath, printer_name, copies, duplex, papersize, quality)
    # 保存原始打印机双面设置（如果需要临时修改）
    saved_duplex = None
    
    try:
        # 如果是 UNC 共享打印机（形如 \\server\printer），尝试建立连接并刷新缓存
        try:
            ensure_printer_connection(printer_name)
        except Exception:
            pass

        print(f"开始打印文件: {filepath}")
        print(f"目标打印机: {printer_name}")
        print(f"打印份数: {copies}")
        print(f"双面设置: {duplex}")
        print(f"纸张大小: {papersize}")
        print(f"打印质量: {quality}")

        # 获取文件扩展名
        file_ext = os.path.splitext(filepath)[1].lower()

        # 如果需要双面打印，先临时启用打印机的双面功能
        if duplex > 1:
            print(f"检测到双面打印需求，准备临时修改打印机设置...")
            saved_duplex = apply_printer_duplex_setting(printer_name, duplex)
            if saved_duplex is not None:
                print(f"已保存打印机原始设置，将在打印完成后恢复")
            time.sleep(0.5)  # 等待设置生效

        # 优先尝试原生 API 打印（支持 DEVMODE，确保双面设置生效）
        def try_native_print():
            try:
                devmode = apply_printer_settings(printer_name, copies, duplex, papersize, quality)
                if devmode is None:
                    print("未能获取有效 DEVMODE，跳过原生打印")
                    return False
                printer_handle = win32print.OpenPrinter(printer_name)
                try:
                    # 打开打印任务
                    doc_info = {
                        'pDocName': os.path.basename(filepath),
                        'pOutputFile': None,
                        'pDatatype': None
                    }
                    job_id = win32print.StartDocPrinter(printer_handle, 1, doc_info)
                    win32print.StartPagePrinter(printer_handle)
                    # 读取文件内容并写入打印机
                    with open(filepath, 'rb') as f:
                        data = f.read()
                        win32print.WritePrinter(printer_handle, data)
                    win32print.EndPagePrinter(printer_handle)
                    win32print.EndDocPrinter(printer_handle)
                    print("原生打印成功，双面参数已生效")
                    return True
                finally:
                    win32print.ClosePrinter(printer_handle)
            except Exception as e:
                print(f"原生打印失败: {e}")
                return False

        if file_ext in ['.pdf', '.txt']:
            if try_native_print():
                print("打印成功")
                return True
            else:
                print("原生打印未成功，回退到外部程序打印")

        # 其它类型或原生打印失败，回退原有逻辑
        if file_ext == '.pdf':
            return print_pdf_with_settings(filepath, printer_name, copies, duplex, papersize, quality)
        elif file_ext in ['.doc', '.docx', '.xls', '.xlsx', '.ppt', '.pptx']:
            return print_office_silent(filepath, printer_name, copies)
        elif file_ext == '.txt':
            return print_text_file_simple(filepath, printer_name, copies)
        else:
            print(f"未知文件类型 {file_ext}，尝试使用系统默认打印方式")
            return print_with_shell_execute(filepath, printer_name, copies)

    except Exception as e:
        print(f"打印操作失败: {e}")
        return print_file_silent_fallback(filepath, printer_name, copies)
    
    finally:
        # 打印完成后，恢复原始打印机设置
        if saved_duplex is not None:
            print("打印任务完成，准备恢复打印机设置...")
            time.sleep(1)  # 等待打印队列处理
            restore_printer_duplex_setting(printer_name, saved_duplex)
            print("打印机设置已恢复")


def validate_duplex_setting(printer_name, duplex_value):
    """验证双面打印设置是否被打印机支持"""
    try:
        # 获取打印机能力
        caps = get_printer_capabilities(printer_name)
        
        # 如果要求双面打印但打印机不支持
        if duplex_value > 1 and not caps.get('duplex_support', False):
            print(f"️ 打印机 '{printer_name}' 不支持双面打印，将改为单面打印")
            return 1  # 强制改为单面
        
        # DC_DUPLEX 不区分翻转方向，保留用户请求，由驱动校验。
        return duplex_value
        
    except Exception as e:
        print(f"验证双面设置时出错: {e}，使用原设置")
        return duplex_value

def save_printer_duplex_setting(printer_name):
    """保存打印机当前的双面打印设置，用于后续恢复"""
    try:
        printer_handle = win32print.OpenPrinter(printer_name)
        try:
            devmode = win32print.GetPrinter(printer_handle, 2)['pDevMode']
            if devmode:
                current_duplex = devmode.Duplex
                print(f"保存打印机当前双面设置: {current_duplex}")
                return current_duplex
        finally:
            win32print.ClosePrinter(printer_handle)
    except Exception as e:
        print(f"保存打印机双面设置失败: {e}")
    return None


def restore_printer_duplex_setting(printer_name, original_duplex):
    """恢复打印机的原始双面打印设置"""
    if original_duplex is None:
        print("跳过恢复：未保存原始设置")
        return False
    
    try:
        printer_handle = win32print.OpenPrinter(printer_name)
        try:
            devmode = win32print.GetPrinter(printer_handle, 2)['pDevMode']
            if devmode:
                # 恢复原始双面设置
                devmode.Duplex = original_duplex
                devmode.Fields |= win32con.DM_DUPLEX
                
                # 应用到打印机默认设置
                win32print.SetPrinter(printer_name, 2, {'pDevMode': devmode}, 0)
                print(f"已恢复打印机双面设置为: {original_duplex}")
                return True
        finally:
            win32print.ClosePrinter(printer_handle)
    except Exception as e:
        print(f"恢复打印机双面设置失败: {e}")
    
    return False


def apply_printer_duplex_setting(printer_name, duplex):
    """临时应用打印机双面设置到打印机硬件配置"""
    if duplex == 1:
        print("单面打印，无需临时修改打印机设置")
        return None
    
    try:
        # 保存当前设置
        original_duplex = save_printer_duplex_setting(printer_name)
        
        # 应用新的双面设置
        printer_handle = win32print.OpenPrinter(printer_name)
        try:
            devmode = win32print.GetPrinter(printer_handle, 2)['pDevMode']
            if devmode:
                if duplex == 2:
                    devmode.Duplex = win32con.DMDUP_VERTICAL
                    print("临时启用打印机: 双面打印 - 长边翻转")
                elif duplex == 3:
                    devmode.Duplex = win32con.DMDUP_HORIZONTAL
                    print("临时启用打印机: 双面打印 - 短边翻转")
                
                devmode.Fields |= win32con.DM_DUPLEX
                
                # 应用到打印机默认设置
                win32print.SetPrinter(printer_name, 2, {'pDevMode': devmode}, 0)
                print(f"已临时修改打印机双面设置，原始设置已保存")
                return original_duplex
        finally:
            win32print.ClosePrinter(printer_handle)
    except Exception as e:
        print(f"应用打印机双面设置失败: {e}")
    
    return None


def apply_printer_settings(printer_name, copies, duplex, papersize, quality):
    """应用打印机设置，返回设备模式"""
    try:
        # 检查打印机名称
        if not printer_name or printer_name.strip() == "":
            print("错误: 打印机名称为空")
            return None
            
        if printer_name == "未检测到可用打印机":
            print("错误: 无可用打印机")
            return None
        
        # 验证并修正双面打印设置
        original_duplex = duplex
        duplex = validate_duplex_setting(printer_name, duplex)
        if duplex != original_duplex:
            print(f"双面设置已从 {original_duplex} 调整为 {duplex}")
        
        print(f"验证后的双面设置: {duplex}")
        
        # 获取打印机的默认设备模式
        printer_handle = win32print.OpenPrinter(printer_name)
        try:
            # 获取设备模式
            devmode = win32print.GetPrinter(printer_handle, 2)['pDevMode']
            if devmode is None:
                print("无法获取设备模式，使用默认设置")
                return None
            
            # 设置打印份数
            if copies > 1:
                devmode.Copies = copies
                print(f"设置打印份数: {copies}")
            
            # 设置双面打印（完整的双面打印逻辑）
            try:
                if duplex == 1:
                    # 单面打印
                    devmode.Duplex = win32con.DMDUP_SIMPLEX
                    print("设置打印模式: 单面打印")
                elif duplex == 2:
                    # 长边翻转双面打印（默认的双面模式）
                    devmode.Duplex = win32con.DMDUP_VERTICAL
                    print("设置打印模式: 双面打印 - 长边翻转")
                elif duplex == 3:
                    # 短边翻转双面打印
                    devmode.Duplex = win32con.DMDUP_HORIZONTAL
                    print("设置打印模式: 双面打印 - 短边翻转")
                else:
                    # 默认为单面打印
                    devmode.Duplex = win32con.DMDUP_SIMPLEX
                    print(f"未知双面设置值 {duplex}，默认使用单面打印")
                    
                # 确保设置生效
                devmode.Fields |= win32con.DM_DUPLEX
                
            except Exception as e:
                print(f"设置双面打印失败: {e}")
                # 失败时默认单面打印
                try:
                    devmode.Duplex = win32con.DMDUP_SIMPLEX
                    devmode.Fields |= win32con.DM_DUPLEX
                    print("双面设置失败，回退到单面打印")
                except:
                    print("双面打印设置完全失败，将使用打印机默认设置")
            
            # 设置纸张大小：支持直接传入DMPAPER数值ID
            try:
                if isinstance(papersize, int) or (isinstance(papersize, str) and papersize.isdigit()):
                    devmode.PaperSize = int(papersize)
                    print(f"设置纸张大小ID: {devmode.PaperSize}")
                else:
                    # 兼容老的名称映射（尽量少用）
                    paper_size_map = {
                        'A4': win32con.DMPAPER_A4,
                        'A3': win32con.DMPAPER_A3,
                        'Letter': win32con.DMPAPER_LETTER,
                        'Legal': win32con.DMPAPER_LEGAL
                    }
                    if papersize in paper_size_map:
                        devmode.PaperSize = paper_size_map[papersize]
                        print(f"设置纸张大小: {papersize}")
            except Exception as e:
                print(f"设置纸张大小失败: {e}")
            
            # 设置打印质量：支持 "600x600" 或 "600 x 600"
            try:
                if isinstance(quality, str) and ('x' in quality or 'X' in quality):
                    parts = quality.lower().replace(' ', '').split('x')
                    if len(parts) >= 2 and parts[0].isdigit() and parts[1].isdigit():
                        devmode.PrintQuality = int(parts[0])
                        devmode.YResolution = int(parts[1])
                        print(f"设置打印分辨率: {devmode.PrintQuality}x{devmode.YResolution}")
                elif isinstance(quality, int) or (isinstance(quality, str) and quality.isdigit()):
                    devmode.PrintQuality = int(quality)
                    print(f"设置打印质量(单值): {devmode.PrintQuality}")
                else:
                    # 兼容旧的关键字
                    if quality == 'high':
                        devmode.PrintQuality = win32con.DMRES_HIGH
                        print("设置打印质量: 高质量")
                    else:
                        devmode.PrintQuality = win32con.DMRES_MEDIUM
                        print("设置打印质量: 普通")
            except Exception as e:
                print(f"设置打印质量失败: {e}")
            
            return devmode
        finally:
            win32print.ClosePrinter(printer_handle)
    except Exception as e:
        print(f"设置打印参数失败: {e}")
        return None

def print_pdf_with_settings(filepath, printer_name, copies, duplex, papersize, quality):
    """使用设置参数打印PDF文件，优先使用WPS和Office"""
    try:
        print(f"打印PDF文件: {filepath}")
        
         # 尝试使用Adobe Reader静默打印
        
        adobe_paths = [
            r"C:\\Program Files\\Adobe\\Acrobat DC\\Acrobat\\Acrobat.exe",
            r"C:\\Program Files (x86)\\Adobe\\Acrobat Reader DC\\Reader\\AcroRd32.exe",
            r"C:\\Program Files\\Adobe\\Acrobat Reader DC\\Reader\\AcroRd32.exe"
        ]
        
        for adobe_path in adobe_paths:
            if os.path.exists(adobe_path):
                try:
                    # 构建Adobe Reader打印命令
                    cmd = f'"{adobe_path}" /p /h "{filepath}"'
                    print(f"使用Adobe Reader打印: {cmd}")
                    
                    # 尝试应用打印设置（部分阅读器可能不生效）
                    _ = apply_printer_settings(printer_name, copies, duplex, papersize, quality)
                    
                    # 执行打印命令
                    result = os.system(cmd)
                    if result == 0:
                        print("Adobe Reader打印命令执行成功")
                        return True
                except Exception as e:
                    print(f"Adobe Reader打印失败: {e}")
                    continue
        
        # 如果Adobe Reader不可用，回退到简单打印
        return print_pdf_silent(filepath, printer_name, copies)
        
    except Exception as e:
        print(f"PDF打印失败: {e}")
        return False

def print_with_shell_execute(filepath, printer_name, copies):
    """使用ShellExecute进行应用程序调用打印"""
    try:
        print(f" 使用ShellExecute打印: {filepath} -> {printer_name}")
        success_count = 0
        for i in range(copies):
            try:
                # 使用关联的应用程序打印
                result = win32api.ShellExecute(
                    0,  # hwnd
                    'print',  # operation
                    filepath,  # file
                    None,  # parameters
                    None,  # directory
                    0  # show command (SW_HIDE)
                )
                
                if result > 32:  # ShellExecute成功
                    success_count += 1
                    time.sleep(1)  # 给应用程序时间处理
                else:
                    print(f"ShellExecute失败，错误代码: {result}")
                    
            except Exception as e:
                print(f"打印第{i+1}份时出错: {e}")
                
        if success_count > 0:
            return True, f"通过关联应用程序打印已发送 ({success_count}/{copies}份)"
        else:
            return False, "所有打印尝试都失败了"
    except Exception as e:
        return False, f"ShellExecute打印失败: {str(e)}"


def convert_file_to_bmp_bytes(filepath, max_width=2480, max_height=3508):
    """尝试将文件转换为 BMP 字节流（优先支持图片、文本和简单PDF第一页）
    如果是 PDF，则返回第一页的 BMP 字节流；多页支持请使用 `convert_pdf_to_bmp_pages`。
    """
    try:
        ext = os.path.splitext(filepath)[1].lower()
        # 图片直接打开并转换为 BMP
        if ext in ['.jpg', '.jpeg', '.png', '.bmp', '.gif', '.tiff']:
            img = Image.open(filepath)
            img = img.convert('RGB')
        elif ext == '.txt':
            # 将文本渲染为简单白底黑字图片
            with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
                text = f.read()
            font = ImageFont.load_default()
            lines = text.splitlines() or [' ']
            width = min(max_width, max([font.getsize(l)[0] for l in lines]) + 20)
            height = min(max_height, (font.getsize(lines[0])[1] + 2) * len(lines) + 20)
            img = Image.new('RGB', (width, height), 'white')
            draw = ImageDraw.Draw(img)
            y = 10
            for line in lines:
                draw.text((10, y), line, fill='black', font=font)
                y += font.getsize(line)[1] + 2
        elif ext == '.pdf':
            try:
                from pdf2image import convert_from_path
                poppler = get_poppler_path()
                pages = convert_from_path(filepath, first_page=1, last_page=1, dpi=300, poppler_path=poppler)
                img = pages[0].convert('RGB')
            except Exception:
                return None
        else:
            # 尝试由 PIL 打开任意文件（失败则跳过）
            try:
                img = Image.open(filepath).convert('RGB')
            except Exception:
                return None

        # 调整尺寸以适配常见打印分辨率（A4 300dpi 大致 2480x3508）
        img.thumbnail((max_width, max_height), PIL_LANCZOS)

        bio = io.BytesIO()
        img.save(bio, format='BMP')
        return bio.getvalue()
    except Exception:
        return None


def convert_pdf_to_bmp_pages(filepath, dpi=300, max_width=3508, max_height=4961):
    """将 PDF 转换为高质量位图列表（每页一个 BMP 字节流），返回 bytes 列表或 None"""
    try:
        from pdf2image import convert_from_path
        poppler = get_poppler_path()
        pages = convert_from_path(filepath, dpi=dpi, poppler_path=poppler)
        bmp_list = []
        for img in pages:
            img = img.convert('RGB')
            img.thumbnail((max_width, max_height), PIL_LANCZOS)
            bio = io.BytesIO()
            img.save(bio, format='BMP')
            bmp_list.append(bio.getvalue())
        return bmp_list
    except Exception as e:
        print(f"PDF->BMP 多页转换失败: {e}")
        return None


def send_pdf_pages_to_printer(printer_name, bmp_pages, copies=1):
    """按页将 BMP 流发送至打印机，尝试在页面间做简单延迟以保证打印机接收。"""
    try:
        for c in range(copies):
            for page_bytes in bmp_pages:
                ok = send_bytes_to_printer_raw(printer_name, page_bytes)
                if not ok:
                    return False
                time.sleep(0.5)
        return True
    except Exception as e:
        print(f"发送 PDF 位图页到打印机失败: {e}")
        return False


def send_bytes_to_printer_raw(printer_name, data_bytes):
    """将原始字节流通过 WritePrinter 写入打印机（简单直接流式写入）"""
    try:
        ph = win32print.OpenPrinter(printer_name)
        try:
            docinfo = ("PythonRaw", None, "RAW")
            job_id = win32print.StartDocPrinter(ph, 1, docinfo)
            win32print.StartPagePrinter(ph)
            win32print.WritePrinter(ph, data_bytes)
            win32print.EndPagePrinter(ph)
            win32print.EndDocPrinter(ph)
            return True
        finally:
            win32print.ClosePrinter(ph)
    except Exception as e:
        print(f"直接写流到打印机失败: {e}")
        return False

def print_file_silent_fallback(filepath, printer_name, copies=1):
    """备用的静默打印方案"""
    try:
        # 方案1: 使用ShellExecute的静默打印
        for i in range(copies):
            win32api.ShellExecute(
                0, 
                'print', 
                filepath, 
                f'/d:"{printer_name}"', 
                '.', 
                win32con.SW_HIDE  # 隐藏窗口
            )
        return True, f"静默打印任务已发送到 {printer_name} ({copies}份)"
        
    except Exception as e1:
        try:
            # 方案2: 使用命令行静默打印
            import tempfile
            
            # 创建批处理文件进行静默打印
            bat_content = f'''@echo off
for /L %%i in (1,1,{copies}) do (
    start /min "" "{filepath}"
)
'''
            with tempfile.NamedTemporaryFile(mode='w', suffix='.bat', delete=False) as bat_file:
                bat_file.write(bat_content)
                bat_file_path = bat_file.name
            
            # 静默执行批处理文件
            subprocess.run([bat_file_path], 
                         creationflags=subprocess.CREATE_NO_WINDOW,
                         shell=True)
            
            # 清理临时文件
            try:
                os.unlink(bat_file_path)
            except:
                pass
                
            return True, f"静默打印任务已发送 ({copies}份) - 备用方案"
            
        except Exception as e2:
            try:
                # 方案3: 最基础的静默方式
                for i in range(copies):
                    subprocess.run(['rundll32.exe', 'mshtml.dll,PrintHTML', filepath],
                                 creationflags=subprocess.CREATE_NO_WINDOW)
                return True, f"基础静默打印已执行 ({copies}份)"
            except Exception as e3:
                # 方案4: 兼容老旧打印机的原始流方案——将文件转换成 BMP 流并直接写入打印机
                try:
                    print("尝试使用备用流式打印（BMP 流）以适配老旧打印机")
                    bmp_bytes = convert_file_to_bmp_bytes(filepath)
                    if bmp_bytes:
                        ok = True
                        for i in range(copies):
                            if not send_bytes_to_printer_raw(printer_name, bmp_bytes):
                                ok = False
                                break
                        if ok:
                            return True, f"已通过位图流发送到 {printer_name} ({copies}份)"
                        else:
                            print("位图流发送到打印机失败")
                    else:
                        print("无法将文件转换为位图流，跳过此方案")
                except Exception as e4:
                    print(f"位图流打印方案失败: {e4}")

                return False, f"所有静默打印方案都失败: {str(e3)}"

def print_text_direct_to_printer(filepath, printer_name, copies=1):
    """使用WIN32 API直接将文本文件发送到指定打印机，支持多种编码"""
    try:
        import win32print
        import chardet
        
        print(f" 使用API直接打印: {filepath}")
        
        # 智能检测文件编码
        content = read_text_with_encoding_detection(filepath)
        if not content:
            return False, "无法读取文本文件内容"
        
        print(f"文件内容长度: {len(content)} 字符")
        
        # 打开指定的打印机
        printer_handle = win32print.OpenPrinter(printer_name)
        
        try:
            success_count = 0
            for i in range(copies):
                # 开始打印作业
                job_id = win32print.StartDocPrinter(printer_handle, 1, ("Text Document", None, "RAW"))
                
                try:
                    win32print.StartPagePrinter(printer_handle)
                    
                    # 智能编码处理：尝试不同的编码方式发送到打印机
                    print_data = None
                    
                    # 尝试多种编码方式
                    encoding_attempts = ['utf-8', 'gbk', 'cp1252', 'latin1']
                    
                    for encoding in encoding_attempts:
                        try:
                            print_data = content.encode(encoding)
                            break
                        except UnicodeEncodeError:
                            continue
                    
                    # 如果所有编码都失败，使用错误替换模式
                    if print_data is None:
                        print_data = content.encode('utf-8', errors='replace')
                        print("️ 使用UTF-8错误替换模式编码")
                    
                    # 发送文本内容到打印机
                    win32print.WritePrinter(printer_handle, print_data)
                    
                    win32print.EndPagePrinter(printer_handle)
                    win32print.EndDocPrinter(printer_handle)
                    success_count += 1
                    print(f" 打印作业 {i+1} 成功")
                    
                except Exception as e:
                    print(f"打印作业 {i+1} 失败: {e}")
                    win32print.AbortPrinter(printer_handle)
                
            return True, f"直接打印到 {printer_name} 成功 ({success_count}/{copies}份)"
            
        finally:
            win32print.ClosePrinter(printer_handle)
            
    except Exception as e:
        return False, f"直接打印失败: {str(e)}"

def print_pdf_silent(filepath, printer_name, copies=1):
    """专门用于PDF文件的静默打印"""
    try:
        # 方案0: 使用Chrome/Edge浏览器的命令行打印
        browser_paths = [
            r"C:\Program Files\Google\Chrome\Application\chrome.exe",
            r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
            r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
            r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        ]
        
        for browser_path in browser_paths:
            if os.path.exists(browser_path):
                try:
                    for i in range(copies):
                        # 使用浏览器的--print-to-pdf-no-header和打印机参数
                        cmd = [browser_path, '--headless', '--disable-gpu', '--print-to-printer', 
                               f'--printer-name={printer_name}', filepath]
                        result = subprocess.run(cmd, 
                                              capture_output=True, 
                                              creationflags=subprocess.CREATE_NO_WINDOW,
                                              timeout=30)
                        time.sleep(2)
                    return True, f"浏览器PDF静默打印已发送到 {printer_name} ({copies}份)"
                except subprocess.TimeoutExpired:
                    print(f"浏览器打印超时，尝试其他方案")
                except Exception as e:
                    print(f"浏览器打印失败: {e}")
        
        # 方案1: 使用Adobe Reader的命令行静默打印
        adobe_paths = [
            r"C:\Program Files\Adobe\Acrobat DC\Acrobat\Acrobat.exe",
            r"C:\Program Files (x86)\Adobe\Acrobat Reader DC\Reader\AcroRd32.exe",
            r"C:\Program Files\Adobe\Acrobat Reader DC\Reader\AcroRd32.exe",
            r"C:\Program Files (x86)\Adobe\Reader 11.0\Reader\AcroRd32.exe",
        ]
        
        adobe_found = False
        for adobe_path in adobe_paths:
            if os.path.exists(adobe_path):
                adobe_found = True
                try:
                    for i in range(copies):
                        # 使用/t参数进行静默打印
                        cmd = [adobe_path, '/t', filepath, printer_name]
                        result = subprocess.run(cmd, 
                                              capture_output=True, 
                                              creationflags=subprocess.CREATE_NO_WINDOW,
                                              timeout=30)  # 30秒超时
                        time.sleep(2)  # 给打印机时间处理
                    return True, f"Adobe PDF静默打印已发送到 {printer_name} ({copies}份)"
                except subprocess.TimeoutExpired:
                    return False, "Adobe Reader打印超时"
                except Exception as e:
                    print(f"Adobe Reader打印失败: {e}")
                    break
        
        if not adobe_found:
            # 方案2: 使用默认PDF阅读器
            try:
                for i in range(copies):
                    # 使用 printto 动词直接打印到指定打印机，不显示对话框
                    result = win32api.ShellExecute(0, 'printto', filepath, f'"{printer_name}"', '', win32con.SW_HIDE)
                    if result <= 32:
                        raise Exception(f"ShellExecute失败，错误代码: {result}")
                    time.sleep(3)  # 给应用程序更多时间
                return True, f"默认PDF阅读器打印已发送到 {printer_name} ({copies}份)"
            except Exception as e:
                print(f"默认PDF阅读器打印失败: {e}")
        
        # 在所有基于应用程序的打印方案都失败后，尝试将 PDF 转为高质量位图并逐页发送（兼容老旧打印机）
        try:
            print("尝试将 PDF 转为高质量位图并逐页发送到打印机作为回退方案")
            bmp_pages = convert_pdf_to_bmp_pages(filepath, dpi=300)
            if bmp_pages:
                sent = send_pdf_pages_to_printer(printer_name, bmp_pages, copies)
                if sent:
                    return True, f"已通过多页位图回退方案发送到 {printer_name} ({copies}份)"
                else:
                    print("通过多页位图发送到打印机失败，继续其他回退方案")
        except Exception as e:
            print(f"多页位图回退方案出错: {e}")

        # 最终备用方案
        return print_file_silent_fallback(filepath, printer_name, copies)
        
    except Exception as e:
        print(f"PDF打印完全失败: {e}")
        return print_file_silent_fallback(filepath, printer_name, copies)

def print_text_file_simple(filepath, printer_name, copies=1):
    """改进的TXT文件打印：支持各种记事本软件创建的文件"""
    try:
        print(f" 开始打印文本文件: {filepath}")
        
        # 检测是否为远程桌面环境
        is_remote_desktop = detect_remote_desktop()
        
        # 方案1: 优先使用直接API打印 (无页码，纯文本)
        print("尝试使用直接API打印...")
        try:
            api_success = print_text_direct_to_printer(filepath, printer_name, copies)
            if api_success[0]:
                return api_success
        except Exception as e:
            print(f"直接API打印失败: {e}")
        
        # 方案2: 使用ShellExecute printto (远程桌面环境下优先使用)
        if is_remote_desktop:
            print(" 远程桌面环境，优先使用printto...")
        else:
            print("尝试使用默认程序printto...")
        sent = 0
        for i in range(copies):
            r = win32api.ShellExecute(0, 'printto', filepath, f'"{printer_name}"', None, 0)
            if r > 32:
                sent += 1
                time.sleep(1)
            else:
                # 回退到普通print
                r2 = win32api.ShellExecute(0, 'print', filepath, None, None, 0)
                if r2 > 32:
                    sent += 1
        
        # 方案3: 尝试WordPad打印 (支持更多编码，但可能有格式)
        if not is_remote_desktop:  # 远程桌面环境下跳过GUI应用
            print("尝试使用WordPad打印...")
            wordpad_success = try_wordpad_print(filepath, printer_name, copies)
            if wordpad_success[0]:
                return wordpad_success
        
        # 方案4: 最后使用记事本打印 (会产生页码)
        if not is_remote_desktop:  # 远程桌面环境下跳过GUI应用
            print(" 尝试使用Windows记事本打印(可能有页码)...")
            notepad_success = try_notepad_print(filepath, printer_name, copies)
            if notepad_success[0]:
                return notepad_success
        
        # 所有方案都失败
        return False, f"所有TXT打印方案都失败，无法发送到指定打印机 {printer_name}"
        
    except Exception as e:
        return False, f"TXT文件打印失败: {e}"

def try_notepad_print(filepath, printer_name, copies=1):
    """使用Windows自带记事本进行打印"""
    try:
        import subprocess
        notepad_path = r"C:\Windows\System32\notepad.exe"
        
        if not os.path.exists(notepad_path):
            return False, "Windows记事本未找到"
        
        success_count = 0
        for i in range(copies):
            try:
                # 使用记事本的打印功能
                # 注意：记事本没有直接的命令行打印参数，所以我们使用printto
                cmd = [notepad_path, '/p', filepath]
                result = subprocess.run(cmd, 
                                      creationflags=subprocess.CREATE_NO_WINDOW,
                                      timeout=30)
                
                # 由于notepad /p 会显示打印对话框，我们改用ShellExecute方式
                # 让系统调用notepad进行printto操作
                
                # 创建临时批处理文件来实现记事本静默打印
                temp_bat = create_notepad_print_batch(filepath, printer_name)
                if temp_bat:
                    bat_result = subprocess.run([temp_bat], 
                                              creationflags=subprocess.CREATE_NO_WINDOW,
                                              timeout=30)
                    if bat_result.returncode == 0:
                        success_count += 1
                    
                    # 清理临时文件
                    try:
                        os.remove(temp_bat)
                    except:
                        pass
                else:
                    # 如果批处理创建失败，使用备用方法
                    r = win32api.ShellExecute(0, 'open', notepad_path, f'/pt "{filepath}" "{printer_name}"', None, 0)
                    if r > 32:
                        success_count += 1
                
                time.sleep(1)
                
            except Exception as e:
                print(f"记事本打印第{i+1}份时出错: {e}")
                continue
        
        if success_count > 0:
            return True, f"Windows记事本打印成功 ({success_count}/{copies}份)"
        else:
            return False, "Windows记事本打印失败"
            
    except Exception as e:
        return False, f"记事本打印异常: {e}"

def try_wordpad_print(filepath, printer_name, copies=1):
    """使用WordPad进行打印（更好的编码支持）"""
    try:
        import subprocess
        wordpad_path = r"C:\Program Files\Windows NT\Accessories\wordpad.exe"
        
        # 64位系统的备用路径
        if not os.path.exists(wordpad_path):
            wordpad_path = r"C:\Program Files (x86)\Windows NT\Accessories\wordpad.exe"
        
        if not os.path.exists(wordpad_path):
            return False, "WordPad未找到"
        
        success_count = 0
        for i in range(copies):
            try:
                # WordPad支持 /pt 参数进行静默打印
                cmd = [wordpad_path, '/pt', filepath, printer_name]
                result = subprocess.run(cmd, 
                                      creationflags=subprocess.CREATE_NO_WINDOW,
                                      timeout=30)
                
                if result.returncode == 0:
                    success_count += 1
                    time.sleep(2)
                else:
                    print(f"WordPad打印返回代码: {result.returncode}")
                    
            except Exception as e:
                print(f"WordPad打印第{i+1}份时出错: {e}")
                continue
        
        if success_count > 0:
            return True, f"WordPad打印成功 ({success_count}/{copies}份)"
        else:
            return False, "WordPad打印失败"
            
    except Exception as e:
        return False, f"WordPad打印异常: {e}"

def read_text_with_encoding_detection(filepath):
    """智能检测文件编码并读取内容，兼容各种记事本软件"""
    try:
        # 常见的编码顺序，按优先级排序
        encodings_to_try = [
            'utf-8-sig',  # UTF-8 with BOM (Notepad3 常用)
            'utf-8',      # UTF-8 无BOM
            'gbk',        # 中文GBK
            'gb2312',     # 中文GB2312
            'cp1252',     # Windows-1252
            'latin1',     # ISO-8859-1
            'utf-16',     # UTF-16
            'utf-16le',   # UTF-16 LE
            'utf-16be'    # UTF-16 BE
        ]
        
        # 方法1: 尝试使用chardet检测编码
        try:
            with open(filepath, 'rb') as f:
                raw_data = f.read()
            
            # 使用chardet检测编码（如果可用）
            try:
                import chardet
                detected = chardet.detect(raw_data)
                if detected and detected['encoding'] and detected['confidence'] > 0.7:
                    detected_encoding = detected['encoding']
                    print(f"检测到编码: {detected_encoding} (置信度: {detected['confidence']:.2f})")
                    
                    # 将检测到的编码放在首位尝试
                    if detected_encoding not in encodings_to_try:
                        encodings_to_try.insert(0, detected_encoding)
                    else:
                        # 将检测到的编码移到首位
                        encodings_to_try.remove(detected_encoding)
                        encodings_to_try.insert(0, detected_encoding)
            except ImportError:
                print("chardet库未安装，使用默认编码顺序")
            
            # 尝试各种编码
            for encoding in encodings_to_try:
                try:
                    content = raw_data.decode(encoding)
                    print(f" 成功使用编码 {encoding} 读取文件")
                    
                    # 验证内容是否合理（不包含太多替换字符）
                    replacement_ratio = content.count('�') / len(content) if len(content) > 0 else 0
                    if replacement_ratio < 0.1:  # 替换字符少于10%
                        return content
                    else:
                        print(f"编码 {encoding} 包含过多替换字符，尝试其他编码")
                        continue
                        
                except (UnicodeDecodeError, UnicodeError) as e:
                    print(f"编码 {encoding} 失败: {e}")
                    continue
            
            # 如果所有编码都失败，使用错误处理模式
            print("️ 所有编码尝试失败，使用错误替换模式")
            return raw_data.decode('utf-8', errors='replace')
            
        except Exception as e:
            print(f"文件读取异常: {e}")
            return None
            
    except Exception as e:
        print(f"编码检测过程异常: {e}")
        return None

def create_notepad_print_batch(filepath, printer_name):
    """创建临时批处理文件实现记事本静默打印"""
    try:
        import tempfile
        
        # 创建临时批处理文件
        temp_dir = tempfile.gettempdir()
        bat_file = os.path.join(temp_dir, f"print_text_{int(time.time())}.bat")
        
        # 批处理内容：使用type命令直接发送到打印机
        bat_content = f'''@echo off
echo 正在打印文件到 {printer_name}...
type "{filepath}" > "\\\\localhost\\{printer_name}"
if errorlevel 1 (
    echo 打印失败
    exit /b 1
) else (
    echo 打印成功
    exit /b 0
)
'''
        
        with open(bat_file, 'w', encoding='gbk') as f:
            f.write(bat_content)
        
        return bat_file
        
    except Exception as e:
        print(f"创建批处理文件失败: {e}")
        return None

def print_office_silent(filepath, printer_name, copies=1):
    """简化的Office文档打印 - 使用最可靠的通用方案
    
    采用与扫描功能相同的简化模式：
    - 直接调用系统工具，不检测
    - 用线程实现超时控制
    - 用户友好的反馈
    """
    import threading
    
    try:
        file_ext = os.path.splitext(filepath)[1].lower()
        print(f"开始Office打印: {os.path.basename(filepath)}")
        
        # 方案1: 使用COM对象直接打印（最通用）
        def try_com_print():
            try:
                import win32com.client
                
                # 根据文件类型选择应用
                if file_ext in ['.doc', '.docx']:
                    app = win32com.client.Dispatch('Word.Application')
                    app.Visible = False
                    doc = app.Documents.Open(filepath, FileName=filepath)
                    
                    # 设置打印参数
                    for i in range(copies):
                        doc.PrintOut(PrintToFile=False, OutputFileName='', Printer=printer_name)
                        time.sleep(2)
                    
                    doc.Close(SaveChanges=False)
                    app.Quit()
                    return True, f"Word文档已打印 ({copies}份)"
                
                elif file_ext in ['.xls', '.xlsx']:
                    app = win32com.client.Dispatch('Excel.Application')
                    app.Visible = False
                    wb = app.Workbooks.Open(filepath)
                    
                    # 设置打印参数
                    for i in range(copies):
                        wb.PrintOut(PrintToFile=False, PrToFileName='', Printer=printer_name)
                        time.sleep(2)
                    
                    wb.Close(SaveChanges=False)
                    app.Quit()
                    return True, f"Excel表格已打印 ({copies}份)"
                
                elif file_ext in ['.ppt', '.pptx']:
                    app = win32com.client.Dispatch('PowerPoint.Application')
                    app.Visible = False
                    pres = app.Presentations.Open(filepath)
                    
                    # 设置打印参数
                    for i in range(copies):
                        pres.PrintOut(PrintToFile=False, OutputFileName='', Printer=printer_name)
                        time.sleep(3)
                    
                    pres.Close()
                    app.Quit()
                    return True, f"PowerPoint演示已打印 ({copies}份)"
                
                return False, "不支持的Office文件类型"
            
            except Exception as e:
                print(f"COM方案失败: {e}")
                return False, str(e)
        
        # 用线程执行COM打印，设置超时防止卡死
        result_holder = [False, ""]
        
        def run_print():
            result_holder[:] = try_com_print()
        
        thread = threading.Thread(target=run_print, daemon=True)
        thread.start()
        thread.join(timeout=60)  # 60秒超时
        
        if result_holder[0]:
            return result_holder
        
        print(f"✗ COM打印失败或超时，回退: {result_holder[1]}")
        
        # 方案2: 使用系统PrintTo（通用方案）
        try:
            print("正在使用系统PrintTo打印...")
            for i in range(copies):
                result = win32api.ShellExecute(
                    0, 'printto', filepath, f'"{printer_name}"', '', win32con.SW_HIDE
                )
                if result > 32:
                    print(f"第{i+1}份PrintTo成功")
                    time.sleep(3)
                else:
                    print(f"✗ 第{i+1}份PrintTo失败: {result}")
            
            return True, f"文档已通过系统PrintTo打印 ({copies}份)"
        
        except Exception as e:
            print(f"✗ PrintTo方案失败: {e}")
        
        # 方案3: 转换为PDF后打印
        try:
            print("正在转换为PDF打印...")
            pdf_path = filepath + '.print_temp.pdf'
            
            # 简单的PDF转换（使用win32print的PdfPrinter或系统转换）
            if file_ext in ['.doc', '.docx', '.xls', '.xlsx', '.ppt', '.pptx']:
                # 尝试使用Microsoft Print to PDF
                result = win32api.ShellExecute(
                    0, 'print', filepath, '', '', win32con.SW_HIDE
                )
                
                if result > 32:
                    return True, f"文档已使用系统默认方式打印 ({copies}份)"
        
        except Exception as e:
            print(f"✗ 转换方案失败: {e}")
        
        # 所有方案都失败
        return False, (
            f"无法打印Office文件: {os.path.basename(filepath)}\n\n"
            "已尝试的方案：\n"
            "1. COM对象直接打印\n"
            "2. 系统PrintTo\n"
            "3. PDF转换打印\n\n"
            "建议：\n"
            "• 检查Office应用程序是否正常安装\n"
            "• 检查打印机连接\n"
            "• 尝试手动打开文件后打印\n"
            "• 将文件转换为PDF格式再打印"
        )
    
    except Exception as e:
        print(f"✗ Office打印异常: {e}")
        return False, f"Office打印异常: {str(e)}"



def print_html_silent(filepath, printer_name, copies=1):
    """专门用于HTML文件的静默打印"""
    try:
        # 方案1: 使用Internet Explorer的静默打印
        for i in range(copies):
            cmd = [
                'rundll32.exe', 
                'mshtml.dll,PrintHTML', 
                filepath
            ]
            subprocess.run(cmd, creationflags=subprocess.CREATE_NO_WINDOW)
        return True, f"HTML静默打印已发送到 {printer_name} ({copies}份)"
        ps_script_direct = f'''
try {{
    $ErrorActionPreference = "Stop"
    
    # 直接使用系统的PrintTo功能
    Write-Host "开始PowerPoint系统打印 {copies} 份..."
    
    for ($i = 1; $i -le {copies}; $i++) {{
        try {{
            # 方法1: 使用COM Automation但不依赖PowerPoint应用程序
            $shell = New-Object -ComObject Shell.Application
            $folder = $shell.Namespace((Get-Item "{abs_filepath.replace(chr(92), chr(92)+chr(92))}").DirectoryName)
            $item = $folder.ParseName((Get-Item "{abs_filepath.replace(chr(92), chr(92)+chr(92))}").Name)
            
            # 获取打印动词
            $verbs = $item.Verbs()
            $printVerb = $verbs | Where-Object {{ $_.Name -match "打印|Print" }}
            
            if ($printVerb) {{
                $printVerb.DoIt()
                Write-Host "PowerPoint系统打印第${{i}}份已发送"
                Start-Sleep -Seconds 3
            }} else {{
                # 备用方法：使用Start-Process PrintTo
                Start-Process -FilePath "{abs_filepath.replace(chr(92), chr(92)+chr(92))}" -Verb PrintTo -ArgumentList "{printer_name}" -WindowStyle Hidden -Wait
                Write-Host "PowerPoint PrintTo第${{i}}份完成"
                Start-Sleep -Seconds 2
            }}
        }} catch {{
            Write-Host "PowerPoint系统打印第${{i}}份失败: $_"
            
            # 最后备用：直接文件关联打印
            try {{
                cmd /c 'print /d:"{printer_name}" "{abs_filepath.replace(chr(92), chr(92)+chr(92))}"'
                Write-Host "PowerPoint命令行打印第${{i}}份完成"
            }} catch {{
                Write-Host "PowerPoint所有打印方法都失败了"
            }}
        }}
    }}
    
    Write-Output "PowerPoint直接打印完成"
}} catch {{
    Write-Host "PowerPoint直接打印失败: $_"
    exit 1
}}
'''
        
        # 尝试PowerShell直接打印
        try:
            result = subprocess.run(['powershell', '-WindowStyle', 'Hidden', '-Command', ps_script_direct],
                                  capture_output=True, text=True, timeout=120,
                                  creationflags=subprocess.CREATE_NO_WINDOW)
            if result.returncode == 0:
                print(" PowerPoint直接打印成功")
                return True, f"PowerPoint直接打印完成 ({copies}份)"
            else:
                print(f"PowerPoint直接打印stderr: {result.stderr}")
        except Exception as e:
            print(f"PowerPoint直接打印异常: {e}")
        
        # 方案2: 使用win32api直接打印
        print(" 尝试Win32API直接打印...")
        try:
            for i in range(copies):
                # 使用Windows API直接打印
                result = win32api.ShellExecute(0, 'printto', abs_filepath, f'"{printer_name}"', None, 0)
                if result > 32:  # ShellExecute成功返回值 > 32
                    print(f" PowerPoint Win32API打印第{i+1}份成功")
                    time.sleep(3)
                else:
                    print(f" PowerPoint Win32API打印第{i+1}份失败，返回码: {result}")
            
            return True, f"PowerPoint Win32API打印完成 ({copies}份)"
        except Exception as e:
            print(f"PowerPoint Win32API打印异常: {e}")
        
        # 方案3: 调用Office/WPS静默转换为PDF打印（最可靠的备用方案）
        print(" 尝试Office/WPS静默转换PDF打印...")
        try:
            temp_dir = tempfile.gettempdir()
            temp_pdf_path = os.path.join(temp_dir, f"ppt_convert_{int(time.time() * 1000)}.pdf")
            
            # 首先尝试 Microsoft PowerPoint COM 转换
            print(" 尝试Microsoft PowerPoint转换PDF...")
            ps_script_ppt_pdf = f'''
try {{
    $ErrorActionPreference = "Stop"
    $ppt = New-Object -ComObject PowerPoint.Application
    $ppt.Visible = $false
    $ppt.DisplayAlerts = 0
    Write-Host "PowerPoint COM创建成功"
    
    $presentation = $ppt.Presentations.Open("{abs_filepath.replace(chr(92), chr(92)+chr(92))}")
    Write-Host "演示文稿打开成功"
    
    # PowerPoint SaveAs PDF (格式号32)
    $presentation.SaveAs("{temp_pdf_path.replace(chr(92), chr(92)+chr(92))}", 32)
    Write-Host "PDF转换完成: {temp_pdf_path.replace(chr(92), chr(92)+chr(92))}"
    
    $presentation.Close()
    $ppt.Quit()
    
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($presentation) | Out-Null
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($ppt) | Out-Null
    [System.GC]::Collect()
    
    Write-Output "PowerPoint PDF转换成功"
}} catch {{
    Write-Host "PowerPoint PDF转换失败: $_"
    if ($ppt) {{
        try {{ 
            if ($presentation) {{ $presentation.Close() }}
            $ppt.Quit()
        }} catch {{}}
    }}
    exit 1
}}
'''
            
            try:
                result = subprocess.run(['powershell', '-WindowStyle', 'Hidden', '-Command', ps_script_ppt_pdf],
                                      capture_output=True, text=True, timeout=60,
                                      creationflags=subprocess.CREATE_NO_WINDOW)
                if result.returncode == 0 and os.path.exists(temp_pdf_path):
                    print(f" Microsoft PowerPoint PDF转换成功: {temp_pdf_path}")
                    
                    # 打印PDF
                    for i in range(copies):
                        try:
                            print_result = win32api.ShellExecute(0, 'printto', temp_pdf_path, f'"{printer_name}"', None, 0)
                            if print_result > 32:
                                print(f" PowerPoint PDF转换打印第{i+1}份成功")
                            else:
                                print(f" PowerPoint PDF转换打印第{i+1}份失败，返回码: {print_result}")
                            time.sleep(2)
                        except Exception as e:
                            print(f" 打印第{i+1}份PDF失败: {e}")
                    
                    # 清理临时PDF
                    try:
                        time.sleep(1)
                        os.remove(temp_pdf_path)
                        print(" 临时PDF已清理")
                    except:
                        pass
                    
                    return True, f"PowerPoint COM转换PDF打印完成 ({copies}份)"
            except subprocess.TimeoutExpired:
                print(" Microsoft PowerPoint PDF转换超时")
            except Exception as e:
                print(f" Microsoft PowerPoint PDF转换异常: {e}")
            
            # 尝试 WPS Presentation COM 转换
            print(" 尝试WPS Presentation转换PDF...")
            ps_script_wps_pdf = f'''
try {{
    $ErrorActionPreference = "Stop"
    $wpp = New-Object -ComObject wpp.application
    $wpp.Visible = $false
    Write-Host "WPS Presentation COM创建成功"
    
    $presentation = $wpp.Presentations.Open("{abs_filepath.replace(chr(92), chr(92)+chr(92))}")
    Write-Host "WPS演示文稿打开成功"
    
    # WPS 使用 ExportAsFixedFormat 方法 (格式2=PDF)
    $presentation.ExportAsFixedFormat("{temp_pdf_path.replace(chr(92), chr(92)+chr(92))}", 2)
    Write-Host "WPS PDF转换完成: {temp_pdf_path.replace(chr(92), chr(92)+chr(92))}"
    
    $presentation.Close()
    $wpp.Quit()
    
    Write-Output "WPS PDF转换成功"
}} catch {{
    Write-Host "WPS Presentation PDF转换失败: $_"
    if ($wpp) {{
        try {{ 
            if ($presentation) {{ $presentation.Close() }}
            $wpp.Quit()
        }} catch {{}}
    }}
    exit 1
}}
'''
            
            try:
                result = subprocess.run(['powershell', '-WindowStyle', 'Hidden', '-Command', ps_script_wps_pdf],
                                      capture_output=True, text=True, timeout=60,
                                      creationflags=subprocess.CREATE_NO_WINDOW)
                if result.returncode == 0 and os.path.exists(temp_pdf_path):
                    print(f" WPS Presentation PDF转换成功: {temp_pdf_path}")
                    
                    # 打印PDF
                    for i in range(copies):
                        try:
                            print_result = win32api.ShellExecute(0, 'printto', temp_pdf_path, f'"{printer_name}"', None, 0)
                            if print_result > 32:
                                print(f" WPS PDF转换打印第{i+1}份成功")
                            else:
                                print(f" WPS PDF转换打印第{i+1}份失败，返回码: {print_result}")
                            time.sleep(2)
                        except Exception as e:
                            print(f" 打印第{i+1}份PDF失败: {e}")
                    
                    # 清理临时PDF
                    try:
                        time.sleep(1)
                        os.remove(temp_pdf_path)
                        print(" 临时PDF已清理")
                    except:
                        pass
                    
                    return True, f"WPS COM转换PDF打印完成 ({copies}份)"
            except subprocess.TimeoutExpired:
                print(" WPS Presentation PDF转换超时")
            except Exception as e:
                print(f" WPS Presentation PDF转换异常: {e}")
            
            # 如果COM转换都失败，尝试 LibreOffice 作为备选
            print(" 尝试LibreOffice转换PDF...")
            libreoffice_paths = [
                r"C:\Program Files\LibreOffice\program\soffice.exe",
                r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"
            ]
            
            for lo_path in libreoffice_paths:
                if os.path.exists(lo_path):
                    print(f" 找到LibreOffice: {lo_path}")
                    
                    try:
                        # LibreOffice命令行转换PDF
                        convert_cmd = [lo_path, '--headless', '--convert-to', 'pdf', '--outdir', temp_dir, abs_filepath]
                        convert_result = subprocess.run(convert_cmd, capture_output=True, 
                                                     creationflags=subprocess.CREATE_NO_WINDOW, timeout=60)
                        
                        if convert_result.returncode == 0:
                            # LibreOffice生成的PDF文件名
                            base_name = os.path.splitext(os.path.basename(abs_filepath))[0]
                            lo_generated_pdf = os.path.join(temp_dir, f"{base_name}.pdf")
                            
                            if os.path.exists(lo_generated_pdf):
                                print(f" LibreOffice PDF转换成功: {lo_generated_pdf}")
                                
                                # 打印PDF
                                for i in range(copies):
                                    try:
                                        print_result = win32api.ShellExecute(0, 'printto', lo_generated_pdf, f'"{printer_name}"', None, 0)
                                        if print_result > 32:
                                            print(f" LibreOffice PDF打印第{i+1}份成功")
                                        else:
                                            print(f" LibreOffice PDF打印第{i+1}份失败，返回码: {print_result}")
                                        time.sleep(2)
                                    except Exception as e:
                                        print(f" 打印第{i+1}份PDF失败: {e}")
                                
                                # 清理临时PDF
                                try:
                                    time.sleep(1)
                                    os.remove(lo_generated_pdf)
                                    print(" 临时PDF已清理")
                                except:
                                    pass
                                
                                return True, f"LibreOffice转换PDF打印完成 ({copies}份)"
                    except Exception as e:
                        print(f" LibreOffice转换异常: {e}")
            
            print(" 未找到Office/WPS/LibreOffice，无法进行PDF转换")
            
        except Exception as e:
            print(f" PDF转换打印异常: {e}")
        
        print(" PowerPoint所有直接打印方法都失败")
        return False, "PowerPoint直接打印失败：所有方法都无法成功"
        
    except Exception as e:
        print(f"PowerPoint直接打印函数异常: {e}")
        return False, f"PowerPoint直接打印异常: {str(e)}"


def print_office_com(filepath, printer_name, copies, file_ext):
    """强化Office COM打印 - 支持Microsoft Office和WPS Office"""
    try:
        abs_filepath = os.path.abspath(filepath)
        print(f" 强化Office COM打印: {abs_filepath}")
        
        if file_ext in ['.doc', '.docx']:
            # Word文档 - 优先Microsoft Word，回退WPS Writer
            print(" 强化Word COM打印...")
            
            # 方案1: Microsoft Word - 智能页面边距优化
            print(" 尝试Microsoft Word...")
            ps_script_word = f'''
try {{
    $ErrorActionPreference = "Stop"
    
    # 创建Microsoft Word COM对象
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = $false
    Write-Host "Microsoft Word COM创建成功"
    
    # 打开文档
    $doc = $word.Documents.Open("{abs_filepath.replace(chr(92), chr(92)+chr(92))}")
    Write-Host "Word文档打开成功"
    
    # 智能页面设置优化
    try {{
        $pageSetup = $doc.Range().PageSetup
        Write-Host "获取页面设置成功"
        
        # 检查是否有页眉页脚内容（保留用户设置）
        $hasHeader = $false
        $hasFooter = $false
        
        try {{
            if ($doc.Sections.Count -gt 0) {{
                $section = $doc.Sections.Item(1)
                $headerText = $section.Headers.Item(1).Range.Text
                $footerText = $section.Footers.Item(1).Range.Text
                
                # 检查是否有实际内容（不只是空白字符）
                if ($headerText -and $headerText.Trim().Length -gt 1) {{
                    $hasHeader = $true
                    Write-Host "检测到页眉内容，将保留"
                }}
                
                if ($footerText -and $footerText.Trim().Length -gt 1) {{
                    $hasFooter = $true
                    Write-Host "检测到页脚内容，将保留"
                }}
            }}
        }} catch {{
            Write-Host "页眉页脚检测失败，使用保守设置: $_"
        }}
        
        # 备份原始边距
        $originalTopMargin = $pageSetup.TopMargin
        $originalBottomMargin = $pageSetup.BottomMargin
        $originalLeftMargin = $pageSetup.LeftMargin
        $originalRightMargin = $pageSetup.RightMargin
        $originalHeaderDistance = $pageSetup.HeaderDistance
        $originalFooterDistance = $pageSetup.FooterDistance
        
        Write-Host "原始边距 - 上: $originalTopMargin, 下: $originalBottomMargin, 左: $originalLeftMargin, 右: $originalRightMargin"
        Write-Host "页眉距离: $originalHeaderDistance, 页脚距离: $originalFooterDistance"
        
        # 优化边距设置（单位：磅，1英寸=72磅）
        $optimizedTopMargin = 36      # 0.5英寸
        $optimizedBottomMargin = 36   # 0.5英寸
        $optimizedLeftMargin = 54     # 0.75英寸
        $optimizedRightMargin = 54    # 0.75英寸
        
        # 如果有页眉，保留足够空间
        if ($hasHeader) {{
            $optimizedTopMargin = [math]::Max($originalTopMargin, 54)  # 至少0.75英寸
            $pageSetup.HeaderDistance = [math]::Min($originalHeaderDistance, 18)  # 页眉距离优化
            Write-Host "保留页眉空间，顶部边距: $optimizedTopMargin"
        }} else {{
            # 没有页眉时，最小化顶部边距，最大化打印区域
            $optimizedTopMargin = 18  # 仅0.25英寸的最小边距
            $pageSetup.HeaderDistance = 0  # 无页眉时不需要页眉距离
            Write-Host "无页眉，最小化顶部边距: $optimizedTopMargin"
        }}
        
        # 如果有页脚，保留足够空间
        if ($hasFooter) {{
            $optimizedBottomMargin = [math]::Max($originalBottomMargin, 54)  # 至少0.75英寸
            $pageSetup.FooterDistance = [math]::Min($originalFooterDistance, 18)  # 页脚距离优化
            Write-Host "保留页脚空间，底部边距: $optimizedBottomMargin"
        }} else {{
            # 没有页脚时，最小化底部边距，最大化打印区域
            $optimizedBottomMargin = 18  # 仅0.25英寸的最小边距
            $pageSetup.FooterDistance = 0  # 无页脚时不需要页脚距离
            Write-Host "无页脚，最小化底部边距: $optimizedBottomMargin"
        }}
        
        # 应用优化边距
        $pageSetup.TopMargin = $optimizedTopMargin
        $pageSetup.BottomMargin = $optimizedBottomMargin
        $pageSetup.LeftMargin = $optimizedLeftMargin
        $pageSetup.RightMargin = $optimizedRightMargin
        
        Write-Host "已优化页面边距 - 上: $optimizedTopMargin, 下: $optimizedBottomMargin, 左: $optimizedLeftMargin, 右: $optimizedRightMargin"
        Write-Host "页眉状态: $hasHeader, 页脚状态: $hasFooter"
        
    }} catch {{
        Write-Host "页面设置优化失败，使用默认设置: $_"
    }}
    
    # 设置打印机
    try {{
        $word.ActivePrinter = "{printer_name}"
        Write-Host "Word打印机设置成功: {printer_name}"
    }} catch {{
        Write-Host "Word无法设置指定打印机，使用默认"
    }}
    
    # 执行打印 - 使用更可靠的参数
    Write-Host "开始Word打印 {copies} 份..."
    for ($i = 1; $i -le {copies}; $i++) {{
        try {{
            # PrintOut(Background, Append, Range, OutputFileName, From, To, Item, Copies, Pages, PageType, PrintToFile, Collate, ActivePrinterMacGX, ManualDuplexPrint, PrintZoomColumn, PrintZoomRow, PrintZoomPaperWidth, PrintZoomPaperHeight)
            $doc.PrintOut([ref]$false, [ref]$false, [ref]0, [ref]"", [ref]1, [ref]($doc.Range().End), [ref]7, [ref]1)
            Write-Host "Word打印第${{i}}份完成"
            Start-Sleep -Seconds 2
        }} catch {{
            Write-Host "Word打印第${{i}}份失败: $_"
        }}
    }}
    
    $doc.Close([ref]$false)
    $word.Quit()
    
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($doc) | Out-Null
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    
    Write-Output "Microsoft Word打印成功"
}} catch {{
    Write-Host "Microsoft Word打印失败: $_"
    if ($word) {{
        try {{ $word.Quit() }} catch {{}}
    }}
    exit 1
}}
'''
            
            # 尝试Microsoft Word
            try:
                result = subprocess.run(['powershell', '-WindowStyle', 'Hidden', '-Command', ps_script_word],
                                      capture_output=True, text=True, timeout=60,
                                      creationflags=subprocess.CREATE_NO_WINDOW)
                if result.returncode == 0:
                    print(" Microsoft Word COM打印成功")
                    return True, f"Microsoft Word COM打印完成 ({copies}份)"
                else:
                    print(f" Microsoft Word COM失败: {result.stderr[:200] if result.stderr else '无错误信息'}")
            except subprocess.TimeoutExpired:
                print(" Microsoft Word COM超时")
            except Exception as e:
                print(f"Microsoft Word COM异常: {e}")
            
            # 方案2: WPS Writer - 智能页面边距优化
            print(" 尝试WPS Writer...")
            ps_script_wps_writer = f'''
try {{
    $ErrorActionPreference = "Stop"
    
    # 创建WPS Writer COM对象
    $wps = New-Object -ComObject wps.application
    $wps.Visible = $false
    $wps.DisplayAlerts = $false
    Write-Host "WPS Writer COM创建成功"
    
    $doc = $null
    try {{
        # 打开文档
        $doc = $wps.Documents.Open("{abs_filepath.replace(chr(92), chr(92)+chr(92))}")
        Write-Host "WPS Writer文档打开成功"
        
        # WPS Writer智能页面设置优化
        try {{
            $pageSetup = $doc.Range().PageSetup
            Write-Host "获取WPS页面设置成功"
            
            # 检查WPS页眉页脚内容
            $hasHeader = $false
            $hasFooter = $false
            
            try {{
                if ($doc.Sections.Count -gt 0) {{
                    $section = $doc.Sections.Item(1)
                    
                    # WPS页眉检查
                    try {{
                        $headerText = $section.Headers.Item(1).Range.Text
                        if ($headerText -and $headerText.Trim().Length -gt 1) {{
                            $hasHeader = $true
                            Write-Host "WPS检测到页眉内容"
                        }}
                    }} catch {{ }}
                    
                    # WPS页脚检查
                    try {{
                        $footerText = $section.Footers.Item(1).Range.Text
                        if ($footerText -and $footerText.Trim().Length -gt 1) {{
                            $hasFooter = $true
                            Write-Host "WPS检测到页脚内容"
                        }}
                    }} catch {{ }}
                }}
            }} catch {{
                Write-Host "WPS页眉页脚检测异常: $_"
            }}
            
            # WPS边距优化（磅为单位）
            $wpsOptTopMargin = 36      # 0.5英寸
            $wpsOptBottomMargin = 36   # 0.5英寸
            $wpsOptLeftMargin = 54     # 0.75英寸
            $wpsOptRightMargin = 54    # 0.75英寸
            
            # WPS页眉处理
            if ($hasHeader) {{
                $wpsOptTopMargin = 72      # 1英寸，为页眉保留空间
                try {{ $pageSetup.HeaderDistance = 18 }} catch {{ }}
            }} else {{
                try {{ $pageSetup.HeaderDistance = 18 }} catch {{ }}
            }}
            
            # WPS页脚处理 - 重点优化
            if ($hasFooter) {{
                $wpsOptBottomMargin = 72   # 1英寸，为页脚保留空间
                try {{ $pageSetup.FooterDistance = 18 }} catch {{ }}
                Write-Host "WPS保留页脚空间"
            }} else {{
                # 没有页脚时，大幅减少底部边距，释放预留空间
                $wpsOptBottomMargin = 30   # 约0.42英寸，最小化底部空白
                try {{ $pageSetup.FooterDistance = 12 }} catch {{ }}
                Write-Host "WPS优化底部边距，释放页脚空间"
            }}
            
            # 应用WPS优化边距
            try {{
                $pageSetup.TopMargin = $wpsOptTopMargin
                $pageSetup.BottomMargin = $wpsOptBottomMargin
                $pageSetup.LeftMargin = $wpsOptLeftMargin
                $pageSetup.RightMargin = $wpsOptRightMargin
                Write-Host "WPS页面边距已优化 - 上: $wpsOptTopMargin, 下: $wpsOptBottomMargin"
            }} catch {{
                Write-Host "WPS边距设置失败: $_"
            }}
            
        }} catch {{
            Write-Host "WPS页面优化失败，使用默认: $_"
        }}
        
        # 设置打印机
        try {{
            $wps.ActivePrinter = "{printer_name}"
            Write-Host "WPS Writer打印机设置成功"
        }} catch {{
            Write-Host "WPS Writer无法设置指定打印机，使用默认"
        }}
        
        # 执行打印
        for ($i = 1; $i -le {copies}; $i++) {{
            try {{
                $doc.PrintOut()
                Write-Host "WPS Writer打印第${{i}}份完成"
                Start-Sleep -Seconds 2
            }} catch {{
                Write-Host "WPS Writer打印第${{i}}份失败: $_"
            }}
        }}
    }} finally {{
        # 确保资源清理
        if ($doc) {{
            try {{
                $doc.Close([ref]$false)
                [System.Runtime.Interopservices.Marshal]::ReleaseComObject($doc) | Out-Null
            }} catch {{
                Write-Host "清理文档对象失败: $_"
            }}
        }}
        
        if ($wps) {{
            try {{
                $wps.Quit()
                [System.Runtime.Interopservices.Marshal]::ReleaseComObject($wps) | Out-Null
            }} catch {{
                Write-Host "清理WPS对象失败: $_"
            }}
        }}
        
        # 强制垃圾回收
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
        [System.GC]::Collect()
    }}
    
    Write-Output "WPS Writer打印成功"
}} catch {{
    Write-Host "WPS Writer打印失败: $_"
    exit 1
}}
'''
            
            try:
                result = subprocess.run(['powershell', '-WindowStyle', 'Hidden', '-Command', ps_script_wps_writer],
                                      capture_output=True, text=True, timeout=45,
                                      creationflags=subprocess.CREATE_NO_WINDOW)
                if result.returncode == 0:
                    print(" WPS Writer COM打印成功")
                    return True, f"WPS Writer COM打印完成 ({copies}份)"
                else:
                    print(f" WPS Writer COM失败: {result.stderr[:200] if result.stderr else '无错误信息'}")
            except subprocess.TimeoutExpired:
                print(" WPS Writer COM超时")
            except Exception as e:
                print(f"WPS Writer COM异常: {e}")
            
            print(" Word文档COM打印失败")
            return False, "Word COM对象均不可用"
        elif file_ext in ['.xls', '.xlsx']:
            # Excel文档 - 优先Microsoft Excel，回退WPS Spreadsheets
            print(" 强化Excel COM打印...")
            
            # 方案1: Microsoft Excel - 智能页面边距优化
            print(" 尝试Microsoft Excel...")
            ps_script_excel = f'''
try {{
    $ErrorActionPreference = "Stop"
    
    # 创建Microsoft Excel COM对象
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    Write-Host "Microsoft Excel COM创建成功"
    
    # 打开工作簿
    $workbook = $excel.Workbooks.Open("{abs_filepath.replace(chr(92), chr(92)+chr(92))}")
    Write-Host "Excel工作簿打开成功"
    
    # Excel智能页面设置优化
    try {{
        if ($workbook.Worksheets.Count -gt 0) {{
            $worksheet = $workbook.Worksheets.Item(1)
            $pageSetup = $worksheet.PageSetup
            Write-Host "获取Excel页面设置成功"
            
            # 检查Excel页眉页脚内容
            $hasHeader = $false
            $hasFooter = $false
            
            try {{
                # Excel页眉检查
                if ($pageSetup.CenterHeader -or $pageSetup.LeftHeader -or $pageSetup.RightHeader) {{
                    $headerContent = ($pageSetup.CenterHeader + $pageSetup.LeftHeader + $pageSetup.RightHeader).Trim()
                    if ($headerContent.Length -gt 0) {{
                        $hasHeader = $true
                        Write-Host "Excel检测到页眉内容"
                    }}
                }}
                
                # Excel页脚检查
                if ($pageSetup.CenterFooter -or $pageSetup.LeftFooter -or $pageSetup.RightFooter) {{
                    $footerContent = ($pageSetup.CenterFooter + $pageSetup.LeftFooter + $pageSetup.RightFooter).Trim()
                    if ($footerContent.Length -gt 0) {{
                        $hasFooter = $true
                        Write-Host "Excel检测到页脚内容"
                    }}
                }}
            }} catch {{
                Write-Host "Excel页眉页脚检测异常: $_"
            }}
            
            # Excel边距优化（英寸为单位）
            $excelOptLeftMargin = 0.75    # 0.75英寸，左右边距保持适中
            $excelOptRightMargin = 0.75   # 0.75英寸
            
            # Excel页眉处理
            if ($hasHeader) {{
                $excelOptTopMargin = 1.0      # 1英寸，为页眉保留空间
                Write-Host "Excel保留页眉空间"
            }} else {{
                # 没有页眉时，最小化顶部边距
                $excelOptTopMargin = 0.25     # 0.25英寸，最小化顶部空白
                Write-Host "Excel优化顶部边距，释放页眉空间"
            }}
            
            # Excel页脚处理 - 重点优化
            if ($hasFooter) {{
                $excelOptBottomMargin = 1.0   # 1英寸，为页脚保留空间
                Write-Host "Excel保留页脚空间"
            }} else {{
                # 没有页脚时，最小化底部边距
                $excelOptBottomMargin = 0.25  # 0.25英寸，最小化底部空白
                Write-Host "Excel优化底部边距，释放页脚空间"
            }}
            
            # 应用Excel优化边距
            try {{
                $pageSetup.TopMargin = $excel.Application.InchesToPoints($excelOptTopMargin)
                $pageSetup.BottomMargin = $excel.Application.InchesToPoints($excelOptBottomMargin)
                $pageSetup.LeftMargin = $excel.Application.InchesToPoints($excelOptLeftMargin)
                $pageSetup.RightMargin = $excel.Application.InchesToPoints($excelOptRightMargin)
                Write-Host "Excel页面边距已优化 - 上: $excelOptTopMargin, 下: $excelOptBottomMargin"
            }} catch {{
                Write-Host "Excel边距设置失败: $_"
            }}
        }}
    }} catch {{
        Write-Host "Excel页面优化失败，使用默认: $_"
    }}
    
    # 设置打印机
    try {{
        $excel.ActivePrinter = "{printer_name}"
        Write-Host "Excel打印机设置成功: {printer_name}"
    }} catch {{
        Write-Host "Excel无法设置指定打印机，使用默认"
    }}
    
    # 执行打印 - 使用更精确的参数
    Write-Host "开始Excel打印 {copies} 份..."
    for ($i = 1; $i -le {copies}; $i++) {{
        try {{
            # PrintOut(From, To, Copies, Preview, ActivePrinter, PrintToFile, Collate, PrToFileName)
            $workbook.PrintOut([Type]::Missing, [Type]::Missing, 1, [Type]::Missing, [Type]::Missing, [Type]::Missing, [Type]::Missing, [Type]::Missing)
            Write-Host "Excel打印第${{i}}份完成"
            Start-Sleep -Seconds 2
        }} catch {{
            Write-Host "Excel打印第${{i}}份失败: $_"
        }}
    }}
    
    $workbook.Close([ref]$false)
    $excel.Quit()
    
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($workbook) | Out-Null
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    
    Write-Output "Microsoft Excel打印成功"
}} catch {{
    Write-Host "Microsoft Excel打印失败: $_"
    if ($excel) {{
        try {{ $excel.Quit() }} catch {{}}
    }}
    exit 1
}}
'''
            
            # 尝试Microsoft Excel
            try:
                result = subprocess.run(['powershell', '-WindowStyle', 'Hidden', '-Command', ps_script_excel],
                                      capture_output=True, text=True, timeout=60,
                                      creationflags=subprocess.CREATE_NO_WINDOW)
                if result.returncode == 0:
                    print(" Microsoft Excel COM打印成功")
                    return True, f"Microsoft Excel COM打印完成 ({copies}份)"
            except Exception as e:
                print(f"Microsoft Excel COM异常: {e}")
            
            # 方案2: WPS Spreadsheets - 智能页面边距优化
            print(" 尝试WPS Spreadsheets...")
            ps_script_wps_excel = f'''
try {{
    $ErrorActionPreference = "Stop"
    
    # 创建WPS Spreadsheets COM对象
    $et = New-Object -ComObject et.application
    $et.Visible = $false
    Write-Host "WPS Spreadsheets COM创建成功"
    
    # 打开工作簿
    $workbook = $et.Workbooks.Open("{abs_filepath.replace(chr(92), chr(92)+chr(92))}")
    Write-Host "WPS Spreadsheets工作簿打开成功"
    
    # WPS Spreadsheets智能页面设置优化
    try {{
        if ($workbook.Worksheets.Count -gt 0) {{
            $worksheet = $workbook.Worksheets.Item(1)
            $pageSetup = $worksheet.PageSetup
            Write-Host "获取WPS Spreadsheets页面设置成功"
            
            # 检查WPS页眉页脚内容
            $hasHeader = $false
            $hasFooter = $false
            
            try {{
                # WPS页眉检查
                if ($pageSetup.CenterHeader -or $pageSetup.LeftHeader -or $pageSetup.RightHeader) {{
                    $headerContent = ($pageSetup.CenterHeader + $pageSetup.LeftHeader + $pageSetup.RightHeader).Trim()
                    if ($headerContent.Length -gt 0) {{
                        $hasHeader = $true
                        Write-Host "WPS Spreadsheets检测到页眉内容"
                    }}
                }}
                
                # WPS页脚检查
                if ($pageSetup.CenterFooter -or $pageSetup.LeftFooter -or $pageSetup.RightFooter) {{
                    $footerContent = ($pageSetup.CenterFooter + $pageSetup.LeftFooter + $pageSetup.RightFooter).Trim()
                    if ($footerContent.Length -gt 0) {{
                        $hasFooter = $true
                        Write-Host "WPS Spreadsheets检测到页脚内容"
                    }}
                }}
            }} catch {{
                Write-Host "WPS页眉页脚检测异常: $_"
            }}
            
            # WPS边距优化（磅为单位）
            $wpsOptTopMargin = 36      # 0.5英寸
            $wpsOptBottomMargin = 36   # 0.5英寸
            $wpsOptLeftMargin = 54     # 0.75英寸
            $wpsOptRightMargin = 54    # 0.75英寸
            
            # WPS页眉处理
            if ($hasHeader) {{
                $wpsOptTopMargin = 72      # 1英寸，为页眉保留空间
            }}
            
            # WPS页脚处理 - 重点优化
            if ($hasFooter) {{
                $wpsOptBottomMargin = 72   # 1英寸，为页脚保留空间
                Write-Host "WPS Spreadsheets保留页脚空间"
            }} else {{
                # 没有页脚时，大幅减少底部边距，释放预留空间
                $wpsOptBottomMargin = 30   # 约0.42英寸，最小化底部空白
                Write-Host "WPS Spreadsheets优化底部边距，释放页脚空间"
            }}
            
            # 应用WPS优化边距
            try {{
                $pageSetup.TopMargin = $wpsOptTopMargin
                $pageSetup.BottomMargin = $wpsOptBottomMargin
                $pageSetup.LeftMargin = $wpsOptLeftMargin
                $pageSetup.RightMargin = $wpsOptRightMargin
                Write-Host "WPS Spreadsheets页面边距已优化 - 上: $wpsOptTopMargin, 下: $wpsOptBottomMargin"
            }} catch {{
                Write-Host "WPS边距设置失败: $_"
            }}
        }}
    }} catch {{
        Write-Host "WPS Spreadsheets页面优化失败，使用默认: $_"
    }}
    
    # 设置打印机
    try {{
        $et.ActivePrinter = "{printer_name}"
        Write-Host "WPS Spreadsheets打印机设置成功"
    }} catch {{
        Write-Host "WPS Spreadsheets无法设置指定打印机，使用默认"
    }}
    
    # 执行打印
    for ($i = 1; $i -le {copies}; $i++) {{
        try {{
            $workbook.PrintOut()
            Write-Host "WPS Spreadsheets打印第${{i}}份完成"
            Start-Sleep -Seconds 2
        }} catch {{
            Write-Host "WPS Spreadsheets打印第${{i}}份失败: $_"
        }}
    }}
    
    $workbook.Close([ref]$false)
    $et.Quit()
    Write-Output "WPS Spreadsheets打印成功"
}} catch {{
    Write-Host "WPS Spreadsheets打印失败: $_"
    if ($et) {{
        try {{ $et.Quit() }} catch {{}}
    }}
    exit 1
}}
'''
            
            try:
                result = subprocess.run(['powershell', '-WindowStyle', 'Hidden', '-Command', ps_script_wps_excel],
                                      capture_output=True, text=True, timeout=45,
                                      creationflags=subprocess.CREATE_NO_WINDOW)
                if result.returncode == 0:
                    print(" WPS Spreadsheets COM打印成功")
                    return True, f"WPS Spreadsheets COM打印完成 ({copies}份)"
            except Exception as e:
                print(f"WPS Spreadsheets COM异常: {e}")
            
            print(" Excel文档COM打印失败")
            return False, "Excel COM对象均不可用"
        elif file_ext in ['.ppt', '.pptx']:
            # PowerPoint文档 - 优先Microsoft PowerPoint，回退WPS Presentation
            print("️ 强化PowerPoint COM打印...")
            
            # 方案1: Microsoft PowerPoint - 智能页面边距优化
            print(" 尝试Microsoft PowerPoint...")
            ps_script_ppt = f'''
try {{
    $ErrorActionPreference = "Stop"
    
    # 创建Microsoft PowerPoint COM对象，增加权限处理
    $ppt = New-Object -ComObject PowerPoint.Application
    $ppt.Visible = $false
    $ppt.DisplayAlerts = 0  # 禁用所有警告
    Start-Sleep -Seconds 1
    Write-Host "Microsoft PowerPoint COM创建成功"
    
    # 打开演示文稿 - 简化参数
    $presentation = $ppt.Presentations.Open("{abs_filepath.replace(chr(92), chr(92)+chr(92))}")
    Write-Host "PowerPoint演示文稿打开成功"
    
    # PowerPoint智能页面设置优化
    try {{
        if ($presentation.Slides.Count -gt 0) {{
            Write-Host "开始PowerPoint页面设置优化..."
            
            # 检查PowerPoint母版中的页眉页脚
            $hasHeader = $false
            $hasFooter = $false
            
            try {{
                $slideMaster = $presentation.SlideMaster
                
                # 检查母版的页眉页脚设置
                if ($slideMaster.HeadersFooters.Header.Visible -and $slideMaster.HeadersFooters.Header.Text.Trim().Length -gt 0) {{
                    $hasHeader = $true
                    Write-Host "PowerPoint检测到页眉内容"
                }}
                
                if ($slideMaster.HeadersFooters.Footer.Visible -and $slideMaster.HeadersFooters.Footer.Text.Trim().Length -gt 0) {{
                    $hasFooter = $true
                    Write-Host "PowerPoint检测到页脚内容"
                }}
                
                # 检查页码设置
                if ($slideMaster.HeadersFooters.SlideNumber.Visible) {{
                    Write-Host "PowerPoint检测到页码显示"
                    # 页码通常在底部，按页脚处理
                    $hasFooter = $true
                }}
            }} catch {{
                Write-Host "PowerPoint母版检测异常: $_"
            }}
            
            # PowerPoint页面设置优化
            try {{
                $pageSetup = $presentation.PageSetup
                
                # PowerPoint边距优化（磅为单位）
                # PowerPoint的页面设置相对简单，主要是幻灯片尺寸
                if (-not $hasFooter) {{
                    # 如果没有页脚/页码，尝试优化底部空间
                    Write-Host "PowerPoint优化：无页脚内容，最大化内容空间"
                    
                    # 尝试调整幻灯片的内容边距（如果支持）
                    # PowerPoint的边距控制相对有限，主要通过母版调整
                    try {{
                        # 设置为更紧凑的页面设置
                        Write-Host "PowerPoint设置紧凑打印模式"
                    }} catch {{
                        Write-Host "PowerPoint边距调整有限"
                    }}
                }} else {{
                    Write-Host "PowerPoint保留页眉页脚空间"
                }}
            }} catch {{
                Write-Host "PowerPoint页面设置异常: $_"
            }}
        }}
    }} catch {{
        Write-Host "PowerPoint页面优化失败，使用默认: $_"
    }}
    
    # 设置打印机
    try {{
        $ppt.ActivePrinter = "{printer_name}"
        Write-Host "PowerPoint打印机设置成功: {printer_name}"
    }} catch {{
        Write-Host "PowerPoint无法设置指定打印机，使用默认"
    }}
    
    # 执行打印 - 先尝试PDF转换方案（更可靠）
    Write-Host "开始PowerPoint打印 {copies} 份..."
    for ($i = 1; $i -le {copies}; $i++) {{
        $success = $false
        
        # 优先使用PDF转换方案（更稳定）
        try {{
            Write-Host "尝试PowerPoint PDF转换打印第${{i}}份..."
            $tempPdf = "$env:TEMP\\ppt_print_${{i}}.pdf"
            # 导出为PDF
            $presentation.SaveAs($tempPdf, 32)  # 32 = ppSaveAsPDF
            Write-Host "PDF导出成功: $tempPdf"
            
            # 打印PDF
            # 使用正确的PrintTo动词指定打印机
            Start-Process -FilePath $tempPdf -Verb PrintTo -ArgumentList "{printer_name}" -WindowStyle Hidden -Wait
            Start-Sleep -Seconds 2
            
            # 清理临时文件
            if (Test-Path $tempPdf) {{
                Remove-Item $tempPdf -Force -ErrorAction SilentlyContinue
            }}
            
            Write-Host "PowerPoint第${{i}}份PDF转换打印成功"
            $success = $true
        }} catch {{
            Write-Host "PowerPoint PDF转换第${{i}}份失败: $_"
        }}
        
        # 如果PDF方案失败，尝试直接打印
        if (-not $success) {{
            try {{
                Write-Host "尝试PowerPoint直接打印第${{i}}份..."
                $presentation.PrintOut()
                Write-Host "PowerPoint直接打印第${{i}}份成功"
                Start-Sleep -Seconds 3
            }} catch {{
                Write-Host "PowerPoint直接打印第${{i}}份也失败: $_"
                throw "所有PowerPoint打印方法都失败了"
            }}
        }}
    }}
    
    $presentation.Close()
    $ppt.Quit()
    
    # 清理COM对象
    try {{
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($presentation) | Out-Null
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($ppt) | Out-Null
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
    }} catch {{
        # 忽略清理错误
    }}
    
    Write-Output "Microsoft PowerPoint打印成功"
}} catch {{
    Write-Host "Microsoft PowerPoint打印失败: $_"
    if ($ppt) {{
        try {{
            if ($presentation) {{ $presentation.Close() }}
            $ppt.Quit()
        }} catch {{}}
    }}
    exit 1
}}
'''
            
            # 尝试Microsoft PowerPoint
            try:
                result = subprocess.run(['powershell', '-WindowStyle', 'Hidden', '-Command', ps_script_ppt],
                                      capture_output=True, text=True, timeout=90,
                                      creationflags=subprocess.CREATE_NO_WINDOW)
                if result.returncode == 0:
                    print(" Microsoft PowerPoint COM打印成功")
                    return True, f"Microsoft PowerPoint COM打印完成 ({copies}份)"
            except Exception as e:
                print(f"Microsoft PowerPoint COM异常: {e}")
            
            # 方案2: WPS Presentation - 智能页面边距优化
            print(" 尝试WPS Presentation...")
            ps_script_wps_ppt = f'''
try {{
    $ErrorActionPreference = "Stop"
    
    # 创建WPS Presentation COM对象
    $wpp = New-Object -ComObject wpp.application
    $wpp.Visible = $false
    Write-Host "WPS Presentation COM创建成功"
    
    # 打开演示文稿
    $presentation = $wpp.Presentations.Open("{abs_filepath.replace(chr(92), chr(92)+chr(92))}")
    Write-Host "WPS Presentation文档打开成功"
    
    # WPS Presentation智能页面设置优化
    try {{
        if ($presentation.Slides.Count -gt 0) {{
            Write-Host "开始WPS Presentation页面设置优化..."
            
            # 检查WPS Presentation母版中的页眉页脚
            $hasHeader = $false
            $hasFooter = $false
            
            try {{
                $slideMaster = $presentation.SlideMaster
                
                # 检查母版的页眉页脚设置
                if ($slideMaster.HeadersFooters.Header.Visible -and $slideMaster.HeadersFooters.Header.Text.Trim().Length -gt 0) {{
                    $hasHeader = $true
                    Write-Host "WPS Presentation检测到页眉内容"
                }}
                
                if ($slideMaster.HeadersFooters.Footer.Visible -and $slideMaster.HeadersFooters.Footer.Text.Trim().Length -gt 0) {{
                    $hasFooter = $true
                    Write-Host "WPS Presentation检测到页脚内容"
                }}
                
                # 检查页码设置
                if ($slideMaster.HeadersFooters.SlideNumber.Visible) {{
                    Write-Host "WPS Presentation检测到页码显示"
                    # 页码通常在底部，按页脚处理
                    $hasFooter = $true
                }}
            }} catch {{
                Write-Host "WPS Presentation母版检测异常: $_"
            }}
            
            # WPS Presentation页面设置优化
            try {{
                if (-not $hasFooter) {{
                    # 如果没有页脚/页码，尝试优化底部空间
                    Write-Host "WPS Presentation优化：无页脚内容，最大化内容空间"
                    
                    # WPS的演示文稿边距控制相对有限
                    try {{
                        Write-Host "WPS Presentation设置紧凑打印模式"
                        # WPS特定的打印优化设置可以在这里添加
                    }} catch {{
                        Write-Host "WPS Presentation边距调整有限"
                    }}
                }} else {{
                    Write-Host "WPS Presentation保留页眉页脚空间"
                }}
            }} catch {{
                Write-Host "WPS Presentation页面设置异常: $_"
            }}
        }}
    }} catch {{
        Write-Host "WPS Presentation页面优化失败，使用默认: $_"
    }}
    
    # 设置打印机
    try {{
        $wpp.ActivePrinter = "{printer_name}"
        Write-Host "WPS Presentation打印机设置成功"
    }} catch {{
        Write-Host "WPS Presentation无法设置指定打印机，使用默认"
    }}
    
    # 执行打印
    for ($i = 1; $i -le {copies}; $i++) {{
        try {{
            $presentation.PrintOut()
            Write-Host "WPS Presentation打印第${{i}}份完成"
            Start-Sleep -Seconds 3
        }} catch {{
            Write-Host "WPS Presentation直接打印第${{i}}份失败，尝试PDF转换: $_"
            try {{
                $tempPdf = "$env:TEMP\\wps_ppt_temp_${{i}}.pdf"
                $presentation.ExportAsFixedFormat($tempPdf, 2)  # 2=PDF格式
                # 使用正确的PrintTo动词指定打印机
                Start-Process -FilePath $tempPdf -Verb PrintTo -ArgumentList "{printer_name}" -WindowStyle Hidden -Wait
                Start-Sleep -Seconds 2
                Remove-Item $tempPdf -Force -ErrorAction SilentlyContinue
                Write-Host "WPS Presentation第${{i}}份PDF转换打印成功"
            }} catch {{
                Write-Host "WPS Presentation第${{i}}份PDF转换失败: $_"
            }}
        }}
    }}
    
    $presentation.Close()
    $wpp.Quit()
    Write-Output "WPS Presentation打印成功"
}} catch {{
    Write-Host "WPS Presentation打印失败: $_"
    if ($wpp) {{
        try {{ $wpp.Quit() }} catch {{}}
    }}
    exit 1
}}
'''
            
            try:
                result = subprocess.run(['powershell', '-WindowStyle', 'Hidden', '-Command', ps_script_wps_ppt],
                                      capture_output=True, text=True, timeout=75,
                                      creationflags=subprocess.CREATE_NO_WINDOW)
                if result.returncode == 0:
                    print(" WPS Presentation COM打印成功")
                    return True, f"WPS Presentation COM打印完成 ({copies}份)"
            except Exception as e:
                print(f"WPS Presentation COM异常: {e}")
            
            print(" PowerPoint文档COM打印失败")
            return False, f"""PowerPoint COM打印失败详情：

已尝试的COM方案：
1. Microsoft PowerPoint COM (包含PDF转换备用)
2. WPS Presentation COM (包含PDF转换备用)

可能原因：
- PowerPoint/WPS未正确安装或注册
- COM对象权限不足
- 文档格式损坏或不兼容
- 打印机驱动问题

建议解决方案：
1. 手动打开 {os.path.basename(filepath)} 测试是否正常
2. 尝试"打印到PDF"测试COM功能
3. 重新注册Office COM: regsvr32 /i pptcore.dll
4. 以管理员权限运行打印服务"""
        else:
            print(" 不支持的Office文档类型")
            return print_file_silent_fallback(filepath, printer_name, copies)
        
    except Exception as e:
        print(f"Office COM打印整体异常: {e}")
        return False, f"Office COM异常: {str(e)}"

def print_html_silent(filepath, printer_name, copies=1):
    """专门用于HTML文件的静默打印"""
    try:
        # 方案1: 使用Internet Explorer的静默打印
        for i in range(copies):
            cmd = [
                'rundll32.exe', 
                'mshtml.dll,PrintHTML', 
                filepath
            ]
            subprocess.run(cmd, creationflags=subprocess.CREATE_NO_WINDOW)
        return True, f"HTML静默打印已发送到 {printer_name} ({copies}份)"
        
    except Exception as e1:
        try:
            # 方案2: 使用PowerShell和Internet Explorer COM对象
            ps_script = f'''
try {{
    $ie = New-Object -ComObject InternetExplorer.Application
    $ie.Visible = $false
    $ie.Navigate("file:///{filepath.replace(chr(92), '/')}")
    while ($ie.Busy) {{ Start-Sleep -Milliseconds 100 }}
    for ($i = 1; $i -le {copies}; $i++) {{
        $ie.ExecWB(6, 2)  # 静默打印
    }}
    $ie.Quit()
    Write-Host "HTML打印完成"
}} catch {{
    Write-Host "HTML打印失败： $_"
}}
'''
            subprocess.run(['powershell', '-WindowStyle', 'Hidden', '-Command', ps_script],
                          creationflags=subprocess.CREATE_NO_WINDOW)
            return True, f"HTML PowerShell静默打印已执行 ({copies}份)"
            
        except Exception as e2:
            # 备用方案
            return print_file_silent_fallback(filepath, printer_name, copies)

def get_printer_capabilities(printer_name):
    """获取指定打印机的功能参数（原始返回）
    返回结构:
    {
        'duplex_support': bool,
        'color_support': bool,
        'papers': [{'id': int, 'name': str}],
        'resolutions': ['600x600', ...],
        'printer_status': str,
        'driver_name': str,
        'port_name': str
    }
    """
    try:
        print(f"正在获取打印机 '{printer_name}' 的实际参数...")
        
        # 检查打印机名称是否有效
        if not printer_name or printer_name.strip() == "" or printer_name == "未检测到可用打印机":
            print("打印机名称无效")
            return {
                'duplex_support': False,
                'color_support': False,
                'paper_sizes': ['A4'],
                'quality_levels': ['normal'],
                'printer_status': '离线或不可用',
                'driver_name': '未知'
            }
        
        # 尝试打开打印机并获取其属性
        printer_handle = win32print.OpenPrinter(printer_name)
        
        try:
            # 获取打印机信息
            printer_info = win32print.GetPrinter(printer_handle, 2)
            driver_name = printer_info.get('pDriverName', '未知')
            port_name = printer_info.get('pPortName', '未知')
            status = printer_info.get('Status', 0)
            
            print(f"打印机驱动: {driver_name}")
            print(f"打印机端口: {port_name}")
            print(f"打印机状态码: {status}")
            
            # 解析打印机状态
            printer_status = '在线'
            if status != 0:
                status_descriptions = {
                    0x00000001: '暂停',
                    0x00000002: '错误',
                    0x00000004: '正在删除',
                    0x00000008: '缺纸',
                    0x00000010: '缺纸',
                    0x00000020: '手动送纸',
                    0x00000040: '纸张故障',
                    0x00000080: '离线',
                    0x00000100: 'I/O 活动',
                    0x00000200: '忙',
                    0x00000400: '正在打印',
                    0x00000800: '输出槽满',
                    0x00001000: '不可用',
                    0x00002000: '等待',
                    0x00004000: '正在处理',
                    0x00008000: '正在初始化',
                    0x00010000: '正在预热',
                    0x00020000: '碳粉不足',
                    0x00040000: '没有碳粉',
                    0x00080000: '页面错误',
                    0x00100000: '用户干预',
                    0x00200000: '内存不足',
                    0x00400000: '门打开'
                }
                # 找到最符合的状态描述
                for status_bit, description in status_descriptions.items():
                    if status & status_bit:
                        printer_status = description
                        break
                else:
                    printer_status = f'未知状态 ({status})'
            
            # 获取设备功能，使用自定义的常量
            duplex_support = False
            color_support = False
            papers = []  # [{'id': int, 'name': str}]
            resolutions_list = []  # ['600x600']
            
            try:
                # 检查双面打印支持
                try:
                    duplex_caps = win32print.DeviceCapabilities(printer_name, port_name, DC_DUPLEX, None)
                    # DC_DUPLEX 只报告支持 (1) 或不支持 (0)，不是翻转方向的位掩码。
                    duplex_support = duplex_caps == 1
                    print(f"双面打印支持: {duplex_support} (DeviceCapabilities返回: {duplex_caps})")
                except Exception as e:
                    print(f"检查双面打印支持失败: {e}")
                
                # 检查颜色支持
                try:
                    color_caps = win32print.DeviceCapabilities(printer_name, port_name, DC_COLORDEVICE, None)
                    color_support = color_caps == 1
                    print(f"颜色打印支持: {color_support} (DeviceCapabilities返回: {color_caps})")
                except Exception as e:
                    print(f"检查颜色支持失败: {e}")
                    color_support = False
                
                # 获取支持的纸张（ID+名称）
                try:
                    paper_ids = win32print.DeviceCapabilities(printer_name, port_name, DC_PAPERS, None)
                    paper_names = win32print.DeviceCapabilities(printer_name, port_name, DC_PAPERNAMES, None)
                    if paper_ids and paper_names:
                        # DC_PAPERNAMES 通常返回每个名称固定长度的字节/字符串数组
                        # pywin32 会解码为字符串元组，名称末尾可能含有\x00
                        count = min(len(paper_ids), len(paper_names))
                        for i in range(count):
                            pid = paper_ids[i]
                            pname = paper_names[i]
                            if isinstance(pname, bytes):
                                try:
                                    pname = pname.decode('mbcs', errors='ignore')
                                except Exception:
                                    pname = str(pname)
                            pname = pname.replace('\x00', '').strip()
                            if pname:
                                papers.append({'id': int(pid), 'name': pname})
                        print(f"纸张(原始): {papers[:8]}{' ...' if len(papers)>8 else ''}")
                    else:
                        print("未获取到纸张列表")
                except Exception as e:
                    print(f"获取纸张列表失败: {e}")
                
                # 获取打印分辨率（原始DPI列表）
                try:
                    resolutions = win32print.DeviceCapabilities(printer_name, port_name, DC_ENUMRESOLUTIONS, None)
                    if resolutions:
                        for res in resolutions:
                            # pywin32 分辨率项通常为 dict 或 tuple，包含 xdpi/ydpi
                            if isinstance(res, dict):
                                xdpi = res.get('xdpi') or res.get('X') or 0
                                ydpi = res.get('ydpi') or res.get('Y') or 0
                            elif isinstance(res, (tuple, list)) and len(res) >= 2:
                                xdpi, ydpi = res[0], res[1]
                            else:
                                continue
                            if xdpi and ydpi:
                                resolutions_list.append(f"{xdpi}x{ydpi}")
                        print(f"分辨率(原始): {resolutions_list}")
                    else:
                        print("未获取到分辨率列表")
                except Exception as e:
                    print(f"获取分辨率失败: {e}")
                
            except Exception as e:
                print(f"获取设备功能时出错: {e}")
            
            capabilities = {
                'duplex_support': duplex_support,
                'duplex_modes': ['long_edge', 'short_edge'] if duplex_support else [],
                'color_support': color_support,
                'papers': papers,
                'resolutions': resolutions_list,
                'printer_status': printer_status,
                'driver_name': driver_name,
                'port_name': port_name
            }
            
            print(f"最终获取的打印机参数: {capabilities}")
            return capabilities
            
        finally:
            win32print.ClosePrinter(printer_handle)
            
    except Exception as e:
        print(f"无法访问打印机 '{printer_name}': {e}")
        # 返回默认功能，表示打印机不可用
        return {
            'duplex_support': False,
            'duplex_modes': [],
            'color_support': False,
            'papers': [],
            'resolutions': [],
            'printer_status': '离线或不可用',
            'driver_name': '未知',
            'port_name': ''
        }
 
def get_logs():
    with LOG_LOCK:
        if not os.path.exists(LOG_FILE):
            return []
        with open(LOG_FILE, 'r', encoding='utf-8') as f:
            return f.readlines()[-50:][::-1]

def clean_old_logs():
    """清理旧的打印日志，保留最近的记录"""
    try:
        removed = clean_print_log('count', automatic=True)
        if removed:
            print(f"日志清理完成，删除了 {removed} 条旧记录，保留最新1000条")
    except Exception as e:
        print(f"日志清理失败: {e}")


def clean_old_logs_by_date():
    """按日期清理日志，删除7天前的记录"""
    try:
        removed = clean_print_log('date')
        if removed:
            print(f"按日期清理日志完成，删除了 {removed} 条7天前的记录")
    except Exception as e:
        print(f"按日期清理日志失败: {e}")

def clean_print_log(mode, automatic=False):
    """清理打印日志，手动操作忽略定时任务的 5 MB 门槛。"""
    from datetime import timedelta
    with LOG_LOCK:
        if not os.path.isfile(LOG_FILE):
            return 0
        if automatic and mode == 'count' and os.path.getsize(LOG_FILE) <= 5 * 1024 * 1024:
            return 0
        with open(LOG_FILE, 'r', encoding='utf-8') as f:
            lines = f.readlines()
        if mode == 'count':
            keep = lines[-1000:]
        elif mode == 'date':
            cutoff = datetime.now() - timedelta(days=7)
            keep = []
            for line in lines:
                try:
                    if datetime.strptime(line[:19], '%Y-%m-%d %H:%M:%S') < cutoff:
                        continue
                except ValueError:
                    pass
                keep.append(line)
        else:
            raise ValueError('未知的日志清理方式')
        removed = len(lines) - len(keep)
        if removed:
            with open(LOG_FILE, 'w', encoding='utf-8') as f:
                f.writelines(keep)
        return removed

def periodic_log_cleanup():
    """定期日志清理任务"""
    import time
    while True:
        try:
            # 每天检查一次日志大小
            time.sleep(86400)  # 24小时
            
            from datetime import datetime
            current_hour = datetime.now().hour
            
                 # 下午3点执行清理任务
            if current_hour == 15:
                print(" 执行定时日志清理...")
                # 先按大小清理
                clean_old_logs()
                # 再按日期清理
                clean_old_logs_by_date()
            else:
                # 如果不是下午3点，等到下午3点再执行
                import datetime as dt
                now = dt.datetime.now()
                target_time = now.replace(hour=15, minute=0, second=0, microsecond=0)
                if now.hour >= 15:
                    target_time += dt.timedelta(days=1)  # 明天下午3点
                
                sleep_seconds = (target_time - now).total_seconds()
                print(f" 日志清理将在 {target_time.strftime('%Y-%m-%d %H:%M')} 执行")
                time.sleep(sleep_seconds)
           
        except Exception as e:
            print(f"定期日志清理异常: {e}")
            time.sleep(3600)  # 出错后1小时再试

@app.route('/health')
def health_check():
    """健康检查端点"""
    try:
        # 更新服务管理器的健康检查状态
        service_manager.update_health_check()
        
        # 计算正确的运行时间
        uptime = 0
        if hasattr(service_manager, 'start_time') and service_manager.start_time:
            uptime = time.time() - service_manager.start_time
        
        # 返回基本的服务状态信息
        return jsonify({
            'status': 'healthy',
            'timestamp': time.time(),
            'service_running': service_manager.service_running,
            'uptime': uptime
        }), 200
        
    except Exception as e:
        return jsonify({
            'status': 'unhealthy',
            'error': str(e),
            'timestamp': time.time()
        }), 500

@app.route('/api/printer_info')
def get_printer_info_api():
    """API端点：获取指定打印机的信息"""
    try:
        printer_name = request.args.get('printer')
        if printer_name not in PRINTERS:
            return jsonify({'success': False, 'error': '未找到打印机'}), 400
        
        capabilities = get_printer_capabilities(printer_name)
        return jsonify({
            'success': True,
            'capabilities': capabilities
        })
    except Exception as e:
        return jsonify({
            'success': False,
            'error': str(e)
        })

@app.route('/api/delete_file', methods=['POST'])
def delete_file_api():
    """API端点：删除队列中的单个文件"""
    try:
        print(f" 收到删除文件请求")
        print(f"   Content-Type: {request.content_type}")
        print(f"   Headers: {dict(request.headers)}")
        print(f"   Method: {request.method}")
        
        # 尝试解析JSON数据
        try:
            data = request.get_json()
            print(f"   解析的JSON数据: {data}")
        except Exception as json_error:
            print(f" JSON解析错误: {json_error}")
            return jsonify({'success': False, 'error': f'JSON解析错误: {str(json_error)}'})
        
        if not data or 'filename' not in data:
            print(f" 请求数据无效: {data}")
            return jsonify({'success': False, 'error': '未提供文件名'})
        
        filename = data['filename']
        filepath = safe_child_path(UPLOAD_FOLDER, filename)
        if filepath is None:
            return jsonify({'success': False, 'error': '非法文件名'}), 400
        print(f"准备删除文件: {filepath}")
        
        # 检查文件是否存在
        if not os.path.exists(filepath):
            print(f"文件不存在: {filepath}")
            return jsonify({'success': False, 'error': '文件不存在或已被删除'})
        
        with DEVICE_LOCK:
            if DEVICE_STATUS['is_printing']:
                return jsonify(success=False, error='正在提交打印任务，请稍后再试'), 409
            os.remove(filepath)
        return jsonify(success=True, message=f'已清理暂存文件 {filename}')
    except OSError as exc:
        return jsonify(success=False, error=str(exc)), 409


@app.route('/api/delete_all_files', methods=['POST'])
def delete_all_files_api():
    """仅清理暂存目录；不要操作其他用户的 Windows 队列。"""
    count = 0
    with DEVICE_LOCK:
        if DEVICE_STATUS['is_printing']:
            return jsonify(success=False, error='正在提交打印任务，请稍后再试'), 409
        for filename in os.listdir(UPLOAD_FOLDER):
            path = safe_child_path(UPLOAD_FOLDER, filename)
            if path and os.path.isfile(path):
                try:
                    os.remove(path)
                    count += 1
                except OSError:
                    continue
    return jsonify(success=True, count=count, message=f'已清理 {count} 个暂存文件')

@app.route('/api/refresh_printers')
def refresh_printers_api():
    """API端点：刷新打印机列表"""
    try:
        # 刷新打印机列表
        success = refresh_printer_list()
        if success:
            default_printer = get_default_printer()
            return jsonify({
                'success': True,
                'printers': PRINTERS,
                'default_printer': default_printer,
                'message': f'已刷新，检测到 {len(PRINTERS)} 台打印机'
            })
        else:
            return jsonify({
                'success': False,
                'error': '刷新打印机列表失败'
            })
    except Exception as e:
        return jsonify({
            'success': False,
            'error': str(e)
        })

# ================== 扫描功能路由 ==================

@app.route('/api/get_scanners')
def get_scanners():
    """获取可用扫描仪列表的API"""
    try:
        scanners = get_available_scanners()
        return jsonify({
            'success': True,
            'scanners': scanners,
            'count': len(scanners)
        })
    except Exception as e:
        return jsonify({
            'success': False,
            'error': f'获取扫描仪列表失败: {str(e)}'
        })

@app.route('/api/device_status')
def get_device_status():
    """获取设备状态（打印和扫描）"""
    global DEVICE_STATUS
    
    current_time = time.time()
    
    # 计算运行时间
    print_duration = 0
    scan_duration = 0
    
    if DEVICE_STATUS['is_printing'] and DEVICE_STATUS['print_start_time']:
        print_duration = int(current_time - DEVICE_STATUS['print_start_time'])
    
    if DEVICE_STATUS['is_scanning'] and DEVICE_STATUS['scan_start_time']:
        scan_duration = int(current_time - DEVICE_STATUS['scan_start_time'])
    
    return jsonify({
        'success': True,
        'is_printing': DEVICE_STATUS['is_printing'],
        'is_scanning': DEVICE_STATUS['is_scanning'],
        'print_duration': print_duration,
        'scan_duration': scan_duration,
        'print_client': DEVICE_STATUS['print_client'],
        'scan_client': DEVICE_STATUS['scan_client']
    })

@app.route('/api/scan', methods=['POST'])
def scan_document():
    """执行扫描的API - 增加设备互斥检查"""
    global DEVICE_STATUS
    
    try:
        # 检查设备状态 - 不允许打印和扫描同时进行
        if DEVICE_STATUS['is_printing']:
            print_duration = int(time.time() - DEVICE_STATUS['print_start_time']) if DEVICE_STATUS['print_start_time'] else 0
            return jsonify({
                'success': False,
                'error': f'设备正在打印中，无法开始扫描\n\n正在打印: {print_duration}秒\n操作者: {DEVICE_STATUS["print_client"]}\n\n请等待打印完成后再试'
            })
        
        if DEVICE_STATUS['is_scanning']:
            scan_duration = int(time.time() - DEVICE_STATUS['scan_start_time']) if DEVICE_STATUS['scan_start_time'] else 0
            return jsonify({
                'success': False,
                'error': f'扫描仪正在使用中\n\n正在扫描: {scan_duration}秒\n操作者: {DEVICE_STATUS["scan_client"]}\n\n请稍后再试'
            })
        
        # 获取表单参数
        scanner_id = request.form.get('scanner_id', 'default')
        scanner_name = request.form.get('scanner_name', '默认扫描仪')
        scan_format = request.form.get('format', SCAN_FORMAT_DEFAULT).upper()
        duplex = _parse_duplex(request.form.get('duplex', 'double'))
        
        # 获取客户端信息用于日志
        client_info = get_client_info()
        
        print(f" 收到扫描请求: 扫描仪={scanner_name}, 格式={scan_format}, 客户端={client_info}")
        
        if not claim_device('scan', client_info):
            return jsonify(success=False, error='设备忙，请稍后再试'), 409
        scan_event('STATE_BUSY', reason='scan_document置位is_scanning',
                   client=client_info, duplex=duplex, fmt=scan_format)

        try:
            # 执行扫描
            success, message = start_scan_silent(scanner_id, scanner_name, scan_format, duplex=duplex)
        finally:
            # 无论成功失败都要重置扫描状态
            scan_event('STATE_IDLE', reason='scan_document扫描流程结束',
                       client=client_info,
                       elapsed=(round(time.time() - DEVICE_STATUS['scan_start_time'], 1)
                                if DEVICE_STATUS.get('scan_start_time') else 0))
            release_device('scan')
        
        if success:
            print(f" 扫描成功: {message}")
            
            # 记录扫描日志
            log_scan(scanner_name, scan_format, client_info, message)
            
            return jsonify({
                'success': True,
                'message': message
            })
        else:
            print(f" 扫描失败: {message}")
            
            # 记录扫描失败日志
            log_scan(scanner_name, scan_format, client_info, f"扫描失败: {message}")
            
            return jsonify({
                'success': False,
                'error': message
            })
    
    except Exception as e:
        error_msg = f"扫描请求处理异常: {str(e)}"
        print(f" {error_msg}")
        
        return jsonify({
            'success': False,
            'error': error_msg
        })

@app.route('/api/scanned_files')
def get_scanned_files_api():
    """获取扫描文件列表的API"""
    try:
        files = get_scanned_files()
        return jsonify({
            'success': True,
            'files': files,
            'count': len(files)
        })
    except Exception as e:
        return jsonify({
            'success': False,
            'error': f'获取扫描文件列表失败: {str(e)}'
        })

def _schedule_delete_after_download(response, file_paths):
    """在下载响应完全发送后删除本次下载的源文件。

    通过 response.call_on_close 注册回调，确保文件在响应流关闭
    （即传输完成或客户端断开）之后才删除，避免"边传边删"造成文件截断。
    下载即取走：本次已下载的内容不再保留在服务端。
    """
    paths = [p for p in (file_paths or []) if isinstance(p, str)]

    def _do_delete():
        removed = 0
        for p in paths:
            try:
                if os.path.isfile(p):
                    os.remove(p)
                    removed += 1
            except Exception as e:
                print(f"[WARN] 下载后清理失败 {os.path.basename(p)}: {e}")
        if removed:
            print(f"[清理] 下载完成后已删除 {removed} 个源文件")

    # 用 after_this_request 保证在视图返回后即注册清理（测试客户端与真实服务器均触发）。
    # 调用方需保证下载内容已缓冲到内存（单文件转 BytesIO / 批量已为内存 ZIP），
    # 这样此时删除源文件不会影响正在进行的响应传输。
    @after_this_request
    def _cleanup(resp):
        _do_delete()
        return resp
    return response


@app.route('/api/scanned_files/batch/download', methods=['POST', 'OPTIONS'])
def batch_download_scanned_files():
    """批量下载扫描文件，打包为 ZIP。

    POST JSON: {"files": ["a.png", "b.jpg"]}  或  {"files": []} 表示全部
    也兼容表单字段 files[]（多个）或 files（逗号分隔）。
    """
    if request.method == 'OPTIONS':
        resp = app.make_default_options_response()
        resp.headers['Access-Control-Allow-Origin'] = '*'
        resp.headers['Access-Control-Allow-Methods'] = 'POST, OPTIONS'
        resp.headers['Access-Control-Allow-Headers'] = 'Content-Type'
        return resp

    try:
        scan_folder = path_manager.get_scan_dir()
        if not os.path.exists(scan_folder):
            return jsonify({'success': False, 'error': '扫描目录不存在'}), 404

        requested = []
        if request.is_json:
            data = request.get_json(silent=True) or {}
            requested = data.get('files') or []
        if not requested:
            requested = request.form.getlist('files[]') or request.form.getlist('files')
        if not requested and request.form.get('files'):
            requested = [s.strip() for s in request.form.get('files').split(',') if s.strip()]

        if isinstance(requested, str):
            requested = [requested]

        if requested:
            # 校验文件名合法性，防目录穿越
            safe_names = []
            for name in requested:
                file_path = safe_child_path(scan_folder, name)
                if file_path and os.path.isfile(file_path):
                    safe_names.append(name)
            if not safe_names:
                return jsonify({'success': False, 'error': '没有可下载的有效文件'}), 400
        else:
            # 未指定文件 -> 打包全部
            safe_names = [
                name for name in os.listdir(scan_folder)
                if not name.startswith('.')
                and (safe_child_path(scan_folder, name) is not None)
                and os.path.isfile(safe_child_path(scan_folder, name))
            ]
            if not safe_names:
                return jsonify({'success': False, 'error': '暂无扫描文件'}), 404

        memory_file = io.BytesIO()
        added = []
        with zipfile.ZipFile(memory_file, 'w', zipfile.ZIP_DEFLATED) as zf:
            for name in safe_names:
                try:
                    file_path = safe_child_path(scan_folder, name)
                    if file_path is None:
                        continue
                    zf.write(file_path, arcname=name)
                    added.append(name)
                except (OSError, FileNotFoundError):
                    # 文件可能在 30 分钟自动清理中被删除，跳过
                    continue
        memory_file.seek(0)

        if not added:
            return jsonify({'success': False, 'error': '文件在打包前已被清理'}), 410

        zip_name = '扫描文件_%s.zip' % datetime.now().strftime('%Y%m%d_%H%M%S')
        resp = send_file(memory_file, mimetype='application/zip',
                         as_attachment=True, download_name=zip_name)
        resp.headers['Access-Control-Allow-Origin'] = '*'
        resp.headers['X-Files-Count'] = str(len(added))
        # 下载完成后清理本次打包的源文件（ZIP 已在内存中，删除不影响传输）
        source_paths = [
            file_path for name in added
            for file_path in [safe_child_path(scan_folder, name)]
            if file_path is not None
        ]
        return _schedule_delete_after_download(resp, source_paths)

    except Exception as e:
        return jsonify({'success': False, 'error': f'批量下载失败: {str(e)}'}), 500

@app.route('/api/scanned_files/<filename>')
def download_scanned_file(filename):
    """下载扫描文件"""
    try:
        scan_folder = path_manager.get_scan_dir()
        
        file_path = safe_child_path(scan_folder, filename)
        if file_path is None:
            return jsonify({'error': '非法文件名'}), 400
        
        # 检查文件是否存在
        if not os.path.exists(file_path):
            return jsonify({'error': '文件不存在'}), 404
        
        file_ext = os.path.splitext(filename)[1].lower()
        # 先把文件读入内存再发送，使得下载后删除源文件不会影响正在进行的传输。
        # 扫描页 JPEG 通常 <2MB，内存开销可接受。
        with open(file_path, 'rb') as fp:
            file_buf = io.BytesIO(fp.read())
        file_buf.seek(0)
        mimetype = 'application/pdf' if file_ext == '.pdf' else None
        resp = send_file(file_buf, mimetype=mimetype,
                         as_attachment=True, download_name=filename)
        # 下载完成后删除本次下载的源文件
        return _schedule_delete_after_download(resp, [file_path])

    except Exception as e:
        return jsonify({'error': f'下载文件失败: {str(e)}'}), 500

@app.route('/api/scanned_files/<filename>/preview')
def preview_scanned_file(filename):
    """预览扫描文件（仅限图片）"""
    try:
        scan_folder = path_manager.get_scan_dir()
        
        file_path = safe_child_path(scan_folder, filename)
        if file_path is None:
            return jsonify({'error': '非法文件名'}), 400
        
        # 检查文件是否存在
        if not os.path.exists(file_path):
            return jsonify({'error': '文件不存在'}), 404
        
        # 检查是否是图片文件
        file_ext = os.path.splitext(filename)[1].lower()
        if file_ext not in ['.jpg', '.jpeg', '.png', '.bmp', '.tiff', '.tif']:
            return jsonify({'error': '该文件类型不支持预览'}), 400
        
        return send_from_directory(scan_folder, filename)
        
    except Exception as e:
        return jsonify({'error': f'预览文件失败: {str(e)}'}), 500

@app.route('/api/scanned_files/<filename>/print', methods=['POST'])
def print_scanned_file(filename):
    """打印扫描文件"""
    try:
        scan_folder = path_manager.get_scan_dir()
        
        file_path = safe_child_path(scan_folder, filename)
        if file_path is None:
            return jsonify({'success': False, 'error': '非法文件名'}), 400
        
        # 检查文件是否存在
        if not os.path.exists(file_path):
            return jsonify({'success': False, 'error': '文件不存在'})
        
        # 获取打印机参数
        printer_name = request.json.get('printer', get_default_printer())
        copies = int(request.json.get('copies', 1))
        
        # 获取客户端信息
        client_info = get_client_info()
        
        print(f"️ 收到扫描文件打印请求: {filename} -> {printer_name}, 客户端: {client_info}")
        
        # 执行打印
        if printer_name not in PRINTERS or not 1 <= copies <= 9999:
            return jsonify(success=False, error='打印机或份数无效'), 400
        if not claim_device('print', client_info):
            return jsonify(success=False, error='设备忙，请稍后再试'), 409
        try:
            result = print_file_with_settings(file_path, printer_name, copies)
        finally:
            release_device('print')
        success = result[0] if isinstance(result, tuple) else result
        
        if success:
            message = f"扫描文件 {filename} 已发送到打印机 {printer_name}"
            print(f" {message}")
            
            # 记录打印日志
            log_file_write(f"{datetime.now()} 客户端: {client_info} 打印扫描文件: {filename} -> {printer_name} (份数: {copies})\n")
            
            return jsonify({
                'success': True,
                'message': message
            })
        else:
            error_msg = result[1] if isinstance(result, tuple) else f"扫描文件 {filename} 打印失败"
            print(f" {error_msg}")
            return jsonify({
                'success': False,
                'error': error_msg
            })
    
    except Exception as e:
        error_msg = f"打印扫描文件异常: {str(e)}"
        print(f" {error_msg}")
        return jsonify({
            'success': False,
            'error': error_msg
        })

@app.route('/api/scanned_files/<filename>/delete', methods=['DELETE'])
def delete_scanned_file(filename):
    """删除扫描文件"""
    try:
        scan_folder = path_manager.get_scan_dir()

        file_path = safe_child_path(scan_folder, filename)
        if file_path is None:
            return jsonify({'success': False, 'error': '非法文件名'}), 400
        
        # 检查文件是否存在
        if not os.path.isfile(file_path):
            return jsonify({'success': False, 'error': '文件不存在'}), 404
        
        # 删除文件
        os.remove(file_path)
        
        # 获取客户端信息并记录日志
        client_info = get_client_info()
        log_file_write(f"{datetime.now()} 客户端: {client_info} 删除扫描文件: {filename}\n")
        
        print(f"扫描文件已删除: {filename}")
        
        return jsonify({
            'success': True,
            'message': f'文件 {filename} 已删除'
        })
        
    except Exception as e:
        error_msg = f"删除扫描文件失败: {str(e)}"
        print(f"{error_msg}")
        return jsonify({
            'success': False,
            'error': error_msg
        })

@app.route('/api/clear_scanned_files', methods=['POST', 'OPTIONS'])
def clear_all_scanned_files():
    """清空所有扫描文件"""
    if request.method == 'OPTIONS':
        resp = app.make_default_options_response()
        resp.headers['Access-Control-Allow-Origin'] = '*'
        resp.headers['Access-Control-Allow-Methods'] = 'POST, OPTIONS'
        resp.headers['Access-Control-Allow-Headers'] = 'Content-Type'
        return resp
    
    try:
        scan_folder = path_manager.get_scan_dir()
        
        if not os.path.exists(scan_folder):
            return jsonify({
                'status': 'success',
                'deleted_count': 0,
                'message': '扫描文件夹不存在'
            })
        
        # 获取所有扫描文件
        deleted_count = 0
        for filename in os.listdir(scan_folder):
            file_path = safe_child_path(scan_folder, filename)
            if file_path and os.path.isfile(file_path):
                try:
                    os.remove(file_path)
                    deleted_count += 1
                except Exception as e:
                    print(f"删除文件失败: {filename} - {e}")
        
        # 记录日志
        client_info = get_client_info()
        log_file_write(f"{datetime.now()} 客户端: {client_info} 清空扫描队列: 删除了 {deleted_count} 个文件\n")
        
        print(f"扫描队列已清空: 删除了 {deleted_count} 个文件")
        
        return jsonify({
            'status': 'success',
            'deleted_count': deleted_count,
            'message': f'已清空 {deleted_count} 个扫描文件'
        })
    except Exception as e:
        error_msg = f"清空扫描队列失败: {str(e)}"
        print(f"{error_msg}")
        return jsonify({
            'status': 'error',
            'error': error_msg
        }), 500

@app.route('/api/print_queue')
def get_print_queue_api():
    printer = request.args.get('printer')
    if printer and printer not in PRINTERS:
        return jsonify(success=False, error='未找到打印机'), 400
    try:
        jobs = [job for name in ([printer] if printer else PRINTERS) for job in read_queue(name)]
        for job in jobs:
            job['status_description'] = describe(job['status'])
            job['actively_printing'] = bool(job['status'] & 0x10)
        return jsonify(success=True, jobs=jobs, count=len(jobs))
    except Exception as exc:
        return jsonify(success=False, error=str(exc)), 503


@app.route('/api/print_tasks')
def print_receipts():
    return jsonify(tasks=PRINT_TASKS.get(request.args.getlist('token')[:100]))


@app.route('/api/uploads')
def get_uploads():
    return jsonify(files=get_file_list())


def get_file_list():
    """获取上传文件夹中的文件列表（包含详细信息）"""
    file_list = []
    try:
        for filename in os.listdir(UPLOAD_FOLDER):
            filepath = safe_child_path(UPLOAD_FOLDER, filename)
            if filepath and os.path.isfile(filepath):
                try:
                    # 获取文件信息
                    stat = os.stat(filepath)
                    file_size = stat.st_size
                    upload_time = datetime.fromtimestamp(stat.st_mtime)
                    
                    # 格式化文件大小
                    if file_size < 1024:
                        size_str = f"{file_size} B"
                    elif file_size < 1024 * 1024:
                        size_str = f"{file_size / 1024:.1f} KB"
                    else:
                        size_str = f"{file_size / (1024 * 1024):.1f} MB"
                    
                    # 获取文件扩展名
                    extension = os.path.splitext(filename)[1].lower().lstrip('.')
                    
                    file_info = {
                        'name': filename,
                        'size': file_size,
                        'size_str': size_str,
                        'upload_time': upload_time.strftime('%m-%d %H:%M'),
                        'extension': extension or 'unknown'
                    }
                    
                    file_list.append(file_info)
                except Exception as e:
                    print(f"获取文件 {filename} 信息时出错: {e}")
                    # 如果无法获取详细信息，至少保留文件名
                    file_list.append({
                        'name': filename,
                        'size': 0,
                        'size_str': 'Unknown',
                        'upload_time': 'Unknown',
                        'extension': 'unknown'
                    })
        
        # 按上传时间排序（最新的在前）
        file_list.sort(key=lambda x: x['upload_time'], reverse=True)
    except Exception as e:
        print(f"获取文件列表时出错: {e}")
    
    return file_list

def _dispatch_file_print(filepath, printer, copies, duplex, papersize, quality):
    """Send an existing local file to its format-specific print backend."""
    file_ext = os.path.splitext(filepath)[1].lower()
    if file_ext == '.pdf':
        result = print_pdf_silent(filepath, printer, copies)
    elif file_ext in ('.jpg', '.jpeg', '.png', '.bmp', '.gif'):
        result = print_photo(filepath, printer, copies, duplex, papersize, quality)
    elif file_ext in ('.doc', '.docx', '.xls', '.xlsx', '.ppt', '.pptx'):
        result = print_office_silent(filepath, printer, copies)
    elif file_ext == '.txt':
        result = print_text_file_simple(filepath, printer, copies)
    else:
        result = print_file_with_settings(
            filepath, printer, copies, duplex, papersize, quality)

    if isinstance(result, tuple):
        if len(result) >= 2:
            return bool(result[0]), result[1], result
        if len(result) == 1:
            return bool(result[0]), '打印任务已发送', result
        return False, '打印方法未返回结果', result
    if result is True:
        return True, '打印任务已发送', result
    if result is False:
        return False, '打印失败', result
    return False, '未知错误: {}'.format(result), result


@app.route('/', methods=['POST'])
def submit_print():
    messages, tasks = [], []
    success_count = 0

    def note(text, category):
        messages.append((category, text.strip()))

    def respond(status=200):
        if request.accept_mimetypes.best == 'application/json':
            return jsonify(success=success_count > 0, count=success_count,
                           messages=messages, tasks=tasks), status
        for category, text in messages:
            flash(text, category)
        return redirect(url_for('upload_file'))

    printer = request.form.get('printer')
    copies = request.form.get('copies', 1, type=int)
    if request.form.get('copies') == 'custom':
        copies = request.form.get('custom_copies', type=int)
    duplex = request.form.get('duplex', 1, type=int)
    papersize = request.form.get('papersize', '9')
    quality = request.form.get('quality', '600x600')
    uploaded_files = [f for f in request.files.getlist('file') if f.filename]
    if not uploaded_files or printer not in PRINTERS:
        note('请选择文件和当前可用的打印机', 'danger')
        return respond(400)
    if not copies or not 1 <= copies <= 9999 or duplex not in (1, 2, 3):
        note('份数或单双面设置无效', 'danger')
        return respond(400)
    client_info = get_client_info()
    if not claim_device('print', client_info):
        note('设备正在处理其他打印或扫描任务，请稍后再试', 'warning')
        return respond(409)
    try:
        # 处理上传的文件
        for f in uploaded_files:
            max_filename_length = min(
                220, max_upload_filename_length(UPLOAD_FOLDER))
            if max_filename_length < 1:
                note(" 上传目录路径过长，无法安全保存文件，请调整程序位置", "danger")
                continue

            filename = safe_upload_filename(
                f.filename, max_length=max_filename_length)
            if filename is None:
                note(f" 文件名无效或无法适配 Windows 路径长度，已跳过: {f.filename}", "warning")
                continue
            if not allowed_file(filename):
                note(f" 文件 {f.filename} 的格式不支持，已跳过", "warning")
                continue

            # 确保文件名唯一，避免覆盖；路径始终限定在上传目录内。
            original_filename = filename
            counter = 0
            max_attempts = 100
            reserved_file = None
            while counter <= max_attempts:
                if counter:
                    name, ext = os.path.splitext(original_filename)
                    candidate_name = f"{name}_{counter}{ext}"
                else:
                    candidate_name = original_filename
                filepath = safe_child_path(UPLOAD_FOLDER, candidate_name)
                if filepath is None:
                    break
                try:
                    reserved_file = open(filepath, 'xb')
                    filename = candidate_name
                    break
                except FileExistsError:
                    counter += 1
                except OSError as e:
                    print(f"预留上传文件失败: {e}")
                    break

            if reserved_file is None:
                note(f" 文件 {original_filename} 名称冲突或路径无效，请重命名后再上传！", "danger")
                continue

            upload_saved = False
            try:
                # 独占创建文件，避免并发上传覆盖已有文件。
                with reserved_file:
                    f.save(reserved_file)

                # 验证文件是否成功保存
                if not os.path.exists(filepath) or os.path.getsize(filepath) == 0:
                    try:
                        os.remove(filepath)
                    except OSError:
                        pass
                    note(f" 文件 {filename} 保存失败，请重试！", "danger")
                    continue
                upload_saved = True

                print(f" 文件已保存: {filepath} (大小: {os.path.getsize(filepath)} 字节)")

                print(f" 开始打印文件: {filename} -> {printer}")
                success, message, result = _dispatch_file_print(
                    filepath, printer, copies, duplex, papersize, quality)
                file_ext = os.path.splitext(filepath)[1].lower()

                if success:
                    success_count += 1
                    if file_ext in ('.jpg', '.jpeg', '.png', '.bmp', '.gif'):
                        # EndDoc has returned: GDI has copied the pixels, so the spooler
                        # no longer needs the upload. Never retry deletion by filename.
                        try:
                            tasks.append(PRINT_TASKS.add(printer, filename, result[2]))
                        except Exception:
                            note('已提交，但暂时无法跟踪状态，请查看 Windows 打印队列', 'warning')
                        try:
                            os.remove(filepath)
                        except OSError:
                            note('照片已提交，暂存文件将在后台清理', 'warning')
                    print(f" 已提交: {filename} -> {message}")
                    note(f" {filename} {message}", "success")
                    log_print(filename, printer, copies, duplex, papersize, quality, client_info)
                else:
                    print(f" 打印失败: {filename} -> {message}")
                    note(f" {filename} 打印失败: {message}", "danger")
                    log_print(f"{filename} 失败: {message}", printer, copies, duplex, papersize, quality, client_info)

            except Exception as e:
                if not upload_saved:
                    try:
                        os.remove(filepath)
                    except OSError:
                        pass
                print(f"️ 打印异常: {filename} -> {str(e)}")
                error_msg = f"打印异常: {str(e)}"
                note(f"️ {filename} {error_msg}", "danger")
                log_print(f"{filename} {error_msg}", printer, copies, duplex, papersize, quality, client_info)
                import traceback
                traceback.print_exc()
    except Exception as exc:
        note(f'请求处理异常：{exc}。重试前请先查看打印队列。', 'danger')
    finally:
        release_device('print')
    if not messages:
        note('请选择支持的文件格式', 'warning')
    return respond()


@app.route('/')
def upload_file():
    files = get_file_list()  # 使用新的文件列表函数
    logs = get_logs()
    config = load_config()
    config_error = bool(_CONFIG_LOAD_ERROR)
    
    # 环境状态检测已取消
    env_status = None
    
    default_printer = get_default_printer()
    printer_caps = {}
    if PRINTERS:
        printer_caps = get_printer_capabilities(default_printer if default_printer in PRINTERS else PRINTERS[0])
    else:
        # 如果没有打印机，提供默认功能信息
        printer_caps = {
            'duplex_support': False,
            'color_support': False,
            'paper_sizes': ['A4', 'A3', 'Letter'],
            'quality_levels': ['normal'],
            'printer_status': '无可用打印机',
            'driver_name': '未知'
        }
    
    # 获取端口配置信息
    current_port = getattr(app, 'current_port', 5000)
    config_port = get_config_port()
    port_from_config = (current_port == config_port)
    
    return render_template_string(HTML, printers=PRINTERS, files=files, logs=logs, 
                                printer_caps=printer_caps, default_printer=default_printer,
                                env_status=env_status, current_port=current_port,
                                port_from_config=port_from_config,
                                show_log_settings=can_manage_logs(),
                                file_transfer_enabled=config.get('file_transfer_enabled') is True,
                                templates_enabled=config.get('templates_enabled') is True,
                                config_error=config_error)
 
def _port_settings_page(message='', is_error=False):
    """Render the loopback-only port settings form."""
    message_html = ''
    if message:
        style = 'color:#b42318;background:#fef3f2' if is_error \
            else 'color:#176b45;background:#ecfdf3'
        message_html = '<p style="padding:12px;border-radius:10px;{}">{}</p>'.format(
            style, html.escape(message))
    page = '''<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>服务端口设置</title>
<style>
*{box-sizing:border-box}body{margin:0;padding:24px;background:#f1f5fb;color:#172033;
font:16px/1.6 "Segoe UI",Arial,sans-serif}
main{max-width:520px;margin:8vh auto;padding:28px;background:#fff;border:1px solid #e5eaf2;
border-radius:16px;box-shadow:0 14px 42px #17203314}
h1{font-size:1.4rem;margin-top:0}label{display:block;font-weight:600;margin:20px 0 8px}
input{width:100%;padding:12px;border:1px solid #cbd5e1;border-radius:9px;font-size:1rem}
button{margin-top:16px;padding:12px 18px;border:0;border-radius:9px;background:#2563eb;
color:#fff;font-size:1rem;cursor:pointer}small{display:block;color:#64748b;margin-top:14px}
@media(max-width:600px){body{padding:12px}main{margin:5vh auto;padding:20px}}
</style></head><body><main>
<h1>服务端口设置</h1>
<p>当前运行端口：__CURRENT_PORT__；已保存端口：__CONFIG_PORT__。</p>
__MESSAGE__
<form method="post" action="/settings/port">
<input type="hidden" name="token" value="__TOKEN__">
<label for="port">新端口（1024–65535）</label>
<input id="port" name="port" type="number" min="1024" max="65535"
       value="__CONFIG_PORT__" required>
<button type="submit">保存端口</button>
</form>
<small>此页面只允许本机打开。保存后请退出并重新启动程序，新端口才会生效。</small>
</main></body></html>'''
    return (page
            .replace('__CURRENT_PORT__', str(getattr(app, 'current_port', 5000)))
            .replace('__CONFIG_PORT__', str(get_config_port()))
            .replace('__TOKEN__', PORT_SETTINGS_TOKEN)
            .replace('__MESSAGE__', message_html))


@app.route('/settings/port', methods=['GET', 'POST'])
def port_settings():
    """Loopback-only port settings; never expose configuration writes to LAN."""
    host = request.host.lower()
    local_host = (
        host in ('127.0.0.1', 'localhost')
        or host.startswith('127.0.0.1:')
        or host.startswith('localhost:')
    )
    if request.remote_addr not in ('127.0.0.1', '::1') or not local_host:
        return '此设置仅允许本机访问', 403

    if request.method == 'GET':
        return _port_settings_page()

    submitted_token = request.form.get('token', '')
    if not hmac.compare_digest(submitted_token, PORT_SETTINGS_TOKEN):
        return _port_settings_page('设置页面已过期，请从托盘菜单重新打开。', True), 403

    try:
        new_port = int(request.form.get('port', ''))
    except (TypeError, ValueError):
        return _port_settings_page('请输入有效的端口号。', True), 400

    if not 1024 <= new_port <= 65535:
        return _port_settings_page('端口范围必须是 1024–65535。', True), 400

    current_port = getattr(app, 'current_port', 5000)
    if new_port != current_port:
        sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        try:
            # The service listens on 0.0.0.0, so reserve/check the wildcard address.
            sock.bind(('0.0.0.0', new_port))
        except OSError:
            return _port_settings_page('该端口已被占用，请选择其他端口。', True), 409
        finally:
            sock.close()

    if not save_port_config(new_port):
        return _port_settings_page('配置保存失败，请检查程序目录的写入权限。', True), 500
    return _port_settings_page(
        '已保存端口 {}。退出并重新启动程序后生效。'.format(new_port))


_LOG_LAN_NETWORKS = tuple(ipaddress.ip_network(value) for value in (
    '10.0.0.0/8', '172.16.0.0/12', '192.168.0.0/16',
    '127.0.0.0/8', '::1/128', 'fc00::/7', 'fe80::/10',
))


def _is_log_lan_address(value):
    try:
        address = ipaddress.ip_address(value.split('%', 1)[0])
        if isinstance(address, ipaddress.IPv6Address) and address.ipv4_mapped:
            address = address.ipv4_mapped
        return any(address.version == network.version and address in network
                   for network in _LOG_LAN_NETWORKS)
    except ValueError:
        return False


def can_manage_logs():
    """Allow direct local/LAN requests without trusting forwarded headers."""
    if not _is_log_lan_address(request.remote_addr or ''):
        return False
    try:
        host = urllib.parse.urlsplit('//' + request.host).hostname or ''
        return (host.lower().rstrip('.') in ('localhost', socket.gethostname().lower())
                or _is_log_lan_address(host))
    except ValueError:
        return False


def _log_settings_response(message='', is_error=False, status=200):
    response = app.make_response((_log_settings_page(message, is_error), status))
    response.headers['Cache-Control'] = 'no-store'
    return response


@app.route('/settings/logs', methods=['GET', 'POST'])
def log_settings():
    """View and clean logs from this computer or its private network."""
    if not can_manage_logs():
        return '日志管理仅允许本机和局域网访问，请使用服务电脑的局域网 IP 地址。', 403

    if request.method == 'POST':
        if not hmac.compare_digest(request.form.get('token', '').encode('utf-8'),
                                   LOG_SETTINGS_TOKEN.encode('ascii')):
            return _log_settings_response('页面已过期，请刷新日志页面后重试。', True, 403)
        mode = request.form.get('mode', '')
        if mode not in ('count', 'date'):
            return _log_settings_response('清理方式无效。', True, 400)
        try:
            removed = clean_print_log(mode)
            description = ('保留最近1000条' if mode == 'count' else '删除7天前记录')
            message = f'已{description}；清理了 {removed} 条。' if removed else '没有符合条件的旧记录。'
            return _log_settings_response(message)
        except Exception as e:
            return _log_settings_response(f'清理失败：{e}', True, 500)

    return _log_settings_response()


def _log_settings_page(message='', is_error=False):
    """Render the responsive log-management page."""
    try:
        size = os.path.getsize(LOG_FILE) if os.path.isfile(LOG_FILE) else 0
        size_text = '{:.1f} KB'.format(size / 1024.0)
    except OSError:
        size_text = '无法读取'
    entries = get_logs()
    rows = ''.join('<li>{}</li>'.format(html.escape(line.rstrip())) for line in entries)
    if not rows:
        rows = '<li class="empty">当前没有打印日志。正常模式默认不写入日志；调试模式会记录。</li>'
    notice = ''
    if message:
        color = '#b42318' if is_error else '#176b45'
        background = '#fef3f2' if is_error else '#ecfdf3'
        notice = '<p class="notice" style="color:{};background:{}">{}</p>'.format(
            color, background, html.escape(message))
    page = '''<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>日志管理</title><style>
*{box-sizing:border-box}body{margin:0;padding:20px;background:#f1f5fb;color:#172033;
font:16px/1.6 "Segoe UI",Arial,sans-serif}main{max-width:760px;margin:4vh auto;padding:24px;
background:#fff;border:1px solid #e5eaf2;border-radius:16px;box-shadow:0 14px 42px #17203314}
h1{margin:0;font-size:1.4rem}p{color:#526078}.page-head{display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap}
a{color:#205cce;text-decoration:none;display:inline-flex;align-items:center;min-height:44px}
.actions{display:flex;flex-wrap:wrap;gap:10px;margin:18px 0}
button{border:0;border-radius:9px;padding:11px 14px;color:white;background:#2563eb;font:inherit;cursor:pointer}
button.secondary{background:#475569}.notice{padding:12px;border-radius:10px}ol{padding-left:28px}
li{overflow-wrap:anywhere;margin:6px 0}.empty{color:#64748b}
@media(max-width:600px){body{padding:10px}main{margin:2vh auto;padding:17px}.actions form{flex:1}
button{width:100%}}
</style></head><body><main><header class="page-head"><h1>日志管理</h1><a href="/">返回打印与扫描</a></header>
<p>文件大小：__SIZE__。清理前会询问确认；关闭或取消确认窗口不会执行操作。</p>__NOTICE__
<p>同一局域网内可访问此服务的设备均可查看和清理这里的打印日志。</p>
<div class="actions">
<form method="post"><input type="hidden" name="token" value="__TOKEN__">
<input type="hidden" name="mode" value="count">
<button type="submit" onclick="return confirm('仅保留最新1000条日志，可以继续吗？')">保留最新1000条</button></form>
<form method="post"><input type="hidden" name="token" value="__TOKEN__">
<input type="hidden" name="mode" value="date">
<button class="secondary" type="submit" onclick="return confirm('删除7天前的日志，可以继续吗？')">删除7天前的记录</button></form>
</div><h2>最近记录</h2><ol>__ROWS__</ol></main></body></html>'''
    return (page.replace('__SIZE__', html.escape(size_text))
            .replace('__NOTICE__', notice)
            .replace('__TOKEN__', LOG_SETTINGS_TOKEN)
            .replace('__ROWS__', rows))


def _optional_storage_config():
    return load_config()


def _managed_retention_summary(value, default_days):
    try:
        days = int(value)
    except (TypeError, ValueError):
        days = default_days
    if days <= 0:
        return '当前不会自动清理，需手动删除。'
    return '保留 {} 天，后台每 30 分钟检查并清理超期文件。'.format(days)


def _managed_file_rows(folder):
    rows = []
    try:
        for name in os.listdir(folder):
            path = _managed_file_path(folder, name)
            if not path or not os.path.isfile(path):
                continue
            stat = os.stat(path)
            rows.append({
                'name': name,
                'size': stat.st_size,
                'modified': datetime.fromtimestamp(stat.st_mtime).strftime('%Y-%m-%d %H:%M'),
                'printable': allowed_file(name),
            })
    except OSError:
        pass
    return sorted(rows, key=lambda row: row['modified'], reverse=True)


def _managed_file_path(folder, filename):
    """Resolve a managed file without following a user-created symbolic link."""
    path = safe_child_path(folder, filename)
    if not path:
        return None
    lexical_path = os.path.abspath(os.path.join(os.path.abspath(folder), filename))
    if os.path.islink(lexical_path):
        return None
    return path


def _cleanup_managed_folder(folder, retention_days):
    try:
        retention_days = int(retention_days)
    except (TypeError, ValueError):
        return 0
    if retention_days <= 0 or not os.path.isdir(folder):
        return 0
    cutoff = time.time() - retention_days * 86400
    removed = 0
    try:
        for name in os.listdir(folder):
            path = _managed_file_path(folder, name)
            if path and os.path.isfile(path):
                try:
                    if os.path.getmtime(path) < cutoff:
                        os.remove(path)
                        removed += 1
                except OSError:
                    pass
    except OSError:
        pass
    return removed


def _optional_storage_page(title, description, rows, storage, upload=False,
                           message='', templates_enabled=False, printers=None,
                           default_printer='', retention_hint=''):
    notice = '<p class="notice">{}</p>'.format(html.escape(message)) if message else ''
    printers = printers or []
    default_printer = default_printer if default_printer in printers else (
        printers[0] if printers else '')
    items = []
    for row in rows:
        name = row['name']
        encoded = urllib.parse.quote(name, safe='')
        escaped_name = html.escape(name)
        action_forms = [
            '<a class="action-button download" href="/{}/download/{}" download>下载</a>'
            .format(storage, encoded)
        ]
        if row.get('printable'):
            action_forms.append(
                '''<form class="inline-action print-form" method="post"
action="/api/managed-files/{}/{}/print" data-file="{}">
<input type="hidden" name="token" value="{}">
<input type="hidden" name="printer" value="{}">
<input type="hidden" name="copies" value="1">
<input type="hidden" name="duplex" value="1">
<input type="hidden" name="papersize" value="9">
<input type="hidden" name="quality" value="600x600">
<button class="action-button print" type="submit"{}>打印</button></form>'''
                .format(storage, encoded, html.escape(name, quote=True),
                        SHARED_FILES_TOKEN, html.escape(default_printer, quote=True),
                        '' if printers else ' disabled'))
        if storage == 'shared' and templates_enabled:
            action_forms.append(
                '''<form class="inline-action move-form" method="post"
action="/api/managed-files/shared/{}/move" data-file="{}">
<input type="hidden" name="token" value="{}">
<button class="action-button move" type="submit">转存到模板库</button></form>'''
                .format(encoded, html.escape(name, quote=True), SHARED_FILES_TOKEN))
        action_forms.append(
            '''<form class="inline-action delete-form" method="post"
action="/api/managed-files/{}/{}/delete" data-file="{}">
<input type="hidden" name="token" value="{}">
<button class="action-button delete" type="submit">删除</button></form>'''
            .format(storage, encoded, html.escape(name, quote=True), SHARED_FILES_TOKEN))
        items.append(
            '<li><div class="file-info"><span class="filename">{}</span>'
            '<small>{} · {}</small></div><div class="file-actions">{}</div></li>'
            .format(escaped_name, _format_file_size(row['size']),
                    html.escape(row['modified']), ''.join(action_forms)))
    if not items:
        empty_message = ('这里还没有文件。上传后可以下载、打印，或转存到模板库。'
                         if storage == 'shared' else
                         '模板库还是空的。可从文件中转页转存，或在服务电脑的 templates 文件夹中添加。')
        items.append('<li class="empty">{}</li>'.format(empty_message))
    upload_form = ''
    if upload:
        upload_form = '''<form class="upload" method="post" enctype="multipart/form-data">
<input type="hidden" name="token" value="__TOKEN__">
<label class="drop-zone" for="files" id="dropZone">
<input id="files" class="file-picker" name="files" type="file" multiple required>
<svg width="32" height="32" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 16V3m-5 5 5-5 5 5M3 15v4a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-4"/></svg>
<strong>点击选择文件，或拖到这里</strong>
<span>可多选，文件会暂存在服务电脑的 shared_files 文件夹</span>
</label>
<div class="upload-summary" id="selectedSummary" hidden></div>
<div class="upload-footer"><small>单次请求总大小上限 100 MB。__RETENTION_HINT__</small>
<button type="submit" class="upload-button">上传文件</button></div>
<p id="uploadStatus" class="upload-status" role="status" aria-live="polite"></p>
</form>
<script>
var uploadForm = document.querySelector('.upload');
var fileInput = document.getElementById('files');
var dropZone = document.getElementById('dropZone');
var selectedSummary = document.getElementById('selectedSummary');
var uploadStatus = document.getElementById('uploadStatus');
function formatUploadSize(bytes) {
    if (bytes < 1024) return bytes + ' B';
    if (bytes < 1048576) return (bytes / 1024).toFixed(1) + ' KB';
    return (bytes / 1048576).toFixed(1) + ' MB';
}
function updateSelectedFiles() {
    var total = 0, names = [], index;
    for (index = 0; index < fileInput.files.length; index++) {
        total += fileInput.files[index].size;
        names.push(fileInput.files[index].name);
    }
    selectedSummary.style.display = names.length ? 'block' : 'none';
    selectedSummary.textContent = names.length
        ? names.length + ' 个文件 · ' + formatUploadSize(total) + ' · ' + names.join('、')
        : '';
}
fileInput.addEventListener('change', updateSelectedFiles);
dropZone.addEventListener('dragover', function(event) {
    event.preventDefault();
    dropZone.classList.add('dragging');
});
dropZone.addEventListener('dragleave', function() {
    dropZone.classList.remove('dragging');
});
dropZone.addEventListener('drop', function(event) {
    event.preventDefault();
    dropZone.classList.remove('dragging');
    if (event.dataTransfer && event.dataTransfer.files) {
        try {
            fileInput.files = event.dataTransfer.files;
            updateSelectedFiles();
        } catch (ignore) {
            uploadStatus.textContent = '此浏览器不支持拖放上传，请点击区域选择文件。';
        }
    }
});
uploadForm.addEventListener('submit', function(event) {
    event.preventDefault();
    var form = event.currentTarget, button = form.querySelector('.upload-button');
    var status = uploadStatus;
    var files = fileInput.files, total = 0, index;
    for (index = 0; index < files.length; index++) total += files[index].size;
    if (total >= 100 * 1024 * 1024) {
        status.textContent = '文件总大小超过单次上传限制，请分批上传。';
        return;
    }
    var xhr = new XMLHttpRequest();
    xhr.open('POST', '/shared');
    button.disabled = true;
    status.textContent = '正在上传…';
    xhr.upload.onprogress = function(progress) {
        if (progress.lengthComputable) {
            status.textContent = '正在上传 ' + Math.round(progress.loaded / progress.total * 100) + '%';
        }
    };
    xhr.onload = function() {
        if (xhr.status === 200) {
            document.open();
            document.write(xhr.responseText);
            document.close();
        } else {
            button.disabled = false;
            status.textContent = xhr.status === 413
                ? '文件总大小超过单次上传限制，请分批上传。'
                : '上传未完成，请刷新页面后重试。';
        }
    };
    xhr.onerror = function() {
        button.disabled = false;
        status.textContent = '网络连接中断，请先查看列表确认文件是否已收到。';
    };
    xhr.send(new FormData(form));
});
</script>'''.replace('__TOKEN__', SHARED_FILES_TOKEN).replace(
            '__RETENTION_HINT__', html.escape(retention_hint))
    print_settings = ''
    if printers and any(row.get('printable') for row in rows):
        options = ''.join(
            '<option value="{}"{}>{}</option>'.format(
                html.escape(printer, quote=True),
                ' selected' if printer == default_printer else '',
                html.escape(printer))
            for printer in printers)
        print_settings = '''<section class="print-settings" aria-label="打印设置">
<div><label for="storagePrinter">打印机</label><select id="storagePrinter">__PRINTER_OPTIONS__</select></div>
<div><label for="storageCopies">份数</label><input id="storageCopies" type="number" min="1" max="9999" value="1"></div>
<small>照片使用默认的 A4、600×600 和单面设置；其他格式按对应程序的默认设置打印。</small>
</section>'''.replace('__PRINTER_OPTIONS__', options)
    print_notice = ''
    if not printers and any(row.get('printable') for row in rows):
        print_notice = (
            '<p class="print-unavailable" role="status">'
            '未检测到可用打印机。请在服务电脑检查打印机连接和驱动，'
            '然后重启服务或刷新打印机列表。</p>')
    page = '''<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>__TITLE__ · LanPrinting</title><style>
*{box-sizing:border-box}body{margin:0;padding:20px;background:#f1f5fb;color:#172033;
font:16px/1.6 "Segoe UI",Arial,sans-serif}
main{max-width:760px;margin:4vh auto;padding:24px;background:#fff;border:1px solid #e5eaf2;
border-radius:16px;box-shadow:0 14px 42px #17203314}
header{display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap}
h1{font-size:1.35rem;margin:0}p{color:#526078}a{color:#205cce;text-decoration:none}
a,button{min-height:42px;display:inline-flex;align-items:center}
ul{list-style:none;padding:0;margin:16px 0}li{display:flex;align-items:center;justify-content:space-between;
gap:14px;padding:14px 0;border-bottom:1px solid #e5eaf2;min-width:0}
.file-info{min-width:0;flex:1}.filename{display:block;overflow-wrap:anywhere;word-break:break-word;font-weight:600}
small{display:block;color:#64748b;margin-top:3px}.file-actions{display:flex;align-items:center;justify-content:flex-end;
flex-wrap:wrap;gap:7px}.inline-action{display:inline-flex;margin:0}
.action-button,button{border-radius:9px;padding:8px 12px;border:1px solid #cbd5e1;background:#f8fafc;
color:#244b83;font:inherit;cursor:pointer;text-decoration:none;justify-content:center;white-space:nowrap}
.action-button.print,.upload-button{background:#205cce;color:white;border-color:#205cce}
.action-button.delete{color:#a6333a;border-color:#e8c4c7;background:#fffafa}
.action-button:disabled{opacity:.48;cursor:not-allowed}
.upload{margin:20px 0;padding:16px;background:#fff;border:1px solid #e1e7f1;border-radius:14px}
.drop-zone{position:relative;display:flex;min-height:170px;flex-direction:column;align-items:center;justify-content:center;
gap:7px;padding:20px;border:2px dashed #c7d5e8;border-radius:14px;background:#f7faff;color:#24558e;
text-align:center;cursor:pointer;transition:border-color .16s ease,background-color .16s ease}
.drop-zone:hover,.drop-zone.dragging{border-color:#3975d8;background:#edf4ff}
.drop-zone:focus-within{outline:3px solid #9bbcf1;outline-offset:2px}
.drop-zone svg{color:#647b9b}.drop-zone strong{font-size:1.02rem}.drop-zone span{color:#64748b;font-size:.9rem}
.file-picker{position:absolute;width:1px;height:1px;overflow:hidden;opacity:0;clip:rect(0,0,0,0)}
.upload-summary{margin-top:10px;padding:10px 12px;border-radius:9px;background:#f1f5fb;color:#3f526c;
overflow-wrap:anywhere;font-size:.9rem}
.upload-footer{display:flex;align-items:center;justify-content:space-between;gap:12px;margin-top:12px}
.upload-footer small{margin:0}.upload-button{min-width:120px}
.upload-status{min-height:1.4em;margin:8px 0 0;font-size:.9rem}
.notice{padding:11px 13px;border:1px solid #cbdcf3;border-radius:10px;background:#f2f7ff;color:#31547f}
.print-settings{display:flex;align-items:end;flex-wrap:wrap;gap:12px;margin:18px 0 8px;padding:14px;
border:1px solid #e1e7f1;border-radius:12px;background:#f8faff}
.print-settings>div{display:flex;align-items:center;gap:8px}.print-settings label{font-weight:600}
.print-settings select,.print-settings input{min-height:40px;max-width:100%;padding:7px 10px;border:1px solid #cbd5e1;
border-radius:8px;background:white;color:#172033;font:inherit}.print-settings small{flex-basis:100%;margin:0}
.print-unavailable{margin:18px 0 8px;padding:11px 13px;border:1px solid #f0d5a5;border-radius:10px;
background:#fff9ec;color:#79520d}
.empty{color:#64748b}@media(max-width:600px){body{padding:10px}main{margin:2vh auto;padding:17px}
li{align-items:flex-start;flex-direction:column}.file-actions{width:100%;justify-content:flex-start}
.action-button{min-height:44px}.upload-footer{align-items:stretch;flex-direction:column}
.upload-button{width:100%;min-height:46px}.print-settings>div{flex:1;flex-direction:column;align-items:stretch}
.print-settings select,.print-settings input{width:100%}}
</style></head><body><main><header><h1>__TITLE__</h1><a href="/">返回首页</a></header>
<p>__DESCRIPTION__</p>__NOTICE____PRINT_SETTINGS____PRINT_NOTICE____UPLOAD__<ul>__ROWS__</ul>
<script>
var storagePrinter = document.getElementById('storagePrinter');
var storageCopies = document.getElementById('storageCopies');
var printForms = document.querySelectorAll('.print-form');
for (var i = 0; i < printForms.length; i++) {
    (function(form) {
    form.addEventListener('submit', function(event) {
        var printer = storagePrinter ? storagePrinter.value : '';
        var copies = storageCopies ? parseInt(storageCopies.value, 10) : 1;
        if (!printer || !copies || copies < 1 || copies > 9999) {
            event.preventDefault();
            alert('请选择打印机并填写 1 到 9999 之间的份数。');
            return;
        }
        if (!confirm('将“' + form.getAttribute('data-file') + '”以 ' + copies +
                ' 份发送到“' + printer + '”？')) {
            event.preventDefault();
            return;
        }
        form.elements.printer.value = printer;
        form.elements.copies.value = copies;
    });
    })(printForms[i]);
}
var moveForms = document.querySelectorAll('.move-form');
for (var j = 0; j < moveForms.length; j++) {
    (function(form) {
    form.addEventListener('submit', function(event) {
        if (!confirm('将“' + form.getAttribute('data-file') +
                '”移出文件中转区并保存到模板库？')) event.preventDefault();
    });
    })(moveForms[j]);
}
var deleteForms = document.querySelectorAll('.delete-form');
for (var k = 0; k < deleteForms.length; k++) {
    (function(form) {
    form.addEventListener('submit', function(event) {
        if (!confirm('确定删除“' + form.getAttribute('data-file') + '”？此操作无法撤销。')) {
            event.preventDefault();
        }
    });
    })(deleteForms[k]);
}
</script></main></body></html>'''
    return (page.replace('__TITLE__', html.escape(title))
            .replace('__DESCRIPTION__', html.escape(description))
            .replace('__NOTICE__', notice)
            .replace('__PRINT_SETTINGS__', print_settings)
            .replace('__PRINT_NOTICE__', print_notice)
            .replace('__RETENTION_HINT__', html.escape(retention_hint))
            .replace('__UPLOAD__', upload_form)
            .replace('__ROWS__', ''.join(items)))


@app.route('/shared', methods=['GET', 'POST'])
def shared_files_page():
    config = _optional_storage_config()
    if config.get('file_transfer_enabled') is not True:
        return '文件传输功能未启用。', 404
    if not can_manage_logs():
        return '文件传输仅允许本机和局域网访问。', 403
    folder = path_manager.get_shared_files_dir()
    os.makedirs(folder, exist_ok=True)
    retention_hint = _managed_retention_summary(
        config.get('file_transfer_retention_days', 7), 7)
    message = ''
    if request.method == 'POST':
        if not hmac.compare_digest(request.form.get('token', '').encode('utf-8'),
                                   SHARED_FILES_TOKEN.encode('ascii')):
            return '上传页面已过期，请刷新后重试。', 403
        uploaded = [item for item in request.files.getlist('files') if item.filename]
        if not uploaded:
            message = '请选择至少一个文件。'
        else:
            saved, failed = 0, 0
            for item in uploaded:
                budget = min(220, max_upload_filename_length(folder))
                name = safe_upload_filename(item.filename, max_length=budget)
                if not name:
                    failed += 1
                    continue
                stem, extension = os.path.splitext(name)
                for index in range(101):
                    candidate = name if index == 0 else '{}_{}{}'.format(stem, index, extension)
                    target = safe_child_path(folder, candidate)
                    if not target:
                        failed += 1
                        break
                    created = False
                    try:
                        with open(target, 'xb') as output:
                            created = True
                            item.save(output)
                        saved += 1
                        break
                    except FileExistsError:
                        continue
                    except OSError:
                        if created:
                            try:
                                os.remove(target)
                            except OSError:
                                pass
                        failed += 1
                        break
                else:
                    failed += 1
            message = '已上传 {} 个文件。'.format(saved)
            if failed:
                message += '另有 {} 个文件因名称冲突或保存失败未能上传。'.format(failed)
        rows = _managed_file_rows(folder)
        return _optional_storage_page(
        '文件中转', '在可信任的局域网内暂存文件；需要长期保留时，可转存到模板库。',
        rows, 'shared', upload=True, message=message,
        templates_enabled=config.get('templates_enabled') is True,
        printers=PRINTERS, default_printer=get_default_printer(),
        retention_hint=retention_hint)
    return _optional_storage_page(
        '文件中转', '在可信任的局域网内暂存文件；需要长期保留时，可转存到模板库。',
        _managed_file_rows(folder), 'shared', upload=True,
        message=request.args.get('message', ''),
        templates_enabled=config.get('templates_enabled') is True,
        printers=PRINTERS, default_printer=get_default_printer(),
        retention_hint=retention_hint)


@app.route('/shared/download/<filename>')
def download_shared_file(filename):
    config = _optional_storage_config()
    if config.get('file_transfer_enabled') is not True:
        return '文件传输功能未启用。', 404
    if not can_manage_logs():
        return '文件传输仅允许本机和局域网访问。', 403
    folder = path_manager.get_shared_files_dir()
    path = _managed_file_path(folder, filename)
    if not path:
        return '非法文件名', 400
    if not os.path.isfile(path):
        return '文件不存在', 404
    return send_from_directory(folder, filename, as_attachment=True)


@app.route('/templates')
def templates_page():
    config = _optional_storage_config()
    if config.get('templates_enabled') is not True:
        return '模板库功能未启用。', 404
    if not can_manage_logs():
        return '模板库仅允许本机和局域网访问。', 403
    folder = path_manager.get_templates_dir()
    os.makedirs(folder, exist_ok=True)
    retention_hint = _managed_retention_summary(
        config.get('template_retention_days', 0), 0)
    return _optional_storage_page(
        '模板库', '长期保留并复用的文件。{} 可从服务电脑本地维护。'.format(retention_hint),
        _managed_file_rows(folder), 'templates',
        message=request.args.get('message', ''),
        printers=PRINTERS, default_printer=get_default_printer(),
        retention_hint=retention_hint)


@app.route('/templates/download/<filename>')
def download_template_file(filename):
    config = _optional_storage_config()
    if config.get('templates_enabled') is not True:
        return '模板库功能未启用。', 404
    if not can_manage_logs():
        return '模板库仅允许本机和局域网访问。', 403
    folder = path_manager.get_templates_dir()
    path = _managed_file_path(folder, filename)
    if not path:
        return '非法文件名', 400
    if not os.path.isfile(path):
        return '文件不存在', 404
    return send_from_directory(folder, filename, as_attachment=True)


def _utf16_units(value):
    return len(value.encode('utf-16-le')) // 2


def _truncate_utf16_units(value, max_units):
    return value.encode('utf-16-le')[:max_units * 2].decode(
        'utf-16-le', errors='ignore')


def _move_managed_file(source_folder, destination_folder, filename):
    """Copy into a unique destination name, then remove the temporary source."""
    source_path = _managed_file_path(source_folder, filename)
    if not source_path or not os.path.isfile(source_path):
        return None, '文件不存在或无法安全访问。'
    try:
        budget = min(220, max_upload_filename_length(destination_folder))
    except (OSError, UnicodeError):
        return None, '模板目录路径过长，无法安全保存文件。'
    if budget < 16:
        return None, '模板目录路径过长，无法安全保存文件。'

    base_name = safe_upload_filename(filename, max_length=budget)
    if not base_name:
        return None, '文件名无效，无法转存。'
    stem, extension = os.path.splitext(base_name)
    for index in range(1001):
        suffix = '' if index == 0 else '_{}'.format(index)
        stem_budget = budget - _utf16_units(extension) - _utf16_units(suffix)
        if stem_budget < 1:
            return None, '文件名过长，无法在模板库中创建不重名副本。'
        candidate_stem = _truncate_utf16_units(stem, stem_budget).rstrip(' .')
        if not candidate_stem:
            return None, '文件名过长，无法在模板库中创建不重名副本。'
        candidate = candidate_stem + suffix + extension
        destination_path = _managed_file_path(destination_folder, candidate)
        if not destination_path:
            return None, '文件名无效，无法转存。'
        created = False
        try:
            with open(destination_path, 'xb') as output:
                created = True
                with open(source_path, 'rb') as source:
                    while True:
                        chunk = source.read(1024 * 1024)
                        if not chunk:
                            break
                        output.write(chunk)
            break
        except FileExistsError:
            continue
        except OSError as exc:
            if created:
                try:
                    os.remove(destination_path)
                except OSError:
                    pass
            return None, '转存失败：{}'.format(exc)
    else:
        return None, '模板库中同名文件过多，未能转存。'

    try:
        os.remove(source_path)
    except OSError as exc:
        try:
            os.remove(destination_path)
        except OSError:
            pass
        return None, '模板副本已创建，但中转区原文件无法移除：{}'.format(exc)
    return candidate, ''


def _storage_feature_enabled(storage, config):
    if storage == 'shared':
        return config.get('file_transfer_enabled') is True
    if storage == 'templates':
        return config.get('templates_enabled') is True
    return False


def _managed_storage_redirect(storage, message):
    endpoint = 'shared_files_page' if storage == 'shared' else 'templates_page'
    return redirect(url_for(endpoint, message=message))


@app.route('/api/managed-files/<storage>/<filename>/<action>', methods=['POST'])
def manage_stored_file(storage, filename, action):
    """Delete, move or print one file from a managed storage folder."""
    if storage not in ('shared', 'templates') or action not in ('delete', 'move', 'print'):
        return '无效的文件操作。', 404
    config = _optional_storage_config()
    if not _storage_feature_enabled(storage, config):
        return '对应文件功能未启用。', 404
    if action == 'move' and (
            storage != 'shared' or config.get('templates_enabled') is not True):
        return '模板库功能未启用，无法转存。', 404
    if not can_manage_logs():
        return '文件管理仅允许本机和局域网访问。', 403
    if not hmac.compare_digest(request.form.get('token', '').encode('utf-8'),
                               SHARED_FILES_TOKEN.encode('ascii')):
        return '操作页面已过期，请刷新后重试。', 403

    source_folder = (path_manager.get_shared_files_dir() if storage == 'shared'
                     else path_manager.get_templates_dir())
    source_path = _managed_file_path(source_folder, filename)
    if not source_path or not os.path.isfile(source_path):
        return _managed_storage_redirect(storage, '文件不存在或无法安全访问。')

    if action == 'delete':
        try:
            os.remove(source_path)
        except OSError as exc:
            return _managed_storage_redirect(storage, '删除失败：{}'.format(exc))
        return _managed_storage_redirect(storage, '已删除“{}”。'.format(filename))

    if action == 'move':
        destination_folder = path_manager.get_templates_dir()
        os.makedirs(destination_folder, exist_ok=True)
        saved_name, error = _move_managed_file(
            source_folder, destination_folder, filename)
        if error:
            return _managed_storage_redirect(storage, error)
        return _managed_storage_redirect(
            storage, '已转存为模板库中的“{}”，不再受文件中转区保留期限影响。'.format(
                saved_name))

    if not allowed_file(filename):
        return _managed_storage_redirect(
            storage, '“{}”的格式暂不支持打印。'.format(filename))
    printer = request.form.get('printer', '')
    copies = request.form.get('copies', 1, type=int)
    duplex = request.form.get('duplex', 1, type=int)
    papersize = request.form.get('papersize', '9')
    quality = request.form.get('quality', '600x600')
    if printer not in PRINTERS:
        return _managed_storage_redirect(storage, '请选择当前可用的打印机。')
    if not copies or not 1 <= copies <= 9999 or duplex not in (1, 2, 3):
        return _managed_storage_redirect(storage, '打印份数或单双面设置无效。')
    client_info = get_client_info()
    if not claim_device('print', client_info):
        return _managed_storage_redirect(
            storage, '设备正在处理其他打印或扫描任务，请稍后再试。')
    try:
        success, print_message, result = _dispatch_file_print(
            source_path, printer, copies, duplex, papersize, quality)
        if success:
            if os.path.splitext(filename)[1].lower() in (
                    '.jpg', '.jpeg', '.png', '.bmp', '.gif'):
                try:
                    PRINT_TASKS.add(printer, filename, result[2])
                except Exception:
                    print_message += '（任务状态暂不可用，请查看 Windows 打印队列）'
            log_print(filename, printer, copies, duplex, papersize, quality, client_info)
            message = '已提交“{}”：{}。原文件仍保留。'.format(filename, print_message)
        else:
            log_print('{} 失败: {}'.format(filename, print_message), printer, copies,
                      duplex, papersize, quality, client_info)
            message = '“{}”打印失败：{}'.format(filename, print_message)
    except Exception as exc:
        message = '“{}”打印异常：{}'.format(filename, exc)
        log_print(message, printer, copies, duplex, papersize, quality, client_info)
    finally:
        release_device('print')
    return _managed_storage_redirect(storage, message)


def _format_file_size(size):
    if size < 1024:
        return '{} B'.format(size)
    if size < 1024 * 1024:
        return '{:.1f} KB'.format(size / 1024.0)
    return '{:.1f} MB'.format(size / (1024.0 * 1024))


@app.route('/preview/<filename>')
def preview_file(filename):
    fpath = safe_child_path(UPLOAD_FOLDER, filename)
    if fpath is None:
        return '非法文件名', 400
    if not os.path.isfile(fpath):
        return '文件不存在', 404

    escaped_filename = html.escape(filename)
    download_url = '/uploads/' + urllib.parse.quote(filename, safe='')
    try:
        ext = filename.rsplit('.', 1)[1].lower() if '.' in filename else ''

        if ext in {'jpg', 'jpeg', 'png'}:
            return send_from_directory(UPLOAD_FOLDER, filename, mimetype=f'image/{ext}')
        if ext == 'pdf':
            return send_from_directory(UPLOAD_FOLDER, filename, mimetype='application/pdf')

        page_start = '''<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>文件预览</title>
<style>
body{margin:0;padding:24px;background:#f3f6fb;color:#172033;
font:16px/1.6 "Segoe UI",Arial,sans-serif}
main{max-width:900px;margin:0 auto;background:#fff;padding:24px;
border:1px solid #e4e9f2;border-radius:16px;box-shadow:0 12px 36px #17203312}
h1{font-size:1.25rem;overflow-wrap:anywhere}
a{color:#2563eb}pre{white-space:pre-wrap;overflow-wrap:anywhere;
font:14px/1.65 Consolas,monospace}
@media(max-width:600px){body{padding:12px}main{padding:16px;border-radius:12px}}
</style></head><body><main>'''
        page_end = '</main></body></html>'

        if ext == 'txt':
            try:
                with open(fpath, 'r', encoding='utf-8') as f:
                    content = f.read()
            except UnicodeDecodeError:
                try:
                    with open(fpath, 'r', encoding='gbk') as f:
                        content = f.read()
                except Exception:
                    content = '此文本文件无法以 UTF-8 或 GBK 编码读取。'
            return (
                page_start
                + '<h1>文件预览：{}</h1><p><a href="/">返回首页</a></p><pre>{}</pre>'
                .format(escaped_filename, html.escape(content))
                + page_end
            )

        file_size = os.path.getsize(fpath)
        if file_size < 1024:
            size_str = '{} B'.format(file_size)
        elif file_size < 1024 * 1024:
            size_str = '{:.1f} KB'.format(file_size / 1024.0)
        else:
            size_str = '{:.1f} MB'.format(file_size / (1024.0 * 1024))
        file_type = html.escape(ext.upper() if ext else 'Unknown')
        return (
            page_start
            + '<h1>文件信息：{}</h1><p>类型：{}<br>大小：{}</p>'
              '<p>此文件类型不支持在线预览。</p>'
              '<p><a href="{}" download>下载文件</a>　<a href="/">返回首页</a></p>'
            .format(escaped_filename, file_type, size_str, download_url)
            + page_end
        )
    except Exception as e:
        safe_error = html.escape(str(e))
        return (
            page_start
            + '<h1>预览错误</h1><p>{}</p><p><a href="/">返回首页</a></p>'
            .format(safe_error)
            + page_end
        ), 500

# 添加直接下载路由
@app.route('/uploads/<filename>')
def download_file(filename):
    """提供文件下载"""
    file_path = safe_child_path(UPLOAD_FOLDER, filename)
    if file_path is None:
        return '非法文件名', 400
    if not os.path.isfile(file_path):
        return '文件不存在', 404
    return send_from_directory(UPLOAD_FOLDER, filename, as_attachment=True)
 
 
def run_flask():
    """运行Flask服务 - 优化稳定性版本"""
    port = getattr(app, 'current_port', 5000)
    max_restart_attempts = 3
    restart_count = 0
    
    while restart_count < max_restart_attempts:
        try:
            print(f" 正在启动Flask服务 (端口:{port}, 尝试:{restart_count + 1}/{max_restart_attempts})...")
            service_manager.mark_service_running()
            
            # 优化Flask配置，增强长期运行稳定性
            from werkzeug.serving import WSGIRequestHandler
            
            # 自定义请求处理器，增加错误处理
            class OptimizedRequestHandler(WSGIRequestHandler):
                def handle_one_request(self):
                    try:
                        super().handle_one_request()
                    except Exception as e:
                        # 忽略客户端断开连接等常见错误
                        if 'Connection aborted' not in str(e) and 'Broken pipe' not in str(e):
                            print(f"️ 请求处理异常: {e}")
                
                def log_error(self, format, *args):
                    # 过滤常见的无害错误日志
                    error_msg = format % args if args else format
                    if any(ignore in error_msg for ignore in [
                        'Connection aborted', 'Broken pipe', 'Connection reset',
                        'Bad file descriptor', 'Invalid HTTP method'
                    ]):
                        return
                    super().log_error(format, *args)
            
            app.run(
                host='0.0.0.0',
                port=port,
                use_reloader=False,
                threaded=True,
                debug=False,
                request_handler=OptimizedRequestHandler,
                # 优化参数
                processes=1,
                passthrough_errors=False
            )
            break  # 正常退出则跳出循环
            
        except OSError as e:
            service_manager.mark_service_stopped()
            if "Address already in use" in str(e):
                print(f" 端口 {port} 已被占用，Flask服务启动失败")
                break
            else:
                print(f" Flask服务启动失败: {e}")
                restart_count += 1
                if restart_count < max_restart_attempts:
                    print(f" {5}秒后重试...")
                    time.sleep(5)
        except Exception as e:
            service_manager.mark_service_stopped()
            print(f" Flask服务异常停止: {e}")
            restart_count += 1
            if restart_count < max_restart_attempts and service_manager.service_running:
                print(f" Flask服务将在{5 * restart_count}秒后自动重启...")
                time.sleep(5 * restart_count)  # 递增延迟
            else:
                print(" Flask服务重启次数已达上限，停止尝试")
                break

def get_waitress_config_for_windows():
    """根据Windows版本返回优化的Waitress配置"""
    import platform
    import sys
    
    try:
        windows_version = platform.release()
        windows_build = None
        
        if hasattr(sys, 'getwindowsversion'):
            win_info = sys.getwindowsversion()
            windows_build = win_info.build if hasattr(win_info, 'build') else None
        
        is_win7 = windows_version == "7"
        is_win11 = windows_build and windows_build >= 22000 if windows_build else False
        
        if is_win7:
            # Win7保守配置，降低资源消耗
            return {
                'threads': 4,                    # 较少线程
                'connection_limit': 50,          # 较少连接
                'cleanup_interval': 120,         # 更频繁清理
                'channel_timeout': 180,          # 较短超时
                'max_request_body_size': 52428800,  # 50MB
                'send_bytes': 4096,              # 较小缓冲区
                'asyncore_use_poll': False,      # Win7可能不支持poll
                'backlog': 32,
                'recv_bytes': 4096
            }
        elif is_win11:
            # Win11高性能配置
            return {
                'threads': 12,                   # 更多线程
                'connection_limit': 500,         # 更多连接
                'cleanup_interval': 30,          # 较少清理频率
                'channel_timeout': 600,          # 更长超时
                'max_request_body_size': 209715200,  # 200MB
                'send_bytes': 16384,             # 更大缓冲区
                'asyncore_use_poll': False,      # Windows 使用 select
                'backlog': 128,
                'recv_bytes': 16384
            }
        else:
            # Win10标准配置
            return {
                'threads': 8,
                'connection_limit': 200,
                'cleanup_interval': 60,
                'channel_timeout': 300,
                'max_request_body_size': 104857600,  # 100MB
                'send_bytes': 8192,
                'asyncore_use_poll': False,
                'backlog': 64,
                'recv_bytes': 8192
            }
    except Exception as e:
        print(f"️ Waitress配置检测失败，使用默认配置: {e}")
        # 返回安全的默认配置
        return {
            'threads': 6,
            'connection_limit': 100,
            'cleanup_interval': 90,
            'channel_timeout': 240,
            'max_request_body_size': 104857600,
            'send_bytes': 8192,
            'asyncore_use_poll': False,
            'backlog': 64,
            'recv_bytes': 8192
        }

def run_wsgi():
    """运行WSGI服务 - 生产环境优化版本"""
    port = getattr(app, 'current_port', 5000)
    max_restart_attempts = 3
    restart_count = 0
    
    try:
        from waitress import serve
        from waitress.server import create_server
        
        while restart_count < max_restart_attempts:
            try:
                print(f" 正在启动WSGI服务 (端口:{port}, 尝试:{restart_count + 1}/{max_restart_attempts})...")
                service_manager.mark_service_running()
                
                # 根据Windows版本优化waitress配置
                config = get_waitress_config_for_windows()
                
                server = create_server(
                    app,
                    host='0.0.0.0',
                    port=port,
                    **config
                )
                
                print(f" WSGI服务器配置完成，开始监听...")
                server.run()
                break
                
            except OSError as e:
                service_manager.mark_service_stopped()
                if "Address already in use" in str(e):
                    print(f" 端口 {port} 已被占用，WSGI服务启动失败")
                    break
                else:
                    print(f" WSGI服务启动失败: {e}")
                    restart_count += 1
                    if restart_count < max_restart_attempts:
                        print(f" {5 * restart_count}秒后重试...")
                        time.sleep(5 * restart_count)
            except Exception as e:
                service_manager.mark_service_stopped()
                print(f" WSGI服务异常停止: {e}")
                restart_count += 1
                if restart_count < max_restart_attempts and service_manager.service_running:
                    print(f" WSGI服务将在{5 * restart_count}秒后自动重启...")
                    time.sleep(5 * restart_count)
                else:
                    print(" WSGI服务重启次数已达上限，停止尝试")
                    break
                    
    except ImportError:
        print("️ Waitress未安装，回退到Flask内置服务器")
        run_flask()
 
 
def on_quit(icon, item):
    print(" 正在退出程序...")
    
    try:
        # 1. 标记正在关闭，防止重启
        service_manager.is_shutting_down = True
        
        # 2. 标记服务停止状态
        service_manager.mark_service_stopped()
        
        # 3. 清除任何重启标志
        service_manager.clear_restart()
        
        # 3. 尝试关闭Flask服务器
        print(" 正在关闭Web服务...")
        try:
            if hasattr(app, 'shutdown'):
                app.shutdown()
        except Exception as e:
            print(f"关闭Flask服务时出错: {e}")
        
        # 4. 等待服务线程结束
        print("🧵 正在等待服务线程结束...")
        threads_to_wait = []
        
        if service_manager.flask_thread and service_manager.flask_thread.is_alive():
            threads_to_wait.append(("Flask服务", service_manager.flask_thread))
        
        if service_manager.cleaner_thread and service_manager.cleaner_thread.is_alive():
            threads_to_wait.append(("文件清理", service_manager.cleaner_thread))
            
        if service_manager.monitor_thread and service_manager.monitor_thread.is_alive():
            threads_to_wait.append(("服务监控", service_manager.monitor_thread))
        
        # 给重要线程更多时间优雅退出
        for thread_name, thread in threads_to_wait:
            try:
                print(f"  等待 {thread_name} 线程结束...")
                thread.join(timeout=2)  # 给每个线程2秒时间
                if thread.is_alive():
                    print(f"  ️ {thread_name} 线程未能在2秒内退出")
                else:
                    print(f"   {thread_name} 线程已结束")
            except Exception as e:
                print(f"   等待 {thread_name} 线程时出错: {e}")
        
        # 5. 检查剩余的活跃线程
        remaining_threads = [t for t in threading.enumerate() 
                           if t is not threading.current_thread() and not t.daemon]
        
        if remaining_threads:
            print(f"️ 还有 {len(remaining_threads)} 个非守护线程仍在运行")
            for t in remaining_threads:
                thread_name = getattr(t, 'name', 'Unknown')
                print(f"  - {thread_name}")
        
        # 6. 停止托盘图标
        print("️ 正在停止托盘图标...")
        icon.stop()
        
        # 7. 清理临时文件（可选）
        try:
            import tempfile
            temp_dir = tempfile.gettempdir()
            print(f"清理完成")
        except Exception as e:
            print(f"清理临时文件时出错: {e}")
            
        print(" 程序退出准备完成")
        
    except Exception as e:
        print(f" 退出过程中出现错误: {e}")
    
    finally:
        # 8. 强制退出进程 
        print(" 强制退出程序")
        try:
            # 使用os._exit确保立即退出
            import os
            os._exit(0)
        except Exception:
            # 最后的备用方案
            import sys
            sys.exit(0)

def clear_console():
    """清理控制台内容"""
    try:
        import os
        if os.name == 'nt':  # Windows
            os.system('cls')
            print(" 控制台已清理")
    except:
        pass

def auto_clear_console():
    """定期自动清理控制台的后台任务"""
    while True:
        try:
            # 每30分钟检查一次，如果控制台文本超过1000行则清理
            time.sleep(1800)  # 30分钟
            if CONSOLE_VISIBLE:
                import os
                if os.name == 'nt':
                    from ctypes import windll, create_string_buffer
                    h = windll.kernel32.GetStdHandle(-11)
                    csbi = create_string_buffer(22)
                    windll.kernel32.GetConsoleScreenBufferInfo(h, csbi)
                    lines = csbi.raw[8] * 0x10000 | csbi.raw[9]
                    if lines > 1000:
                        clear_console()
                        print(" 自动清理：控制台文本超过1000行")
        except:
            time.sleep(300)  # 出错后5分钟再试

def show_console():
    """显示控制台窗口"""
    global CONSOLE_WINDOW, CONSOLE_VISIBLE
    try:
        import ctypes
        if not CONSOLE_WINDOW:
            CONSOLE_WINDOW = ctypes.windll.kernel32.GetConsoleWindow()
        if not CONSOLE_WINDOW:
            # CREATE_NO_WINDOW may attach a console without a visible HWND.
            ctypes.windll.kernel32.FreeConsole()
            if not ctypes.windll.kernel32.AllocConsole():
                raise ctypes.WinError()
            for stream_name, device, mode in (
                    ('stdin', 'CONIN$', 'r'),
                    ('stdout', 'CONOUT$', 'w'),
                    ('stderr', 'CONOUT$', 'w')):
                old_stream = getattr(sys, stream_name, None)
                if old_stream is not None:
                    try:
                        old_stream.close()
                    except Exception:
                        pass
                setattr(sys, stream_name, open(
                    device, mode, encoding=locale.getpreferredencoding(False),
                    errors='replace' if stream_name == 'stdin' else 'backslashreplace',
                    buffering=1 if stream_name != 'stdin' else -1))
            CONSOLE_WINDOW = ctypes.windll.kernel32.GetConsoleWindow()
        if CONSOLE_WINDOW:
            ctypes.windll.user32.ShowWindow(CONSOLE_WINDOW, 1)  # SW_SHOWNORMAL
            ctypes.windll.user32.SetForegroundWindow(CONSOLE_WINDOW)
            CONSOLE_VISIBLE = True
    except Exception as e:
        print("无法显示控制台: {}".format(e))

def hide_console():
    """隐藏控制台窗口"""
    global CONSOLE_WINDOW, CONSOLE_VISIBLE
    try:
        import ctypes
        if not CONSOLE_WINDOW:
            CONSOLE_WINDOW = ctypes.windll.kernel32.GetConsoleWindow()
        if CONSOLE_WINDOW:
            ctypes.windll.user32.ShowWindow(CONSOLE_WINDOW, 0)  # SW_HIDE
            CONSOLE_VISIBLE = False
    except:
        pass

def toggle_console_window(icon, item):
    """切换控制台窗口显示/隐藏"""
    if CONSOLE_VISIBLE:
        hide_console()
    else:
        show_console()
    # 刷新托盘菜单
    icon.menu = build_menu(icon)
 
def on_toggle_autostart(icon, item):
    current = get_autostart()
    set_autostart(not current)
    # 刷新菜单
    icon.menu = build_menu(icon)


# ===== Windows 原生消息框，避免在托盘回调内创建 Tk 窗口 =====
def show_message_box(msg_type, title, message):
    """Show a native Windows message box without creating a Tk event loop."""
    try:
        buttons = {
            'yesno': 0x00000004,
            'okcancel': 0x00000001,
            'yesnocancel': 0x00000003,
        }.get(msg_type, 0)
        icons = {
            'error': 0x00000010,
            'warning': 0x00000030,
            'info': 0x00000040,
        }
        flags = buttons | icons.get(msg_type, 0x00000040) | 0x00040000 | 0x00010000
        result = ctypes.windll.user32.MessageBoxW(
            None, str(message), str(title), flags)
        if msg_type == 'yesno':
            return result == 6  # IDYES
        if msg_type == 'okcancel':
            return result == 1  # IDOK
        if msg_type == 'yesnocancel':
            if result == 6:
                return True
            if result == 7:
                return False
            return None
        return None
    except Exception:
        print("[{}] {}".format(title, message))
        return False if msg_type == 'yesno' else None


def _open_local_page(path):
    import webbrowser
    port = getattr(app, 'current_port', 5000)
    webbrowser.open('http://127.0.0.1:{}{}'.format(port, path), new=2)


def on_show_ip_config(icon, item):
    """通过浏览器打开主页，网络配置功能已集成在托盘菜单"""
    import webbrowser
    ip = get_local_ip()
    port = getattr(app, 'current_port', 5000)
    url = f"http://{ip}:{port}/"
    webbrowser.open(url)

def on_set_current_ip_static(icon, item):
    """Open Windows adapter settings instead of guessing network parameters."""
    try:
        control_path = os.path.join(
            os.environ.get('WINDIR', r'C:\Windows'), 'System32', 'control.exe')
        subprocess.Popen([control_path, 'ncpa.cpl'])
    except Exception as e:
        print("无法打开网络设置: {}".format(e))
        _tray_notify(icon, '无法打开网络设置', str(e))





def on_enable_dhcp(icon, item):
    """Open adapter settings so DHCP can be enabled on the intended adapter."""
    try:
        control_path = os.path.join(
            os.environ.get('WINDIR', r'C:\Windows'), 'System32', 'control.exe')
        subprocess.Popen([control_path, 'ncpa.cpl'])
    except Exception as e:
        print("无法打开网络设置: {}".format(e))
        _tray_notify(icon, '无法打开网络设置', str(e))

def on_open_github(icon, item):
    """打开LanPrinting 项目主页页面"""
    import webbrowser
    webbrowser.open("https://github.com/jiuyue52/LanPrinting")

def on_view_config(icon, item):
    """查看当前配置"""
    try:
        config = load_config()
        config_info = f"""当前配置信息：

端口设置: {config.get('port', 5000)} {'' if config.get('port') else '(默认)'}
配置文件: {CONFIG_FILE}

配置文件内容：
{json.dumps(config, ensure_ascii=False, indent=2) if config else '{}'}

说明：
• 端口设置保存后需要手动重新运行程序才能生效
• 配置文件位于上面列出的路径，首次启动自动生成
• port、scan_retention_days 用于服务端口和扫描文件保留时长
• poppler_enabled / poppler_path 控制 PDF 回退打印使用的 Poppler
• file_transfer_enabled / file_transfer_retention_days 控制局域网文件传输
• templates_enabled / template_retention_days 控制根目录模板库
• 可通过托盘菜单修改端口和扫描文件保留时长"""
        
        show_message_box("info", "配置信息", config_info)
    except Exception as e:
        show_message_box("error", "错误", f"查看配置时发生错误: {str(e)}")

def on_reset_config(icon, item):
    """重置配置到默认值"""
    try:
        result = show_message_box(
            "yesno",
            "重置配置确认",
            "确定要重置所有配置到默认值吗？\n\n"
            "这将：\n"
            "• 将端口重置为 5000\n"
            "• 删除当前配置文件\n"
            "• 需要重启程序生效"
        )
        
        if result:
            try:
                if os.path.exists(CONFIG_FILE):
                    os.remove(CONFIG_FILE)
                    show_message_box("info", "重置成功", "配置已重置，程序将重启以应用默认设置")
                    
                    # 重启程序
                    import subprocess
                    import sys
                    icon.stop()
                    subprocess.Popen(get_launch_command(sys.argv[1:]))
                    sys.exit(0)
                else:
                    show_message_box("info", "提示", "配置文件不存在，当前已是默认配置")
            except Exception as e:
                show_message_box("error", "错误", f"重置配置失败: {str(e)}")
    except Exception as e:
        pass

def on_change_port(icon, item):
    """Open a loopback-only page for changing the service port."""
    try:
        _open_local_page('/settings/port')
    except Exception as e:
        print("无法打开端口设置: {}".format(e))
        _tray_notify(icon, '无法打开端口设置', str(e))

def on_clean_logs(icon, item):
    """在本机网页管理日志，避免托盘消息回调里的模态对话框。"""
    try:
        _open_local_page('/settings/logs')
    except Exception as e:
        print("无法打开日志管理: {}".format(e))
        _tray_notify(icon, '无法打开日志管理', str(e))

def _tray_notify(icon, title, message):
    """托盘气泡通知，失败时静默（部分环境不支持）。"""
    try:
        icon.notify(message, title=title)
    except Exception:
        pass


def on_set_scan_retention(icon, item, days=None):
    """托盘：设置扫描文件保留时长策略。"""
    if days is None:
        return
    try:
        set_scan_retention_days(days)
        _tray_notify(icon, '扫描文件清理', '已设置保留最近 %d 天的扫描文件，后台将自动清理' % days)
        print(f"[设置] 扫描文件保留时长设为 {days} 天")
    except Exception as e:
        _tray_notify(icon, '设置失败', str(e))


def is_scan_retention_checked(days):
    """托盘菜单：当前保留时长是否选中（用于勾选标记）。"""
    def _check(item):
        return get_scan_retention_days() == days
    return _check


def on_cleanup_scan_now(icon, item):
    """托盘：立即按当前策略清理一次扫描文件。"""
    try:
        days = get_scan_retention_days()
        n = cleanup_scan_files_by_retention(days)
        _tray_notify(icon, '扫描文件清理', '已清理 %d 个超过 %d 天的文件' % (n, days))
    except Exception as e:
        _tray_notify(icon, '清理失败', str(e))


def on_view_log_info(icon, item):
    """在本机网页查看日志信息。"""
    try:
        _open_local_page('/settings/logs')
    except Exception as e:
        print("无法打开日志管理: {}".format(e))
        _tray_notify(icon, '无法打开日志管理', str(e))

def on_clear_console(icon, item):
    """手动清理控制台"""
    if CONSOLE_VISIBLE:
        clear_console()


def build_menu(icon):
    autostart = get_autostart()
    ip = get_local_ip()
    port = getattr(app, 'current_port', 5000)  # 获取当前端口
    ip_config = get_current_ip_config()
    
    # 构建IP状态显示文本
    ip_status = f"当前IP: {ip}"
    if ip_config:
        if ip_config.get('dhcp_enabled') is True:
            ip_status += " (DHCP)"
        elif ip_config.get('dhcp_enabled') is False:
            ip_status += " (静态)"
    
    # 检查端口是否来自配置文件
    config_port = get_config_port()
    port_status = f"当前端口: {port}"
    if port == config_port:
        port_status += " "
    else:
        port_status += " (临时)"
    
    return pystray.Menu(
        pystray.MenuItem(f'服务地址: {ip}:{port}', on_show_ip_config),
        pystray.MenuItem(ip_status, None, enabled=False),
        pystray.Menu.SEPARATOR,
        pystray.MenuItem('网络适配器设置', pystray.Menu(
            pystray.MenuItem('打开网卡设置（静态IP）', on_set_current_ip_static),
            pystray.MenuItem('打开网卡设置（DHCP）', on_enable_dhcp),
            pystray.Menu.SEPARATOR,
            pystray.MenuItem(port_status, None, enabled=False),
            pystray.MenuItem('更改端口', on_change_port),
        )),
        pystray.MenuItem('日志管理', pystray.Menu(
            pystray.MenuItem('查看日志信息', on_view_log_info),
            pystray.MenuItem('清理日志', on_clean_logs),
        )),
        pystray.MenuItem('扫描文件清理', pystray.Menu(
            pystray.MenuItem('保留时长', None, enabled=False),
            *[pystray.MenuItem(
                label,
                (lambda icon, item, *, d=days: on_set_scan_retention(icon, item, d)),
                checked=is_scan_retention_checked(days))
              for label, days in SCAN_RETENTION_OPTIONS],
            pystray.Menu.SEPARATOR,
            pystray.MenuItem('立即清理一次', on_cleanup_scan_now),
        )),
        pystray.MenuItem('开机自启：' + ('已开启' if autostart else '未开启'), on_toggle_autostart),
        pystray.Menu.SEPARATOR,
        # 控制台控制选项（所有模式下都可用）
        pystray.MenuItem('控制台', pystray.Menu(
            pystray.MenuItem('显示/隐藏', toggle_console_window),
            pystray.MenuItem('清理内容', on_clear_console),
            pystray.MenuItem('状态：' + ('可见' if CONSOLE_VISIBLE else '隐藏'), None, enabled=False),
        )),
        pystray.Menu.SEPARATOR,
        pystray.MenuItem('LanPrinting 项目主页', on_open_github),
        pystray.MenuItem('退出', on_quit)
    )
 
def setup_tray():
    """设置系统托盘 - 针对不同Windows版本优化"""
    import platform
    import sys
    
    # 检测Windows版本
    try:
        windows_version = platform.release()
        windows_build = None
        
        if hasattr(sys, 'getwindowsversion'):
            win_info = sys.getwindowsversion()
            windows_build = win_info.build if hasattr(win_info, 'build') else None
        
        is_win7 = windows_version == "7"
        is_win11 = windows_build and windows_build >= 22000 if windows_build else False
        
    except Exception as e:
        print(f"Windows版本检测失败: {e}")
        is_win7 = False
        is_win11 = False
    
    try:
        # 加载logo.ico文件 - 改进路径查找逻辑
        logo_path = None
        
        # 候选路径列表，按优先级排序
        candidate_paths = []
        
        if hasattr(sys, '_MEIPASS'):
            # PyInstaller打包后的路径
            candidate_paths.extend([
                path_manager.get_resource_path('logo.ico'),  # 打包内的资源
                os.path.join(os.path.dirname(sys.executable), 'logo.ico'),  # exe同级目录
            ])
        else:
            # 源码运行时的路径
            candidate_paths.extend([
                path_manager.get_resource_path('logo.ico'),
                os.path.join(os.path.dirname(os.path.abspath(__file__)), 'logo.ico'),
                os.path.join(os.getcwd(), 'logo.ico'),
            ])
        
        # 通用备选路径
        candidate_paths.extend([
            'logo.ico',  # 当前工作目录
            path_manager.get_data_path('logo.ico'),  # 程序目录
        ])
        
        # 查找第一个存在的图标文件
        for path in candidate_paths:
            if os.path.exists(path):
                logo_path = path
                print(f"找到图标文件: {logo_path}")
                break
        
        # 加载图标文件
        if logo_path:
            try:
                image = Image.open(logo_path)
                print(f"成功加载图标文件，尺寸: {image.size}")
                    
            except Exception as e:
                print(f"加载图标失败: {e}，使用默认图标")
                logo_path = None
        
        if not logo_path:
            print("未找到logo.ico文件，创建默认图标")
            # 创建简单的默认图标
            image = Image.new('RGB', (32, 32), color='blue')
            draw = ImageDraw.Draw(image)
            draw.text((12, 12), "P", fill='white')
        
        # 创建系统托盘图标
        icon_title = '内网打印及扫描服务'
        
        icon = pystray.Icon('print_server', image, icon_title)
        icon.menu = build_menu(icon)
        
        try:
            icon.run()
        except Exception as e:
            error_msg = f"系统托盘功能启动失败，但程序核心功能正常。\n\n错误信息: {str(e)}\n\n"
            
            if is_win7:
                error_msg += "Win7系统托盘兼容性问题较常见，这是正常现象。\n"
            elif is_win11:
                error_msg += "Win11可能需要管理员权限或安全软件授权。\n"
            
            error_msg += f"您仍可以通过以下方式使用程序：\n• 直接访问: http://{get_local_ip()}:{getattr(app, 'current_port', 5000)}\n• 程序会继续在后台运行\n• 使用 Ctrl+C 可以停止程序"
            
            show_error_dialog("系统托盘启动失败", error_msg, is_critical=False)
            
            # 保持程序运行
            try:
                while True:
                    time.sleep(1)
            except KeyboardInterrupt:
                print("程序被用户中断")
                sys.exit(0)
        
    except Exception as e:
        print(f"系统托盘初始化失败: {e}")
        
        # 显示详细错误信息
        show_error_dialog(
            "系统托盘初始化失败",
            f"无法初始化系统托盘，可能的原因：\n\n"
            f"1. 缺少图标文件 logo.ico\n"
            f"2. 系统不支持托盘功能\n"
            f"3. 相关库文件缺失\n\n"
            f"程序核心功能正常，您可以直接访问：\n"
            f"http://{get_local_ip()}:{getattr(app, 'current_port', 5000)}\n\n"
            f"错误详情: {str(e)}",
            is_critical=False
        )
        
        # 如果系统托盘失败，至少保持程序运行
        print("程序将继续运行，但没有系统托盘图标")
        print(f"您可以通过浏览器访问: http://{get_local_ip()}:{getattr(app, 'current_port', 5000)}")
        
        # 保持主线程不退出
        try:
            while True:
                time.sleep(1)
        except KeyboardInterrupt:
            print("程序被用户中断")
            sys.exit(0)

def show_error_dialog(title, message, is_critical=True):
    """显示友好的错误对话框"""
    show_message_box(
        "error" if is_critical else "warning", title, message)
    return True

def check_admin_privileges():
    """检查是否以管理员模式运行"""
    try:
        import ctypes
        return ctypes.windll.shell32.IsUserAnAdmin()
    except Exception:
        return False

def check_windows_features():
    """检查Windows特性和服务"""
    issues = []
    suggestions = []
    
    try:
        # 检查打印服务是否运行
        result = subprocess.run(['sc', 'query', 'Spooler'],
                              capture_output=True, text=True, encoding='gbk', errors='replace', timeout=5)
        if 'RUNNING' not in result.stdout:
            issues.append("Windows打印服务未运行")
            suggestions.append("启动打印服务：sc start Spooler")
    except Exception:
        pass
    
    try:
        # 检查Windows防火墙状态
        result = subprocess.run(['netsh', 'advfirewall', 'show', 'allprofiles', 'state'],
                              capture_output=True, text=True, encoding='gbk', errors='replace', timeout=5)
        if 'ON' in result.stdout:
            suggestions.append("如果无法访问服务，可能需要在防火墙中允许Python或此程序")
    except Exception:
        pass
    
    return issues, suggestions

if __name__ == '__main__' and '--self-test' in sys.argv:
    # Exercise the frozen application without binding a port or starting a print job.
    for asset in ('logo.ico', 'bootstrap.min.css', 'bootstrap.bundle.min.js'):
        if not os.path.isfile(path_manager.get_resource_path(asset)):
            raise SystemExit('Missing asset: ' + asset)
    if not scan_image_utils or not build_menu(None):
        raise SystemExit('Module or tray menu unavailable')
    PRINTERS = []
    with app.test_client() as client:
        if client.get('/').status_code != 200 or client.get('/api/print_tasks').json != {'tasks': []}:
            raise SystemExit('Web UI self-test failed')
    print('LANPRINT_SELF_TEST_OK')
    sys.exit(0)


if __name__ == '__main__':
    try:
        poppler_path = get_poppler_path()
        print("Poppler 路径: {}".format(poppler_path or "系统 PATH（未指定有效目录）"))
        start_optional_storage_cleanup()
        debug_log('=' * 50)
        debug_log('DEBUG 会话开始 %s，日志文件: %s'
                  % (datetime.now().strftime('%Y-%m-%d %H:%M:%S'), _get_debug_log_path()))
        debug_log('=' * 50)

        # 统一的控制台处理逻辑（所有 Windows 版本）
        if hasattr(sys, '_MEIPASS'):
            print(" 检测到exe文件运行模式")
            print(" 内网打印及扫描服务")
        
        # 无论是exe还是源码运行，都统一处理控制台
        try:
            import ctypes
            import msvcrt
            
            kernel32 = ctypes.windll.kernel32
            user32 = ctypes.windll.user32
            
            CONSOLE_WINDOW = kernel32.GetConsoleWindow()

            if '--background' in sys.argv:
                CONSOLE_VISIBLE = False
            elif VERBOSE_LOG:
                # DEBUG 模式：保持控制台可见，不等待、不隐藏，便于实时查看日志
                CONSOLE_VISIBLE = True
                print("\n[DEBUG模式] 控制台保持可见，详细日志实时显示并写入 debug_log.txt")
            elif CONSOLE_WINDOW:
                print("\n按任意键可在5秒内保留控制台窗口，否则尝试隐藏控制台。")
                print("Windows Terminal 可能保留任务栏窗口；便携包请用根目录 LanPrinting.exe 后台启动。")
                print("\n程序在托盘栏运行，右键程序图标，最上方第一个就是IP端口信息...")
                print("\n局域网下的其他设备可在浏览器地址栏里输入该IP端口，访问可视化网页，进行打印和扫描操作...")
                sys.stdout.flush()
                
                start = time.time()
                keep_console = False
                
                # 等待 5 秒或检测到按键
                while time.time() - start < 5:
                    if msvcrt.kbhit():
                        _ = msvcrt.getch()
                        keep_console = True
                        print("\n已保留控制台窗口（用户按键）")
                        CONSOLE_VISIBLE = True
                        break
                    time.sleep(0.1)
                
                if not keep_console:
                    # 5 秒后隐藏控制台
                    user32.ShowWindow(CONSOLE_WINDOW, 0)  # SW_HIDE
                    CONSOLE_VISIBLE = False
        
        except Exception as e:
            # 如果控制台处理失败，保持可见
            print(f"控制台处理异常: {e}")
            

        
        # 检查命令行参数中的端口设置，并加载配置文件
        import sys
        port = get_config_port()  # 首先从配置文件获取端口
        
        # 命令行参数可以覆盖配置文件设置（用于临时更改）
        for arg in sys.argv:
            if arg.startswith('--port='):
                try:
                    cmdline_port = int(arg.split('=')[1])
                    port = cmdline_port
                    print(f"使用命令行指定端口: {port}")
                except ValueError:
                    print(f"警告: 无效的端口参数 {arg}，使用配置文件端口 {port}")
        
        # 保存当前端口到应用对象
        app.current_port = port
        
        print("=" * 60)
        print("              内网打印及扫描服务")
        print("    GitHub: https://github.com/jiuyue52/LanPrinting")
        print("=" * 60)
        
        # 检测中文计算机名
        try:
            import socket
            current_hostname = socket.gethostname()
            if any(ord(c) > 127 for c in current_hostname):
                print(f"   警告: 检测到中文计算机名!")
                print(f"   当前计算机名: {current_hostname}")
                print(f"   ")
                print(f"   中文计算机名可能导致以下问题:")
                print(f"   • 网络连接时名称解析错误")
                print(f"   • 远程客户端无法正确获取本机标识")
                print(f"   • 某些网络功能异常")
                print(f"   ")
                print(f"   建议解决方案:")
                print(f"   1. 右键'此电脑' → '属性'")
                print(f"   2. 点击'重命名这台电脑'")
                print(f"   3. 改为英文名(例如: PrintServer-01)")
                print(f"   4. 重启电脑生效")
                print(f"")
        except Exception as e:
            print(f" 计算机名检测异常: {e}")
        
        # 检查管理员权限
        is_admin = check_admin_privileges()
        if is_admin:
            print(" 当前运行模式: 管理员模式 (所有功能可用)")
        else:
            print(" 当前运行模式: 非管理员模式（部分功能受限）")
            print("")
            print("  未以管理员身份运行，部分功能可能无法正常使用！")
            print("")
            print("  请关闭当前程序后，右键exe程序 → '以管理员身份运行' 重新运行以获得完整功能")
            print("")
        
        # 显示路径信息（便于调试）
        print(f"程序目录: {path_manager.app_dir}")
        print(f"上传目录: {UPLOAD_FOLDER}")
        print(f"配置文件: {CONFIG_FILE}")
        print(f"日志文件: {'debug_log.txt / ' + LOG_FILE if VERBOSE_LOG else '正常模式不落盘日志文件'}")
        if hasattr(sys, '_MEIPASS'):
            print(f" 运行模式: PyInstaller打包 (资源目录: {sys._MEIPASS})")
        else:
            print(f" 运行模式: 源码运行")
        
        # 显示端口信息
        config_port = get_config_port()
        if port == config_port:
            print(f" 使用配置端口: {port}")
        else:
            print(f" 使用临时端口: {port} (配置端口: {config_port})")
        
        # 初始化控制台窗口句柄（所有Windows版本通用）
        try:
            import ctypes
            kernel32 = ctypes.windll.kernel32
            CONSOLE_WINDOW = kernel32.GetConsoleWindow()
            print(" 控制台控制功能已就绪")
        except:
            pass

        # 检测网络状态
        local_ip = get_local_ip()
        if local_ip == '127.0.0.1':
            print(" 网络状态: 离线模式")
            print("    本地打印功能完全正常")
            print("    直接使用系统打印机")
            print("    网络恢复后自动启用完整功能")
            print(f"   本机访问: http://127.0.0.1:{port}")
            
            # 在离线模式下不显示网络异常对话框，因为这是正常情况
            # 用户可能就是想在单机环境下使用打印功能
            
        else:
            print(f" 网络状态: 在线 (IP: {local_ip})")
            print("      完整功能可用")
            print("      支持网络打印机参数获取")
        
        print(f"检测到 {len(PRINTERS)} 台打印机")
        if PRINTERS:
            for i, printer in enumerate(PRINTERS[:3], 1):  # 只显示前3台
                print(f"   {i}. {printer}")
            if len(PRINTERS) > 3:
                print(f"   ... 还有 {len(PRINTERS) - 3} 台打印机")
        else:
            print("未检测到打印机，仍可使用扫描功能。连接打印机并安装驱动后，在打印页点击刷新。")
        
        print("服务器将启动在: http://{}:{}".format(local_ip, port))
        print("=" * 60)
        
        # 检查Windows功能和服务
        issues, suggestions = check_windows_features()
        if issues:
            print(" 检测到以下问题：")
            for issue in issues:
                print(f"   - {issue}")
            print(" 建议解决方案：")
            for suggestion in suggestions:
                print(f"   - {suggestion}")
        
        # 检查端口是否被占用
        import socket
        sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        try:
            sock.bind(('localhost', port))
            sock.close()
        except socket.error:
            error_msg = f"""端口 {port} 已被占用！

可能的原因：
• 该端口被其他程序占用
• 之前的程序实例未完全关闭
• 系统服务占用了该端口

解决方案：
1. 更换端口：
   python print_server.py --port=5001
   
2. 查找占用进程：
   netstat -ano | findstr :{port}
   
3. 在任务管理器中确认占用程序后再结束该程序
   
4. 重启计算机后再试

如果问题持续，建议使用其他端口号（如5001-5010）"""
            
            show_error_dialog("端口占用错误", error_msg)
            sys.exit(1)
        
        # 启动定期清理线程
        service_manager.cleaner_thread = threading.Thread(target=clean_old_files, daemon=True)
        service_manager.cleaner_thread.start()
        
        # 启动服务监控线程
        service_manager.monitor_thread = threading.Thread(target=monitor_service_health, daemon=True)
        service_manager.monitor_thread.start()
        print("【OK】服务监控线程已启动")
        
        # 启动控制台自动清理线程
        console_cleaner_thread = threading.Thread(target=auto_clear_console, daemon=True)
        console_cleaner_thread.start()
        print("【OK】控制台自动清理线程已启动")
        
        # 记录服务启动时间
        service_manager.start_time = time.time()
        
        # 判断是否为生产环境
        if os.environ.get('USE_WSGI', '').lower() == 'true':
            service_manager.flask_thread = threading.Thread(target=run_wsgi, daemon=True)
        else:
            service_manager.flask_thread = threading.Thread(target=run_flask, daemon=True)
        service_manager.flask_thread.start()
        
        # 等待Flask服务启动
        print("正在启动Web服务...")
        time.sleep(2)
        
        # 显示启动成功提示
        print("打印服务启动完成！")
        
        if local_ip == '127.0.0.1':
            # 离线模式启动成功
            print(" 离线模式已就绪")
            if len(PRINTERS) > 0:
                print(f"    本机访问: http://127.0.0.1:{port}")
                print(f"    可用打印机: {len(PRINTERS)} 台")
                print("     本地打印功能完全正常")
            else:
                print(f"   本机访问: http://127.0.0.1:{port}")
                print("    未检测到打印机，请检查打印机连接")
                print("    网络恢复后将自动启用完整功能")
        else:
            # 在线模式启动成功
            print(" 在线模式已就绪")
            
            print(f"   访问地址: http://{local_ip}:{port}")
            
            if len(PRINTERS) > 0:
                print(f"   可用打印机: {len(PRINTERS)} 台")
            else:
                print("   未检测到打印机，请检查打印机连接")
            
        print("右键托盘图标查看更多功能")
            
            # 启动成功提示已移除，程序静默启动
        
        setup_tray()
        
    except KeyboardInterrupt:
        print("\n程序被用户中断 (Ctrl+C)，正在优雅退出...")
        try:
            # 使用相同的优雅退出逻辑
            service_manager.mark_service_stopped()
            service_manager.clear_restart()
            
            # 等待重要线程结束
            if service_manager.flask_thread and service_manager.flask_thread.is_alive():
                print("等待Web服务结束...")
                service_manager.flask_thread.join(timeout=1)

            print("【OK】优雅退出完成")
        except Exception as e:
            print(f"优雅退出失败: {e}")
        finally:
            # 强制退出
            import os
            os._exit(0)
    except Exception as e:
        # 获取更详细的系统信息用于诊断
        try:
            import platform
            import traceback
            
            system_info = {
                'system': platform.system(),
                'release': platform.release(),
                'version': platform.version(),
                'machine': platform.machine(),
                'processor': platform.processor(),
                'python_version': platform.python_version(),
            }
            
            # Win11特有错误分析
            win11_hints = []
            error_str = str(e).lower()
            
            if 'access' in error_str or 'permission' in error_str:
                win11_hints.append("权限问题：请以管理员身份运行程序")
            
            if 'import' in error_str or 'module' in error_str:
                win11_hints.append("依赖库缺失：程序打包可能不完整")
            
            if 'socket' in error_str or 'bind' in error_str:
                win11_hints.append("网络权限：检查防火墙和Windows Defender设置")
            
            if 'file' in error_str or 'path' in error_str:
                win11_hints.append("路径问题：避免中文路径，移动到英文目录")
                
            # 生成详细错误报告
            full_traceback = traceback.format_exc()
            
        except:
            system_info = {'error': '无法获取系统信息'}
            win11_hints = []
            full_traceback = str(e)
        
        error_msg = f"""程序启动时发生严重错误：

 错误信息: {str(e)}

️ 系统信息:
• 系统: {system_info.get('system', 'Unknown')} {system_info.get('release', 'Unknown')}
• Python: {system_info.get('python_version', 'Unknown')}
• 架构: {system_info.get('machine', 'Unknown')}

 Win11专用诊断:
""" + '\n'.join(f"• {hint}" for hint in win11_hints) + f"""

 解决方案：
1. 【立即尝试】右键程序图标 → "以管理员身份运行"
2. 【Win11专用】添加Windows Defender排除项：
   • 开始菜单搜索"Windows安全中心"
   • 病毒和威胁防护 → 管理设置 → 添加或删除排除项
   • 添加文件夹：程序所在目录
3. 【路径问题】移动程序到简单英文路径：
   • 例如：C:\\Tools\\PrintService\\
4. 【网络问题】检查防火墙设置：
   • Windows设置 → 隐私和安全性 → Windows安全中心
5. 【依赖问题】重新下载完整版程序

 获取帮助：
• GitHub Issues: https://github.com/jiuyue52/LanPrinting/issues
• 提交时请包含上述系统信息和错误详情

--- 技术详情 (请复制给开发者) ---
{full_traceback}
系统详情: {system_info}
"""
        
        show_error_dialog("程序启动失败 - Win11兼容性", error_msg)
        print(f"\n严重错误: {e}")
        print(f"系统: {system_info}")
        if win11_hints:
            print(f" Win11提示: {', '.join(win11_hints)}")
        print("\n--- 完整错误信息 ---")
        import traceback
        traceback.print_exc()
        sys.exit(1)
