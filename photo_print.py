"""通过指定打印机的 GDI 设备上下文打印图片，不修改系统打印首选项。"""

import ctypes
import os
import struct
from contextlib import suppress
from ctypes import wintypes

import pywintypes
import win32con as con
import win32gui
import win32print
from PIL import Image, ImageOps


def _load_photo(filepath):
    with Image.open(filepath) as source:
        image = ImageOps.exif_transpose(source)
    if 'A' in image.getbands() or 'transparency' in image.info:
        rgba = image.convert('RGBA')
        image = Image.new('RGB', rgba.size, 'white')
        image.paste(rgba, mask=rgba.getchannel('A'))
    return image if image.mode == 'RGB' else image.convert('RGB')


def _device_mode(printer, landscape, duplex, papersize, quality):
    handle = win32print.OpenPrinter(printer)
    try:
        # 驱动私有数据长度各不相同，先查询完整大小，再读取默认设置。
        props = win32print.DocumentProperties
        size = props(0, handle, printer, None, None, 0)
        extra = max(0, size - pywintypes.DEVMODEType().Size)
        if size <= 0 or extra > 65535:
            raise ValueError('打印驱动返回的设置长度无效')
        mode = pywintypes.DEVMODEType(extra)
        if props(0, handle, printer, mode, None, con.DM_OUT_BUFFER) != con.IDOK:
            raise ValueError('无法读取打印机设置')

        paper_ids = {'a4': con.DMPAPER_A4, 'a3': con.DMPAPER_A3,
                     'letter': con.DMPAPER_LETTER, 'legal': con.DMPAPER_LEGAL}
        paper = int(paper_ids.get(str(papersize).lower(), papersize))
        if not 1 <= paper <= 32767 or duplex not in (1, 2, 3):
            raise ValueError('纸张或单双面设置无效')
        mode.Fields &= ~(con.DM_FORMNAME | con.DM_PAPERLENGTH | con.DM_PAPERWIDTH)
        mode.PaperSize = paper
        mode.Orientation = con.DMORIENT_LANDSCAPE if landscape else con.DMORIENT_PORTRAIT
        mode.Duplex = duplex
        mode.Copies = 1  # 份数由同一个作业内的页循环控制，避免驱动再倍增。
        mode.Fields |= con.DM_PAPERSIZE | con.DM_ORIENTATION | con.DM_DUPLEX | con.DM_COPIES

        quality = str(quality).lower().replace(' ', '')
        if quality in ('normal', 'high'):
            mode.PrintQuality = con.DMRES_HIGH if quality == 'high' else con.DMRES_MEDIUM
            mode.Fields &= ~con.DM_YRESOLUTION
        else:
            x, _, y = quality.partition('x')
            xdpi, ydpi = int(x), int(y or x)
            if not (1 <= xdpi <= 32767 and 1 <= ydpi <= 32767):
                raise ValueError('打印分辨率无效')
            mode.PrintQuality, mode.YResolution = xdpi, ydpi
            mode.Fields |= con.DM_YRESOLUTION
        mode.Fields |= con.DM_PRINTQUALITY
        flags = con.DM_IN_BUFFER | con.DM_OUT_BUFFER
        if props(0, handle, printer, mode, mode, flags) != con.IDOK:
            raise ValueError('打印驱动未接受本次设置')
        if mode.Copies > 1:
            raise ValueError('打印驱动未接受单份设置，已停止以免重复打印')
        return mode
    finally:
        win32print.ClosePrinter(handle)


def _prepare_page(image, dc):
    width, height, dx, dy = (win32print.GetDeviceCaps(dc, cap) for cap in
                             (con.HORZRES, con.VERTRES, con.LOGPIXELSX, con.LOGPIXELSY))
    if min(width, height, dx, dy) <= 0:
        raise ValueError('无法读取打印机可打印区域或分辨率')
    # 驱动不接受横向纸张时转动图片。X/Y DPI 不同时按物理长度等比适配。
    if (width * dy - height * dx) * (image.width - image.height) < 0:
        image = image.transpose(getattr(Image, 'Transpose', Image).ROTATE_90)
    scale = min(width / (image.width * dx), height / (image.height * dy))
    w = max(1, round(image.width * dx * scale))
    h = max(1, round(image.height * dy * scale))
    dest = ((width - w) // 2, (height - h) // 2, w, h)

    # 下采样用 Lanczos；放大交给 GDI，避免按整张高 DPI 纸张分配大图。
    size = min(image.width, w), min(image.height, h)
    if size != image.size:
        image = image.resize(size, getattr(Image, 'Resampling', Image).LANCZOS)
    stride = (image.width * 3 + 3) & ~3
    data = image.tobytes('raw', 'BGR', stride, -1)
    # BITMAPINFOHEADER：24 位 RGB、由下至上、每行补齐至 4 字节。
    info = struct.pack('<IiiHHIIiiII', 40, image.width, image.height, 1, 24,
                       0, len(data), 0, 0, 0, 0)
    return (dest, size, data, info), (dx, dy)


def _draw_page(dc, dest, size, data, info):
    # ImageWin.Dib.draw 不返回绘制结果；直接检查 GDI，避免空白页被报告为成功。
    gdi = ctypes.windll.gdi32
    hdc = wintypes.HDC(dc)
    win32gui.SetStretchBltMode(dc, con.HALFTONE)
    if not gdi.SetBrushOrgEx(hdc, 0, 0, None):
        raise OSError('无法设置打印图像的网点原点')
    lines = gdi.StretchDIBits(hdc, *dest, 0, 0, *size, data, info,
                              con.DIB_RGB_COLORS, con.SRCCOPY)
    if lines <= 0:
        raise OSError('打印驱动绘制图片失败')


def print_photo(filepath, printer_name, copies=1, duplex=1, papersize='9', quality='600x600'):
    """返回 (是否提交, 提示, Windows 作业号)。任何失败均不自动转交其他程序重印。"""
    dc = job_id = None
    try:
        copies = int(copies)
        if not printer_name or not printer_name.strip() or not 1 <= copies <= 9999:
            raise ValueError('打印机名称或份数无效')
        image = _load_photo(filepath)
        mode = _device_mode(printer_name, image.width > image.height,
                            int(duplex), papersize, quality)
        dc = win32gui.CreateDC('WINSPOOL', printer_name, mode)
        page, (dx, dy) = _prepare_page(image, dc)
        del image
        job_id = win32print.StartDoc(dc, (os.path.basename(filepath), None, None, 0))
        if not job_id or job_id < 0:
            raise OSError('打印机未返回有效作业号')
        for i in range(copies):
            # 双面模式下每份单页照片都应从正面开始。
            if i and mode.Duplex in (2, 3):
                win32print.StartPage(dc)
                win32print.EndPage(dc)
            win32print.StartPage(dc)
            _draw_page(dc, *page)
            win32print.EndPage(dc)
        win32print.EndDoc(dc)
        return True, f'图片已提交至 {printer_name}（{copies} 份，绘制 {dx}×{dy} DPI）', job_id
    except Exception as exc:
        message = f'图片打印失败：{exc}'
        if job_id and job_id > 0:
            with suppress(Exception):
                win32print.AbortDoc(dc)
            message += f'。请核对打印队列中的作业 {job_id} 后再决定是否重印'
        return False, message, None
    finally:
        if dc is not None:
            with suppress(Exception):
                win32gui.DeleteDC(dc)
