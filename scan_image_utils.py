#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""扫描图像后处理工具模块（内网打印及扫描服务 2.6 改造）

职责：
1. 自动剔除空白页（blank page detection）
2. 自动识别并裁剪扫描产生的灰底背景（gray background removal）
3. 将结果校正为 A4 比例与 A4 像素尺寸（A4 normalization）

设计原则：
- 纯函数式，仅依赖 Pillow，便于独立单元测试和无扫描仪环境下的验证
- 保留原图色彩，不对内容做二值化，避免丢失浅色文字/印章
- 灰底判定基于"页面边缘大块低饱和、近中灰、内部均匀"的特征，避免误伤页面内容
"""

import io
import os

from PIL import Image, ImageStat

PIL_BICUBIC = getattr(getattr(Image, 'Resampling', Image), 'BICUBIC')
PIL_LANCZOS = getattr(getattr(Image, 'Resampling', Image), 'LANCZOS')

# 方向检测参数：
# 主判据为"文字行方向"——横排文字的行投影标准差大于列投影，竖排反之。
# 该方法对纯文字文档同样有效，不依赖表格线。表格线方向作为辅助佐证，
# 红色印章位置用于区分旋转90度/270度以及180度倒置。
ORIENT_SAMPLE_SCALE = 5      # 缩略比例（加速检测）
ORIENT_LONG_LINE_RATIO = 0.45  # 线段长度超过边长该比例记为长线
ORIENT_ROTATE_MIN_LINES = 4   # 竖线数超过该值才考虑旋转
ORIENT_RED_MIN_PIXELS = 20    # 红色像素少于该值视为无印章，不参与判向
ORIENT_TEXT_RATIO_MIN = 1.18  # 列/行投影std比值超过该值判定为竖排文字
WHITE_DETECT_SCALE = 4       # 白色主体连通域检测的缩略比例（加速）

# 倾斜矫正(skew/deskew)参数：投影能量法，在转正后的图上搜索最佳补偿角。
DESKEW_MAX_ANGLE = 5.0       # 最大搜索角（度）
DESKEW_STEP = 0.5            # 搜索步长（度）
DESKEW_MIN_GAIN = 1.08       # 能量提升超过该比例才实际矫正（避免无意义微转）
DESKEW_CENTER_RATIO = 0.80   # 只统计中心区域，排除旋转填充边

# A4 物理尺寸 210mm x 297mm，比例 297/210 ≈ 1.4142857
A4_RATIO = 297.0 / 210.0  # 高 / 宽

# 常用扫描分辨率下的 A4 像素尺寸（宽, 高）
A4_SIZE_BY_DPI = {
    150: (1240, 1754),
    200: (1654, 2339),
    300: (2480, 3508),
}

# 灰底判定参数
GRAY_SAT_MAX = 18          # 通道极差（max-min）小于该值视为中性灰
GRAY_LEVEL_MIN = 120       # 灰底灰度下界
GRAY_LEVEL_MAX = 235       # 灰底灰度上界
GRAY_UNIFORM_STD_MAX = 26  # 边缘区域灰度标准差上限（越均匀越可能是背景）
BORDER_SAMPLE_RATIO = 0.08  # 四边采样带占对应边长的比例
BORDER_SAMPLE_MIN = 8      # 采样带最小像素宽度

# 空白页判定参数
BLANK_STD_MAX = 6.0        # 灰度标准差小于该值视为接近纯色
BLANK_DARK_RATIO_MAX = 0.006  # 明显暗于背景的像素占比上限
BLANK_DARK_DELTA = 18      # 相对背景灰度差超过该值记为"内容像素"

# 裁剪安全参数
CROP_MIN_CONTENT_RATIO = 0.30  # 内容框面积小于整页该比例时不裁剪（防误切）
CROP_MARGIN_RATIO = 0.01       # 内容框四周保留的边距比例

# JPEG 压缩参数：单页目标上限约2MB，优先保画质，必要时才降分辨率
JPEG_TARGET_MAX_BYTES = 2 * 1024 * 1024
JPEG_MIN_QUALITY = 30  # 最低品质下限；用户可在扫描页选择60~95
JPEG_MIN_SCALE = 0.35
JPEG_QUALITY_STEP = 5


def normalize_dpi(dpi):
    """将任意 DPI 归一到最接近的受支持 A4 输出分辨率。"""
    try:
        dpi = int(dpi)
    except (TypeError, ValueError):
        return 200
    if dpi in A4_SIZE_BY_DPI:
        return dpi
    return min(A4_SIZE_BY_DPI, key=lambda d: abs(d - dpi))


def get_a4_size(dpi=200, landscape=False):
    """返回目标 A4 像素尺寸 (宽, 高)。"""
    dpi = normalize_dpi(dpi)
    w, h = A4_SIZE_BY_DPI[dpi]
    return (h, w) if landscape else (w, h)


def _to_gray(image):
    """转灰度（兼容老版本 Pillow）。"""
    if image.mode == 'L':
        return image
    return image.convert('L')


def analyze_gray_background(image):
    """分析四角与四边采样区，判断是否存在扫描灰底背景。

    纸张通常居中放置，四角最可能是纯灰底；四边窄带作为补充。
    对每个采样区独立判定"中性灰 + 灰度在区间内 + 足够均匀"，
    过半采样区符合即认定存在灰底。这样即使某条边采样带跨越
    "灰底→纸张"边界，也不会导致整体漏判。

    返回 dict:
        has_gray_border: bool
        border_level: float  估计的灰底灰度均值（取合格采样区）
        border_std: float    合格采样区平均标准差
        reason: str
    """
    gray = _to_gray(image)
    w, h = gray.size

    # 四角方块：边长取较短边的 5%，限制在 [8, 48]
    corner = max(BORDER_SAMPLE_MIN, min(int(min(w, h) * 0.05), 48))
    corner = min(corner, max(1, w // 3), max(1, h // 3))

    # 四边最外侧窄带：宽度取较短边的 1.5%，限制在 [2, 16]
    strip = max(2, min(int(min(w, h) * 0.015), 16))
    strip = min(strip, max(1, w // 2), max(1, h // 2))

    regions = [
        gray.crop((0, 0, corner, corner)),
        gray.crop((w - corner, 0, w, corner)),
        gray.crop((0, h - corner, corner, h)),
        gray.crop((w - corner, h - corner, w, h)),
        gray.crop((0, 0, w, strip)),
        gray.crop((0, h - strip, w, h)),
        gray.crop((0, 0, strip, h)),
        gray.crop((w - strip, 0, w, h)),
    ]

    good_levels, good_stds = [], []
    for region in regions:
        stat = ImageStat.Stat(region)
        level, std = stat.mean[0], stat.stddev[0]
        if (GRAY_LEVEL_MIN <= level <= GRAY_LEVEL_MAX and
                std <= GRAY_UNIFORM_STD_MAX):
            good_levels.append(level)
            good_stds.append(std)

    has_border = len(good_levels) >= (len(regions) // 2 + 1)
    avg_level = (sum(good_levels) / len(good_levels)) if good_levels else \
        sum(ImageStat.Stat(r).mean[0] for r in regions[:4]) / 4.0
    avg_std = (sum(good_stds) / len(good_stds)) if good_stds else GRAY_UNIFORM_STD_MAX

    reason = ['合格采样区 %d/%d' % (len(good_levels), len(regions))]
    if has_border:
        reason.append('检测到均匀灰底背景')
    else:
        reason.append('未达到灰底判定阈值')

    return {
        'has_gray_border': has_border,
        'border_level': round(avg_level, 2),
        'border_std': round(avg_std, 2),
        'reason': '；'.join(reason),
    }


def _white_threshold(gray):
    """动态求"白色纸张"阈值：取灰度直方图高位峰与中位之间的分隔点。

    扫描灰底约170-200，白色纸张约215-235。用图像自身的高分位数
    (p90)减去一个裕量作为阈值，避免对不同亮度扫描件写死数值。
    """
    hist = gray.histogram()
    total = sum(hist)
    if total <= 0:
        return 210
    p90 = p50 = 0
    acc = 0
    for level, count in enumerate(hist):
        acc += count
        if p50 == 0 and acc >= total * 0.5:
            p50 = level
        if acc >= total * 0.90:
            p90 = level
            break
    # 阈值取中位与p90之间偏上的位置；纸张是高亮区，灰底在低位
    threshold = int(p50 + (p90 - p50) * 0.55)
    return max(180, min(230, threshold))


def detect_white_paper_bbox(image):
    """动态检测"白色纸张主体"边界框（用户要求的主体识别裁剪）。

    核心思想：主体是明亮的白纸，背景是扫描灰底。直接找高亮连通区域，
    而不是用灰底反推——后者在纸张带阴影、灰底不均时容易误裁。
    步骤：动态阈值 → 高亮mask → 最大连通区域外接框 → 面积校验。

    纯 Pillow 实现连通域标记（4邻域，基于行游程合并），无第三方依赖。
    返回 (x0,y0,x1,y1) 或 None。
    """
    gray = _to_gray(image)
    w, h = gray.size
    threshold = _white_threshold(gray)
    mask = gray.point(lambda p: 255 if p >= threshold else 0)
    mw, mh = max(1, w // WHITE_DETECT_SCALE), max(1, h // WHITE_DETECT_SCALE)
    mask = mask.resize((mw, mh))
    px = list(mask.getdata())

    # 行游程合并法求最大连通区域（4邻域）
    parent = {}

    def find(a):
        while parent.get(a, a) != a:
            parent[a] = parent.get(parent[a], parent[a])
            a = parent[a]
        return a

    def union(a, b):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[rb] = ra

    runs = []
    for y in range(mh):
        row_runs = []
        x = 0
        while x < mw:
            if px[y * mw + x]:
                x0 = x
                while x < mw and px[y * mw + x]:
                    x += 1
                row_runs.append((y, x0, x - 1))
            else:
                x += 1
        runs.append(row_runs)

    labels = []
    for y, row_runs in enumerate(runs):
        cur = []
        for (yy, x0, x1) in row_runs:
            lbl = (y, x0)
            parent[lbl] = lbl
            # 与上一行重叠的游程合并
            if y > 0:
                for plbl, (py, px0, px1) in zip(labels[y - 1], runs[y - 1]):
                    if px0 <= x1 and x0 <= px1:
                        union(lbl, plbl)
            cur.append(lbl)
        labels.append(cur)

    if not parent:
        return None

    # 汇总每个连通区域的外接框
    boxes = {}
    for y, row_runs in enumerate(runs):
        for lbl, (yy, x0, x1) in zip(labels[y], row_runs):
            root = find(lbl)
            if root not in boxes:
                boxes[root] = [x0, y, x1 + 1, y + 1]
            else:
                b = boxes[root]
                b[0] = min(b[0], x0)
                b[1] = min(b[1], y)
                b[2] = max(b[2], x1 + 1)
                b[3] = max(b[3], y + 1)

    if not boxes:
        return None

    # 选面积最大的连通区域（主体纸张）
    best = max(boxes.values(), key=lambda b: (b[2] - b[0]) * (b[3] - b[1]))
    sx, sy = w / float(mw), h / float(mh)
    x0, y0, x1, y1 = (int(best[0] * sx), int(best[1] * sy),
                      min(w, int(best[2] * sx)), min(h, int(best[3] * sy)))
    if (x1 - x0) * (y1 - y0) < w * h * CROP_MIN_CONTENT_RATIO:
        return None
    return (x0, y0, x1, y1)


def detect_content_bbox(image, gray_level=None):
    """检测页面内容区域（纸张）边界框（灰底反推法，保留作兜底）。

    优先使用 detect_white_paper_bbox（白色主体检测）；
    本函数基于"偏离灰底灰度=前景"，在灰底不均时可靠性略低，作兼容兜底。
    """
    gray = _to_gray(image)
    w, h = gray.size
    if gray_level is None:
        gray_level = ImageStat.Stat(gray).mean[0]

    threshold = max(12, int(abs(gray_level - 245) * 0.25))
    mask = gray.point(lambda p: 255 if abs(p - gray_level) > threshold else 0)
    bbox = mask.getbbox()
    if bbox is None:
        return None

    x0, y0, x1, y1 = bbox
    if (x1 - x0) * (y1 - y0) < w * h * CROP_MIN_CONTENT_RATIO:
        return None
    return bbox


def is_blank_page(image, gray_border=None):
    """判定是否为空白页（供扫描后自动剔除）。

    判定条件（满足其一）：
    - 整页灰度标准差极小且整体接近纯白/纯黑/均匀灰
    - 明显偏离背景灰度的内容像素占比极低
    """
    gray = _to_gray(image)
    stat = ImageStat.Stat(gray)
    mean, std = stat.mean[0], stat.stddev[0]

    level = gray_border if gray_border is not None else mean
    delta = max(BLANK_DARK_DELTA, int((245 - level) * 0.12))
    dark_mask = gray.point(lambda p: 255 if abs(p - level) > delta else 0)
    hist = dark_mask.histogram()
    total = gray.size[0] * gray.size[1]
    content_ratio = sum(hist[128:]) / float(total)

    reasons = []
    if std < BLANK_STD_MAX:
        reasons.append("灰度标准差%.2f<%.2f" % (std, BLANK_STD_MAX))
    if content_ratio < BLANK_DARK_RATIO_MAX:
        reasons.append("内容像素占比%.4f<%.4f" % (content_ratio, BLANK_DARK_RATIO_MAX))

    return {
        'is_blank': bool(reasons),
        'mean': round(mean, 2),
        'std': round(std, 2),
        'content_ratio': round(content_ratio, 5),
        'reason': '；'.join(reasons) if reasons else '检测到有效内容',
    }


def _binary_mask(gray, delta=25):
    """按局部背景生成前景二值图（文字/表格线为255）。"""
    bg = ImageStat.Stat(gray).mean[0]
    return gray.point(lambda p: 255 if p < bg - delta else 0)


def _projection_std(binary):
    """计算二值前景在行方向、列方向投影的标准差。

    这是判断文字行方向的核心：横排文字会形成清晰的"文字行"，
    行投影起伏大(std高)、列投影相对连续；竖排时相反。
    该判据对纯文字文档同样成立，不依赖是否存在表格线。
    """
    w, h = binary.size
    px = list(binary.getdata())
    rows = [sum(1 for x in range(w) if px[y * w + x]) for y in range(h)]
    cols = [sum(1 for y in range(h) if px[y * w + x]) for x in range(w)]

    def std(arr):
        n = len(arr)
        if n == 0:
            return 0.0
        mean = sum(arr) / float(n)
        var = sum((v - mean) ** 2 for v in arr) / float(n)
        return var ** 0.5

    return std(rows), std(cols)


def _count_long_lines(binary, ratio=ORIENT_LONG_LINE_RATIO):
    """统计二值图中横贯/纵贯的长线数量（表格线，作为方向辅助佐证）。"""
    w, h = binary.size
    px = list(binary.getdata())
    need_h = max(2, int(w * ratio))
    need_v = max(2, int(h * ratio))

    hlines = 0
    for y in range(h):
        row = px[y * w:(y + 1) * w]
        best = run = 0
        for v in row:
            run = run + 1 if v else 0
            if run > best:
                best = run
        if best >= need_h:
            hlines += 1

    vlines = 0
    for x in range(w):
        best = run = 0
        for y in range(h):
            v = px[y * w + x]
            run = run + 1 if v else 0
            if run > best:
                best = run
        if best >= need_v:
            vlines += 1
    return hlines, vlines


def _red_top_ratio(rgb):
    """红色像素中位于上半区的比例；无有效红色像素时返回 None。
    财务文档的红章通常盖在标题附近（页面上方），可用于判定旋转方向与180度倒置。"""
    w, h = rgb.size
    px = list(rgb.getdata())
    top = bot = 0
    mid = h // 2
    for i, (r, g, b) in enumerate(px):
        if r > 110 and r - g > 35 and r - b > 35:
            if (i // w) < mid:
                top += 1
            else:
                bot += 1
    total = top + bot
    if total < ORIENT_RED_MIN_PIXELS:
        return None
    return top / float(total)


def detect_orientation(image):
    """根据内容自动判断页面方向，返回 (angle, info)。

    angle 为需要逆时针旋转的角度：0/90/180/270。
    主判据：文字行方向（行/列投影标准差之比），对纯文字与表格文档均有效；
    佐证：表格线横竖比；红章位置用于区分90/270与180度倒置。
    """
    rgb = image.convert('RGB')
    gray = _to_gray(image)
    w, h = image.size
    sw = max(1, w // ORIENT_SAMPLE_SCALE)
    sh = max(1, h // ORIENT_SAMPLE_SCALE)
    small_gray = gray.resize((sw, sh))
    small_rgb = rgb.resize((sw, sh))

    binary = _binary_mask(small_gray)
    row_std, col_std = _projection_std(binary)
    hlines, vlines = _count_long_lines(binary)
    info = {
        'row_std': round(row_std, 2), 'col_std': round(col_std, 2),
        'hlines': hlines, 'vlines': vlines, 'method': '',
    }

    # 主判据：列投影std显著大于行投影std → 文字竖排（页面放反90度）
    text_vertical = col_std > row_std * ORIENT_TEXT_RATIO_MIN
    # 佐证：竖线显著多于横线
    line_vertical = (vlines > hlines * 1.5 and vlines >= ORIENT_ROTATE_MIN_LINES)
    need_rotate = text_vertical or line_vertical
    info['text_vertical'] = text_vertical
    info['line_vertical'] = line_vertical

    if not need_rotate:
        # 未放反90度：再用印章判断是否180度倒置
        red = _red_top_ratio(small_rgb)
        info['red_top_ratio'] = red
        if red is not None and red < 0.25:
            info['method'] = 'red-stamp-180'
            return 180, info
        info['method'] = 'text-upright'
        return 0, info

    # 放反90度：比较 +90 与 +270，选"印章在上 + 文字行投影更横"者
    candidates = []
    for angle in (90, 270):
        rot_rgb = small_rgb.rotate(angle, expand=True)
        red = _red_top_ratio(rot_rgb)
        rot_bin = _binary_mask(rot_rgb.convert('L'))
        rr_std, rc_std = _projection_std(rot_bin)
        rhl, rvl = _count_long_lines(rot_bin)
        score = 0.0
        if red is not None:
            score += red * 10
        # 转正后应是横排文字：行投影std应大于列投影std
        if rr_std > rc_std:
            score += 3
        score += min(rhl, 30) / 30.0 * 2
        candidates.append((score, angle, red, round(rr_std, 1), round(rc_std, 1), rhl))
    candidates.sort(reverse=True)
    best = candidates[0]
    info['method'] = 'text-direction+red-stamp'
    info['red_top_ratio'] = best[2]
    info['candidates'] = [(c[1], round(c[0], 2), c[2], c[3], c[4]) for c in candidates]
    return best[1], info


def rotate_to_upright(image, angle):
    """按给定角度（逆时针）旋转，无旋转时原样返回。"""
    if not angle:
        return image
    return image.rotate(angle, expand=True)


def _row_projection_energy(image):
    """行投影能量：sum(row_count^2)，衡量文字行的水平对齐程度。
    只统计中心区域，排除旋转填充边缘的影响。"""
    w, h = image.size
    x0, ew = int(w * (1 - DESKEW_CENTER_RATIO) / 2), int(w * DESKEW_CENTER_RATIO)
    y0, eh = int(h * (1 - DESKEW_CENTER_RATIO) / 2), int(h * DESKEW_CENTER_RATIO)
    if ew < 1 or eh < 1:
        return 0.0
    px = list(image.getdata())
    total = 0
    for y in range(y0, y0 + eh):
        c = 0
        base = y * w
        for x in range(x0, x0 + ew):
            if px[base + x]:
                c += 1
        total += c * c
    return total / float(ew * eh)


def measure_skew(image):
    """measure倾斜角，返回 (需补偿的逆时针角度, info)。
    在 [−MAX, MAX] 搜索使行投影能量最大的补偿角；能量提升不足则不矫正。"""
    gray = _to_gray(image)
    w, h = image.size
    sw, sh = max(1, w // ORIENT_SAMPLE_SCALE), max(1, h // ORIENT_SAMPLE_SCALE)
    small = gray.resize((sw, sh))
    binary = _binary_mask(small)

    best_angle, best_energy = 0.0, -1.0
    base_energy = _row_projection_energy(binary)
    a = -DESKEW_MAX_ANGLE
    while a <= DESKEW_MAX_ANGLE + 1e-9:
        rot = binary.rotate(a, resample=Image.BILINEAR, expand=False, fillcolor=0)
        e = _row_projection_energy(rot)
        if e > best_energy:
            best_energy, best_angle = e, a
        a += DESKEW_STEP

    gain = best_energy / base_energy if base_energy > 0 else 1.0
    apply = gain >= DESKEW_MIN_GAIN and abs(best_angle) >= DESKEW_STEP
    info = {
        'angle': best_angle if apply else 0.0,
        'raw_angle': best_angle,
        'gain': round(gain, 3),
        'base_energy': round(base_energy, 2),
        'best_energy': round(best_energy, 2),
        'applied': bool(apply),
    }
    return info['angle'], info


def deskew(image, angle, fill=None):
    """按补偿角旋转图像以校正倾斜。

    fill 用图像背景（灰底）的灰度值填充旋转留白，使旋转后的画布上
    只有"灰底"和"白色纸张"两类区域，方便后续用白色主体检测干净裁剪。
    """
    if not angle:
        return image
    if fill is None:
        stat = ImageStat.Stat(image.crop((0, 0, max(2, image.size[0] // 20),
                                          max(2, image.size[1] // 20))))
        fill = tuple(int(v) for v in stat.mean) if image.mode == 'RGB' else int(stat.mean[0])
    try:
        return image.rotate(angle, resample=PIL_BICUBIC, expand=True, fillcolor=fill)
    except TypeError:
        # 老版本 Pillow 无 fillcolor 参数：先铺背景色再旋转
        canvas = Image.new(image.mode, image.size, fill)
        canvas.paste(image, (0, 0))
        return canvas.rotate(angle, resample=PIL_BICUBIC, expand=True)


def _fit_to_a4(image, dpi=200, background=(255, 255, 255), auto_landscape=True):
    """等比缩放并居中放置到 A4 画布，不拉伸变形。

    auto_landscape=True 时按图片宽高比自动选择 A4 横版/竖版。
    """
    landscape = False
    if auto_landscape:
        src_w, src_h = image.size
        landscape = src_w > src_h
    target_w, target_h = get_a4_size(dpi, landscape=landscape)
    src_w, src_h = image.size
    scale = min(target_w / float(src_w), target_h / float(src_h))
    new_w = max(1, int(round(src_w * scale)))
    new_h = max(1, int(round(src_h * scale)))
    resized = image.resize((new_w, new_h), PIL_LANCZOS)

    mode = image.mode
    bg_value = background[0] if mode in ('L', '1') else background
    canvas = Image.new(mode, (target_w, target_h), bg_value)
    canvas.paste(resized, ((target_w - new_w) // 2, (target_h - new_h) // 2))
    return canvas


def _save_jpeg_with_size_limit(image, out_path, max_bytes=JPEG_TARGET_MAX_BYTES,
                               max_quality=None):
    """保存JPEG，自动调节质量与分辨率使单页大小不超过 max_bytes。

    策略：先在高画质区间降 quality，仍超限才等比缩小尺寸；尽量保持A4比例。
    max_quality 为用户选择的品质上限(30~100)，None 时用默认 95。
    返回压缩摘要，供调用方记录实际大小、质量与缩放比例。
    """
    if image.mode != 'RGB':
        image = image.convert('RGB')

    top_quality = int(max_quality) if max_quality else 95
    top_quality = max(JPEG_MIN_QUALITY, min(100, top_quality))
    best = None
    scale = 1.0
    working = image

    while True:
        for quality in range(top_quality, JPEG_MIN_QUALITY - 1, -JPEG_QUALITY_STEP):
            buf = io.BytesIO()
            # 不使用 optimize=True：Pillow 在 subsampling=0 + optimize 组合下
            # 对大尺寸随机纹理图会报 "broken data stream"
            working.save(buf, format='JPEG', quality=quality,
                         subsampling=0)
            size = buf.tell()
            if size <= max_bytes:
                with open(out_path, 'wb') as fp:
                    fp.write(buf.getvalue())
                return {
                    'bytes': size,
                    'quality': quality,
                    'scale': round(scale, 3),
                    'size': working.size,
                    'limit_met': True,
                }
            if best is None or size < best['bytes']:
                best = {'bytes': size, 'quality': quality,
                        'buffer': buf, 'size': working.size}

        if scale <= JPEG_MIN_SCALE + 1e-6:
            break
        scale = max(JPEG_MIN_SCALE, scale * 0.9)
        new_size = (max(1, int(round(image.size[0] * scale))),
                    max(1, int(round(image.size[1] * scale))))
        working = image.resize(new_size, PIL_LANCZOS)

    # 到达最低质量与最小缩放仍超限：写出最优结果，避免中断扫描
    with open(out_path, 'wb') as fp:
        fp.write(best['buffer'].getvalue())
    return {
        'bytes': best['bytes'],
        'quality': best['quality'],
        'scale': round(scale, 3),
        'size': best['size'],
        'limit_met': False,
    }


def process_scan_image(input_path, dpi=200, crop_gray=True, remove_blank=True,
                       output_path=None, compress_jpeg=True,
                       jpeg_max_bytes=JPEG_TARGET_MAX_BYTES,
                       auto_rotate=False, auto_landscape=True, jpeg_quality=None):
    """扫描图像后处理主入口。

    流程：读取 -> [可选方向检测与旋转] -> 灰底分析 -> 空白页判定 -> 裁剪灰底
          -> A4 校正(自动横竖版) -> 保存
    空白页且 remove_blank=True 时不写出文件，并返回 blank=True。

    auto_rotate 默认 False：扫描结果保持原始方向，不做自动转正/倾斜矫正。
    仅当调用方显式 auto_rotate=True 时才启用方向检测与 deskew。
    裁剪灰底(crop_gray)与方向处理相互独立，始终按开关执行。

    返回 dict:
        success, blank, modified, src_size, out_size, a4_size,
        gray_info, blank_info, cropped, orientation, output_path, message
    """
    result = {
        'success': False,
        'blank': False,
        'modified': False,
        'src_size': None,
        'out_size': None,
        'a4_size': None,
        'gray_info': {},
        'blank_info': {},
        'cropped': False,
        'crop_method': '',
        'orientation': {'angle': 0, 'info': {}},
        'skew': {},
        'compression': {},
        'output_path': output_path or input_path,
        'message': '',
    }

    try:
        with Image.open(input_path) as im:
            image = im.convert('RGB') if im.mode not in ('RGB', 'L') else im.copy()

        result['src_size'] = image.size

        # 1) 方向检测与校正（根据内容判断，需最先做，否则后续裁剪/A4都会错）
        orientation_info = {}
        orientation_angle = 0
        if auto_rotate:
            try:
                orientation_angle, orientation_info = detect_orientation(image)
                if orientation_angle:
                    image = rotate_to_upright(image, orientation_angle)
                    result['modified'] = True
            except Exception as _oe:
                # 方向检测失败不应中断后处理，按原方向继续
                orientation_info = {'error': str(_oe)}
        result['orientation'] = {
            'angle': orientation_angle,
            'info': orientation_info,
        }

        # 2) 倾斜矫正(deskew)：修复扫描时纸张放歪导致的几度倾斜。
        #    必须在方向转正之后、灰底裁剪之前做，否则裁出的页面仍是歪的。
        skew_info = {}
        if auto_rotate:
            try:
                skew_angle, skew_info = measure_skew(image)
                if skew_angle:
                    image = deskew(image, skew_angle)
                    result['modified'] = True
            except Exception as _se:
                skew_info = {'error': str(_se), 'applied': False}
        result['skew'] = skew_info

        gray_info = analyze_gray_background(image)
        result['gray_info'] = gray_info

        blank_info = is_blank_page(
            image,
            gray_border=gray_info['border_level'] if gray_info['has_gray_border'] else None,
        )
        result['blank_info'] = blank_info

        if blank_info['is_blank']:
            result['blank'] = True
            if remove_blank:
                result['message'] = '空白页，已剔除：' + blank_info['reason']
                return result

        # 裁剪灰底：优先用"白色主体检测"直接框出纸张（用户要求），
        # 失败时回退到灰底反推法。旋转+deskew 已在前两步完成，此处裁的是转正后的图。
        bbox = None
        method = ''
        if crop_gray:
            try:
                bbox = detect_white_paper_bbox(image)
                if bbox:
                    method = 'white-paper'
            except Exception:
                bbox = None
            if bbox is None and gray_info['has_gray_border']:
                bbox = detect_content_bbox(image, gray_level=gray_info['border_level'])
                if bbox:
                    method = 'gray-border'
            if bbox:
                x0, y0, x1, y1 = bbox
                mx = max(2, int((x1 - x0) * CROP_MARGIN_RATIO))
                my = max(2, int((y1 - y0) * CROP_MARGIN_RATIO))
                image = image.crop((max(0, x0 - mx), max(0, y0 - my),
                                   min(image.size[0], x1 + mx), min(image.size[1], y1 + my)))
                result['cropped'] = True
                result['modified'] = True
                result['crop_method'] = method
        # A4 校正：auto_landscape=True 时按内容宽高比自动选横版/竖版；
        # 否则统一竖版（兼容旧调用方）。比例或尺寸不符都重新生成。
        landscape = (image.size[0] > image.size[1]) if auto_landscape else False
        a4_w, a4_h = get_a4_size(dpi, landscape=landscape)
        result['a4_size'] = (a4_w, a4_h)
        target_ratio = a4_h / float(a4_w)
        ratio = image.size[1] / float(image.size[0])
        need_a4 = abs(ratio - target_ratio) / target_ratio > 0.01 or image.size != (a4_w, a4_h)
        if need_a4:
            image = _fit_to_a4(image, dpi=dpi, auto_landscape=auto_landscape)
            result['modified'] = True

        result['out_size'] = image.size

        out_path = result['output_path']
        if out_path and out_path != input_path:
            out_dir = os.path.dirname(out_path)
            if out_dir and not os.path.exists(out_dir):
                os.makedirs(out_dir, exist_ok=True)

        save_kwargs = {}
        ext = os.path.splitext(out_path)[1].lower()
        if ext in ('.jpg', '.jpeg'):
            if compress_jpeg:
                result['compression'] = _save_jpeg_with_size_limit(
                    image, out_path, max_bytes=jpeg_max_bytes,
                    max_quality=jpeg_quality)
            else:
                if image.mode == 'RGBA':
                    image = image.convert('RGB')
                save_kwargs = {'quality': 92, 'subsampling': 0}
                image.save(out_path, **save_kwargs)
        else:
            image.save(out_path, **save_kwargs)

        if result['compression'].get('size'):
            result['out_size'] = result['compression']['size']

        result['success'] = True
        rotate_note = ('已自动转正%d°；' % orientation_angle) if orientation_angle else ''
        skew_note = ''
        if skew_info.get('applied'):
            skew_note = '已矫正倾斜%+.1f°；' % skew_info.get('angle', 0)
        result['message'] = (
            rotate_note + skew_note +
            ('已裁剪灰底；' if result['cropped'] else '') +
            ('已校正为A4%s %dx%d' % ('横版' if landscape else '竖版', a4_w, a4_h)
             if need_a4 else 'A4尺寸已合规')
        )
        if result['compression']:
            result['message'] += '；JPEG压缩至%.2fMB' % (
                result['compression']['bytes'] / (1024.0 * 1024.0))
        return result

    except Exception as exc:
        result['message'] = '后处理失败：%s' % exc
        return result


def process_scan_batch(paths, dpi=200, crop_gray=True, remove_blank=True):
    """批量处理扫描文件，返回每个文件的结果汇总。"""
    processed, blanks, failed = [], [], []
    for path in paths:
        res = process_scan_image(path, dpi=dpi, crop_gray=crop_gray, remove_blank=remove_blank)
        if res['blank'] and remove_blank:
            try:
                if os.path.exists(path):
                    os.remove(path)
            except OSError:
                pass
            blanks.append({'path': path, 'reason': res['blank_info'].get('reason', '')})
        elif res['success']:
            processed.append(res)
        else:
            failed.append({'path': path, 'reason': res['message']})
    return {
        'processed': processed,
        'blanks_removed': blanks,
        'failed': failed,
        'summary': '处理%d个，剔除空白页%d个，失败%d个' % (
            len(processed), len(blanks), len(failed)),
    }
