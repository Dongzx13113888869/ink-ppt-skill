# -*- coding: utf-8 -*-
"""水墨国风背景与印章生成"""
import os, math, zlib
import numpy as np
from PIL import Image, ImageDraw, ImageFilter, ImageFont

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.abspath(os.environ.get("PPT_ASSETS_DIR") or os.path.join(HERE, "..", "assets"))
os.makedirs(OUT, exist_ok=True)

# 印章字体：优先 macOS 宋体，其次 Linux 常见中文衬线字体
_SEAL_FONT_CANDIDATES = [
    "/System/Library/Fonts/Supplemental/Songti.ttc",
    "/usr/share/fonts/opentype/noto/NotoSerifCJK-Bold.ttc",
    "/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc",
    "/usr/share/fonts/truetype/noto/NotoSerifCJK-Bold.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
    "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
]


def _seal_font(size):
    for fp in _SEAL_FONT_CANDIDATES:
        if os.path.exists(fp):
            try:
                return ImageFont.truetype(fp, size, index=0)
            except Exception:
                continue
    return ImageFont.load_default()
W, H = 2560, 1440


def smooth1d(n, rng, kernel=61):
    v = rng.normal(0, 1, n + kernel)
    k = np.exp(-np.linspace(-2.5, 2.5, kernel) ** 2)
    k /= k.sum()
    s = np.convolve(v, k, mode="same")[kernel // 2: kernel // 2 + n]
    return s


def ridge_line(width, rng, base, amp, peaks=6, peak_h=1.0, rough=0.16):
    """生成山脊线 y(x) 像素坐标，越低 y 越大"""
    x = np.linspace(0, 1, width)
    bumps = np.zeros(width)
    for _ in range(peaks):
        c = rng.uniform(-0.05, 1.05)
        w = rng.uniform(0.05, 0.16)
        h = rng.uniform(0.45, 1.0)
        bumps += h * np.exp(-((x - c) / w) ** 2)
    bumps = bumps / max(bumps.max(), 1e-6)
    irregular = smooth1d(width, rng, 121)
    irregular = irregular / max(np.abs(irregular).max(), 1e-6)
    fine = smooth1d(width, rng, 21)
    fine = fine / max(np.abs(fine).max(), 1e-6)
    y = base - amp * (peak_h * bumps + rough * irregular + rough * 0.35 * fine)
    return y.astype(np.float32)


def blend(base, color, alpha):
    """base: HxWx3 float 0..255, color: tuple or HxWx3, alpha: HxW float 0..1"""
    col = np.asarray(color, dtype=np.float32)
    if col.ndim == 1:
        col = col[None, None, :]
    a = alpha[:, :, None]
    return base * (1 - a) + col * a


def screen(base, color, alpha):
    b = base / 255.0
    c = np.asarray(color, dtype=np.float32) / 255.0
    if c.ndim == 1:
        c = c[None, None, :]
    a = alpha[:, :, None]
    out = 1 - (1 - b) * (1 - c * a)
    return out * 255.0


def lowfreq2d(h, w, rng, gh=18, gw=32):
    g = rng.random((gh, gw)).astype(np.float32)
    im = Image.fromarray((g * 255).astype(np.uint8)).resize((w, h), Image.BICUBIC)
    a = np.asarray(im, dtype=np.float32) / 255.0
    a = (a - a.mean()) / (a.std() + 1e-6)
    return a


# ============================================================
# 1) 封面 / 结尾 深色水墨背景
# ============================================================
def make_cover(with_moon=True, outname="ink_cover.jpg"):
    rng = np.random.default_rng(20261111)
    Y, X = np.mgrid[0:H, 0:W].astype(np.float32)
    u = Y / H
    # 墨蓝底色：左上近墨黑，中右深青蓝，底部沉墨
    top = np.array([8, 16, 26], dtype=np.float32)
    mid = np.array([16, 40, 58], dtype=np.float32)
    bot = np.array([5, 12, 20], dtype=np.float32)
    base = np.zeros((H, W, 3), dtype=np.float32)
    t1 = np.clip(u / 0.62, 0, 1)[:, :, None]
    t2 = np.clip((u - 0.62) / 0.38, 0, 1)[:, :, None]
    base[:] = top[None, None, :] * (1 - t1) + mid[None, None, :] * t1
    base = base * (1 - t2) + bot[None, None, :] * t2

    # 大范围青蓝墨晕
    def radial(cx, cy, rx, ry, power=2.0):
        d = np.sqrt(((X - cx) / rx) ** 2 + ((Y - cy) / ry) ** 2)
        return np.clip(1 - d, 0, 1) ** power

    base = screen(base, (36, 78, 104), radial(W * 0.68, H * 0.30, W * 0.55, H * 0.60, 1.9) * 0.42)
    base = screen(base, (22, 58, 82), radial(W * 0.12, H * 0.78, W * 0.45, H * 0.50, 1.9) * 0.35)

    # 宣纸颗粒
    grain = rng.normal(0, 1, (H // 2, W // 2)).astype(np.float32)
    grain = np.asarray(Image.fromarray(np.clip(grain * 40 + 128, 0, 255).astype(np.uint8)).resize((W, H), Image.BICUBIC), dtype=np.float32)
    base += ((grain - 128) / 40 * 2.2)[:, :, None]
    low = lowfreq2d(H, W, rng, 24, 42)
    base *= (1 + 0.035 * low)[:, :, None]

    # 皓月（可关闭）
    if with_moon:
        mx, my, mr = W * 0.805, H * 0.225, W * 0.098
        dm = np.sqrt((X - mx) ** 2 + (Y - my) ** 2)
        glow = np.exp(-(dm / (mr * 2.9)) ** 1.7) * 0.55 + np.exp(-(dm / (mr * 1.35)) ** 2) * 0.35
        base = screen(base, (226, 208, 170), glow)
        disc = np.clip((mr - dm) / 3.0, 0, 1)
        # 月面淡淡纹理
        moon_tex = 0.955 + 0.045 * np.clip(lowfreq2d(H, W, rng, 30, 30), -1, 1)
        moon_col = np.zeros((H, W, 3), dtype=np.float32)
        moon_col[:] = np.array([240, 228, 200], dtype=np.float32) * moon_tex[:, :, None]
        base = blend(base, moon_col, disc * 0.92)
        # 月边柔光
        base = screen(base, (255, 236, 200), np.exp(-((dm - mr) / 18.0) ** 2) * 0.35)
    else:
        # 无月时，右上角保留极淡墨云晕染
        dcloud = np.sqrt(((X - W * 0.82) / (W * 0.36)) ** 2 + ((Y - H * 0.22) / (H * 0.30)) ** 2)
        base = screen(base, (48, 82, 104), np.clip(1 - dcloud, 0, 1) ** 2 * 0.30)

    # 云雾（月下与山间）
    def fog_band(cy, hgt, strength, seed):
        r2 = np.random.default_rng(seed)
        n = smooth1d(W, r2, 301)
        n = (n - n.min()) / (n.max() - n.min() + 1e-6)
        band = np.exp(-((Y - cy) / hgt) ** 2) * (0.35 + 0.65 * n[None, :]) * strength
        return band

    base = screen(base, (120, 158, 180), fog_band(H * 0.40, H * 0.055, 0.22, 11))
    base = screen(base, (106, 146, 170), fog_band(H * 0.50, H * 0.06, 0.18, 12))

    # 远山（后 -> 前）
    layers = [
        # base, amp, peaks, peak_h, color, alpha_top, alpha_bot, rough
        (0.705, 0.155, 6, 1.00, (62, 94, 114), 0.30, 0.46, 0.16),
        (0.760, 0.140, 5, 0.95, (46, 76, 96), 0.42, 0.58, 0.18),
        (0.815, 0.125, 6, 0.90, (30, 54, 72), 0.58, 0.74, 0.20),
        (0.875, 0.105, 5, 0.90, (17, 34, 48), 0.74, 0.88, 0.20),
        (0.945, 0.075, 6, 0.85, (6, 13, 20), 0.86, 0.96, 0.22),
    ]
    tex = lowfreq2d(H, W, rng, 40, 60)
    for li, (rb, amp, peaks, ph, col, a_top, a_bot, rough) in enumerate(layers):
        r = ridge_line(W, rng, H * rb, H * amp, peaks=peaks, peak_h=ph, rough=rough)
        edge = 2.2 + li * 0.4
        mask = 1.0 / (1.0 + np.exp(np.clip(-(Y - r[None, :]) / edge, -60, 60)))
        depth = np.clip((Y - r[None, :]) / (H * 0.26), 0, 1)
        wash = 1 + (0.10 * tex * 0.5) * (1 - depth)  # 山脊处水痕变化
        alpha = mask * (a_top + (a_bot - a_top) * depth) * np.clip(wash, 0.6, 1.25)
        # 山体内部下方渐深
        base = blend(base, col, np.clip(alpha, 0, 0.97))
        # 山脚雾带
        if li < len(layers) - 1:
            fy = r.mean() + H * (0.035 + 0.01 * li)
            fg = np.exp(-((Y - fy) / (H * 0.032)) ** 2) * (0.5 + 0.5 * smooth1d(W, rng, 401)[None, :] ** 0 + 0.0)
            fg *= (0.55 + 0.45 * np.clip(tex * 0.5 + 0.5, 0, 1))
            base = screen(base, (150, 180, 198), fg * (0.16 + 0.05 * li))

    # 水墨飞溅 / 墨点
    spl = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    sd = ImageDraw.Draw(spl)
    r2 = np.random.default_rng(77)
    for _ in range(46):
        cx = r2.uniform(0, W)
        cy = H * (0.80 + r2.uniform(0, 0.2))
        rr = r2.uniform(1.2, 6.0) * (1.0 if r2.random() < 0.8 else 2.4)
        a = int(r2.uniform(24, 85))
        sd.ellipse([cx - rr, cy - rr, cx + rr, cy + rr], fill=(8, 14, 22, a))
    for _ in range(12):
        cx = r2.uniform(0, W)
        cy = H * (0.72 + r2.uniform(0, 0.22))
        rr = r2.uniform(10, 42)
        a = int(r2.uniform(10, 30))
        sd.ellipse([cx - rr, cy - rr * 0.7, cx + rr, cy + rr * 0.7], fill=(10, 20, 30, a))
    spl = spl.filter(ImageFilter.GaussianBlur(2.4))
    arr = np.asarray(spl, dtype=np.float32)
    base = blend(base, arr[:, :, :3], (arr[:, :, 3] / 255.0) * 0.8)

    # 金色微尘（极克制）
    dust = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    dd = ImageDraw.Draw(dust)
    r3 = np.random.default_rng(88)
    for _ in range(130):
        cx = r3.normal(W * 0.62, W * 0.26)
        cy = r3.normal(H * 0.62, H * 0.16)
        rr = r3.uniform(0.7, 2.0)
        a = int(r3.uniform(30, 110))
        dd.ellipse([cx - rr, cy - rr, cx + rr, cy + rr], fill=(224, 190, 126, a))
    dust = dust.filter(ImageFilter.GaussianBlur(0.8))
    arr = np.asarray(dust, dtype=np.float32)
    base = screen(base, arr[:, :, :3], (arr[:, :, 3] / 255.0) * 0.9)

    # 暗角
    d = np.sqrt(((X - W * 0.52) / (W * 0.72)) ** 2 + ((Y - H * 0.5) / (H * 0.72)) ** 2)
    vig = np.clip(1 - 0.36 * np.clip(d - 0.45, 0, 1) ** 1.6, 0, 1)
    base *= vig[:, :, None]

    img = np.clip(base, 0, 255).astype(np.uint8)
    out = os.path.join(OUT, outname)
    Image.fromarray(img).save(out, quality=94, subsampling=1)
    print("saved", out)


# ============================================================
# 2) 内页宣纸背景
# ============================================================
def make_content():
    rng = np.random.default_rng(20261112)
    Y, X = np.mgrid[0:H, 0:W].astype(np.float32)
    u = Y / H
    tl = np.array([250, 247, 240], dtype=np.float32)
    tr = np.array([244, 245, 240], dtype=np.float32)
    bl = np.array([247, 242, 233], dtype=np.float32)
    br = np.array([242, 243, 238], dtype=np.float32)
    xs = (X / W)[:, :, None]
    ys = Y[:, :, None] / H
    top = tl[None, None, :] * (1 - xs) + tr[None, None, :] * xs
    bot = bl[None, None, :] * (1 - xs) + br[None, None, :] * xs
    base = (top * (1 - ys) + bot * ys).copy()

    # 纸浆不均匀（低频）
    low = lowfreq2d(H, W, rng, 20, 36)
    base += low[:, :, None] * 1.0

    # 宣纸纤维
    fib = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    fd = ImageDraw.Draw(fib)
    r2 = np.random.default_rng(5)
    for _ in range(5200):
        x0 = r2.uniform(0, W)
        y0 = r2.uniform(0, H)
        ln = r2.uniform(14, 90)
        ang = r2.normal(0.0, 0.20) + (0 if r2.random() < 0.82 else math.pi / 2.2)
        x1 = x0 + ln * math.cos(ang)
        y1 = y0 + ln * math.sin(ang)
        a = int(r2.uniform(7, 18))
        c = (128, 110, 84, a) if r2.random() < 0.7 else (255, 255, 250, a + 6)
        fd.line([(x0, y0), (x1, y1)], fill=c, width=1)
    fib = fib.filter(ImageFilter.GaussianBlur(0.45))
    arr = np.asarray(fib, dtype=np.float32)
    base = blend(base, arr[:, :, :3], arr[:, :, 3] / 255.0)

    # 细颗粒
    fine = rng.normal(0, 1.05, (H, W)).astype(np.float32)
    base += fine[:, :, None]

    # 右上远山淡墨
    def draw_ink(read_ridge, xfade, yfade, col, op):
        r = read_ridge
        mask = 1.0 / (1.0 + np.exp(-(Y - r[None, :]) / 2.6))
        depth = np.clip((Y - r[None, :]) / (H * 0.2), 0, 1)
        alpha = mask * xfade[None, :] * (1 - yfade) * op * (0.55 + 0.45 * depth)
        return alpha

    tex = clip_tex = np.clip(lowfreq2d(H, W, rng, 40, 60) * 0.5 + 0.5, 0, 1)
    # 右下角淡墨山水
    layers = [
        (0.855, 0.085, 5, (84, 112, 128), 0.085),
        (0.895, 0.070, 5, (64, 92, 108), 0.10),
        (0.935, 0.055, 6, (44, 70, 86), 0.115),
    ]
    fade = np.clip((X - W * 0.43) / (W * 0.25), 0, 1) ** 1.6
    for rb, amp, peaks, col, op in layers:
        r = ridge_line(W, rng, H * rb, H * amp, peaks=peaks, peak_h=0.85, rough=0.18)
        mask = 1.0 / (1.0 + np.exp(np.clip(-(Y - r[None, :]) / 3.0, -60, 60)))
        depth = np.clip((Y - r[None, :]) / (H * 0.18), 0, 1)
        # 山顶处淡，向下渐隐入纸
        alpha = mask * fade * (1 - depth * 0.7) * (0.55 + 0.45 * tex) * op
        base = blend(base, col, alpha)

    # 右上角淡墨晕染
    d = np.sqrt(((X - W * 1.02) / (W * 0.34)) ** 2 + ((Y + H * 0.05) / (H * 0.32)) ** 2)
    base = blend(base, (52, 74, 90), np.clip(1 - d, 0, 1) ** 2 * 0.055 * (0.6 + 0.4 * tex))

    # 底部极淡暖色
    d2 = np.sqrt(((X - W * 0.05) / (W * 0.4)) ** 2 + ((Y - H * 1.0) / (H * 0.35)) ** 2)
    base = blend(base, (226, 208, 170), np.clip(1 - d2, 0, 1) ** 2 * 0.10)

    # 暗角轻微
    d = np.sqrt(((X - W * 0.5) / (W * 0.78)) ** 2 + ((Y - H * 0.5) / (H * 0.78)) ** 2)
    vig = np.clip(1 - 0.10 * np.clip(d - 0.55, 0, 1) ** 1.6, 0, 1)
    base *= vig[:, :, None]

    img = np.clip(base, 0, 255).astype(np.uint8)
    out = os.path.join(OUT, "ink_content.jpg")
    Image.fromarray(img).save(out, quality=93, subsampling=1)
    print("saved", out)


# ============================================================
# 3) 朱砂印章
# ============================================================
def make_seal(chars, filename, red=(166, 58, 43), layout="v"):
    S = 720  # 3x 超采样
    rng = np.random.default_rng(zlib.crc32(filename.encode("utf-8")) % 10000)
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    # 外框圆角方形
    pad = 36
    rad = 78
    d.rounded_rectangle([pad, pad, S - pad, S - pad], radius=rad, fill=red + (255,))
    # 内边框
    inset = 96
    d.rounded_rectangle([inset, inset, S - inset, S - inset], radius=44, outline=(248, 236, 216, 235), width=15)
    # 文字
    ft = _seal_font(258)
    col = (248, 238, 220, 250)
    if layout == "v":
        for i, ch in enumerate(chars):
            cy = S * (0.30 + 0.40 * i) if len(chars) == 2 else S * 0.5
            if len(chars) == 1:
                ft = _seal_font(300)
            d.text((S / 2, cy), ch, font=ft, fill=col, anchor="mm")
    else:
        ft = _seal_font(240)
        pos = [(S * 0.31, S * 0.31), (S * 0.69, S * 0.31), (S * 0.31, S * 0.69), (S * 0.69, S * 0.69)]
        for ch, p in zip(chars, pos):
            d.text(p, ch, font=ft, fill=col, anchor="mm")

    arr = np.asarray(img, dtype=np.float32)
    a = arr[:, :, 3]

    # 印章斑驳：噪点侵蚀 + 边缘残缺
    n1 = rng.normal(0, 1, (S, S)).astype(np.float32)
    n1 = np.asarray(Image.fromarray(np.clip(n1 * 42 + 128, 0, 255).astype(np.uint8)).filter(ImageFilter.GaussianBlur(1.2)), dtype=np.float32)
    n1 = (n1 - 128) / 42
    n2 = lowfreq2d(S, S, rng, 24, 24)
    keep = np.clip(0.86 + 0.22 * n1 * 0.6 + 0.14 * n2, 0.15, 1.0)
    # 边缘侵蚀：距离边越近越容易被吃掉
    yy, xx = np.mgrid[0:S, 0:S].astype(np.float32)
    edge_d = np.minimum(np.minimum(xx - pad, S - pad - xx), np.minimum(yy - pad, S - pad - yy))
    erode = np.clip((edge_d + 10 * n1) / 26.0, 0.0, 1.0)
    a2 = a * keep * erode
    # 随机小孔
    holes = (rng.random((S, S)) > 0.9965).astype(np.float32)
    holes = np.asarray(Image.fromarray((holes * 255).astype(np.uint8)).filter(ImageFilter.GaussianBlur(1.0)), dtype=np.float32) / 255.0
    a2 *= (1 - holes * 0.9)

    arr[:, :, 3] = np.clip(a2, 0, 255)
    # 颜色轻微深浅变化
    arr[:, :, 0] = np.clip(arr[:, :, 0] + n2 * 10, 0, 255)
    arr[:, :, 1] = np.clip(arr[:, :, 1] + n2 * 5, 0, 255)
    im = Image.fromarray(arr.astype(np.uint8), "RGBA").resize((240, 240), Image.LANCZOS)
    out = os.path.join(OUT, filename)
    im.save(out)
    print("saved", out)


if __name__ == "__main__":
    # 环境变量 PPT_WITH_MOON=1 可恢复封面右上角的淡月；默认无月更简洁
    with_moon = os.environ.get("PPT_WITH_MOON", "0") == "1"
    make_cover(with_moon=with_moon, outname="ink_cover.jpg")
    if with_moon:
        make_cover(with_moon=False, outname="ink_cover_nomoon.jpg")
    make_content()
    # 印章文字按需修改；文件名与 make_deck.py 中的 SEAL_* 对应
    make_seal("述职", "seal_shuzhi.png")
    make_seal("敬呈", "seal_jingcheng.png")
    make_seal("资管", "seal_ziguan.png")
    make_seal("资产管理", "seal_zichan.png", layout="grid")
