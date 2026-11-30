# -*- coding: utf-8 -*-
"""生成应用图标资产：app.png / app.ico / app.icns / 多尺寸 PNG。

纯标准库实现（zlib + struct + 数学 SDF），构建环境零额外依赖。
图形与 main.py 的 draw_logo 同源：渐变圆角方章 + 文档页 + 认证勾徽章。
用法：python make_icons.py
"""

import math
import struct
import zlib
from pathlib import Path

OUT = Path(__file__).resolve().parent / "assets"
BASE_SIZE = 512
SIZES = (16, 32, 48, 64, 128, 256, 512)


def clamp(value, low=0.0, high=1.0):
    return low if value < low else (high if value > high else value)


def cover(distance, aa):
    """SDF 距离转覆盖率，得到边缘抗锯齿。"""
    return clamp(0.5 - distance / aa)


def sd_box(u, v, cx, cy, half_w, half_h, radius):
    qx = abs(u - cx) - (half_w - radius)
    qy = abs(v - cy) - (half_h - radius)
    return math.hypot(max(qx, 0.0), max(qy, 0.0)) + min(max(qx, qy), 0.0) - radius


def sd_circle(u, v, cx, cy, radius):
    return math.hypot(u - cx, v - cy) - radius


def sd_ring(u, v, cx, cy, radius, thickness):
    return abs(sd_circle(u, v, cx, cy, radius)) - thickness


def sd_segment(u, v, ax, ay, bx, by):
    dx, dy = bx - ax, by - ay
    length_sq = dx * dx + dy * dy
    t = clamp(((u - ax) * dx + (v - ay) * dy) / length_sq) if length_sq else 0.0
    return math.hypot(u - (ax + t * dx), v - (ay + t * dy))


def mix(a, b, t):
    t = clamp(t)
    return (a[0] + (b[0] - a[0]) * t,
            a[1] + (b[1] - a[1]) * t,
            a[2] + (b[2] - a[2]) * t)


def shade(u, v, size):
    """归一化坐标 -> (r, g, b, alpha)。"""
    aa = 1.7 / size
    bg_alpha = cover(sd_box(u, v, 0.5, 0.5, 0.5, 0.5, 0.22), aa)
    t = clamp((u + v) * 0.5)
    rgb = mix((58, 106, 240), (30, 63, 168), t)

    # 右上淡色印章环（装饰）
    for radius in (0.13, 0.20, 0.27):
        rgb = mix(rgb, (255, 255, 255),
                  cover(sd_ring(u, v, 0.80, 0.24, radius, 0.005), aa) * 0.13)

    # 文档页
    rgb = mix(rgb, (250, 252, 255),
              cover(sd_box(u, v, 0.43, 0.50, 0.23, 0.31, 0.055), aa))
    for index in range(3):
        width = 0.30 if index < 2 else 0.20
        left = 0.265
        cy = 0.19 + 0.62 * (0.24 + index * 0.20)
        rgb = mix(rgb, (47, 91, 234),
                  cover(sd_box(u, v, left + width / 2.0, cy,
                               width / 2.0, 0.016, 0.008), aa))

    # 认证徽章
    bx, by, br = 0.68, 0.66, 0.205
    rgb = mix(rgb, (255, 255, 255), cover(sd_circle(u, v, bx, by, br), aa))
    rgb = mix(rgb, (30, 63, 168), cover(sd_ring(u, v, bx, by, br, 0.017), aa))
    p1 = (bx - br * 0.48, by + br * 0.02)
    p2 = (bx - br * 0.10, by + br * 0.40)
    p3 = (bx + br * 0.52, by - br * 0.38)
    distance = min(sd_segment(u, v, *p1, *p2), sd_segment(u, v, *p2, *p3))
    rgb = mix(rgb, (15, 157, 110), cover(distance - 0.030, aa))

    return (int(round(rgb[0])), int(round(rgb[1])), int(round(rgb[2])),
            int(round(bg_alpha * 255)))


def render(size):
    pixels = []
    for y in range(size):
        row = []
        v = (y + 0.5) / size
        for x in range(size):
            row.append(shade((x + 0.5) / size, v, size))
        pixels.append(row)
    return pixels


def downsample(pixels, target):
    source = len(pixels)
    factor = source / float(target)
    result = []
    for dy in range(target):
        row = []
        y0, y1 = int(dy * factor), max(int(dy * factor) + 1, int((dy + 1) * factor))
        for dx in range(target):
            x0, x1 = int(dx * factor), max(int(dx * factor) + 1, int((dx + 1) * factor))
            total = [0, 0, 0, 0]
            count = 0
            for yy in range(y0, min(y1, source)):
                for xx in range(x0, min(x1, source)):
                    pixel = pixels[yy][xx]
                    for channel in range(4):
                        total[channel] += pixel[channel]
                    count += 1
            row.append(tuple(int(round(value / count)) for value in total))
        result.append(row)
    return result


def chunk(tag, data):
    return (struct.pack(">I", len(data)) + tag + data +
            struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF))


def png_bytes(pixels):
    height, width = len(pixels), len(pixels[0])
    scanlines = bytearray()
    for row in pixels:
        scanlines.append(0)
        for pixel in row:
            scanlines.extend(bytes((pixel[0], pixel[1], pixel[2], pixel[3])))
    header = struct.pack(">IIBBBBB", width, height, 8, 6, 0, 0, 0)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", header) +
            chunk(b"IDAT", zlib.compress(bytes(scanlines), 9)) +
            chunk(b"IEND", b""))


def write_ico(pngs, sizes):
    """PNG 内嵌 ICO（Windows Vista 及以上支持）。"""
    header = struct.pack("<HHH", 0, 1, len(sizes))
    offset = 6 + 16 * len(sizes)
    entries, blobs = [], []
    for size in sizes:
        data = pngs[size]
        encoded = 0 if size >= 256 else size
        entries.append(struct.pack("<BBBBHHII", encoded, encoded, 0, 0,
                                   1, 32, len(data), offset))
        blobs.append(data)
        offset += len(data)
    (OUT / "app.ico").write_bytes(header + b"".join(entries) + b"".join(blobs))


def write_icns(pngs):
    """PNG 条目型 ICNS（macOS 10.7 及以上支持）。"""
    mapping = ((b"ic07", 128), (b"ic08", 256), (b"ic09", 512))
    parts = []
    for tag, size in mapping:
        data = pngs[size]
        parts.append(tag + struct.pack(">I", 8 + len(data)) + data)
    body = b"".join(parts)
    (OUT / "app.icns").write_bytes(b"icns" + struct.pack(">I", 8 + len(body)) + body)


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    base = render(BASE_SIZE)
    pngs = {}
    for size in SIZES:
        pixels = base if size == BASE_SIZE else downsample(base, size)
        data = png_bytes(pixels)
        pngs[size] = data
        (OUT / ("app_%d.png" % size)).write_bytes(data)

    (OUT / "app.png").write_bytes(pngs[512])
    write_ico(pngs, [16, 32, 48, 64, 128, 256])
    write_icns(pngs)

    ico = (OUT / "app.ico").read_bytes()
    icns = (OUT / "app.icns").read_bytes()
    assert ico[:4] == b"\x00\x00\x01\x00", "ICO 头异常"
    assert icns[:4] == b"icns", "ICNS 头异常"
    assert pngs[512][:8] == b"\x89PNG\r\n\x1a\n", "PNG 头异常"
    print("OK  app.png=%d B  app.ico=%d B (%d 尺寸)  app.icns=%d B" %
          (len(pngs[512]), len(ico), 6, len(icns)))
    for path in sorted(OUT.glob("app*")):
        print("   ", path.name, path.stat().st_size, "B")


if __name__ == "__main__":
    main()
