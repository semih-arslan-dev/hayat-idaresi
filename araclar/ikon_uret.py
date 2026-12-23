# -*- coding: utf-8 -*-
"""hayat.ico dosyasini uretir (lacivert zemin + takvim yapragi + onay isareti). Calistirma: python araclar/ikon_uret.py"""
import os
import struct
import zlib

GREEN = (31, 78, 140)
DARK = (15, 118, 110)
PAPER = (255, 255, 255)
RING = (226, 232, 240)
CHECK = (31, 78, 140)


def rrect(x, y, x0, y0, x1, y1, r):
    if x < x0 or x > x1 or y < y0 or y > y1:
        return False
    cx = min(max(x, x0 + r), x1 - r)
    cy = min(max(y, y0 + r), y1 - r)
    return (x - cx) ** 2 + (y - cy) ** 2 <= r * r


def seg(x, y, ax, ay, bx, by, w):
    dx, dy = bx - ax, by - ay
    t = max(0.0, min(1.0, ((x - ax) * dx + (y - ay) * dy) / (dx * dx + dy * dy)))
    px, py = ax + t * dx, ay + t * dy
    return (x - px) ** 2 + (y - py) ** 2 <= w * w


def color(x, y):
    # takvim halkalari
    for cx in (0.36, 0.64):
        if rrect(x, y, cx - 0.045, 0.14, cx + 0.045, 0.32, 0.04):
            return RING
    if rrect(x, y, 0.20, 0.22, 0.80, 0.84, 0.07):
        if y < 0.38:
            return DARK
        if seg(x, y, 0.35, 0.60, 0.46, 0.71, 0.05) or seg(x, y, 0.46, 0.71, 0.67, 0.48, 0.05):
            return CHECK
        return PAPER
    if rrect(x, y, 0.06, 0.06, 0.94, 0.94, 0.20):
        return GREEN
    return None


def render(n, ss=4):
    rows = []
    for py in range(n):
        row = bytearray()
        for px in range(n):
            acc = [0, 0, 0, 0]
            for sy in range(ss):
                for sx in range(ss):
                    c = color((px + (sx + .5) / ss) / n, (py + (sy + .5) / ss) / n)
                    if c:
                        acc[0] += c[0]; acc[1] += c[1]; acc[2] += c[2]; acc[3] += 1
            k = ss * ss
            if acc[3]:
                row += bytes((acc[0] // acc[3], acc[1] // acc[3], acc[2] // acc[3], 255 * acc[3] // k))
            else:
                row += b"\0\0\0\0"
        rows.append(bytes(row))
    return rows


def png(n, rows):
    def chunk(t, d):
        return struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d) & 0xFFFFFFFF)
    raw = b"".join(b"\0" + r for r in rows)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", n, n, 8, 6, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw, 9)) + chunk(b"IEND", b""))


def main():
    sizes = [16, 24, 32, 48, 64, 256]
    imgs = [png(n, render(n, 4 if n < 128 else 2)) for n in sizes]
    head = struct.pack("<HHH", 0, 1, len(sizes))
    off = 6 + 16 * len(sizes)
    ent = b""
    for n, d in zip(sizes, imgs):
        ent += struct.pack("<BBBBHHII", n % 256, n % 256, 0, 0, 1, 32, len(d), off)
        off += len(d)
    base = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    with open(os.path.join(base, "hayat.ico"), "wb") as f:
        f.write(head + ent + b"".join(imgs))
    with open(os.path.join(base, "araclar", "onizleme.png"), "wb") as f:
        f.write(imgs[-1])
    print("tamam")


if __name__ == "__main__":
    main()
