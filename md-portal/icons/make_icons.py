"""Draws the portal's icon at each size the file windows use, as portal-16.png and so on,
and portal.ico, which holds them all, for the Windows desktop shortcut.

Run from anywhere with the project's Python: python make_icons.py
Only the standard library is used, so there is nothing to install.
"""
import struct
import zlib
from pathlib import Path

HERE = Path(__file__).resolve().parent
BLUE = (10, 90, 168)      # --accent in ui/style.css
WHITE = (255, 255, 255)
FOLD = (190, 212, 236)
LINES = (10, 90, 168)
SIZES = (16, 24, 32, 48, 64, 256)
SAMPLES = 4               # Samples per pixel side, to smooth the edges.


def inside_rounded(x, y, left, top, right, bottom, radius):
    if not (left <= x <= right and top <= y <= bottom):
        return False
    cx = min(max(x, left + radius), right - radius)
    cy = min(max(y, top + radius), bottom - radius)
    return (x - cx) ** 2 + (y - cy) ** 2 <= radius ** 2


def colour_at(x, y):
    """The colour at a point of a 1-by-1 icon, or None where it is see-through."""
    if not inside_rounded(x, y, 0.02, 0.02, 0.98, 0.98, 0.2):
        return None
    left, top, right, bottom, fold = 0.26, 0.16, 0.74, 0.84, 0.16
    if left <= x <= right and top <= y <= bottom:
        corner = x - (right - fold) > y - top  # Above the fold's diagonal.
        if x > right - fold and y < top + fold:
            return BLUE if corner else FOLD
        for line_top, line_right in ((0.42, 0.64), (0.54, 0.64), (0.66, 0.56)):
            if left + 0.1 <= x <= line_right and line_top <= y <= line_top + 0.05:
                return LINES
        return WHITE
    return BLUE


def draw(size):
    rows = []
    for py in range(size):
        row = bytearray([0])  # PNG filter: none
        for px in range(size):
            total, count = [0, 0, 0], 0
            for sy in range(SAMPLES):
                for sx in range(SAMPLES):
                    colour = colour_at((px + (sx + 0.5) / SAMPLES) / size, (py + (sy + 0.5) / SAMPLES) / size)
                    if colour:
                        count += 1
                        total = [t + c for t, c in zip(total, colour)]
            alpha = round(255 * count / SAMPLES ** 2)
            row += bytes([round(t / count) for t in total] + [alpha]) if count else bytes(4)
        rows.append(bytes(row))
    return png(size, b''.join(rows))


def png(size, pixels):
    def chunk(kind, data):
        return struct.pack('>I', len(data)) + kind + data + struct.pack('>I', zlib.crc32(kind + data))
    header = struct.pack('>IIBBBBB', size, size, 8, 6, 0, 0, 0)  # 8-bit RGBA
    return b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', header) + chunk(b'IDAT', zlib.compress(pixels, 9)) + chunk(b'IEND', b'')


def ico(images):
    """A Windows icon file holding each PNG as it is, which Windows Vista and later read."""
    header = struct.pack('<HHH', 0, 1, len(images))
    offset = len(header) + 16 * len(images)
    entries, data = b'', b''
    for size, image in images:
        side = 0 if size >= 256 else size  # 0 means 256 pixels.
        entries += struct.pack('<BBBBHHII', side, side, 0, 0, 1, 32, len(image), offset + len(data))
        data += image
    return header + entries + data


if __name__ == '__main__':
    images = []
    for size in SIZES:
        images.append((size, draw(size)))
        (HERE / f'portal-{size}.png').write_bytes(images[-1][1])
        print(f'portal-{size}.png')
    (HERE / 'portal.ico').write_bytes(ico(images))
    print('portal.ico')
