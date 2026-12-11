"""Сборка корректного многоразмерного .ico (BMP-кадры + AND-маска).

Запуск: python assets/make_icon.py

После пересборки иконку для ярлыка нужно положить туда, откуда её сможет
прочитать Проводник, — например, C:\\Users\\Public\\gsp-bot.ico (см. README).
"""
import struct
from pathlib import Path

from PIL import Image

BASE = Path(__file__).resolve().parent
SOURCE = BASE / "bot.png"
TARGET = BASE / "gsp-bot.ico"
SIZES = [16, 24, 32, 48, 64, 128, 256]


def make_frame(image: Image.Image) -> bytes:
    width, height = image.size
    pixels = image.load()
    xor = bytearray()
    for y in range(height - 1, -1, -1):
        for x in range(width):
            r, g, b, a = pixels[x, y]
            xor += bytes((b, g, r, a))

    mask_row = ((width + 31) // 32) * 4
    mask = bytearray(mask_row * height)
    for y in range(height):
        row = height - 1 - y
        for x in range(width):
            if pixels[x, y][3] < 128:
                mask[row * mask_row + x // 8] |= 1 << (7 - (x % 8))

    header = struct.pack("<IiiHHIIiiII", 40, width, height * 2, 1, 32, 0, width * height * 4, 0, 0, 0, 0)
    return header + bytes(xor) + bytes(mask)


def main() -> None:
    source = Image.open(SOURCE).convert("RGBA")
    frames = [make_frame(source.resize((size, size), Image.LANCZOS)) for size in SIZES]

    offset = 6 + 16 * len(SIZES)
    entries = bytearray()
    for size, frame in zip(SIZES, frames):
        entries += struct.pack("<BBBBHHII", size % 256, size % 256, 0, 0, 1, 32, len(frame), offset)
        offset += len(frame)

    TARGET.write_bytes(struct.pack("<HHH", 0, 1, len(SIZES)) + bytes(entries) + b"".join(frames))
    print("saved", TARGET, TARGET.stat().st_size, "bytes")


if __name__ == "__main__":
    main()
