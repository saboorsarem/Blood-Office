#!/usr/bin/env python3
"""Build the Blood Office Windows icon and resource file.

Steps:
  1. Generate assets/icon/blood-office.ico from assets/icon/blood-office.png
     (32-bit BMP entries for 16-128 px, PNG-compressed 256 px entry).
  2. Compile assets/icon/blood-office.rc into assets/icon/blood-office.res.lib
     with llvm-rc. Blood passes it to lld-link as a resource file, embedding the
     icon in blood-office.exe (Blood itself adds the VERSIONINFO resource from
     package.blood).
  3. With --web, also generate the favicons, PWA icons, and Open Graph card
     used by the GitHub Pages site in docs/.

Usage:
    python scripts/build_icon_res.py          # ICO + resource file
    python scripts/build_icon_res.py --web    # ICO + resource file + web assets
"""

from __future__ import annotations

import argparse
import io
import os
import shutil
import struct
import subprocess
import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parent.parent
ICON_DIR = ROOT / "assets" / "icon"
SOURCE_PNG = ICON_DIR / "blood-office.png"
ICO_PATH = ICON_DIR / "blood-office.ico"
RC_PATH = ICON_DIR / "blood-office.rc"
RES_PATH = ICON_DIR / "blood-office.res.lib"
WEB_DIR = ROOT / "docs" / "assets"

ICO_SIZES = [16, 20, 24, 32, 40, 48, 64, 128, 256]


def find_llvm_tool(name: str) -> Path:
    candidates: list[Path] = []
    env_dir = os.environ.get("BLOOD_LLVM_DIR")
    if env_dir:
        candidates.append(Path(env_dir))
    which = shutil.which(name)
    if which:
        candidates.append(Path(which).resolve().parent)
    candidates.extend([
        Path(r"C:\Program Files\LLVM\bin"),
        Path(r"C:\Program Files (x86)\LLVM\bin"),
        Path(os.environ.get("USERPROFILE", "")) / "scoop" / "apps" / "llvm" / "current" / "bin",
    ])
    home = Path(os.environ.get("USERPROFILE", ""))
    import glob

    for pattern in [
        str(home / ".*" / "work" / "llvm" / "*" / "bin"),
        str(home / ".local" / "llvm" / "*" / "bin"),
        str(home / "llvm" / "*" / "bin"),
        r"C:\Program Files\Microsoft Visual Studio\*\*\VC\Tools\Llvm\x64\bin",
    ]:
        candidates.extend(Path(p) for p in sorted(glob.glob(pattern), reverse=True))
    for directory in candidates:
        exe = directory / (name + ".exe")
        if exe.is_file():
            return exe
    raise SystemExit(f"{name}.exe not found. Set BLOOD_LLVM_DIR or add LLVM bin to PATH.")


def png_bytes(image: Image.Image) -> bytes:
    buffer = io.BytesIO()
    image.save(buffer, format="PNG", optimize=True)
    return buffer.getvalue()


def bmp_icon_entry(image: Image.Image, size: int) -> bytes:
    """32-bit BGRA DIB (XOR bitmap + 1-bit AND mask) in ICO layout."""
    rgba = image.convert("RGBA")
    header = struct.pack(
        "<IIIHHIIIIII",
        40,  # biSize
        size,  # biWidth
        size * 2,  # biHeight (XOR + AND)
        1,  # biPlanes
        32,  # biBitCount
        0,  # BI_RGB
        size * size * 4,  # biSizeImage
        0,
        0,
        0,
        0,
    )
    pixels = rgba.load()
    xor_rows = bytearray()
    for y in range(size - 1, -1, -1):
        row = bytearray()
        for x in range(size):
            r, g, b, a = pixels[x, y]
            row += bytes((b, g, r, a))
        xor_rows += row
    and_stride = ((size + 31) // 32) * 4
    and_mask = bytearray()
    for y in range(size - 1, -1, -1):
        row = bytearray(and_stride)
        for x in range(size):
            if pixels[x, y][3] == 0:
                row[x // 8] |= 1 << (7 - (x % 8))
        and_mask += row
    return header + bytes(xor_rows) + bytes(and_mask)


def build_ico(source: Image.Image, out_path: Path) -> None:
    entries: list[tuple[int, int, bytes]] = []
    for size in ICO_SIZES:
        resized = source.resize((size, size), Image.LANCZOS)
        data = png_bytes(resized) if size >= 256 else bmp_icon_entry(resized, size)
        entries.append((size, 32, data))
    header = struct.pack("<HHH", 0, 1, len(entries))
    offset = 6 + 16 * len(entries)
    directory = bytearray()
    blob = bytearray()
    for size, bpp, data in entries:
        directory += struct.pack(
            "<BBBBHHII",
            0 if size >= 256 else size,
            0 if size >= 256 else size,
            0,
            0,
            1,
            bpp,
            len(data),
            offset,
        )
        blob += data
        offset += len(data)
    out_path.write_bytes(header + bytes(directory) + bytes(blob))


def build_res() -> None:
    """Compile the .rc into a COFF resource file.

    Blood appends ".lib" to every `libs` entry, so the resource is written as
    blood-office.res.lib; lld-link detects resource files by content and merges
    the icon into the executable's resource directory.
    """
    rc = find_llvm_tool("llvm-rc")
    result = subprocess.run(
        [str(rc), "/fo", RES_PATH.name, RC_PATH.name],
        cwd=str(ICON_DIR),
        capture_output=True,
        text=True,
    )
    if result.returncode != 0:
        sys.stderr.write(result.stdout + "\n" + result.stderr + "\n")
        raise SystemExit(result.returncode)


def load_font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = [
        r"C:\Windows\Fonts\segoeuib.ttf" if bold else r"C:\Windows\Fonts\segoeui.ttf",
        "/System/Library/Fonts/Supplemental/Arial Bold.ttf" if bold else "/System/Library/Fonts/Supplemental/Arial.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf" if bold else "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    ]
    for candidate in candidates:
        if Path(candidate).is_file():
            return ImageFont.truetype(candidate, size)
    return ImageFont.load_default()


def build_web(source: Image.Image) -> None:
    WEB_DIR.mkdir(parents=True, exist_ok=True)
    # Site icons (keep transparency; convert RGBA -> P mode only where safe, so stay RGBA)
    source.resize((64, 64), Image.LANCZOS).save(WEB_DIR / "icon-64.png", optimize=True)
    source.resize((192, 192), Image.LANCZOS).save(WEB_DIR / "icon-192.png", optimize=True)
    source.resize((512, 512), Image.LANCZOS).save(WEB_DIR / "icon-512.png", optimize=True)
    # Apple touch icons must be opaque; place the rounded icon on the app's dark background.
    touch = Image.new("RGBA", (180, 180), (16, 16, 24, 255))
    touch.alpha_composite(source.resize((180, 180), Image.LANCZOS))
    touch.convert("RGB").save(WEB_DIR / "apple-touch-icon.png", optimize=True)
    shutil.copyfile(ICO_PATH, ROOT / "docs" / "favicon.ico")

    # Open Graph card (1200x630)
    width, height = 1200, 630
    card = Image.new("RGB", (width, height), (16, 16, 24))
    pixels = card.load()
    for y in range(height):
        for x in range(width):
            # radial accent glow from top-right over a deep navy base
            dx = (x - 980) / 620.0
            dy = (y - 40) / 420.0
            glow = max(0.0, 1.0 - (dx * dx + dy * dy))
            dx2 = (x - 120) / 520.0
            dy2 = (y - 560) / 360.0
            glow2 = max(0.0, 1.0 - (dx2 * dx2 + dy2 * dy2))
            r = int(16 + 150 * glow * 0.85 + 20 * glow2)
            g = int(16 + 18 * glow + 44 * glow2)
            b = int(24 + 30 * glow + 80 * glow2)
            pixels[x, y] = (min(r, 255), min(g, 255), min(b, 255))
    draw = ImageDraw.Draw(card)
    icon = source.resize((232, 232), Image.LANCZOS)
    card.paste(icon, (84, 96), icon)
    title_font = load_font(92, bold=True)
    sub_font = load_font(34)
    tag_font = load_font(24, bold=True)
    draw.text((360, 140), "Blood Office", font=title_font, fill=(243, 244, 248))
    draw.text((362, 258), "Writer · Calc · Slides", font=sub_font, fill=(255, 143, 155))
    draw.text((362, 318), "Native desktop office suite written in Blood.", font=sub_font, fill=(163, 170, 192))
    draw.text((362, 372), "DOCX · XLSX · PPTX · PDF · CSV · Markdown", font=sub_font, fill=(163, 170, 192))
    draw.text((86, 540), "BLOOD 0.0.28  ·  NO ELECTRON  ·  NO BROWSER ENGINE  ·  MIT", font=tag_font, fill=(125, 132, 153))
    card.save(WEB_DIR / "og-card.png", optimize=True)


def main() -> int:
    parser = argparse.ArgumentParser(description="Build Blood Office icon resources.")
    parser.add_argument("--web", action="store_true", help="also regenerate docs web icons and the OG card")
    args = parser.parse_args()
    source = Image.open(SOURCE_PNG).convert("RGBA")
    build_ico(source, ICO_PATH)
    print(f"ICO  {ICO_PATH.relative_to(ROOT)} ({ICO_PATH.stat().st_size // 1024} KB)")
    build_res()
    print(f"RES  {RES_PATH.relative_to(ROOT)} ({RES_PATH.stat().st_size // 1024} KB)")
    if args.web:
        build_web(source)
        print(f"WEB  {WEB_DIR.relative_to(ROOT)} (icons + og-card.png)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
