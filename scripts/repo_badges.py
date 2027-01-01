#!/usr/bin/env python3
"""Render repository-owned README badges as flat SVG files.

Dynamic shields.io badges (release, downloads) call the GitHub API on every
request and intermittently fail with HTTP 520 errors, which GitHub's image
proxy then caches as broken images. This script renders the same flat badge
style locally into docs/assets/badges/ so the README always displays them.

Values are fetched from the GitHub REST API (GITHUB_TOKEN in CI, or the local
git credential helper). Existing SVGs are left untouched if the API call fails.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys
import urllib.error
import urllib.request
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape

REPO = "saboorsarem/Blood-Office"

COLORS = {
    "gray": "#555",
    "blue": "#007ec6",
    "site": "#2B6CB0",
    "blood": "#D62839",
    "orange": "#fe7d37",
    "stars": "#c9911f",
    "bloodso": "#dc1019",
}


def credential_token() -> str:
    token = os.environ.get("GITHUB_TOKEN") or os.environ.get("GH_TOKEN")
    if token:
        return token
    try:
        out = subprocess.check_output(
            ["git", "credential", "fill"],
            input=b"protocol=https\nhost=github.com\n\n",
            stderr=subprocess.DEVNULL,
        ).decode()
        for line in out.splitlines():
            if line.startswith("password="):
                return line.split("=", 1)[1]
    except (OSError, subprocess.CalledProcessError):
        pass
    return ""


def api_get(url: str, token: str) -> Any:
    headers = {"Accept": "application/vnd.github+json", "User-Agent": "blood-office-badges"}
    if token:
        headers["Authorization"] = f"Bearer {token}"
    req = urllib.request.Request(url, headers=headers)
    with urllib.request.urlopen(req, timeout=30) as resp:
        return json.load(resp)


def measure(text: str) -> int:
    """Approximate Verdana 11px text width like shields.io does."""
    try:
        from PIL import ImageFont

        for path in ("C:/Windows/Fonts/verdana.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"):
            if Path(path).exists():
                font = ImageFont.truetype(path, 11)
                return int(round(font.getlength(text)))
    except Exception:
        pass
    return int(round(len(text) * 6.2))


def compact_number(value: int) -> str:
    if value < 1000:
        return str(value)
    if value < 1_000_000:
        return f"{value / 1000:.1f}k".replace(".0k", "k")
    return f"{value / 1_000_000:.1f}m".replace(".0m", "m")


def badge_svg(label: str, message: str, color: str) -> str:
    label_w = measure(label) + 10
    msg_w = measure(message) + 10
    total = label_w + msg_w
    label_x = label_w * 5
    msg_x = (label_w + msg_w / 2) * 10
    label_len = measure(label) * 10
    msg_len = measure(message) * 10
    aria = escape(f"{label}: {message}")
    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{total}" height="20" role="img" aria-label="{aria}">'
        f"<title>{aria}</title>"
        f'<linearGradient id="s" x2="0" y2="100%"><stop offset="0" stop-color="#bbb" stop-opacity=".1"/>'
        f'<stop offset="1" stop-opacity=".1"/></linearGradient>'
        f'<clipPath id="r"><rect width="{total}" height="20" rx="3"/></clipPath>'
        f'<g clip-path="url(#r)"><rect width="{label_w}" height="20" fill="#555"/>'
        f'<rect x="{label_w}" width="{msg_w}" height="20" fill="{color}"/>'
        f'<rect width="{total}" height="20" fill="url(#s)"/></g>'
        f'<g fill="#fff" text-anchor="middle" font-family="Verdana,Geneva,DejaVu Sans,sans-serif" '
        f'text-rendering="geometricPrecision" font-size="110">'
        f'<text x="{label_x}" y="150" fill="#010101" fill-opacity=".3" transform="scale(.1)" textLength="{label_len}">{escape(label)}</text>'
        f'<text x="{label_x}" y="140" transform="scale(.1)" textLength="{label_len}">{escape(label)}</text>'
        f'<text x="{msg_x}" y="150" fill="#010101" fill-opacity=".3" transform="scale(.1)" textLength="{msg_len}">{escape(message)}</text>'
        f'<text x="{msg_x}" y="140" transform="scale(.1)" textLength="{msg_len}">{escape(message)}</text>'
        f"</g></svg>\n"
    )


def x_follow_svg(text: str) -> str:
    """Render a shields-style for-the-badge SVG with the X logo."""
    text_w = int(round(len(text) * 7.1))
    height = 28
    logo_w = 20
    pad = 10
    total = pad + logo_w + text_w + pad
    aria = escape(text.title())
    logo = (
        "M18.244 2.25h3.308l-7.227 8.26 8.502 11.24H16.17l-5.214-6.817L4.99 21.75H1.68"
        "l7.73-8.835L1.254 2.25H8.08l4.713 6.231zm-1.161 17.52h1.833L7.084 4.126H5.117z"
    )
    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{total}" height="{height}" role="img" aria-label="{aria}">'
        f"<title>{aria}</title>"
        f'<linearGradient id="s" x2="0" y2="100%"><stop offset="0" stop-color="#bbb" stop-opacity=".1"/>'
        f'<stop offset="1" stop-opacity=".1"/></linearGradient>'
        f'<clipPath id="r"><rect width="{total}" height="{height}" rx="4"/></clipPath>'
        f'<g clip-path="url(#r)"><rect width="{total}" height="{height}" fill="#000"/>'
        f'<rect width="{total}" height="{height}" fill="url(#s)"/></g>'
        f'<g fill="#fff" font-family="Verdana,Geneva,DejaVu Sans,sans-serif" font-size="110" '
        f'font-weight="700" letter-spacing="1.1" text-anchor="start">'
        f'<g transform="translate({pad} {(height - logo_w) / 2}) scale({logo_w / 24:.4f})"><path fill="#fff" d="{logo}"/></g>'
        f'<text x="{(pad + logo_w + 4) * 10}" y="190" transform="scale(.1)" textLength="{text_w * 10}">{escape(text)}</text>'
        f"</g></svg>\n"
    )


def toolchain_version() -> str:
    package = Path("package.blood")
    if package.exists():
        match = re.search(r'toolchain:\s*"([^"]+)"', package.read_text(encoding="utf-8"))
        if match:
            return match.group(1)
    return "0.0.30"


def package_version() -> str:
    package = Path("package.blood")
    if package.exists():
        match = re.search(r'^\s*version:\s*"([^"]+)"', package.read_text(encoding="utf-8"), re.M)
        if match:
            return match.group(1)
    return "0.0.0"


def latest_stable_release(repo: str, token: str) -> str:
    try:
        releases = api_get(f"https://api.github.com/repos/{repo}/releases?per_page=30", token)
        for rel in releases:
            if not rel.get("draft") and not rel.get("prerelease"):
                return rel["tag_name"]
    except Exception as exc:  # noqa: BLE001 - fall back to local version
        print(f"warning: release lookup failed ({exc}); using package version", file=sys.stderr)
    return "v" + package_version()


def star_count(repo: str, token: str) -> int | None:
    try:
        info = api_get(f"https://api.github.com/repos/{repo}", token)
        return int(info["stargazers_count"])
    except Exception as exc:  # noqa: BLE001 - keep previous badge if lookup fails
        print(f"warning: star count lookup failed ({exc}); keeping existing stars badge", file=sys.stderr)
        return None


def total_downloads(repo: str, token: str) -> int:
    total = 0
    url = f"https://api.github.com/repos/{repo}/releases?per_page=100"
    while url:
        req = urllib.request.Request(
            url,
            headers={
                "Accept": "application/vnd.github+json",
                "User-Agent": "blood-office-badges",
                **({"Authorization": f"Bearer {token}"} if token else {}),
            },
        )
        with urllib.request.urlopen(req, timeout=30) as resp:
            releases = json.load(resp)
            for rel in releases:
                total += sum(int(a.get("download_count", 0)) for a in rel.get("assets", []))
            link = resp.headers.get("Link", "")
            match = re.search(r'<([^>]+)>;\s*rel="next"', link)
            url = match.group(1) if match else ""
    return total


def write_if_changed(path: Path, content: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.exists() and path.read_text(encoding="utf-8") == content:
        print(f"unchanged {path}")
        return
    path.write_text(content, encoding="utf-8", newline="\n")
    print(f"wrote {path}")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--repo", default=REPO)
    parser.add_argument("--token", default=None)
    parser.add_argument("--out-dir", default="docs/assets/badges")
    args = parser.parse_args()

    token = args.token or credential_token()
    out_dir = Path(args.out_dir)

    release = latest_stable_release(args.repo, token)
    try:
        downloads = total_downloads(args.repo, token)
    except Exception as exc:  # noqa: BLE001 - keep previous badge if lookup fails
        print(f"warning: download lookup failed ({exc}); keeping existing downloads badge", file=sys.stderr)
        downloads = None

    write_if_changed(out_dir / "release.svg", badge_svg("release", release, COLORS["orange"]))
    stars = star_count(args.repo, token)
    if stars is not None:
        write_if_changed(out_dir / "stars.svg", badge_svg("stars", compact_number(stars), COLORS["stars"]))
    if downloads is not None:
        write_if_changed(out_dir / "downloads.svg", badge_svg("downloads", compact_number(downloads), COLORS["blue"]))
    write_if_changed(out_dir / "license.svg", badge_svg("license", "MIT", COLORS["blue"]))
    write_if_changed(out_dir / "blood.svg", badge_svg("Blood", toolchain_version(), COLORS["blood"]))
    write_if_changed(out_dir / "site.svg", badge_svg("site", "saboorsarem.com", COLORS["site"]))
    write_if_changed(out_dir / "bloodso.svg", badge_svg("featured on", "blood.so", COLORS["bloodso"]))
    write_if_changed(out_dir / "x-follow.svg", x_follow_svg("FOLLOW ME ON X"))
    write_if_changed(out_dir / "x-follow-us.svg", x_follow_svg("FOLLOW US ON X"))
    return 0


if __name__ == "__main__":
    sys.exit(main())
