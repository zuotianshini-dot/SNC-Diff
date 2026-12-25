"""公司品牌资源与名称。"""

from __future__ import annotations

import sys
from pathlib import Path

COMPANY_NAME = "SNC 星际导控"
COMPANY_NAME_EN = "Space Navigation and Control"
PRODUCT_NAME = "SNC Diff"
BRAND_BLUE = "#035FA5"  # RGB(3, 95, 165)
BRAND_BLUE_RGB = (3, 95, 165)


def _candidate_dirs() -> list[Path]:
    here = Path(__file__).resolve().parent
    dirs = [
        here / "resources",
        here.parents[2] / "assets",
        Path.cwd() / "assets",
    ]
    if getattr(sys, "frozen", False):
        meipass = Path(getattr(sys, "_MEIPASS", Path(sys.executable).parent))
        dirs = [
            meipass / "assets",
            meipass / "snc_diff" / "resources",
            meipass / "resources",
            Path(sys.executable).resolve().parent / "assets",
            *dirs,
        ]
    unique: list[Path] = []
    for item in dirs:
        if item not in unique:
            unique.append(item)
    return unique


def find_asset(filename: str) -> Path | None:
    for folder in _candidate_dirs():
        path = folder / filename
        if path.exists():
            return path
    return None


def logo_path() -> Path | None:
    return find_asset("snc-logo.png")


def icon_path() -> Path | None:
    return find_asset("icon.ico") or find_asset("icon.png")
