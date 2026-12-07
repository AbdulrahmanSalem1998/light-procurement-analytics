"""Sector branding for the Excel reports: official Mofarreh Group sector colours and logos.

Each sector has its own palette (Offset & Digital colour guide) and its own logo
(assets/logos/*.png, transparent background). ``dark`` is used for table headers and
dark cards, ``primary`` for the accent bar, ``tint`` for light fills.
"""
from __future__ import annotations

from pathlib import Path

LOGO_DIR = Path(__file__).resolve().parent.parent / "assets" / "logos"

_CORPORATE = dict(name="Corporate", dark="243322", primary="C57E1F", tint="EEF1EE",
                  grey="6E706E", logo="corporate.png",
                  banner="243322", accent="C57E1F", tab="243322", swatch="243322")
SECTOR_THEMES = {
    "corporate": _CORPORATE,
    "e&c sector": dict(name="E&C Sector", dark="1A4449", primary="61A89C", tint="EFF7F6",
                       grey="6E706E", logo="ec.png",
                       banner="1A4449", accent="61A89C", tab="61A89C", swatch="61A89C"),
    "industrial sector": dict(name="Industrial Sector", dark="0D1F37", primary="DC8436", tint="FAF4E8",
                              grey="6E706E", logo="industrial.png",
                              banner="0D1F37", accent="DC8436", tab="F0DEB8", swatch="C57E1F"),
    "supporting services sector": dict(name="Supporting Services Sector", dark="8E1717", primary="D8403F",
                                       tint="F4F4F4", grey="6E706E", logo="supporting.png",
                                       banner="1D1717", accent="8E1717", tab="8E1717", swatch="8E1717"),
    "real estate sector": dict(name="Real Estate Sector", dark="00303F", primary="6DAABF", tint="E8F5F9",
                               grey="6E706E", logo="realestate.png",
                               banner="00303F", accent="6DAABF", tab="B4E1ED", swatch="6DAABF"),
}


def sector_theme(sector) -> dict:
    """Theme of a sector name (case-insensitive); the Group / Corporate theme if unknown."""
    return SECTOR_THEMES.get(str(sector).strip().lower(), _CORPORATE)


def theme_by_dark(hex_color) -> dict:
    """Theme whose dark colour equals hex_color (reports pass the colour around)."""
    h = str(hex_color).strip().lstrip("#").upper()
    for t in SECTOR_THEMES.values():
        if t["dark"] == h:
            return t
    return _CORPORATE


def logo_file(theme: dict, dark_bg: bool = False) -> str | None:
    """Logo path; dark_bg=True gives the reversed version for dark banners."""
    name = theme["logo"]
    if dark_bg:
        name = name.replace(".png", "_dark.png")
    p = LOGO_DIR / name
    return str(p) if p.exists() else None
