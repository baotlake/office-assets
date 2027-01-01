"""Shared by the template generators: palette, fonts and languages."""
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "public" / "templates" / "v1"
LANGS = ("en", "zh")

INK = "1F2937"
MUTED = "6B7280"
LINE = "D9DEE7"
SOFT = "F4F6FA"
WHITE = "FFFFFF"
NAVY = "17324D"
BLUE = "2F6FED"
TEAL = "0F8B8D"
AMBER = "E9A23B"
CORAL = "E4572E"

LATIN = "Arial"
CJK = "Microsoft YaHei"


def font_name(lang: str) -> str:
    return CJK if lang == "zh" else LATIN


def pick(lang: str, en, zh):
    return zh if lang == "zh" else en
