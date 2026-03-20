import configparser
from pathlib import Path
import sys


def _resolve_locale_dir() -> Path:
    # In a PyInstaller one-file build, bundled data files are unpacked under _MEIPASS.
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        return Path(meipass) / "locale"
    return Path(__file__).resolve().parent / "locale"


_LOCALE_DIR = _resolve_locale_dir()
_strings: dict = {}


def load(lang: str) -> None:
    global _strings
    path = _LOCALE_DIR / f"{lang}.ini"
    if not path.exists():
        path = _LOCALE_DIR / "de.ini"
    config = configparser.ConfigParser(interpolation=None, delimiters=("=",))
    config.read(path, encoding="utf-8")
    _strings = dict(config["strings"]) if "strings" in config else {}


def t(key: str, **kwargs) -> str:
    raw = _strings.get(key, key)
    if kwargs:
        try:
            raw = raw.format(**kwargs)
        except (KeyError, ValueError):
            pass
    return raw.replace("\\n", "\n")
