import configparser
from pathlib import Path

_LOCALE_DIR = Path(__file__).resolve().parent / "locale"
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
