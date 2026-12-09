from __future__ import annotations
import re
import unicodedata

def safe_identifier(value: str, fallback: str = "dataset") -> str:
    """Return a predictable SQL-safe identifier. Not intended as a security boundary."""
    value = unicodedata.normalize("NFKD", str(value)).encode("ascii", "ignore").decode("ascii")
    value = re.sub(r"[^A-Za-z0-9_]+", "_", value).strip("_").lower()
    if not value:
        value = fallback
    if value[0].isdigit():
        value = f"t_{value}"
    return value[:60]


def unique_name(candidate: str, existing: set[str]) -> str:
    base = candidate
    index = 2
    while candidate.casefold() in {x.casefold() for x in existing}:
        candidate = f"{base}_{index}"
        index += 1
    return candidate
