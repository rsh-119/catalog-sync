"""Unit handling: convert pack sizes to a common base so they can be compared.

weight -> grams, volume -> millilitres, count -> number of pieces/bundles/punnets.
"""
from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Optional

_UNITS = {
    # weight
    "kg": ("weight", 1000.0), "kgs": ("weight", 1000.0), "kilo": ("weight", 1000.0),
    "g": ("weight", 1.0), "gm": ("weight", 1.0), "gms": ("weight", 1.0),
    "gram": ("weight", 1.0), "grams": ("weight", 1.0),
    # volume
    "l": ("volume", 1000.0), "ltr": ("volume", 1000.0), "litre": ("volume", 1000.0),
    "liter": ("volume", 1000.0), "ml": ("volume", 1.0),
    # count
    "piece": ("count", 1.0), "pieces": ("count", 1.0), "pc": ("count", 1.0),
    "pcs": ("count", 1.0), "nos": ("count", 1.0), "no": ("count", 1.0),
    "bundle": ("count", 1.0), "bunch": ("count", 1.0), "punnet": ("count", 1.0),
    "packet": ("count", 1.0), "pack": ("count", 1.0), "dozen": ("count", 12.0),
}

_RANGE = re.compile(r"(\d+(?:\.\d+)?)\s*(?:-|to)\s*(\d+(?:\.\d+)?)\s*(kg|gm|g|gms)\b", re.I)
_SINGLE = re.compile(r"(\d+(?:\.\d+)?)\s*(kg|gm|g|gms)\b", re.I)


@dataclass(frozen=True)
class Quantity:
    family: str          # weight | volume | count
    base: float          # grams / ml / pieces
    label: str           # original unit word, lower-case

    def __str__(self) -> str:
        if self.family == "weight":
            return f"{self.base:g} g"
        if self.family == "volume":
            return f"{self.base:g} ml"
        return f"{self.base:g} {self.label}"


def parse_unit(unit: object) -> Optional[tuple[str, float, str]]:
    if unit is None:
        return None
    u = str(unit).strip().lower().rstrip(".")
    if u in _UNITS:
        fam, factor = _UNITS[u]
        return fam, factor, u
    # tolerate sloppy cells such as "250gm" in the unit column
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*([a-z]+)", u)
    if m and m.group(2) in _UNITS:
        fam, factor = _UNITS[m.group(2)]
        return fam, factor * float(m.group(1)), m.group(2)
    return None


def to_quantity(amount: Optional[float], unit: object) -> Optional[Quantity]:
    parsed = parse_unit(unit)
    if parsed is None or amount is None:
        return None
    fam, factor, label = parsed
    return Quantity(fam, float(amount) * factor, label)


def estimated_weight(text: object) -> Optional[float]:
    """Grams implied by a description such as '950 - 1050 gm' or '1 kg'."""
    if not text:
        return None
    s = str(text)
    m = _RANGE.search(s)
    if m:
        lo, hi, unit = float(m.group(1)), float(m.group(2)), m.group(3).lower()
        f = 1000.0 if unit == "kg" else 1.0
        return (lo + hi) / 2 * f
    m = _SINGLE.search(s)
    if m:
        f = 1000.0 if m.group(2).lower() == "kg" else 1.0
        return float(m.group(1)) * f
    return None


def same_size(a: float, b: float, tol: float) -> bool:
    return b > 0 and abs(a - b) / b <= tol
