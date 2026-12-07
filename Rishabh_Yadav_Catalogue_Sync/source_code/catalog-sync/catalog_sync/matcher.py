"""Two-stage product matcher.

Stage 1 - product family: score every catalogue product (parent name) against
the farmer's product name using IDF-weighted concept coverage plus per-word
fuzzy matching. Rare, distinctive words ("capsicum", "papaya") count for much
more than common ones ("leaf", "green"), so "Mint Leaves" is not pulled onto
"Rosemary Leaves" just because both say "leaves".

Stage 2 - variant: inside the chosen family, pick the child row whose pack
size equals the farmer's pack size (0.25 kg -> the 250 g variant), using unit
conversion and, for items sold per piece, the approximate weight in the
variant name ("950 - 1050 gm").

Any doubt at either stage produces a REVIEW decision instead of an update.
"""
from __future__ import annotations

import math
from dataclasses import dataclass, field
from typing import Optional

from rapidfuzz import fuzz

from .text import Vocabulary
from .units import Quantity, estimated_weight, parse_unit, same_size, to_quantity


@dataclass
class CatalogueRow:
    row: int                    # Excel row number (product_id is not unique)
    name: str
    variant: str
    item_code: object
    sale: Optional[float]
    mrp: Optional[float]
    stock: Optional[float]
    pack: Optional[Quantity]
    est_weight: Optional[float]

    @property
    def label(self) -> str:
        v = (self.variant or "").strip(" -")
        return f"{self.name.strip()}" + (f" [{v}]" if v else "")

    @property
    def size_text(self) -> str:
        if self.pack is None:
            return "unknown size"
        s = str(self.pack)
        if self.pack.family == "count" and self.est_weight:
            s += f" (~{self.est_weight:g} g)"
        return s


@dataclass
class Family:
    key: str
    name: str
    tokens: list[tuple[str, str]]
    rows: list[CatalogueRow] = field(default_factory=list)


@dataclass
class Candidate:
    family: Family
    score: float
    matched: list[str]
    rejected_reason: str = ""


@dataclass
class MatchResult:
    status: str                         # MATCH | REVIEW | UNMATCHED
    reason: str
    row: Optional[CatalogueRow] = None
    score: float = 0.0
    candidates: list[Candidate] = field(default_factory=list)
    size_ok: bool = False


class Matcher:
    def __init__(self, rows: list[CatalogueRow], vocab: Vocabulary, cfg: dict):
        self.vocab = vocab
        self.cfg = cfg
        self.families: dict[str, Family] = {}
        for r in rows:
            key = vocab.family_key(r.name)
            if not key:
                continue
            fam = self.families.get(key)
            if fam is None:
                fam = self.families[key] = Family(key, r.name.strip(), vocab.tokens(r.name))
            fam.rows.append(r)
        n = len(self.families)
        df: dict[str, int] = {}
        for fam in self.families.values():
            for canon, _ in fam.tokens:
                df[canon] = df.get(canon, 0) + 1
        self._idf = {t: math.log((n + 1) / (c + 1)) + 1 for t, c in df.items()}
        self._idf_unseen = math.log(n + 1) + 1
        self.by_item_code: dict[str, list[CatalogueRow]] = {}
        for r in rows:
            if r.item_code not in (None, ""):
                self.by_item_code.setdefault(str(r.item_code).strip(), []).append(r)

    # ------------------------------------------------------------------ scoring
    def idf(self, tok: str) -> float:
        return self._idf.get(tok, self._idf_unseen)

    def _credit(self, tok: tuple[str, str], others: list[tuple[str, str]]) -> float:
        canon, surface = tok
        best = 0.0
        thr = self.cfg["fuzzy_token_ratio"]
        for o_canon, o_surface in others:
            if canon == o_canon:
                return 1.0 if surface == o_surface else 0.95
            if len(canon) >= 4 and len(o_canon) >= 4:
                r = fuzz.ratio(canon, o_canon)
                if r >= thr:
                    best = max(best, 0.9 * r / 100)
        return best

    def score(self, query: list[tuple[str, str]], fam: Family) -> tuple[float, list[str]]:
        if not query or not fam.tokens:
            return 0.0, []
        num = den = 0.0
        matched = []
        for tok in query:
            w = self.idf(tok[0])
            c = self._credit(tok, fam.tokens)
            num += w * c
            den += w
            if c:
                matched.append(tok[1])
        forward = num / den
        num = den = 0.0
        for tok in fam.tokens:
            w = self.idf(tok[0])
            num += w * self._credit(tok, query)
            den += w
        reverse = num / den
        return 0.7 * forward + 0.3 * reverse, matched

    # ---------------------------------------------------------------- variants
    def compat(self, farmer_pack: Optional[Quantity], farmer_unit: object,
               row: CatalogueRow) -> str:
        """size_match | size_mismatch | incompatible | unknown"""
        f_unit = parse_unit(farmer_unit)
        if f_unit is None or row.pack is None:
            return "unknown"
        f_fam, v = f_unit[0], row.pack
        if f_fam != v.family:
            if f_fam == "weight" and v.family == "count":
                if farmer_pack and row.est_weight:
                    tol = self.cfg["estimated_weight_tolerance"]
                    return "size_match" if same_size(farmer_pack.base, row.est_weight, tol) else "size_mismatch"
                return "size_mismatch"
            if {f_fam, v.family} == {"weight", "volume"}:
                return "incompatible"           # e.g. vegetable vs a drink
            return "size_mismatch"
        if farmer_pack is None:
            return "unknown"
        return "size_match" if same_size(farmer_pack.base, v.base, self.cfg["pack_tolerance"]) else "size_mismatch"

    def choose_variant(self, fam: Family, farmer_pack, farmer_unit):
        """Returns (row | None, status, note). status: ok | review | reject."""
        verdicts = [(r, self.compat(farmer_pack, farmer_unit, r)) for r in fam.rows]
        sizes = ", ".join(f"{r.size_text}" for r in fam.rows)
        if all(v == "incompatible" for _, v in verdicts):
            return None, "reject", f"unit type differs ({parse_unit(farmer_unit)[0]} vs {fam.rows[0].pack.family})"
        exact = [r for r, v in verdicts if v == "size_match"]
        if len(exact) == 1:
            return exact[0], "ok", ""
        if len(exact) > 1:
            return None, "review", f"{len(exact)} catalogue rows have the same pack size ({sizes})"
        unknown = [r for r, v in verdicts if v == "unknown"]
        if len(fam.rows) == 1 and unknown:
            return fam.rows[0], "ok", "pack size could not be verified (missing size data)"
        want = str(farmer_pack) if farmer_pack else "unknown"
        return None, "review", f"no variant with farmer pack size {want}; catalogue has {sizes}"

    # ------------------------------------------------------------------- match
    def match(self, name: str, farmer_pack: Optional[Quantity], farmer_unit: object) -> MatchResult:
        cfg = self.cfg
        query = self.vocab.tokens(name)
        if not query:
            return MatchResult("UNMATCHED", "product name has no usable words")
        ranked = []
        for fam in self.families.values():
            s, matched = self.score(query, fam)
            if s > 0:
                ranked.append(Candidate(fam, s, matched))
        ranked.sort(key=lambda c: c.score, reverse=True)
        ranked = ranked[:8]

        viable: list[Candidate] = []
        rejected: list[Candidate] = []
        for cand in ranked:
            if cand.score < cfg["review_floor"]:
                continue
            row, status, note = self.choose_variant(cand.family, farmer_pack, farmer_unit)
            if status == "reject":
                cand.rejected_reason = note
                rejected.append(cand)
            else:
                viable.append(cand)
        shown, seen = [], set()
        for c in viable + rejected + ranked:      # unique, keep priority order
            if c.family.key not in seen:
                seen.add(c.family.key)
                shown.append(c)
        shown = shown[:3]

        if not viable:
            if rejected:
                c = rejected[0]
                return MatchResult("UNMATCHED", f"closest name '{c.family.name}' rejected: {c.rejected_reason}",
                                   score=c.score, candidates=shown)
            best = ranked[0].score if ranked else 0.0
            return MatchResult("UNMATCHED", "no catalogue product is similar enough", score=best,
                               candidates=ranked[:3])

        best = viable[0]
        runner = viable[1] if len(viable) > 1 else None
        row, status, note = self.choose_variant(best.family, farmer_pack, farmer_unit)

        if runner and best.score - runner.score < cfg["min_margin"]:
            return MatchResult("REVIEW", f"ambiguous: '{best.family.name}' ({best.score:.2f}) vs "
                               f"'{runner.family.name}' ({runner.score:.2f})",
                               score=best.score, candidates=shown)
        if best.score < cfg["auto_accept"]:
            return MatchResult("REVIEW", f"low-confidence name match with '{best.family.name}'",
                               row=row, score=best.score, candidates=shown, size_ok=status == "ok")
        if status != "ok":
            return MatchResult("REVIEW", f"product '{best.family.name}' found but {note}",
                               score=best.score, candidates=shown)
        return MatchResult("MATCH", note or "confident name and pack-size match", row=row,
                           score=best.score, candidates=shown, size_ok=True)
