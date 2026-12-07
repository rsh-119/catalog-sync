"""Text normalisation for product names.

Product names from farmers and from the catalogue differ in spelling, word
order, regional names (Palak vs Spinach), Hindi script, marketing suffixes
("- Natural", "(Day After Delivery)") and embedded sizes ("1 pc", "250gm").
Everything here turns a raw name into a set of comparable *concept tokens*.
"""
from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field

_DEVANAGARI = re.compile(r"[ऀ-ॿ]+")
_SIZE = re.compile(
    r"\b\d+(?:\.\d+)?\s*(?:-|to)?\s*\d*(?:\.\d+)?\s*"
    r"(?:kg|kgs|gm|gms|g|grams?|ml|ltr|l|pc|pcs|pieces?|nos)\b"
)
_NON_ALNUM = re.compile(r"[^a-z0-9]+")


def singular(word: str) -> str:
    """Very small English singulariser, enough for produce names."""
    if len(word) <= 3:
        return word
    if word.endswith("ies"):
        return word[:-3] + "y"
    if word.endswith("ves"):
        return word[:-3] + "f"          # leaves -> leaf
    if word.endswith("oes"):
        return word[:-2]                # tomatoes -> tomato
    if word.endswith("s") and not word.endswith("ss"):
        return word[:-1]
    return word


def clean(text: object) -> str:
    """Lower-case ASCII string with Hindi script, sizes and punctuation removed."""
    if text is None:
        return ""
    s = unicodedata.normalize("NFKC", str(text)).lower()
    s = _DEVANAGARI.sub(" ", s)
    s = _SIZE.sub(" ", s)
    s = _NON_ALNUM.sub(" ", s)
    return " ".join(s.split())


@dataclass
class Vocabulary:
    stopwords: set[str]
    # phrase (cleaned, singularised words joined by space) -> canonical token
    phrase_map: dict[str, str] = field(default_factory=dict)
    max_phrase_len: int = 1

    @classmethod
    def from_config(cls, cfg: dict) -> "Vocabulary":
        vocab = cls(stopwords={singular(str(w).lower()) for w in cfg.get("stopwords", []) if not isinstance(w, bool)})
        for group in cfg.get("synonyms", []):
            canonical = "_".join(singular(w) for w in clean(group[0]).split())
            for alias in group:
                words = [singular(w) for w in clean(alias).split()]
                vocab.phrase_map[" ".join(words)] = canonical
                vocab.max_phrase_len = max(vocab.max_phrase_len, len(words))
        return vocab

    def tokens(self, text: object) -> list[tuple[str, str]]:
        """Return (canonical, surface) pairs, stopwords removed, order kept.

        ``surface`` is the word as written; ``canonical`` is the synonym-group
        head. Keeping both lets the scorer reward an exact surface match
        (Palak == Palak) slightly above a synonym match (Palak == Spinach).
        """
        words = [singular(w) for w in clean(text).split()]
        out: list[tuple[str, str]] = []
        i = 0
        while i < len(words):
            for n in range(min(self.max_phrase_len, len(words) - i), 0, -1):
                phrase = " ".join(words[i:i + n])
                if phrase in self.phrase_map:
                    out.append((self.phrase_map[phrase], phrase.replace(" ", "_")))
                    i += n
                    break
            else:
                w = words[i]
                if w not in self.stopwords and not w.isdigit():
                    out.append((w, w))
                i += 1
        # de-duplicate while keeping order
        seen, uniq = set(), []
        for tok in out:
            if tok[0] not in seen:
                seen.add(tok[0])
                uniq.append(tok)
        return uniq

    def family_key(self, text: object) -> str:
        """Key used to group catalogue variants that are the same product.

        Sorted canonical tokens, so "Moringa Powder - Natural" and
        "Moringa Powder - Natural." collapse into one family.
        """
        return " ".join(sorted(c for c, _ in self.tokens(text)))
