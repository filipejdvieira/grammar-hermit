"""
hermit_names.py - telling species names and other Latin terms apart from real spelling errors.

Part of Grammar Hermit - Copyright 2026 Filipe José Dias Vieira - https://github.com/filipejdvieira/grammar-hermit
Licensed under the PolyForm Strict License 1.0.0. See LICENSE.

Rule of thumb: italic AND Latin-looking means a name (not spell-checked); italic but English-looking is
checked normally, so typos in emphasised words are still caught. Words that fit neither rule are collected
as "unknown terms" and reported once each. Typos inside names are caught by a consistency check instead
(one rare spelling among many identical ones).
"""

import re
from collections import Counter

# endings typical of Latin species, genus and family names (only used for words the spell checker
# doesn't know, so English words with these endings are never affected)
LATIN_ENDINGS = ("us", "um", "ae", "ii", "ensis", "osa", "osus", "ales", "aceae", "idae", "inae", "oides",
                 "iformis", "monas", "bacter", "bacterium", "coccus", "bacillus", "myces", "mycetes", "ella",
                 "ia", "is", "ix", "ina", "ica", "ata", "ula", "ana", "ium", "io", "ea", "ida", "ensis")
ABBREVIATIONS = {"sp", "spp", "subsp", "ssp", "var", "cf", "aff", "sensu", "str", "pv", "bv", "f"}
# Latin phrases common in scientific writing; never reported as spelling errors
LATIN_TERMS = {"vitro", "vivo", "situ", "silico", "planta", "novo", "vice", "versa", "priori", "posteriori",
               "hoc", "sensu", "lato", "stricto", "bona", "fide", "per", "se", "et", "al", "inter", "alia",
               "circa", "ibid", "idem", "passim", "ad", "libitum", "status", "quo", "post", "mortem", "ovo"}
GENE_RE = re.compile(r"^[a-z]{2,4}[A-Z0-9][A-Za-z0-9]*$")      # lasR, rhlI, luxS, pqsABCDE, rpoS
WORD_RE = re.compile(r"[A-Za-zÀ-ÖØ-öø-ÿ][A-Za-zÀ-ÖØ-öø-ÿ'-]*")


# ---------------------------------------------------------------- reading italics from Word

def _run_is_italic(run) -> bool:
    if run.italic is not None:
        return bool(run.italic)
    try:
        return bool(run.style is not None and run.style.font.italic)
    except Exception:
        return False


def italic_spans(paragraph) -> list[tuple[int, int]]:
    """(start, end) of italic text in paragraph.text, as python-docx renders it."""
    spans, pos = [], 0
    for item in paragraph.iter_inner_content():
        runs = item.runs if hasattr(item, "runs") and not hasattr(item, "italic") else [item]
        for run in runs:
            t = run.text
            if t and _run_is_italic(run):
                if spans and spans[-1][1] == pos:
                    spans[-1] = (spans[-1][0], pos + len(t))
                else:
                    spans.append((pos, pos + len(t)))
            pos += len(t)
    return spans


def italic_words(paragraph) -> list[str]:
    text = paragraph.text
    out = []
    for a, b in italic_spans(paragraph):
        out.extend(WORD_RE.findall(text[a:b]))
    return out


class NameIndex:
    """All words written in italics in one document, with their counts."""

    def __init__(self, words: list[str]):
        self.counts = Counter(w.strip("'-") for w in words if len(w.strip("'-")) >= 2)
        self.lower = {w.lower() for w in self.counts}

    def is_italic(self, word: str) -> bool:
        return word in self.counts or word.lower() in self.lower


# ---------------------------------------------------------------- classification

def latin_like(word: str) -> bool:
    w = word.lower().strip("-'")
    return len(w) >= 4 and w.isalpha() and any(w.endswith(e) for e in LATIN_ENDINGS)


def edit_distance(a: str, b: str) -> int:
    a, b = a.lower(), b.lower()
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb)))
        prev = cur
    return prev[-1]


def classify(word: str, before: str, after: str, suggestions: list[str], names: NameIndex | None) -> str:
    """'name'    : a species name, gene or other Latin term -> don't report as a spelling error
       'unclear' : unknown italic word that is neither clearly Latin nor a near-miss of an English word
       'keep'    : a normal finding (including typos in italic English words)"""
    w = word.strip(".,;:()[]{}\"'")
    if not w or " " in w:
        return "keep"
    if w.lower().rstrip(".") in ABBREVIATIONS or w.lower() in LATIN_TERMS:
        return "name"
    if w[:1].islower() and re.search(r"\b[A-Z][a-z]?\.\s*$", before):  # P. aeruginosa, Ps. putida
        return "name"
    if names is None or not names.is_italic(w):
        return "keep"
    if GENE_RE.match(w):
        return "name"
    prev_words = WORD_RE.findall(before[-40:])
    next_words = WORD_RE.findall(after[:40])
    prev = prev_words[-1] if prev_words else ""
    nxt = next_words[0] if next_words else ""
    if w[:1].isupper() and nxt[:1].islower() and names.is_italic(nxt):        # Genus species
        return "name"
    if w[:1].islower() and prev[:1].isupper() and names.is_italic(prev):      # genus Species -> epithet
        return "name"
    if latin_like(w):
        return "name"
    close = [s for s in suggestions[:3] if s and edit_distance(w, s) <= 2]
    if close:
        return "keep"     # e.g. *signficantly* -> significantly: a typo in an emphasised word
    return "unclear"


def changed_words(orig: str, new: str) -> list[tuple[str, int, list[str]]]:
    """Words of orig that a correction changes: [(word, position in orig, replacement words)]."""
    import difflib
    a = [(m.group(), m.start()) for m in WORD_RE.finditer(orig)]
    b = WORD_RE.findall(new)
    out = []
    sm = difflib.SequenceMatcher(None, [w for w, _ in a], b, autojunk=False)
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op in ("replace", "delete"):
            for w, pos in a[i1:i2]:
                out.append((w, pos, b[j1:j2]))
    return out


# ---------------------------------------------------------------- consistency of names

def name_variants(names: NameIndex) -> list[dict]:
    """Rare spellings that are probably typos of a frequent name: 'aeroginosa' (1x) vs 'aeruginosa' (15x)."""
    merged = Counter()
    shown = {}
    for w, c in names.counts.items():
        merged[w.lower()] += c
        shown.setdefault(w.lower(), w)
    words = [(w, c) for w, c in merged.items() if len(w) >= 5 and not GENE_RE.match(shown[w])]
    out = []
    for rare, cr in words:
        if cr > 3:
            continue
        best = None
        for common, cc in words:
            if common == rare or cc < 3 * cr or common[:2] != rare[:2] or abs(len(common) - len(rare)) > 2:
                continue
            limit = 1 if len(common) < 10 else 2
            if edit_distance(rare, common) <= limit and (best is None or cc > best[1]):
                best = (common, cc)
        if best:
            out.append({"rare": shown[rare], "rare_count": cr, "common": shown[best[0]], "common_count": best[1]})
    return out
