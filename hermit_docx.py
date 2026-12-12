"""
hermit_docx.py - writes Grammar Hermit's findings into a copy of a Word document.

Part of Grammar Hermit - Copyright 2026 Filipe José Dias Vieira - https://github.com/filipejdvieira/grammar-hermit
Licensed under the PolyForm Strict License 1.0.0. See LICENSE.

  * spelling / grammar / punctuation fixes  -> tracked changes (w:ins / w:del), accept or reject in Word
  * style, structure, figure and table findings -> comments
  * where LanguageTool and the model both fix the same words, LanguageTool's fix is tracked and
    the model's alternative becomes a comment

Formatting is preserved: deleted text keeps the formatting of every run it came from (bold, italic,
superscript, colour, font, ...), and inserted text takes the formatting of the text it replaces
(or, for a pure insertion, of the character before it).

Never edited, only commented: hyperlinks, fields (citations from EndNote/Zotero/Mendeley, cross-references),
content controls, equations, and paragraphs that already contain co-authors' tracked changes.
"""

import copy
import datetime as _dt
import difflib
import re

from docx.oxml.ns import qn
from docx.text.run import Run

AUTHOR = "Grammar Hermit"
INITIALS = "GH"
GRAMMAR_AUTHOR = "Grammar Hermit (grammar)"   # authors in the suggestions file
STYLE_AUTHOR = "Grammar Hermit (style)"

W_T, W_DELTEXT, W_R, W_RPR = qn("w:t"), qn("w:delText"), qn("w:r"), qn("w:rPr")
W_INS, W_DEL, W_HYPERLINK = qn("w:ins"), qn("w:del"), qn("w:hyperlink")
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# paragraph children whose text python-docx (and therefore the checkers) don't see: they are barriers
BARRIERS = {qn(t) for t in ("w:fldSimple", "w:ins", "w:del", "w:moveTo", "w:moveFrom", "w:sdt",
                            "w:smartTag", "w:customXml")} | {
    "{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath",
    "{http://schemas.openxmlformats.org/officeDocument/2006/math}oMathPara"}
REVISIONS = {qn(t) for t in ("w:ins", "w:del", "w:moveTo", "w:moveFrom")}

VISIBLE_FORMAT = ("w:i", "w:b", "w:u", "w:vertAlign", "w:strike", "w:dstrike", "w:caps", "w:smallCaps")

STYLE_CATEGORIES = {"STYLE", "REDUNDANCY", "PLAIN_ENGLISH", "CREATIVE_WRITING", "WIKIPEDIA", "MISC"}


def _child_text(child) -> str:
    """Text of one run child, exactly as python-docx's Run.text renders it."""
    tag = child.tag
    if tag == W_T:
        return child.text or ""
    if tag in (qn("w:tab"), qn("w:ptab")):
        return "\t"
    if tag == qn("w:br"):
        return "\n" if child.get(qn("w:type")) in (None, "textWrapping") else ""
    if tag == qn("w:cr"):
        return "\n"
    if tag == qn("w:noBreakHyphen"):
        return "-"
    return ""


class Seg:
    """A piece of a paragraph's text: one run child (or a zero-width barrier)."""
    __slots__ = ("start", "end", "run", "child", "editable", "barrier")

    def __init__(self, start, end, run, child, editable, barrier=False):
        self.start, self.end, self.run, self.child = start, end, run, child
        self.editable, self.barrier = editable, barrier


class ParagraphEditor:
    def __init__(self, paragraph, revs):
        self.paragraph = paragraph
        self.p = paragraph._p
        self.revs = revs
        self.has_revisions = any(el.tag in REVISIONS for el in self.p.iter())
        self.rebuild()

    # ---------------------------------------------------------------- text map
    def rebuild(self):
        segs, pos, field_depth = [], 0, 0
        for el in self.p:
            if el.tag == W_R:
                field_depth, pos = self._add_run(el, segs, pos, field_depth, editable=True)
            elif el.tag == W_HYPERLINK:
                for r in el.iter(W_R):
                    field_depth, pos = self._add_run(r, segs, pos, field_depth, editable=False)
            elif el.tag in BARRIERS:
                segs.append(Seg(pos, pos, None, el, False, barrier=True))
        self.segs, self.text = segs, "".join(
            _child_text(s.child) for s in segs if not s.barrier and s.child is not None)

    @staticmethod
    def _add_run(r, segs, pos, depth, editable):
        for child in r:
            if child.tag == W_RPR:
                continue
            if child.tag == qn("w:fldChar"):
                kind = child.get(qn("w:fldCharType"))
                depth += 1 if kind == "begin" else -1 if kind == "end" else 0
                depth = max(depth, 0)
                segs.append(Seg(pos, pos, r, child, False))
                continue
            t = _child_text(child)
            # runs inside a complex field (citations, cross-references) are read but never edited
            segs.append(Seg(pos, pos + len(t), r, child, editable and depth == 0 and child.tag != qn("w:instrText")))
            pos += len(t)
        return depth, pos

    # ---------------------------------------------------------------- checks
    def editable_range(self, a: int, b: int) -> bool:
        """True if text[a:b] can be deleted (or, for a == b, text inserted at a) safely."""
        if self.has_revisions:
            return False
        for s in self.segs:
            if s.barrier and a < s.start < b:
                return False
            if not s.barrier and s.end > s.start and s.start < b and s.end > a and not s.editable:
                return False
        if a == b:  # insertion: needs an editable neighbour to take formatting from
            return self._seg_at(a - 1) is not None or self._seg_at(a) is not None
        return True

    # ---------------------------------------------------------------- formatting (for style rewrites)
    @staticmethod
    def _look(run):
        """What a reader sees of a run's formatting: italic, bold, underline, super/subscript, strike, caps."""
        rpr = run.find(W_RPR) if run is not None else None
        if rpr is None:
            return ()
        look = []
        for tag in VISIBLE_FORMAT:
            el = rpr.find(qn(tag))
            if el is not None and el.get(qn("w:val")) not in ("0", "false", "none"):
                look.append((tag, el.get(qn("w:val"))))
        return tuple(look)

    def look_at(self, pos: int):
        s = self._seg_at(pos)
        if s is None:
            s = next((s for s in self.segs if not s.barrier and s.run is not None and s.start <= pos < s.end), None)
        return self._look(s.run) if s is not None else None

    def look_near(self, pos: int, new: str):
        """The look an insertion at pos gets (same rule as _rpr_near)."""
        punct = not any(ch.isalnum() for ch in new)
        order = (pos, pos - 1) if punct else (pos - 1, pos)
        s = self._seg_at(order[0]) or self._seg_at(order[1])
        return self._look(s.run) if s is not None else None

    def main_look(self):
        counts = {}
        for s in self.segs:
            if not s.barrier and s.run is not None and s.end > s.start:
                k = self._look(s.run)
                counts[k] = counts.get(k, 0) + s.end - s.start
        return max(counts, key=counts.get) if counts else ()

    def uniform_format(self, a: int, b: int) -> bool:
        """True if all text in [a, b) looks the same (so one replacement loses no italics, bold, ...)."""
        return len({self._look(s.run) for s in self.segs if not s.barrier and s.run is not None
                    and s.end > s.start and s.start < b and s.end > a}) <= 1

    def _seg_at(self, i: int):
        """Editable text segment containing character i."""
        for s in self.segs:
            if not s.barrier and s.editable and s.start <= i < s.end:
                return s
        return None

    # ---------------------------------------------------------------- run surgery
    def split_at(self, pos: int):
        """Make sure an editable run boundary exists at text position pos."""
        for s in self.segs:
            if s.barrier or not s.editable or not (s.start <= pos < s.end):
                continue
            run = s.run
            children = [c for c in run if c.tag != W_RPR]
            idx = children.index(s.child)
            off = pos - s.start
            if off == 0 and idx == 0:
                return  # already at the start of a run
            r2 = copy.deepcopy(run)
            for c in [c for c in r2 if c.tag != W_RPR]:
                r2.remove(c)
            if 0 < off < (s.end - s.start):
                head, tail = s.child.text[:off], s.child.text[off:]
                s.child.text = head
                s.child.set(XML_SPACE, "preserve")
                t2 = copy.deepcopy(s.child)
                t2.text = tail
                r2.append(t2)
                move = children[idx + 1:]
            else:  # off == 0: the whole child moves to the new run
                move = children[idx:]
            for c in move:
                r2.append(c)
            run.addnext(r2)
            self.rebuild()
            return

    def runs_between(self, a: int, b: int) -> list:
        """Run elements whose text lies within [a, b), in order (call split_at(a/b) first)."""
        runs = []
        for s in self.segs:
            if not s.barrier and s.run is not None and s.end > s.start and a <= s.start and s.end <= b:
                if s.run not in runs:
                    runs.append(s.run)
        return runs

    def _rpr_near(self, pos: int, new: str):
        """Formatting for a pure insertion: punctuation takes the formatting of the following character
        (so a comma after an italic word isn't italic), words take that of the preceding character."""
        punct = not any(ch.isalnum() for ch in new)
        order = (pos, pos - 1) if punct else (pos - 1, pos)
        s = self._seg_at(order[0]) or self._seg_at(order[1])
        if s is None:
            return None
        rpr = s.run.find(W_RPR)
        rpr = copy.deepcopy(rpr) if rpr is not None else None
        if rpr is not None:  # never inherit superscript/subscript (citation numbers) for inserted text
            for tag in ("w:vertAlign",):
                for el in rpr.findall(qn(tag)):
                    rpr.remove(el)
        return rpr

    # ---------------------------------------------------------------- tracked changes
    def replace(self, a: int, b: int, new: str, author: str = AUTHOR) -> bool:
        """Tracked deletion of text[a:b] plus tracked insertion of new. Returns False if not possible."""
        if not self.editable_range(a, b):
            return False
        if b > a:
            self.split_at(a)
            self.split_at(b)
            runs = self.runs_between(a, b)
            if not runs:
                return False
            rpr = runs[0].find(W_RPR)
            rpr = copy.deepcopy(rpr) if rpr is not None else None
            del_el = self.revs.element("w:del", author)
            runs[0].addprevious(del_el)
            for r in runs:
                del_el.append(r)
                for t in r.iter(W_T):
                    t.tag = W_DELTEXT
                    t.set(XML_SPACE, "preserve")
            anchor = del_el
        else:
            rpr = self._rpr_near(a, new)
            self.split_at(a)
            anchor = None
            before = [s for s in self.segs if not s.barrier and s.editable and s.end == a and s.end > s.start]
            if before:
                anchor = before[-1].run
        if new:
            ins_el = self.revs.element("w:ins", author)
            ins_el.append(_make_run(new, rpr))
            if anchor is not None:
                anchor.addnext(ins_el)
            else:  # insert before the run that starts at a
                after = [s for s in self.segs if not s.barrier and s.editable and s.start == a and s.end > s.start]
                if not after:
                    return False
                after[0].run.addprevious(ins_el)
        self.rebuild()
        return True

    # ---------------------------------------------------------------- comments
    def comment_runs(self, a: int, b: int) -> list:
        """Runs to anchor a comment on text[a:b]; splits editable runs, widens around hyperlinks and fields."""
        if b <= a:
            b = min(len(self.text), a + 1)
            a = max(0, b - 1)
        # splitting plain runs only changes run boundaries, never text, so it's also safe in paragraphs
        # that contain co-authors' tracked changes (their w:ins / w:del elements are never touched)
        for pos in (a, b):
            if self._seg_at(pos) is not None:
                self.split_at(pos)
        runs = []
        for s in self.segs:
            if not s.barrier and s.run is not None and s.end > s.start and s.start < b and s.end > a:
                if s.run not in runs:
                    runs.append(s.run)
        if not runs:  # e.g. text only inside a Zotero field: anchor on the whole paragraph
            runs = [r for r in self.p.iter(W_R)]
        return runs


def _make_run(text: str, rpr):
    from docx.oxml import OxmlElement
    r = OxmlElement("w:r")
    if rpr is not None:
        rpr = copy.deepcopy(rpr)
        for tag in ("w:rPrChange", "w:ins", "w:del", "w:moveFrom", "w:moveTo"):  # revision marks don't carry over
            for el in rpr.findall(qn(tag)):
                rpr.remove(el)
        r.append(rpr)
    parts = re.split(r"(\t|\n)", text)
    for part in parts:
        if part == "\t":
            r.append(OxmlElement("w:tab"))
        elif part == "\n":
            r.append(OxmlElement("w:br"))
        elif part:
            t = OxmlElement("w:t")
            t.text = part
            t.set(XML_SPACE, "preserve")
            r.append(t)
    return r


class Revisions:
    """Hands out unique revision ids and the author/date attributes for w:ins / w:del."""

    def __init__(self, document):
        ids = [int(v) for v in document.element.body.xpath("//@w:id") if str(v).lstrip("-").isdigit()]
        self.next_id = max(ids + [0]) + 1000
        self.date = _dt.datetime.now(_dt.timezone.utc).replace(microsecond=0).strftime("%Y-%m-%dT%H:%M:%SZ")
        self.count = 0

    def element(self, tag: str, author: str = AUTHOR):
        from docx.oxml import OxmlElement
        el = OxmlElement(tag)
        el.set(qn("w:id"), str(self.next_id))
        el.set(qn("w:author"), author)
        el.set(qn("w:date"), self.date)
        self.next_id += 1
        if tag == "w:ins":
            self.count += 1
        return el


# ---------------------------------------------------------------- diffs

TOKEN_RE = re.compile(r"\w+|\s+|[^\w\s]", re.UNICODE)


def token_edits(orig: str, new: str) -> list[tuple[int, int, str]]:
    """Smallest word-level edits turning orig into new: [(start, end, replacement)], offsets in orig."""
    a, b = TOKEN_RE.findall(orig), TOKEN_RE.findall(new)
    starts, p = [], 0
    for tok in a:
        starts.append(p)
        p += len(tok)
    starts.append(p)
    edits = []
    for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
        if op != "equal":
            edits.append((starts[i1], starts[i2], "".join(b[j1:j2])))
    return edits


# ---------------------------------------------------------------- the annotator

class Annotator:
    """Collects fixes and comments per paragraph, then writes them: comments first (they don't change the
    text, so positions stay valid), then tracked changes from the end of each paragraph backwards.

    A fix is one correction broken down into word-level edits. Fixes added with atomic=True (style rewrites)
    are entered completely or not at all: if any part can't be tracked, the whole rewrite becomes a comment."""

    def __init__(self, document, paras, alt_comments: bool = True):
        self.document = document
        self.paras = paras  # python-docx Paragraph per block index
        self.revs = Revisions(document)
        self.alt_comments = alt_comments  # comment on alternatives that lost an overlap
        self.editors, self.fix_requests, self.comment_requests = {}, {}, {}
        self.groups = 0
        self.stats = {"tracked": 0, "comments": 0, "fallbacks": 0, "unplaced": 0, "grammar": 0, "style": 0}

    def editor(self, block: int) -> ParagraphEditor:
        if block not in self.editors:
            self.editors[block] = ParagraphEditor(self.paras[block], self.revs)
        return self.editors[block]

    # ---------------------------------------------------------------- requests
    def add_comment(self, block: int, a: int, b: int, text: str, author: str = AUTHOR):
        self.comment_requests.setdefault(block, []).append((a, b, text, author))

    def add_paragraph_comment(self, block: int, text: str, author: str = AUTHOR):
        self.add_comment(block, 0, len(self.editor(block).text), text, author)

    def add_fix(self, block: int, a: int, b: int, orig: str, new: str, source: str, priority: int, label: str = "",
                author: str = AUTHOR, atomic: bool = False, whole: bool = False, note: str = "",
                fallback: str = "", kind: str = "grammar"):
        """A correction of text[a:b] (== orig) to new, broken down into word-level edits (or, with whole=True,
        one replacement of the changed stretch). Corrections that change a number (figure numbers, values,
        units) become comments instead. note: comment written with the fix (only if it is entered);
        fallback: comment text used instead if it can't be entered."""
        if re.findall(r"\d+", orig) != re.findall(r"\d+", new):
            extra = f" ({label})" if label else ""
            self.add_comment(block, a, b, fallback + "\nNot entered as a tracked change because it changes a number."
                             if fallback else
                             f"Suggested fix from {source}: \u201c{orig}\u201d \u2192 \u201c{new}\u201d{extra}\n"
                             f"Not entered as a tracked change because it changes a number.", author)
            self.stats["fallbacks"] += 1
            return
        self.groups += 1
        edits = [_trim_edit(orig, new)] if whole else token_edits(orig, new)
        for e0, e1, rep in edits:
            self.fix_requests.setdefault(block, []).append({
                "start": a + e0, "end": a + e1, "new": rep, "source": source, "priority": priority,
                "label": label, "orig_text": orig, "new_full": new, "span": (a, b), "author": author,
                "group": self.groups, "atomic": atomic, "note": note, "fallback": fallback, "kind": kind})

    def find(self, block: int, text: str, nth: int = 0) -> int:
        """Position of the nth occurrence of text in the paragraph, or -1."""
        hay, pos = self.editor(block).text, -1
        for _ in range(nth + 1):
            pos = hay.find(text, pos + 1)
            if pos < 0:
                return -1
        return pos

    # ---------------------------------------------------------------- writing
    def finalize(self):
        for block in sorted(set(self.fix_requests) | set(self.comment_requests)):
            ed = self.editor(block)
            comments = list(self.comment_requests.get(block, []))
            texts = lambda: [c[2] for c in comments]  # noqa: E731
            all_fixes = self.fix_requests.get(block, [])
            fixes = sorted((f for f in all_fixes if not f["atomic"]), key=lambda f: (f["priority"], f["start"]))
            accepted = []
            for f in fixes:
                clash = next((g for g in accepted if _overlap(f, g)), None)
                if clash is None:
                    accepted.append(f)
                elif (clash["start"], clash["end"], clash["new"]) != (f["start"], f["end"], f["new"]) \
                        and self.alt_comments:
                    a, b = f["span"]
                    note = f" ({f['label']})" if f.get("label") else ""
                    alt = (f"Alternative from {f['source']}: \u201c{f['orig_text']}\u201d \u2192 "
                           f"\u201c{f['new_full']}\u201d{note}")
                    if alt not in texts():
                        comments.append((a, b, alt, f["author"]))
            doable = []
            for f in accepted:
                if ed.editable_range(f["start"], f["end"]):
                    doable.append(f)
                    continue
                note = f" ({f['label']})" if f.get("label") else ""
                a, b = f["span"]
                comment = (f"Suggested fix from {f['source']}: \u201c{f['orig_text']}\u201d \u2192 "
                           f"\u201c{f['new_full']}\u201d{note}\nNot entered as a tracked change because "
                           f"{_why_not(ed)}.")
                if comment not in texts():  # one comment per correction, not per word
                    comments.append((a, b, comment, f["author"]))
                self.stats["fallbacks"] += 1
            # atomic groups (style rewrites): all edits or none
            groups = {}
            for f in all_fixes:
                if f["atomic"]:
                    groups.setdefault(f["group"], []).append(f)
            for gid in sorted(groups, key=lambda g: (groups[g][0]["priority"], groups[g][0]["start"])):
                edits = groups[gid]
                first = edits[0]
                a, b = first["span"]
                taken = doable + [g for g in all_fixes if g.get("_taken")]
                if any(_overlap(f, g) for f in edits for g in taken):
                    why = "it overlaps another change"
                elif not all(ed.editable_range(f["start"], f["end"]) for f in edits):
                    why = _why_not(ed)
                else:
                    for f in edits:
                        f["_taken"] = True
                    if first["note"]:
                        comments.append((a, b, first["note"], first["author"]))
                    continue
                comments.append((a, b, f"{first['fallback']}\nNot entered as a tracked change because {why}.",
                                 first["author"]))
                self.stats["fallbacks"] += 1
            doable += [f for f in all_fixes if f.get("_taken")]
            for a, b, text, author in comments:
                self._write_comment(block, a, b, text, author)
            done_groups = set()
            for f in sorted(doable, key=lambda f: (f["start"], f["end"]), reverse=True):
                if ed.replace(f["start"], f["end"], f["new"], f["author"]):
                    self.stats["tracked"] += 1
                    if f["group"] not in done_groups:
                        done_groups.add(f["group"])
                        self.stats[f["kind"]] += 1
                else:
                    self.stats["unplaced"] += 1

    def _write_comment(self, block: int, a: int, b: int, text: str, author: str = AUTHOR):
        ed = self.editor(block)
        runs = ed.comment_runs(a, b)
        if not runs:
            self.stats["unplaced"] += 1
            return
        par = self.paras[block]
        self.document.add_comment([Run(runs[0], par), Run(runs[-1], par)], text=text, author=author,
                                  initials=INITIALS)
        ed.rebuild()
        self.stats["comments"] += 1


def _why_not(ed) -> str:
    return ("this paragraph already contains tracked changes" if ed.has_revisions
            else "it touches a citation, field or hyperlink")


def _trim_edit(orig: str, new: str) -> tuple[int, int, str]:
    """One replacement turning orig into new, without the unchanged words at either end."""
    a, b = TOKEN_RE.findall(orig), TOKEN_RE.findall(new)
    i = 0
    while i < min(len(a), len(b)) and a[i] == b[i]:
        i += 1
    j = 0
    while j < min(len(a), len(b)) - i and a[-1 - j] == b[-1 - j]:
        j += 1
    start = sum(len(t) for t in a[:i])
    end = len(orig) - sum(len(t) for t in a[len(a) - j:]) if j else len(orig)
    return start, end, "".join(b[i:len(b) - j])


# ---------------------------------------------------------------- from findings to fixes and comments

def _lt_is_fix(item) -> bool:
    """LanguageTool findings that become tracked changes. Style rules, findings without a replacement, and
    spelling 'corrections' of very short words (usually units, symbols or abbreviations: xg -> kg) become comments."""
    reps = item.get("replacements") or []
    if not reps or reps[0].strip() in ("", "-") or item.get("category_id") in STYLE_CATEGORIES:
        return False
    if item.get("is_spelling") and len(item.get("original", "").strip()) <= 3:
        return False
    return True


def _lt_comment(item) -> str:
    reps = [r for r in (item.get("replacements") or []) if r.strip() not in ("", "-")]
    extra = f"\nLanguageTool suggests: {', '.join(chr(8220) + r + chr(8221) for r in reps[:3])}" if reps else ""
    return f"LanguageTool: {item.get('explanation', '')}{extra}"


def _text_findings(ann, blocks, passages, tables, model):
    """Locate the spelling, grammar and style findings of the running text and the tables in the paragraphs.
    Yields events, in document-check order:
      ("fix", block, a, b, orig, new, source, priority, label)
      ("comment", block, a, b, text, kind)        kind: "lt" (possible error) or "lt-style"
      ("style", block, a, b, orig, suggestion, category, reason)
      ("table", block, text)                      table consistency, a comment on a cell
      ("unplaced",)"""
    model_src = f"the model ({model})" if model else "the model"
    used = {}

    def locate(block_list, text):
        """Find text in the given paragraphs; repeated finds of the same text move on to later occurrences."""
        for blk in block_list:
            key = (blk, text)
            pos = ann.find(blk, text, used.get(key, 0))
            if pos >= 0:
                used[key] = used.get(key, 0) + 1
                return blk, pos
        return None, -1

    # ---- running text
    for r in passages:
        idxs = r["blocks"]
        texts = [blocks[i][0] for i in idxs]
        starts, p = [], 0
        for t in texts:
            starts.append(p)
            p += len(t) + 2
        lt_name = next((k for k in r["checks"] if k.startswith("LanguageTool")), None)
        for item in r["checks"].get(lt_name, []) if lt_name else []:
            off = item.get("offset")
            k = next((k for k in range(len(idxs)) if off is not None and starts[k] <= off < starts[k] + len(texts[k])), None)
            if k is None:
                continue
            blk, ed = idxs[k], ann.editor(idxs[k])
            lead = len(ed.text) - len(ed.text.lstrip())
            a = lead + off - starts[k]
            orig = item["original"]
            if ed.text[a:a + len(orig)] != orig:
                blk, a = locate([idxs[k]], orig)
                if a < 0:
                    yield ("unplaced",)
                    continue
            if _lt_is_fix(item):
                yield ("fix", blk, a, a + len(orig), orig, item["replacements"][0], "LanguageTool", 0,
                       item["explanation"])
            else:
                sugg = (item.get("replacements") or [""])[0]
                extra = f"\nSuggestion: \u201c{sugg}\u201d" if sugg.strip() not in ("", "-") else ""
                yield ("comment", blk, a, a + len(orig), f"LanguageTool: {item['explanation']}{extra}",
                       "lt-style" if item.get("category_id") in STYLE_CATEGORIES else "lt")
        for item in r["checks"].get(f"{model} \u00b7 spelling", []):
            if item.get("type") == "error" or not item.get("found", True) or not item["original"]:
                continue
            blk, a = locate(idxs, item["original"])
            if a < 0:
                yield ("unplaced",)
                continue
            yield ("fix", blk, a, a + len(item["original"]), item["original"], item["suggestion"], model_src, 1,
                   item.get("explanation", ""))
        for item in r["checks"].get(f"{model} \u00b7 style", []):
            if item.get("type") == "error" or not item.get("found", True) or not item["original"]:
                continue
            blk, a = locate(idxs, item["original"])
            if a < 0:
                yield ("unplaced",)
                continue
            yield ("style", blk, a, a + len(item["original"]), item["original"], item["suggestion"],
                   item.get("type", ""), item.get("explanation", ""))

    # ---- tables
    for label, t, res in tables:
        cell_blocks = t.get("cell_blocks", {})
        header = t["rows"][0] if t["rows"] else []
        for f in res["findings"]:
            if f.get("type") == "error":
                continue
            if f.get("type") == "consistency":
                blk = _cell_from_location(f.get("where", ""), header, cell_blocks)
                if blk is not None:
                    yield ("table", blk, f"Table consistency ({f.get('where', '')}): {f['explanation']}\n"
                                         f"Suggestion: {f['suggestion']}")
                continue
            if not f.get("found", True) or not f.get("original"):
                continue
            is_lt = f.get("source") == "LanguageTool"
            for cell in f.get("cells", []):
                for blk in cell_blocks.get(tuple(cell), []):
                    a = ann.find(blk, f["original"])
                    if a < 0:
                        continue
                    if is_lt and not _lt_is_fix(f):
                        yield ("comment", blk, a, a + len(f["original"]), _lt_comment(f),
                               "lt-style" if f.get("category_id") in STYLE_CATEGORIES else "lt")
                    else:
                        new = f["replacements"][0] if is_lt else f["suggestion"]
                        yield ("fix", blk, a, a + len(f["original"]), f["original"], new,
                               "LanguageTool" if is_lt else model_src, 0 if is_lt else 1, f.get("explanation", ""))


def annotate(meta, blocks, passages, structure, figure_issues, tables, model, body_start,
             heading_level, table_cell_prefix, out_path, unclear_terms=None, name_variants=None) -> str:
    """The comments file: write all findings for one document into a copy and save it to out_path.
    Spelling/grammar fixes are tracked changes; style, structure, tables, figures and names are comments.
    Returns a short summary."""
    ann = Annotator(meta["document"], meta["paras"])

    for ev in _text_findings(ann, blocks, passages, tables, model):
        if ev[0] == "fix":
            ann.add_fix(*ev[1:])
        elif ev[0] == "comment":
            ann.add_comment(*ev[1:5])
        elif ev[0] == "style":
            _, blk, a, b, orig, sugg, kind, why = ev
            ann.add_comment(blk, a, b, f"Style suggestion ({kind}): \u201c{sugg}\u201d\nWhy: {why}")
        elif ev[0] == "table":
            ann.add_paragraph_comment(ev[1], ev[2])
        else:
            ann.stats["unplaced"] += 1

    # ---- structure (outline numbering as in the structure review: P1, P2, ... skip headings and table cells)
    pmap, headings = {}, []
    n = 0
    for i, (text, style) in enumerate(blocks):
        if style.startswith(table_cell_prefix):
            continue
        if heading_level(style) is not None:
            headings.append((i, text))
        else:
            n += 1
            pmap[n] = i
    res = structure.get(model) if isinstance(structure, dict) else None
    if res and not res.get("error"):
        if res.get("overall"):
            ann.add_paragraph_comment(0, f"Structure review (overall): {res['overall']}")
        for f in res.get("findings", []):
            blk = _block_from_location(str(f.get("location", "")), pmap, headings, body_start)
            ann.add_paragraph_comment(blk, f"Structure ({f.get('priority', '')}, {f.get('location', '')}): "
                                           f"{f.get('issue', '')}\nSuggestion: {f.get('suggestion', '')}")

    # ---- figure and table numbering
    for issue in figure_issues:
        if issue.get("level") not in ("error", "warning", "info") or issue.get("block") is None:
            continue
        blk = issue["block"]
        words = issue.get("anchor") or ""
        a = ann.find(blk, words) if words else -1
        text = f"Figure/table check: {issue['message']}"
        if a >= 0:
            ann.add_comment(blk, a, a + len(words), text)
        else:
            ann.add_paragraph_comment(blk, text)

    # ---- names: unknown terms once each (first occurrence), inconsistent spellings at each rare occurrence
    def occurrences(word, limit):
        pat = re.compile(rf"(?<![\w-]){re.escape(word)}(?![\w-])")
        found = []
        for blk in range(body_start, len(blocks)):
            for m in pat.finditer(ann.editor(blk).text):
                found.append((blk, m.start(), m.end()))
                if len(found) >= limit:
                    return found
        return found

    for term, info in sorted((unclear_terms or {}).items()):
        where = occurrences(term, 1)
        if not where:
            ann.stats["unplaced"] += 1
            continue
        blk, a, b = where[0]
        sugg = ", ".join(f"\u201c{x}\u201d" for x in info.get("suggestions", [])[:3])
        ann.add_comment(blk, a, b, f"Unknown term \u201c{term}\u201d (flagged {info.get('count', 1)} time(s)): "
                                   f"a name, or a typo?{(' The spell checker suggests ' + sugg + '.') if sugg else ''}\n"
                                   f"If it's correct, add it to your word list (~/.hermit_words.txt) and it won't "
                                   f"be flagged again.")
    for v in name_variants or []:
        for blk, a, b in occurrences(v["rare"], 5):
            ann.add_comment(blk, a, b, f"Possibly inconsistent spelling: \u201c{v['rare']}\u201d appears "
                                       f"{v['rare_count']} time(s), but \u201c{v['common']}\u201d appears "
                                       f"{v['common_count']} times in this document. A typo?")

    ann.finalize()
    meta["document"].save(str(out_path))
    s = ann.stats
    extra = f", {s['fallbacks']} fix(es) as comments" if s["fallbacks"] else ""
    extra += f", {s['unplaced']} not placed" if s["unplaced"] else ""
    return f"{s['tracked']} tracked change(s), {s['comments']} comment(s){extra}"


# ---------------------------------------------------------------- the suggestions file

# words that make a claim weaker (hedges) or stronger; a style rewrite that drops a hedge or adds a strong word
# changes what the authors claim, so it stays a comment. Making a claim weaker is allowed as a tracked change.
# Forms of one word are one entry ("proves" -> "prove" changes nothing), and a negated strong word ("do not prove",
# "not always") makes a claim weaker, not stronger.
HEDGES = [("may",), ("might",), ("could",), ("suggest", "suggests", "suggested", "suggesting"),
          ("indicate", "indicates", "indicated", "indicating"),
          ("appear to", "appears to", "appeared to", "seem to", "seems to", "seemed to"),
          ("likely",), ("probably",), ("possibly",), ("potentially",), ("presumably",), ("putative", "putatively"),
          ("is implicated in", "are implicated in", "was implicated in", "were implicated in"),
          ("is thought to", "are thought to"), ("is associated with", "are associated with"),
          # German
          ("k\u00f6nnte", "k\u00f6nnten"), ("m\u00f6glicherweise",), ("vermutlich",), ("wahrscheinlich",),
          ("deutet", "deuten"), ("legt nahe", "legen nahe"), ("scheint", "scheinen"), ("mutma\u00dflich",),
          ("potenziell",)]
STRONG = [("prove", "proves", "proved", "proven"), ("demonstrate", "demonstrates", "demonstrated"),
          ("establish", "establishes", "established"), ("clearly",), ("always",), ("never",),
          ("critical", "critically"), ("key",), ("essential",), ("crucial",), ("undoubtedly",),
          ("definitely", "definitively"),
          # German
          ("beweist", "beweisen", "bewiesen"), ("belegt", "belegen"), ("eindeutig",), ("immer",),
          ("nie", "niemals"), ("entscheidend",), ("wesentlich",), ("zweifellos",)]
NEGATION_RE = re.compile(r"(?:\bnot|\bno|n't|\bcannot|\bnicht|\bkein\w*)(?:\W+\w+){0,2}\W+$", re.IGNORECASE)
CITATION_RE = re.compile(r"\[[\d,\s\u2013-]+\]|\([^()]*\b(?:19|20)\d{2}[a-z]?\b[^()]*\)|\bet al\b", re.I)


def _count(forms: tuple, text: str, skip_negated: bool = False) -> int:
    """How often any form of a word occurs; with skip_negated, uses preceded by a negation don't count."""
    n = 0
    for term in forms:
        pat = r"(?<!\w)" + r"\s+".join(re.escape(w) for w in term.split()) + r"(?!\w)"
        for m in re.finditer(pat, text, re.IGNORECASE):
            if not (skip_negated and NEGATION_RE.search(text[max(0, m.start() - 30):m.start()])):
                n += 1
    return n


def style_risk(orig: str, new: str) -> str:
    """Why a style rewrite must stay a comment ('' if it may be a tracked change)."""
    if [c.lower() for c in CITATION_RE.findall(orig)] != [c.lower() for c in CITATION_RE.findall(new)]:
        return "it changes a citation"
    if re.findall(r"\d+", orig) != re.findall(r"\d+", new):
        return "it changes a number"
    dropped = [h[0] for h in HEDGES if _count(h, new) < _count(h, orig)]
    added = [w[0] for w in STRONG if _count(w, new, True) > _count(w, orig, True)]
    if dropped or added:
        q = lambda ws: ", ".join(f"\u201c{w}\u201d" for w in ws[:3])  # noqa: E731
        what = "; ".join(x for x in (f"drops {q(dropped)}" if dropped else "",
                                     f"adds {q(added)}" if added else "") if x)
        return f"it changes how strong the claim is ({what}); check that the evidence supports it"
    return ""


def _apply_merged(span: str, new: str, fixes: list, base: int) -> str:
    """Apply grammar fixes (positions in the paragraph; base = start of span) to the rewrite `new` wherever the
    rewrite kept the original words unchanged. Where the rewrite already changed those words, it is left as is."""
    a, b = TOKEN_RE.findall(span), TOKEN_RE.findall(new)
    sa, sb, p = [], [], 0
    for t in a:
        sa.append(p)
        p += len(t)
    sa.append(p)
    p = 0
    for t in b:
        sb.append(p)
        p += len(t)
    sb.append(p)
    places = []
    blocks = [m for m in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes() if m[0] == "equal"]
    for g in fixes:
        r0, r1 = g["a"] - base, g["b"] - base
        for _, i1, i2, j1, j2 in blocks:
            if sa[i1] <= r0 and r1 <= sa[i2]:
                pos = sb[j1] + (r0 - sa[i1])
                places.append((pos, pos + (r1 - r0), g["new"]))
                break
    for p0, p1, rep in sorted(places, reverse=True):
        new = new[:p0] + rep + new[p1:]
    return new


def annotate_suggestions(meta, blocks, passages, tables, model, out_path) -> str:
    """The suggestions file: spelling/grammar fixes by "Grammar Hermit (grammar)" and style rewrites by
    "Grammar Hermit (style)" as tracked changes, each rewrite with a short comment giving only the reason.
    Grammar fixes inside a rewritten stretch become part of the rewrite (its comment lists them), so rejecting
    the rewrite never silently loses a fix. Rewrites that change numbers or citations, drop a hedge or add a
    strong word stay comments. Structure, tables, figures and names are in the comments file only."""
    ann = Annotator(meta["document"], meta["paras"], alt_comments=False)
    grammar, style = {}, {}
    for ev in _text_findings(ann, blocks, passages, tables, model):
        if ev[0] == "fix":
            _, blk, a, b, orig, new, source, prio, label = ev
            grammar.setdefault(blk, []).append({"a": a, "b": b, "orig": orig, "new": new, "source": source,
                                                "priority": prio, "label": label})
        elif ev[0] == "comment" and ev[5] == "lt":  # possible errors without a safe fix; LT style hints left out
            ann.add_comment(*ev[1:5], author=GRAMMAR_AUTHOR)
        elif ev[0] == "style":
            _, blk, a, b, orig, sugg, kind, why = ev
            style.setdefault(blk, []).append({"a": a, "b": b, "orig": orig, "new": sugg, "kind": kind, "why": why})
        elif ev[0] == "unplaced":
            ann.stats["unplaced"] += 1

    for blk in sorted(set(grammar) | set(style)):
        _suggest_block(ann, blk, grammar.get(blk, []), style.get(blk, []))
    ann.finalize()
    meta["document"].save(str(out_path))
    s = ann.stats
    extra = f", {s['fallbacks']} as comments" if s["fallbacks"] else ""
    extra += f", {s['unplaced']} not placed" if s["unplaced"] else ""
    return (f"{s['grammar']} grammar fix(es) and {s['style']} style change(s) tracked, "
            f"{s['comments']} comment(s){extra}")


def _pick(grammar, idx):
    """The grammar fixes with these indices; where two overlap (LanguageTool vs. the model), the lower
    priority number wins."""
    chosen = []
    for g in sorted((grammar[i] for i in idx), key=lambda g: (g["priority"], g["a"])):
        if not any(g["a"] < c["b"] and c["a"] < g["b"] for c in chosen):
            chosen.append(g)
    return chosen


def _rewrite_edits(ed, orig, new, base):
    """The edits a rewrite will be entered as (paragraph positions), and whether it is one replacement.
    A rewrite of most of the stretch reads better as one replacement, unless that would lose formatting."""
    edits = token_edits(orig, new)
    changed = sum(x1 - x0 for x0, x1, _ in edits)
    e0, e1, rep = _trim_edit(orig, new)
    whole = (len(edits) >= 4 or changed > 0.5 * max(len(orig), 1)) and ed.uniform_format(base + e0, base + e1)
    if whole:
        edits = [(e0, e1, rep)]
    return [(base + x0, base + x1, r) for x0, x1, r in edits], whole


def _format_safe(ed, edits) -> bool:
    """Inserted text takes the formatting of the text it replaces (or next to it). That is wrong when a rewrite
    moves an italic species name, or puts a new word where an italic or superscript word was."""
    main = ed.main_look()
    for x0, x1, rep in edits:
        if x1 > x0 and not ed.uniform_format(x0, x1):
            return False
        gets = ed.look_at(x0) if x1 > x0 else ed.look_near(x0, rep)
        for w in set(re.findall(r"\w+", rep)):
            elsewhere = {ed.look_at(m.start()) for m in re.finditer(rf"(?<!\w){re.escape(w)}(?!\w)", ed.text)}
            elsewhere.discard(None)
            if elsewhere and gets not in elsewhere:
                return False   # the word looks different elsewhere in this paragraph
            if not elsewhere and gets != main:
                return False   # a new word would become italic, bold, superscript, ...
    return True


def _collides(g, edits, base) -> bool:
    """Do the word-level edits of grammar fix g overlap any of the rewrite's edits?"""
    mine = [{"start": g["a"] + x0, "end": g["a"] + x1} for x0, x1, _ in token_edits(g["orig"], g["new"])]
    return any(_overlap(m, {"start": x0, "end": x1}) for m in mine for x0, x1, _ in edits)


def _suggest_block(ann, blk, grammar, style):
    text = ann.editor(blk).text
    digits = lambda g: re.findall(r"\d+", g["orig"]) == re.findall(r"\d+", g["new"])  # noqa: E731
    absorbed, spans = set(), []
    for st in sorted(style, key=lambda x: (x["a"], -x["b"])):
        reason = (st["kind"].strip().capitalize() + ": " if st["kind"].strip() else "") + st["why"].strip()
        proposal = f"Suggested wording: \u201c{st['new']}\u201d\n{reason}"
        if any(st["a"] < q[1] and q[0] < st["b"] for q in spans):
            ann.add_comment(blk, st["a"], st["b"], "Another wording for this text. " + proposal, STYLE_AUTHOR)
            continue
        risk = style_risk(st["orig"], st["new"])
        if risk:
            ann.add_comment(blk, st["a"], st["b"],
                            f"{proposal}\nNot entered as a tracked change because {risk}.", STYLE_AUTHOR)
            ann.stats["fallbacks"] += 1
            continue
        # Word can't put one tracked change on top of another: a grammar fix whose edits collide with the
        # rewrite's edits becomes part of the rewrite (the stretch grows to cover it); fixes elsewhere in the
        # stretch stay separate grammar changes.
        a, b, new, merged = st["a"], st["b"], st["new"], []
        while True:
            body = _apply_merged(text[a:b], new, _pick(grammar, merged), a)
            edits, whole = _rewrite_edits(ann.editor(blk), text[a:b], body, a)
            hit = [i for i, g in enumerate(grammar)
                   if i not in absorbed and i not in merged and digits(g) and _collides(g, edits, a)]
            if not hit:
                break
            for i in hit:
                g = grammar[i]
                if g["a"] < a:
                    new, a = text[g["a"]:a] + new, g["a"]
                if g["b"] > b:
                    new, b = new + text[b:g["b"]], g["b"]
                merged.append(i)
        if any(a < q[1] and q[0] < b for q in spans):  # grown into another rewrite: keep it a comment
            ann.add_comment(blk, st["a"], st["b"], "Another wording for this text. " + proposal, STYLE_AUTHOR)
            continue
        orig, new = text[a:b], body
        if new == orig:
            continue
        also = []
        for g in sorted(_pick(grammar, merged), key=lambda g: g["a"]):
            item = f"\u201c{g['orig']}\u201d \u2192 \u201c{g['new']}\u201d"
            if item not in also:
                also.append(item)
        also_txt = ("\nAlso fixes: " + "; ".join(also)) if also else ""
        ed = ann.editor(blk)
        if not _format_safe(ed, edits):
            ann.add_comment(blk, st["a"], st["b"], f"{proposal}\nNot entered as a tracked change because it would "
                                                   f"change formatting (italics, bold, superscript, ...).", STYLE_AUTHOR)
            ann.stats["fallbacks"] += 1
            continue
        if not all(ed.editable_range(x0, x1) for x0, x1, _ in edits):
            # can't be tracked (citation field, hyperlink, co-authors' changes): the grammar fixes stay separate
            ann.add_comment(blk, st["a"], st["b"], f"{proposal}\nNot entered as a tracked change because "
                                                   f"{_why_not(ed)}.", STYLE_AUTHOR)
            ann.stats["fallbacks"] += 1
            continue
        absorbed.update(merged)
        spans.append((a, b))
        ann.add_fix(blk, a, b, orig, new, "style", 2, author=STYLE_AUTHOR, atomic=True, whole=whole,
                    note=reason + also_txt, fallback=proposal + also_txt, kind="style")
    for i, g in enumerate(grammar):
        if i not in absorbed:
            ann.add_fix(blk, g["a"], g["b"], g["orig"], g["new"], g["source"], g["priority"], g["label"],
                        author=GRAMMAR_AUTHOR)


def _block_from_location(loc: str, pmap: dict, headings: list, fallback: int) -> int:
    m = re.search(r"\bP\s*(\d+)", loc)
    if m and int(m.group(1)) in pmap:
        return pmap[int(m.group(1))]
    low = loc.lower()
    for i, text in headings:
        clean = re.sub(r"^\s*[\d.]+\s*", "", text).strip().lower()
        if len(clean) >= 4 and clean in low:
            return i
    return fallback


def _cell_from_location(loc: str, header: list, cell_blocks: dict):
    """'rows 1 and 2, column 'Purification method'' -> block of the first named cell."""
    row = 1
    m = re.search(r"rows?\s*(\d+)", loc, re.IGNORECASE)
    if m:
        row = int(m.group(1))
    col = 0
    m = re.search(r"column\s*['\"‘“]?([^'\"’”,;]+)", loc, re.IGNORECASE)
    if m:
        name = m.group(1).strip().lower()
        for c, h in enumerate(header):
            if h and (name in h.lower() or h.lower() in name):
                col = c
                break
    for key in ((row, col), (1, col), (0, col), (0, 0)):
        if cell_blocks.get(key):
            return cell_blocks[key][0]
    return None


def _overlap(f, g) -> bool:
    fs, fe, gs, ge = f["start"], f["end"], g["start"], g["end"]
    if fs == fe and gs == ge:      # two insertions: clash only at the same point
        return fs == gs
    if fs == fe:                   # insertion touching or inside the other edit
        return gs <= fs <= ge
    if gs == ge:
        return fs <= gs <= fe
    return fs < ge and gs < fe
