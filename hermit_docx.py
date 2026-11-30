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

W_T, W_DELTEXT, W_R, W_RPR = qn("w:t"), qn("w:delText"), qn("w:r"), qn("w:rPr")
W_INS, W_DEL, W_HYPERLINK = qn("w:ins"), qn("w:del"), qn("w:hyperlink")
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# paragraph children whose text python-docx (and therefore the checkers) don't see: they are barriers
BARRIERS = {qn(t) for t in ("w:fldSimple", "w:ins", "w:del", "w:moveTo", "w:moveFrom", "w:sdt",
                            "w:smartTag", "w:customXml")} | {
    "{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath",
    "{http://schemas.openxmlformats.org/officeDocument/2006/math}oMathPara"}
REVISIONS = {qn(t) for t in ("w:ins", "w:del", "w:moveTo", "w:moveFrom")}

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
    def replace(self, a: int, b: int, new: str) -> bool:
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
            del_el = self.revs.element("w:del")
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
            ins_el = self.revs.element("w:ins")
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

    def element(self, tag: str):
        from docx.oxml import OxmlElement
        el = OxmlElement(tag)
        el.set(qn("w:id"), str(self.next_id))
        el.set(qn("w:author"), AUTHOR)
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
    text, so positions stay valid), then tracked changes from the end of each paragraph backwards."""

    def __init__(self, document, paras):
        self.document = document
        self.paras = paras  # python-docx Paragraph per block index
        self.revs = Revisions(document)
        self.editors, self.fix_requests, self.comment_requests = {}, {}, {}
        self.stats = {"tracked": 0, "comments": 0, "fallbacks": 0, "unplaced": 0}

    def editor(self, block: int) -> ParagraphEditor:
        if block not in self.editors:
            self.editors[block] = ParagraphEditor(self.paras[block], self.revs)
        return self.editors[block]

    # ---------------------------------------------------------------- requests
    def add_comment(self, block: int, a: int, b: int, text: str):
        self.comment_requests.setdefault(block, []).append((a, b, text))

    def add_paragraph_comment(self, block: int, text: str):
        self.add_comment(block, 0, len(self.editor(block).text), text)

    def add_fix(self, block: int, a: int, b: int, orig: str, new: str, source: str, priority: int, label: str = ""):
        """A correction of text[a:b] (== orig) to new, broken down into word-level edits.
        Corrections that change a number (figure numbers, values, units) become comments instead."""
        if re.findall(r"\d+", orig) != re.findall(r"\d+", new):
            note = f" ({label})" if label else ""
            self.add_comment(block, a, b, f"Suggested fix from {source}: \u201c{orig}\u201d \u2192 \u201c{new}\u201d{note}\n"
                                          f"Not entered as a tracked change because it changes a number.")
            self.stats["fallbacks"] += 1
            return
        for e0, e1, rep in token_edits(orig, new):
            self.fix_requests.setdefault(block, []).append({
                "start": a + e0, "end": a + e1, "new": rep, "source": source, "priority": priority,
                "label": label, "orig_text": orig, "new_full": new, "span": (a, b)})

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
            fixes = sorted(self.fix_requests.get(block, []), key=lambda f: (f["priority"], f["start"]))
            accepted = []
            for f in fixes:
                clash = next((g for g in accepted if _overlap(f, g)), None)
                if clash is None:
                    accepted.append(f)
                elif (clash["start"], clash["end"], clash["new"]) != (f["start"], f["end"], f["new"]):
                    a, b = f["span"]
                    note = f" ({f['label']})" if f.get("label") else ""
                    alt = (f"Alternative from {f['source']}: “{f['orig_text']}” → "
                           f"“{f['new_full']}”{note}")
                    if alt not in [c[2] for c in comments]:
                        comments.append((a, b, alt))
            doable = []
            for f in accepted:
                if ed.editable_range(f["start"], f["end"]):
                    doable.append(f)
                    continue
                why = ("this paragraph already contains tracked changes" if ed.has_revisions
                       else "it touches a citation, field or hyperlink")
                note = f" ({f['label']})" if f.get("label") else ""
                a, b = f["span"]
                comment = (f"Suggested fix from {f['source']}: “{f['orig_text']}” → "
                           f"“{f['new_full']}”{note}\nNot entered as a tracked change because {why}.")
                if comment not in [c[2] for c in comments]:  # one comment per correction, not per word
                    comments.append((a, b, comment))
                self.stats["fallbacks"] += 1
            for a, b, text in comments:
                self._write_comment(block, a, b, text)
            for f in sorted(doable, key=lambda f: (f["start"], f["end"]), reverse=True):
                if ed.replace(f["start"], f["end"], f["new"]):
                    self.stats["tracked"] += 1
                else:
                    self.stats["unplaced"] += 1

    def _write_comment(self, block: int, a: int, b: int, text: str):
        ed = self.editor(block)
        runs = ed.comment_runs(a, b)
        if not runs:
            self.stats["unplaced"] += 1
            return
        par = self.paras[block]
        self.document.add_comment([Run(runs[0], par), Run(runs[-1], par)], text=text, author=AUTHOR,
                                  initials=INITIALS)
        ed.rebuild()
        self.stats["comments"] += 1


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


def annotate(meta, blocks, passages, structure, figure_issues, tables, model, body_start,
             heading_level, table_cell_prefix, out_path) -> str:
    """Write all findings for one document into a copy and save it to out_path. Returns a short summary."""
    ann = Annotator(meta["document"], meta["paras"])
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
                    ann.stats["unplaced"] += 1
                    continue
            if _lt_is_fix(item):
                ann.add_fix(blk, a, a + len(orig), orig, item["replacements"][0], "LanguageTool", 0, item["explanation"])
            else:
                sugg = (item.get("replacements") or [""])[0]
                extra = f"\nSuggestion: “{sugg}”" if sugg.strip() not in ("", "-") else ""
                ann.add_comment(blk, a, a + len(orig), f"LanguageTool: {item['explanation']}{extra}")
        for item in r["checks"].get(f"{model} · spelling", []):
            if item.get("type") == "error" or not item.get("found", True) or not item["original"]:
                continue
            blk, a = locate(idxs, item["original"])
            if a < 0:
                ann.stats["unplaced"] += 1
                continue
            ann.add_fix(blk, a, a + len(item["original"]), item["original"], item["suggestion"], model_src, 1,
                        item.get("explanation", ""))
        for item in r["checks"].get(f"{model} · style", []):
            if item.get("type") == "error" or not item.get("found", True) or not item["original"]:
                continue
            blk, a = locate(idxs, item["original"])
            if a < 0:
                ann.stats["unplaced"] += 1
                continue
            ann.add_comment(blk, a, a + len(item["original"]),
                            f"Style suggestion ({item.get('type', '')}): “{item['suggestion']}”\n"
                            f"Why: {item.get('explanation', '')}")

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
                    ann.add_paragraph_comment(blk, f"Table consistency ({f.get('where', '')}): {f['explanation']}\n"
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
                        ann.add_comment(blk, a, a + len(f["original"]), _lt_comment(f))
                    else:
                        new = f["replacements"][0] if is_lt else f["suggestion"]
                        ann.add_fix(blk, a, a + len(f["original"]), f["original"], new,
                                    "LanguageTool" if is_lt else model_src, 0 if is_lt else 1, f.get("explanation", ""))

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

    ann.finalize()
    meta["document"].save(str(out_path))
    s = ann.stats
    extra = f", {s['fallbacks']} fix(es) as comments" if s["fallbacks"] else ""
    extra += f", {s['unplaced']} not placed" if s["unplaced"] else ""
    return f"{s['tracked']} tracked change(s), {s['comments']} comment(s){extra}"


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
