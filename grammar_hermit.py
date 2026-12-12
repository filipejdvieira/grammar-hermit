#!/usr/bin/env python3
"""
Grammar Hermit - an offline proofreader for confidential documents.

Checks documents (.docx, .txt, .md) on your own machine and writes one HTML report.
Nothing leaves the machine: every request goes to 127.0.0.1 (LanguageTool and a local Ollama model).

Tasks:
  spelling  LanguageTool + a local LLM propose spelling, grammar and punctuation fixes;
            Word tables are checked separately, cell by cell, plus a consistency review per table
  style     the local LLM proposes alternative wording (clarity, concision, tone, ...)
            tuned to the document type (paper, review, grant, general)
  structure the local LLM reviews the outline (headings + first sentence of each paragraph)
  figures   rule-based check that figure and table numbers in the text match the captions

Your documents are never modified. For .docx files, Grammar Hermit also writes two annotated copies:
  <name>_hermit_comments.docx     spelling/grammar fixes as tracked changes, everything else as comments
  <name>_hermit_suggestions.docx  spelling/grammar fixes and style rewrites as tracked changes (two authors)
and <report>_findings.json, from which either copy can be made again later without the model (--rebuild).

Examples:
    hermit paper.docx --language en-US --doc-type paper
    hermit review.docx --tasks spelling style structure figures --doc-type review --language en-US
    hermit antrag.docx --tasks spelling style --doc-type grant --context "DFG Sachbeihilfe"
    hermit paper.docx --tasks figures            # no GPU needed
    hermit --rebuild report_findings.json --word-output suggestions   # seconds, no model

Grammar Hermit - Copyright 2026 Filipe José Dias Vieira - https://github.com/filipejdvieira/grammar-hermit
Licensed under the PolyForm Strict License 1.0.0 (noncommercial use only, no changes or redistribution).
See LICENSE and README.md.
"""

__version__ = "0.2.2"

import argparse
import difflib
import hashlib
import io
import os
import html
import json
import re
import sys
import time
from pathlib import Path

import requests

import hermit_names

try:
    import docx  # python-docx
    from docx.table import Table
    from docx.text.paragraph import Paragraph
except ImportError:
    docx = None

# default model: set by setup.sh in the `hermit` command (HERMIT_MODEL), or ministral-3:14b
DEFAULT_MODELS = [os.environ.get("HERMIT_MODEL") or "ministral-3:14b"]
OLLAMA_URL = "http://127.0.0.1:11434"
LT_URL = "http://127.0.0.1:8081"
ALL_TASKS = ["spelling", "style", "structure", "figures"]

LANGUAGE_NAMES = {
    "de": "German (current official spelling rules, as in Duden)",
    "de-DE": "German as used in Germany (current official spelling rules, as in Duden)",
    "de-AT": "German as used in Austria (current official spelling rules)",
    "de-CH": "Swiss Standard German (no ß; current official spelling rules)",
    "en-US": "American English",
    "en-GB": "British English",
    "fr": "French",
}

# ---------------------------------------------------------------- prompts

SPELLING_PROMPT = """You are a meticulous proofreader for {language}.
You receive a passage from a confidential document. Find errors in:
- spelling (orthography), including capitalisation and compound words
- grammar (agreement, case, verb forms)
- punctuation (especially comma rules)

Strict rules:
- Do NOT rewrite for style, tone or clarity. Only fix real errors.
- Do NOT change names, technical terms, abbreviations, numbers or quotes unless clearly misspelled.
- "original" must be copied EXACTLY from the passage, character for character, and be as short as
  possible while still unique (usually the word or a few words around the error).
- "suggestion" is the corrected version of exactly that text.
- If there are no errors, return an empty list.
- Plain text only: no Markdown, no ** or other formatting marks anywhere in the JSON values.
- Write each "explanation" in one short sentence, in the same language as the passage.
- Acronyms, gene/protein names, chemical names and Latin species names are correct unless obviously mistyped.{known_terms}

Respond ONLY with JSON in this shape:
{{"corrections": [{{"original": "...", "suggestion": "...", "type": "spelling|grammar|punctuation", "explanation": "..."}}]}}"""

DOC_TYPE_GUIDANCE = {
    "grant": """The passage comes from a GRANT PROPOSAL. Reviewers read many proposals quickly and score them.
Good grant writing here means:
- aims, objectives and expected outcomes stated concretely and confidently (no vague "we hope to", "it might be interesting")
- active voice and clear ownership ("we will measure ..." rather than "measurements will be carried out")
- short sentences; one idea per sentence; the key point first
- the significance and novelty made explicit for a non-specialist reviewer
- consistent terminology for aims, work packages and methods
- no unnecessary jargon, filler words or repetition""",
    "paper": """The passage comes from a SCIENTIFIC PAPER. Good scientific writing here means:
- precise, concise wording; remove redundancy and filler ("in order to" -> "to", "it is important to note that")
- claims hedged in proportion to the evidence: flag overstatement ("proves", "clearly shows") and needless over-hedging
- consistent terminology: the same concept always has the same name
- conventional tense: methods and own results in past tense, established knowledge in present tense
- clear logical flow between sentences (explicit connectors where the link is not obvious)
- abbreviations defined at first use""",
    "review": """The passage comes from a REVIEW ARTICLE. Good review writing here means:
- synthesis across studies ("Three studies agree that ...; one reports the opposite") rather than listing them one by one
- each paragraph opens with the point it makes, not with the name of a study
- claims hedged in proportion to the evidence; disagreements between studies stated clearly
- consistent terminology: the same concept always has the same name
- present tense for established knowledge, past tense for what a specific study did or found
- precise, concise wording without filler""",
    "general": """The passage comes from a professional document. Good writing here means:
- clear, concise sentences with the key point first
- consistent terminology
- appropriate, professional tone
- no filler words or unnecessary repetition""",
}

STYLE_PROMPT = """You are an experienced editor for {language}.
{guidance}
{context}
Propose improvements to the WORDING of the passage you receive.

Strict rules:
- Propose at most {max_suggestions} suggestions: only the ones with the biggest effect on readability or persuasiveness.
- NEVER change the meaning, facts, numbers, units, names, citations, figure/table references or technical terms.
- NEVER add claims, examples or information that are not in the passage.
- Keep the strength of every claim: never turn hedged wording ("is implicated in", "may", "suggests", "is thought to",
  "could") into stronger wording ("mediates", "shows", "proves"), and never add intensifiers ("critical", "key").
- Plain text only: no Markdown, no ** or other formatting marks anywhere in the JSON values.
- Do not report spelling or grammar errors; another tool handles those.
- "original" must be copied EXACTLY from the passage, character for character: a phrase or at most one sentence.
- "suggestion" is your rewritten version of exactly that text, in the same language.
- "reason" says in one short sentence, in the same language as the passage, why the new wording is better for the
  reader. Don't list or quote the changes (the reader sees them), and don't mention spelling or grammar.
- If the passage is already well written, return an empty list. Do not invent problems.

Respond ONLY with JSON in this shape:
{{"suggestions": [{{"original": "...", "suggestion": "...", "category": "clarity|concision|tone|terminology|flow|hedging", "reason": "..."}}]}}"""

SPELLING_SCHEMA = {
    "type": "object",
    "properties": {"corrections": {"type": "array", "items": {
        "type": "object",
        "properties": {
            "original": {"type": "string"},
            "suggestion": {"type": "string"},
            "type": {"type": "string", "enum": ["spelling", "grammar", "punctuation"]},
            "explanation": {"type": "string"},
        },
        "required": ["original", "suggestion", "type", "explanation"]}}},
    "required": ["corrections"],
}

STYLE_SCHEMA = {
    "type": "object",
    "properties": {"suggestions": {"type": "array", "items": {
        "type": "object",
        "properties": {
            "original": {"type": "string"},
            "suggestion": {"type": "string"},
            "category": {"type": "string",
                         "enum": ["clarity", "concision", "tone", "terminology", "flow", "hedging"]},
            "reason": {"type": "string"},
        },
        "required": ["original", "suggestion", "category", "reason"]}}},
    "required": ["suggestions"],
}


# ---------------------------------------------------------------- reading files

TABLE_CELL = "TableCell|"  # style prefix for paragraphs inside tables


def _cell_text(cell) -> str:
    return "\n".join(p.text for p in cell.paragraphs).strip()


def read_docx(path: Path, data: bytes | None = None):
    """Read a .docx in document order (from data, the file's bytes, if given). Returns (blocks, tables, meta):
    blocks = [(paragraph_text, style_name)] with empty paragraphs removed; paragraphs inside tables have their
             style prefixed with TABLE_CELL (used by the structure outline and the figure check)
    tables = [{"rows": [[cell, ...], ...], "caption": str, "block": index of the table's first block}]
    meta = {"document", "paras", "italics", "data" (the bytes read), "sha256"}"""
    if data is None:
        data = path.read_bytes()  # kept, so the Word copies are made from exactly the version that was checked
    document = docx.Document(io.BytesIO(data))
    blocks, tables, last_para, await_caption = [], [], "", False
    paras = []    # the python-docx Paragraph behind each block (for the annotated Word copy)
    italics = []  # italic words of each block (species names, genes, Latin terms, emphasis)
    for child in document.element.body.iterchildren():
        tag = child.tag.rsplit("}", 1)[-1]
        if tag == "p":
            p = Paragraph(child, document)
            text = p.text.strip()
            if not text:
                continue
            blocks.append((text, p.style.name if p.style is not None else ""))
            paras.append(p)
            italics.append(hermit_names.italic_words(p))
            if await_caption:  # caption placed below the table
                cap = CAPTION_RE.match(text)
                if cap and kind_of(cap.group(1)) == "table":
                    tables[-1]["caption"] = text
                await_caption = False
            last_para = text
        elif tag == "tbl":
            table = Table(child, document)
            rows, seen = [], {}  # seen: cell element -> its block indices (merged cells repeat)
            cell_blocks = {}     # (row, col) in `rows` -> block indices of the cell's paragraphs
            start = len(blocks)
            for row in table.rows:
                cells, row_seen, row_blocks = [], set(), []
                for cell in row.cells:
                    if cell._tc in row_seen:  # horizontally merged: the same cell repeats within the row
                        continue
                    row_seen.add(cell._tc)
                    cells.append(_cell_text(cell))
                    if cell._tc not in seen:
                        idx = []
                        for cp in cell.paragraphs:
                            if cp.text.strip():
                                idx.append(len(blocks))
                                blocks.append((cp.text.strip(),
                                               TABLE_CELL + (cp.style.name if cp.style is not None else "")))
                                paras.append(cp)
                                italics.append(hermit_names.italic_words(cp))
                        seen[cell._tc] = idx
                    row_blocks.append(seen[cell._tc])
                if any(cells):
                    for c, idx in enumerate(row_blocks):
                        cell_blocks[(len(rows), c)] = idx
                    rows.append(cells)
            cap = CAPTION_RE.match(last_para) if last_para else None
            caption = last_para if cap and kind_of(cap.group(1)) == "table" else ""
            if rows:
                tables.append({"rows": rows, "caption": caption, "block": start, "cell_blocks": cell_blocks})
                await_caption = not caption
            last_para = ""
    return blocks, tables, {"document": document, "paras": paras, "italics": italics, "data": data,
                            "sha256": hashlib.sha256(data).hexdigest()}


def read_document(path: Path):
    """Return (blocks, tables, meta) for a .docx, .txt or .md file. Text files have no tables and no meta.
    Markdown headings ('## Methods') get the style name 'Heading 2'."""
    suffix = path.suffix.lower()
    if suffix == ".docx":
        if docx is None:
            sys.exit("python-docx is missing: pip install python-docx")
        return read_docx(path)
    if suffix in {".txt", ".md"}:
        text = path.read_text(encoding="utf-8", errors="replace").replace("\r\n", "\n")
        blocks = []
        for p in text.split("\n\n"):
            for line_block in re.split(r"\n(?=#{1,6}\s)", p):  # a heading line may sit right above text
                m = re.match(r"^(#{1,6})\s+(.*?)(?:\n(.*))?$", line_block.strip(), re.S)
                if m:
                    blocks.append((m.group(2), f"Heading {len(m.group(1))}"))
                    if m.group(3):
                        blocks.append((m.group(3), ""))
                else:
                    blocks.append((line_block, ""))
        return [(t.strip(), st) for t, st in blocks if t.strip()], [], None
    raise ValueError(f"unsupported file type: {path.name} (use .docx, .txt or .md)")


def read_blocks(path: Path) -> list[tuple[str, str]]:
    return read_document(path)[0]


def make_chunks(paragraphs: list[str], max_chars: int) -> list[str]:
    """Group paragraphs into chunks of roughly max_chars, never splitting a paragraph."""
    chunks, current = [], ""
    for p in paragraphs:
        if current and len(current) + len(p) + 2 > max_chars:
            chunks.append(current)
            current = p
        else:
            current = f"{current}\n\n{p}" if current else p
    if current:
        chunks.append(current)
    return chunks


def make_chunks_meta(items: list[tuple[str, int]], max_chars: int) -> list[tuple[str, list[int]]]:
    """Like make_chunks, but for (paragraph_text, block_index) items; keeps the block indices."""
    chunks, cur_text, cur_idx = [], "", []
    for text, idx in items:
        if cur_text and len(cur_text) + len(text) + 2 > max_chars:
            chunks.append((cur_text, cur_idx))
            cur_text, cur_idx = text, [idx]
        else:
            cur_text = f"{cur_text}\n\n{text}" if cur_text else text
            cur_idx = cur_idx + [idx]
    if cur_text:
        chunks.append((cur_text, cur_idx))
    return chunks


def collect_files(inputs: list[str]) -> list[Path]:
    files = []
    for item in inputs:
        p = Path(item)
        if p.is_dir():
            files.extend(sorted(f for f in p.iterdir()
                                if f.suffix.lower() in {".docx", ".txt", ".md"}
                                and not f.name.startswith("~$")))
        elif p.exists():
            files.append(p)
        else:
            print(f"warning: {item} not found, skipped", file=sys.stderr)
    return files


# ---------------------------------------------------------------- structure review

STRUCTURE_GUIDANCE = {
    "paper": """The document is a SCIENTIFIC PAPER. Check in particular:
- the usual order (Introduction, Methods, Results, Discussion, Conclusion) or a justified variant
- the abstract states background, aim, methods, key results (with numbers) and the conclusion
- the introduction moves from the general problem to the gap and ends with a clear aim or research question
- results are presented in the same order as the methods, and each result section starts with its finding
- the discussion opens with the main finding, compares with other work, and names limitations
- the conclusion answers the aim and does not introduce new results
- every paragraph starts with a sentence that states its point (topic sentence)""",
    "grant": """The document is a GRANT PROPOSAL. Check in particular:
- the summary states the problem, the aim, the approach and the expected outcome
- objectives or aims are explicit, numbered and named consistently throughout
- the work plan (work packages, milestones) maps clearly onto the objectives
- significance and novelty are made explicit, not left for the reviewer to infer
- preliminary work shows feasibility; risks and fallback plans are addressed
- each section starts with its main point; reviewers skim
- nothing a reviewer expects is missing (e.g. timeline, team/expertise, expected impact)""",
    "review": """The document is a REVIEW ARTICLE (not original research, so it has no Methods/Results of its own
unless it is a systematic review). Check in particular:
- the abstract states the topic, why a review is needed now, the scope, the main themes or conclusions, and the outlook
- the introduction establishes why the topic matters, what is unclear or new, and ends with the aim and scope of the
  review (ideally also how it is organised)
- if it is a systematic or scoping review: a section on how the literature was searched and selected
- the body is organised by themes or questions, each section opening with its main point, and synthesises studies
  rather than describing them one after another
- tables and figures that summarise studies are introduced and explained in the text
- conflicting findings and limitations of the evidence are discussed
- it ends with knowledge gaps and future directions, and a conclusion that answers the stated aim""",
    "general": """Check in particular:
- the beginning states the purpose of the document
- sections follow a logical order, and nothing important is missing
- each section and paragraph starts with its main point
- the end draws a conclusion or states the next steps""",
}

STRUCTURE_PROMPT = """You are an experienced editor reviewing the STRUCTURE of a document written in {language}.
You do not see the full text. You see its outline: every heading, and for every paragraph its number (P1, P2, ...)
and first sentence. Tables are shown as a single line [Table ...]. Paragraphs before the abstract or the first main
heading are usually front matter (title, authors, affiliations, keywords); do not judge them as content. {abstract_note}
{guidance}
{context}
Rules:
- Judge structure, order, completeness and logical flow. Do NOT comment on spelling, grammar or wording.
- Only report problems you can see in the outline. If something might be in the full text but not in the
  first sentences, say "check whether ..." rather than claiming it is missing.
- "location" names the heading or paragraph number(s) concerned (e.g. "P14-P17" or "Methods"), or "whole document".
- Give at most {max_findings} findings, the most important first. If the structure is good, say so and give few or none.
- Write "overall", "issue" and "suggestion" in the same language as the document, as plain text without Markdown.

Respond ONLY with JSON in this shape:
{{"overall": "2-4 sentences", "findings": [{{"location": "...", "issue": "...", "suggestion": "...", "priority": "high|medium|low"}}]}}"""

STRUCTURE_SCHEMA = {
    "type": "object",
    "properties": {
        "overall": {"type": "string"},
        "findings": {"type": "array", "items": {
            "type": "object",
            "properties": {
                "location": {"type": "string"},
                "issue": {"type": "string"},
                "suggestion": {"type": "string"},
                "priority": {"type": "string", "enum": ["high", "medium", "low"]},
            },
            "required": ["location", "issue", "suggestion", "priority"]}},
    },
    "required": ["overall", "findings"],
}

HEADING_RE = re.compile(r"^(heading|überschrift|title|titel)\s*(\d*)", re.IGNORECASE)
ABSTRACT_RE = re.compile(r"\b(abstract|summary|zusammenfassung|kurzfassung)\b", re.IGNORECASE)
SENTENCE_END = re.compile(r"(?<=[.!?])\s+(?=[A-ZÄÖÜ0-9\"„(])")


def heading_level(style: str):
    m = HEADING_RE.match(style.strip())
    if not m:
        return None
    return int(m.group(2)) if m.group(2) else 0


NO_SENTENCE_END = {"fig", "figs", "approx", "resp", "abb", "bzw", "vgl", "inkl", "ggf", "usw", "e.g", "i.e", "z.b",
                   "u.a", "d.h", "sp", "spp", "var", "nr", "dr", "prof", "ca", "st", "vol", "pp", "eq", "ref", "refs", "no"}


def first_sentence(text: str, limit: int) -> str:
    """First sentence of text, not fooled by initials ('A. Author') or abbreviations ('Fig. 2', 'et al.')."""
    text = text.strip()
    sentence = text
    for m in SENTENCE_END.finditer(text):
        before = text[:m.start()]
        word = before.split()[-1] if before.split() else ""
        core = word.rstrip(".!?").lower()
        if word.endswith(".") and core.isdigit() and len(before.split()) <= 2:
            continue  # "1. Smith ...", "Table 1. Signal molecules ..."
        if word.endswith(".") and ((len(core) == 1 and core.isalpha()) or core in NO_SENTENCE_END
                                   or before.lower().endswith("et al.")):
            continue
        sentence = before
        break
    return sentence if len(sentence) <= limit else sentence[:limit].rstrip() + "\u2026"


def build_outline(blocks: list[tuple[str, str]], num_ctx: int):
    """Return (outline_text, abstract_text, n_headings, n_paragraphs, truncated), shortened to fit the context
    window. Very long documents are cut off at the end; 'truncated' is then True."""
    budget = max(4000, (num_ctx - 3000) * 3)  # characters; ~3 chars per token, room for prompt + answer
    items, abstract, in_abstract = [], [], False
    for text, style in blocks:
        if style.startswith(TABLE_CELL):
            if items and items[-1][0] == "t":
                items[-1] = ("t", items[-1][1] + 1, items[-1][2])
            else:
                items.append(("t", 1, text))
            continue
        level = heading_level(style)
        if level is not None:
            items.append(("h", level, text))
            in_abstract = bool(ABSTRACT_RE.search(text))
        else:
            if any(c in style.lower() for c in CAPTION_STYLES) or CAPTION_RE.match(text):
                text = "[caption] " + text
            items.append(("p", 0, text))
            if in_abstract:
                abstract.append(text)
    n_head = sum(1 for k, _, _ in items if k == "h")
    n_par = sum(1 for k, _, _ in items if k == "p")
    abstract_text = "\n".join(abstract)[:2000]
    for limit in (220, 140, 90, 60):
        lines, pn, tn = [], 0, 0
        for kind, level, text in items:
            if kind == "t":
                tn += 1
                lines.append(f"  [Table T{tn}: {level} cells, first cell: {first_sentence(text, 60)}]")
            elif kind == "h":
                lines.append(f"TITLE: {text}" if level == 0 else f"{'#' * level} {text}")
            else:
                pn += 1
                lines.append(f"  P{pn}: {first_sentence(text, limit)}")
        outline = "\n".join(lines)
        if len(outline) + len(abstract_text) <= budget:
            break
    room = budget - len(abstract_text)
    truncated = len(outline) > room
    if truncated:
        outline = outline[:outline.rfind("\n", 0, room)] + "\n[... outline cut off here: document too long ...]"
    return outline, abstract_text, n_head, n_par, truncated


def check_structure_llm(blocks, model, args):
    outline, abstract, n_head, n_par, truncated = build_outline(blocks, args.num_ctx)
    notes = []
    if abstract:
        notes.append("The full text of the abstract/summary is given separately after the outline.")
    if n_head == 0:
        notes.append("The document has no formatted headings, so the outline shows paragraphs only.")
    if truncated:
        notes.append("The outline is cut off before the end of the document; do not report the missing end as missing.")
    context = f"Context about this document: {args.context}\n" if args.context else ""
    system = STRUCTURE_PROMPT.format(language=LANGUAGE_NAMES.get(args.language, args.language),
                                     abstract_note=" ".join(notes), guidance=STRUCTURE_GUIDANCE[args.doc_type],
                                     context=context, max_findings=args.max_structure)
    user = f"OUTLINE\n{outline}"
    if abstract:
        user += f"\n\nFULL ABSTRACT / SUMMARY\n{abstract}"
    data, err = call_ollama(model, system, user, STRUCTURE_SCHEMA, args.ollama_url, args.num_ctx, 0.2, 2000)
    result = {"outline": outline, "n_headings": n_head, "n_paragraphs": n_par, "truncated": truncated}
    if err:
        result.update(overall=err, findings=[], error=True)
        return result
    order = {"high": 0, "medium": 1, "low": 2}
    findings = sorted(data.get("findings", []), key=lambda f: order.get(f.get("priority"), 3))
    result.update(overall=str(data.get("overall", "")), findings=findings, error=False)
    return result


# ---------------------------------------------------------------- front matter and references

START_RE = re.compile(r"^\s*(\d+\.?\s*)?(abstract|summary|zusammenfassung|kurzfassung)\s*:?\s*$", re.IGNORECASE)
END_RE = re.compile(r"^\s*(\d+\.?\s*)?(references|reference list|bibliography|literature cited|works cited|"
                    r"literatur|literaturverzeichnis|quellen|quellenverzeichnis)\s*:?\s*$", re.IGNORECASE)


AFTER_REFS_RE = re.compile(r"^\s*(tables?|figures?|figure legends?|figure captions?|legends?|supplementary\b.*|"
                           r"tabellen|abbildungen|abbildungsverzeichnis|tabellenverzeichnis)\s*:?\s*$", re.IGNORECASE)


def body_range(blocks: list[tuple[str, str]], skip_front: bool, skip_refs: bool) -> tuple[int, int, int]:
    """Return (start, ref_start, ref_end). The main text is blocks[start:ref_start] + blocks[ref_end:]:
    it starts at the 'Abstract' line (if found among the first 80 paragraphs) and leaves out the reference list,
    which runs from 'References' up to the next table, caption or heading (journals often put tables and
    figure legends after the references)."""
    start, ref_start, ref_end = 0, len(blocks), len(blocks)
    if skip_front:
        for i, (text, _) in enumerate(blocks[:80]):
            if START_RE.match(text):
                start = i
                break
    if skip_refs:
        for i in range(len(blocks) - 1, start, -1):
            if END_RE.match(blocks[i][0]):
                ref_start = i
                break
        if ref_start < len(blocks):
            for j in range(ref_start + 1, len(blocks)):
                text, style = blocks[j]
                if (style.startswith(TABLE_CELL) or CAPTION_RE.match(text) or heading_level(style) is not None
                        or AFTER_REFS_RE.match(text)):
                    ref_end = j
                    break
    return start, ref_start, ref_end


# ---------------------------------------------------------------- figure / table check

# keyword -> kind. Longer forms first so "Abbildungen" wins over "Abb".
REF_WORDS = [
    (r"Abbildungen|Abbildung|Abb\.", "figure"),
    (r"Figures|Figure|Figs\.|Fig\.", "figure"),
    (r"Tabellen|Tabelle|Tab\.", "table"),
    (r"Tables|Table", "table"),
]
KIND_LABEL = {"figure": "Figure", "table": "Table"}
NUM = r"S?\d+[a-z]?"
NUM_LIST = rf"{NUM}(?:\s*(?:[-–—]|,|\band\b|\bund\b|&|\bbis\b|\bto\b)\s*{NUM})*"
MENTION_RE = re.compile(rf"\b({'|'.join(w for w, _ in REF_WORDS)})\s*({NUM_LIST})", re.IGNORECASE)
CAPTION_RE = re.compile(rf"^\s*({'|'.join(w for w, _ in REF_WORDS)})\s*({NUM})\s*([.:|–—-])",
                        re.IGNORECASE)
CAPTION_STYLES = ("caption", "beschriftung", "legende")


def kind_of(word: str) -> str:
    for pattern, kind in REF_WORDS:
        if re.fullmatch(pattern, word, re.IGNORECASE):
            return kind
    return "figure"


def parse_number(token: str):
    """'3b' -> (False, 3); 'S2' -> (True, 2)."""
    m = re.fullmatch(r"(S?)(\d+)[a-z]?", token.strip(), re.IGNORECASE)
    if not m:
        return None
    return bool(m.group(1)), int(m.group(2))


def expand_numbers(num_list: str):
    """'2-4, 6 und 7b' -> [(False,2),(False,3),(False,4),(False,6),(False,7)]."""
    out = []
    parts = re.split(r"(\s*[-–—]\s*|\s+bis\s+|\s+to\s+)", num_list)
    i = 0
    while i < len(parts):
        piece = parts[i]
        nums = [parse_number(t) for t in re.split(r"\s*(?:,|\band\b|\bund\b|&)\s*", piece, flags=re.IGNORECASE)]
        nums = [n for n in nums if n]
        if i + 2 < len(parts) and nums:  # range: last number of this piece .. first of the next
            nxt = [parse_number(t) for t in re.split(r"\s*(?:,|\band\b|\bund\b|&)\s*", parts[i + 2],
                                                     flags=re.IGNORECASE)]
            nxt = [n for n in nxt if n]
            out.extend(nums[:-1])
            if nxt and nxt[0][0] == nums[-1][0] and 0 <= nxt[0][1] - nums[-1][1] <= 50:
                out.extend((nums[-1][0], k) for k in range(nums[-1][1], nxt[0][1] + 1))
                parts[i + 2] = re.sub(rf"^\s*{NUM}", "", parts[i + 2], count=1)
            else:
                out.append(nums[-1])
            i += 2
            continue
        out.extend(nums)
        i += 1
    return out


def snippet(text: str, start: int, end: int, width: int = 60) -> str:
    a, b = max(0, start - width), min(len(text), end + width)
    return ("…" if a > 0 else "") + text[a:b] + ("…" if b < len(text) else "")


def check_figures(blocks: list[tuple[str, str]], index: list[int] | None = None) -> list[dict]:
    """Compare figure/table captions with the references in the body text.
    index: the original block number of each entry in blocks (for placing comments in the Word copy)."""
    index = index if index is not None else list(range(len(blocks)))
    captions = {"figure": [], "table": []}          # [(number, text, block)]
    first_mention = {"figure": {}, "table": {}}     # number -> (order, snippet, block, matched words)
    supplementary = set()
    order = 0

    for (text, style), bi in zip(blocks, index):
        is_caption_style = any(s in style.lower() for s in CAPTION_STYLES)
        cap = CAPTION_RE.match(text)
        if cap is None and is_caption_style:
            cap = re.match(rf"^\s*({'|'.join(w for w, _ in REF_WORDS)})\s*({NUM})", text, re.IGNORECASE)
        if cap:
            parsed = parse_number(cap.group(2))
            if parsed and not parsed[0]:
                captions[kind_of(cap.group(1))].append((parsed[1], text[:120], bi))
            continue  # captions are not counted as mentions
        for m in MENTION_RE.finditer(text):
            kind = kind_of(m.group(1))
            for is_supp, n in expand_numbers(m.group(2)):
                if is_supp:
                    supplementary.add(f"{KIND_LABEL[kind]} S{n}")
                    continue
                order += 1
                first_mention[kind].setdefault(n, (order, snippet(text, m.start(), m.end()), bi, m.group(0)))

    issues = []
    for kind in ("figure", "table"):
        label = KIND_LABEL[kind]
        nums = [n for n, _, _ in captions[kind]]
        cap_block = {}
        for n, _, b in captions[kind]:
            cap_block.setdefault(n, b)
        mentioned = first_mention[kind]
        if not nums and not mentioned:
            continue
        if not nums:
            first = min(mentioned.values(), key=lambda v: v[0])
            issues.append({"level": "warning", "message":
                           f"{label}s are mentioned in the text, but no {label.lower()} captions were found. "
                           f"Captions inside text boxes or in a separate file can't be read; check by hand.",
                           "block": first[2], "anchor": first[3]})
            continue
        # duplicates and gaps in caption numbering
        dupes = sorted({n for n in nums if nums.count(n) > 1})
        for n in dupes:
            second = [b for m, _, b in captions[kind] if m == n][1]
            issues.append({"level": "error", "message": f"Two or more captions are numbered {label} {n}.",
                           "block": second, "anchor": ""})
        missing = [n for n in range(1, max(nums) + 1) if n not in nums]
        if missing:
            after = min((n for n in nums if n > missing[0]), default=max(nums))
            issues.append({"level": "error", "message":
                           f"{label} captions skip number(s) {', '.join(map(str, missing))}.",
                           "block": cap_block.get(after), "anchor": ""})
        if nums != sorted(nums):
            bad = next(b for (n1, _, _), (n2, _, b) in zip(captions[kind], captions[kind][1:]) if n2 < n1)
            issues.append({"level": "error", "message":
                           f"{label} captions are out of order in the document: {', '.join(map(str, nums))}.",
                           "block": bad, "anchor": ""})
        # references without caption
        for n, (_, where, b, words) in sorted(mentioned.items()):
            if n not in nums:
                issues.append({"level": "error", "message": f"{label} {n} is referenced but has no caption.",
                               "where": where, "block": b, "anchor": words})
        # captions never referenced
        for n, cap_text, b in captions[kind]:
            if n not in mentioned:
                issues.append({"level": "warning", "message": f"{label} {n} has a caption but is never referenced "
                               f"in the text.", "where": cap_text, "block": b, "anchor": ""})
        # first mentions should run 1, 2, 3, ...
        by_order = [n for n, _ in sorted(mentioned.items(), key=lambda kv: kv[1][0]) if n in nums]
        for prev, cur in zip(by_order, by_order[1:]):
            if cur < prev:
                issues.append({"level": "info", "message":
                               f"{label} {cur} is first referenced after {label} {prev}. Many journals and "
                               f"funders expect figures to be numbered in order of first mention.",
                               "where": mentioned[cur][1], "block": mentioned[cur][2], "anchor": mentioned[cur][3]})
                break
        issues.append({"level": "summary", "message":
                       f"{len(nums)} {label.lower()} caption(s) found; {len(mentioned)} different "
                       f"{label.lower()} number(s) referenced in the text."})
    if supplementary:
        issues.append({"level": "info", "message": "Supplementary references found (not checked, captions are "
                       "usually in a separate file): " + ", ".join(sorted(supplementary)) + "."})
    if not issues:
        issues.append({"level": "ok", "message": "No figures or tables found."})
    return issues


# ---------------------------------------------------------------- checkers

def check_languagetool(text: str, language: str, url: str, picky: bool, disabled_rules: str = "") -> list[dict]:
    data = {"text": text, "language": language}
    if picky:
        data["level"] = "picky"
    if disabled_rules:
        data["disabledRules"] = disabled_rules
    r = requests.post(f"{url}/v2/check", data=data, timeout=120)
    r.raise_for_status()
    out = []
    skip_spans = [u.span() for u in re.finditer(r"https?://\S+|www\.\S+|[\w.+-]+@[\w-]+(\.[\w-]+)+|doi:\s*\S+|"
                                               r"\b10\.\d{4,9}/\S+", text, re.IGNORECASE)]
    for m in r.json().get("matches", []):
        start, length = m["offset"], m["length"]
        if any(a <= start < b or a < start + length <= b for a, b in skip_spans):
            continue  # inside a web link, email address or DOI
        rule = m.get("rule", {})
        out.append({
            "original": text[start:start + length],
            "suggestion": ", ".join(rep["value"] for rep in m.get("replacements", [])[:3]) or "-",
            "type": rule.get("category", {}).get("name", ""),
            "explanation": m.get("message", ""),
            "found": True,
            "is_spelling": rule.get("issueType") == "misspelling" or rule.get("category", {}).get("id") == "TYPOS",
            "offset": start,
            "replacements": [rep["value"] for rep in m.get("replacements", [])[:5]],
            "category_id": rule.get("category", {}).get("id", ""),
            "rule_id": rule.get("id", ""),
        })
    return out


REQUEST_LOG = []                    # one entry per model request: what it was, tokens in/out, time
CURRENT = {"task": "", "item": ""}  # what the main loop is working on, for the log
QUEUE = None                        # the GPU queue of this run (hermit_queue.GpuQueue), if any


def call_ollama(model: str, system: str, text: str, schema: dict, url: str, num_ctx: int, temperature: float,
                max_tokens: int = 1500):
    """One request to the local model. max_tokens caps the answer, so a model that gets stuck repeating itself
    stops after a minute or two instead of running for a very long time."""
    payload = {
        "model": model,
        "messages": [{"role": "system", "content": system}, {"role": "user", "content": text}],
        "format": schema,
        "stream": False,
        "options": {"temperature": temperature, "num_ctx": num_ctx, "num_predict": max_tokens,
                    "repeat_penalty": 1.1},
        "keep_alive": "15m",   # keep the model loaded between requests of a long run
    }
    t0 = time.time()
    r = requests.post(f"{url}/api/chat", json=payload, timeout=600)
    r.raise_for_status()
    reply = r.json()
    out_tok, gen_ns = reply.get("eval_count") or 0, reply.get("eval_duration") or 0
    REQUEST_LOG.append({
        "task": CURRENT["task"], "item": CURRENT["item"], "seconds": round(time.time() - t0, 1),
        "prompt_tokens": reply.get("prompt_eval_count") or 0,
        "prompt_seconds": round((reply.get("prompt_eval_duration") or 0) / 1e9, 2),
        "output_tokens": out_tok, "output_seconds": round(gen_ns / 1e9, 2),
        "tokens_per_second": round(out_tok / (gen_ns / 1e9), 1) if gen_ns else 0,
        "load_seconds": round((reply.get("load_duration") or 0) / 1e9, 2),
        "cut_off": reply.get("done_reason") == "length", "max_tokens": max_tokens})
    content = reply["message"]["content"]
    try:
        return json.loads(content), None
    except json.JSONDecodeError:
        if reply.get("done_reason") == "length":
            return None, (f"The model's answer was cut off after {max_tokens} tokens (it probably got stuck "
                          f"repeating itself). Run this part again.")
        return None, f"Model returned invalid JSON: {content[:200]}"


MARKDOWN_RE = re.compile(r"\*\*|__|(?<!\w)\*(?=\S)|(?<=\S)\*(?!\w)|`")
CHAR_MAP = str.maketrans({"\u2013": "-", "\u2014": "-", "\u2212": "-", "\u2010": "-", "\u2011": "-",
                          "\u201c": '"', "\u201d": '"', "\u201e": '"', "\u2018": "'", "\u2019": "'",
                          "\u00a0": " ", "\u202f": " "})


def strip_markdown(t: str) -> str:
    return MARKDOWN_RE.sub("", t)


def loose(t: str) -> str:
    """Comparison form: no markdown, plain dashes and quotes, single spaces."""
    return re.sub(r"\s+", " ", strip_markdown(t).translate(CHAR_MAP)).strip()


def split_rewrite(orig: str, sugg: str, context: int = 2) -> list[tuple[str, str]]:
    """Small models sometimes return a whole rewritten paragraph as one 'correction'.
    Break it into the individual changed spots, each with a few words of context."""
    a, b = orig.split(" "), sugg.split(" ")
    parts = []
    for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
        if op == "equal":
            continue
        lo, hi = max(0, i1 - context), min(len(a), i2 + context)
        new = a[lo:i1] + b[j1:j2] + a[i2:hi]
        parts.append((" ".join(a[lo:hi]), " ".join(new)))
    return parts


def normalise(items: list, text: str, type_key: str, expl_key: str, split_long: bool = False) -> list[dict]:
    out, loose_text = [], loose(text)
    for c in items:
        orig = strip_markdown(str(c.get("original", ""))).strip()
        sugg = strip_markdown(str(c.get("suggestion", ""))).strip()
        if not orig or orig == sugg:
            continue  # empty or no-op
        found = orig in text or loose(orig) in loose_text
        if split_long and found and len(orig) > 80:
            for o, n in split_rewrite(orig, sugg):
                out.append({"original": o, "suggestion": n, "type": str(c.get(type_key, "")),
                            "explanation": "(part of a longer correction) " + str(c.get(expl_key, "")),
                            "found": True})
            continue
        out.append({"original": orig, "suggestion": sugg, "type": str(c.get(type_key, "")),
                    "explanation": str(c.get(expl_key, "")), "found": found})
    return out


SHARED_WORDLIST = Path("/opt/grammar-hermit/wordlist.txt")
USER_WORDLIST = Path.home() / ".hermit_words.txt"


def load_wordlist(extra: list[str]) -> set[str]:
    """Words that count as correct: shared list, the user's own list, and any --wordlist files.
    One word or term per line; lines starting with # are comments."""
    words = set()
    for path in [SHARED_WORDLIST, USER_WORDLIST] + [Path(e) for e in extra]:
        if path.is_file():
            for line in path.read_text(encoding="utf-8", errors="replace").splitlines():
                line = line.strip()
                if line and not line.startswith("#"):
                    words.add(line)
    return words


def looks_like_acronym(word: str) -> bool:
    """EV, EVs, QS, OMV, sRNA, LuxR, C12-HSL, PQS: two or more capitals, or a capital plus a digit."""
    w = word.strip().strip(".,;:()[]")
    if not w or " " in w or len(w) > 25:
        return False
    upper = sum(c.isupper() for c in w)
    digits = sum(c.isdigit() for c in w)
    return upper >= 2 or (upper >= 1 and digits >= 1)


def is_known_term(word: str, words: set[str], skip_acronyms: bool) -> bool:
    w = word.strip().strip(".,;:()[]")
    if not w:
        return False
    if w in words or w.lower() in {x.lower() for x in words if x.islower()}:
        return True
    if w.endswith("s") and w[:-1] in words:  # plural of a listed term
        return True
    return skip_acronyms and looks_like_acronym(w)


def error_item(msg: str) -> list[dict]:
    return [{"original": "", "suggestion": "", "type": "error", "explanation": msg, "found": False}]


def filter_known(items: list[dict], args, from_lt: bool) -> tuple[list[dict], int]:
    """Drop spelling hits on acronyms and word-list terms. Returns (kept, number_hidden)."""
    kept, hidden = [], 0
    for c in items:
        spelling = c.get("is_spelling") if from_lt else c.get("type") == "spelling"
        if spelling and is_known_term(c["original"], args.words, not args.check_acronyms):
            hidden += 1
            continue
        kept.append(c)
    return kept, hidden


def filter_terms(items: list[dict], text: str, args, from_lt: bool, fname: str) -> tuple[list[dict], int]:
    """filter_known, plus species names and other Latin terms (see hermit_names).
    Unknown italic terms are removed here and reported once each (args.unclear)."""
    kept, hidden = filter_known(items, args, from_lt)
    names = args.names.get(fname)
    out = []
    for c in kept:
        if from_lt:
            if not c.get("is_spelling"):
                out.append(c)
                continue
            off = c.get("offset", text.find(c["original"]))
            before, after = text[max(0, off - 60):off], text[off + len(c["original"]):off + len(c["original"]) + 60]
            verdicts = [(c["original"], hermit_names.classify(c["original"], before, after,
                                                              c.get("replacements") or [], names),
                         c.get("replacements") or [])]
        else:
            if c.get("type") == "error" or not c.get("original"):
                out.append(c)
                continue
            pos = text.find(c["original"])
            verdicts = []
            for word, wpos, repl in hermit_names.changed_words(c["original"], c.get("suggestion", "")):
                ctx = (pos + wpos) if pos >= 0 else -1
                before = text[max(0, ctx - 60):ctx] if ctx >= 0 else c["original"][:wpos]
                after = text[ctx + len(word):ctx + len(word) + 60] if ctx >= 0 else c["original"][wpos + len(word):]
                verdicts.append((word, hermit_names.classify(word, before, after, repl, names), repl))
        kinds = {v for _, v, _ in verdicts}
        if verdicts and kinds <= {"name"}:
            hidden += 1
            args.names_hidden[fname] = args.names_hidden.get(fname, 0) + 1
        elif verdicts and kinds <= {"name", "unclear"}:
            hidden += 1
            for word, v, repl in verdicts:
                if v == "unclear":
                    entry = args.unclear.setdefault(fname, {}).setdefault(word, {"count": 0, "suggestions": []})
                    entry["count"] += 1
                    for r in repl[:3]:
                        if r and r not in entry["suggestions"]:
                            entry["suggestions"].append(r)
        else:
            out.append(c)
    return out, hidden


def check_spelling_llm(text, model, args):
    known = ""
    if args.words:
        known = "\n- These terms are correct as written: " + ", ".join(sorted(args.words)[:300]) + "."
    system = SPELLING_PROMPT.format(language=LANGUAGE_NAMES.get(args.language, args.language), known_terms=known)
    data, err = call_ollama(model, system, text, SPELLING_SCHEMA, args.ollama_url, args.num_ctx, 0, 1200)
    return error_item(err) if err else normalise(data.get("corrections", []), text, "type", "explanation",
                                                 split_long=True)


def check_style_llm(text, model, args):
    context = f"Context about this document: {args.context}\n" if args.context else ""
    system = STYLE_PROMPT.format(language=LANGUAGE_NAMES.get(args.language, args.language),
                                 guidance=DOC_TYPE_GUIDANCE[args.doc_type], context=context,
                                 max_suggestions=args.max_style)
    data, err = call_ollama(model, system, text, STYLE_SCHEMA, args.ollama_url, args.num_ctx, 0.2, 1500)
    return error_item(err) if err else normalise(data.get("suggestions", []), text, "category", "reason")


def check_services(args, need_ollama: bool, need_lt: bool):
    if need_ollama:
        try:
            tags = requests.get(f"{args.ollama_url}/api/tags", timeout=10).json()
        except requests.RequestException:
            sys.exit(f"Ollama is not reachable at {args.ollama_url}. Start it with: sudo systemctl start ollama")
        installed = {m["name"] for m in tags.get("models", [])}
        missing = [m for m in args.models if m not in installed and f"{m}:latest" not in installed]
        if missing:
            sys.exit(f"Model(s) not installed: {', '.join(missing)}\n"
                     f"Installed: {', '.join(sorted(installed)) or 'none'}")
    if need_lt:
        try:
            requests.get(f"{args.lt_url}/v2/languages", timeout=10).raise_for_status()
        except requests.RequestException:
            sys.exit(f"LanguageTool is not reachable at {args.lt_url}. "
                     f"Start it with: sudo systemctl start languagetool (or use --no-languagetool).")


# ---------------------------------------------------------------- tables

TABLE_LT_DISABLED = "PUNCTUATION_PARAGRAPH_END,UPPERCASE_SENTENCE_START,SENTENCE_FRAGMENT,WHITESPACE_RULE"

TABLE_NOTE = """
The text is a TABLE, given row by row as "Row N: column header: cell value | column header: cell value | ...".
Cells are fragments, not sentences: do not add final punctuation and do not capitalise their first word.
Only correct real errors inside the cell values and headers. "original" must be copied from a single cell."""

CONSISTENCY_PROMPT = """You are a meticulous copy editor checking a TABLE in a document written in {language}.
The table is given row by row as "Row N: column header: cell value | ...".
Find INCONSISTENCIES within the table, in particular:
- the same kind of information written differently in different rows (units, spacing, symbols such as "xg" vs
  "x g" vs "× g", time formats such as "1h30" vs "1 h 30 min", number formats such as "200 000" vs "200,000")
- abbreviations or names written differently (e.g. "LC-MS" vs "LCMS", italic species names vs plain)
- singular/plural or verb agreement that differs between similar cells
- capitalisation that differs between similar cells or headers
Rules:
- Report only real inconsistencies you can point to in the table. Do not report spelling errors or style.
- "location" names the rows and column concerned (e.g. "rows 2 and 5, column 'Purification method'").
- "suggestion" says which form to use everywhere, following common scientific conventions.
- At most {max_findings} findings; return an empty list if the table is consistent.
- Plain text only, no Markdown. Write in the same language as the table.

Respond ONLY with JSON in this shape:
{{"findings": [{{"location": "...", "issue": "...", "suggestion": "..."}}]}}"""

CONSISTENCY_SCHEMA = {
    "type": "object",
    "properties": {"findings": {"type": "array", "items": {
        "type": "object",
        "properties": {"location": {"type": "string"}, "issue": {"type": "string"},
                       "suggestion": {"type": "string"}},
        "required": ["location", "issue", "suggestion"]}}},
    "required": ["findings"],
}


def table_label(t: dict, n: int) -> str:
    return t["caption"][:120] if t["caption"] else f"Table {n} (no caption found)"


def table_rows_text(t: dict, max_chars: int) -> list[str]:
    """The table as 'Row N: header: value | ...' lines, grouped into chunks of about max_chars."""
    rows = t["rows"]
    header = rows[0]
    lines = ["Columns: " + " | ".join(h or "-" for h in header)]
    for r, row in enumerate(rows[1:], 1):
        cells = [f"{header[c] if c < len(header) and header[c] else f'column {c + 1}'}: {v}"
                 for c, v in enumerate(row) if v]
        lines.append(f"Row {r}: " + " | ".join(cells))
    return make_chunks(lines, max_chars) if lines else []


def locate_in_table(original: str, t: dict) -> tuple[str, list[tuple[int, int]]]:
    """Find which cells contain the text. Returns (readable location, [(row, col), ...])."""
    target, hits = loose(original), []
    for r, row in enumerate(t["rows"]):
        for c, value in enumerate(row):
            if value and target and target in loose(value):
                hits.append((r, c))
    if not hits:
        return "not found in table", []
    header = t["rows"][0]
    parts = []
    for r, c in hits[:4]:
        col = header[c] if c < len(header) and header[c] else f"column {c + 1}"
        parts.append(f"header '{col}'" if r == 0 else f"row {r}, {col}")
    more = f" (+{len(hits) - 4} more)" if len(hits) > 4 else ""
    return "; ".join(parts) + more, hits


def check_table(t: dict, args, picky: bool, use_lt: bool, models: list[str], hidden: list[int], fname: str = "") -> dict:
    """Spelling (LanguageTool + model) and a consistency review for one table."""
    findings = []
    cell_texts = [v for row in t["rows"] for v in row if v]
    full = "\n\n".join(cell_texts)
    if use_lt:
        items = check_languagetool(full, args.language, args.lt_url, picky, TABLE_LT_DISABLED)
        items, h = filter_terms(items, full, args, True, fname)
        hidden[0] += h
        for c in items:
            where, cells = locate_in_table(c["original"], t)
            findings.append({"source": "LanguageTool", "where": where, "cells": cells, **c})
    lang = LANGUAGE_NAMES.get(args.language, args.language)
    for model in models:
        known = ""
        if args.words:
            known = "\n- These terms are correct as written: " + ", ".join(sorted(args.words)[:300]) + "."
        system = SPELLING_PROMPT.format(language=lang, known_terms=known) + TABLE_NOTE
        for chunk in table_rows_text(t, 2500):
            try:
                data, err = call_ollama(model, system, chunk, SPELLING_SCHEMA, args.ollama_url, args.num_ctx, 0, 1200)
            except requests.RequestException as e:
                data, err = None, f"Request failed: {e}"
            if err:
                findings.append({"source": f"{model} · spelling", "where": "-", "cells": [], "original": "",
                                 "suggestion": "", "type": "error", "explanation": err, "found": False})
                continue
            items, h = filter_terms(normalise(data.get("corrections", []), full, "type", "explanation",
                                              split_long=True), full, args, False, fname)
            hidden[0] += h
            for c in items:
                where, cells = locate_in_table(c["original"], t)
                c["found"] = c["found"] and bool(cells)
                findings.append({"source": f"{model} · spelling", "where": where, "cells": cells, **c})
        # consistency: the whole table at once (shortened if very large)
        whole = "\n".join(table_rows_text(t, 10 ** 9))[:max(4000, (args.num_ctx - 2500) * 3)]
        system = CONSISTENCY_PROMPT.format(language=lang, max_findings=10)
        try:
            data, err = call_ollama(model, system, whole, CONSISTENCY_SCHEMA, args.ollama_url, args.num_ctx, 0.1, 1500)
        except requests.RequestException as e:
            data, err = None, f"Request failed: {e}"
        if err:
            findings.append({"source": f"{model} · consistency", "where": "-", "cells": [], "original": "",
                             "suggestion": "", "type": "error", "explanation": err, "found": False})
        else:
            for f in data.get("findings", []):
                findings.append({"source": f"{model} · consistency", "where": strip_markdown(str(f.get("location", ""))),
                                 "cells": [], "original": "", "suggestion": strip_markdown(str(f.get("suggestion", ""))),
                                 "type": "consistency", "explanation": strip_markdown(str(f.get("issue", ""))),
                                 "found": True})
    # merge duplicates (the same fix reported for several cells by the same checker)
    merged, index = [], {}
    for f in findings:
        key = (f["source"], f["original"], f["suggestion"]) if f["original"] else None
        if key and key in index:
            m = merged[index[key]]
            m["cells"] = m["cells"] + [c for c in f["cells"] if c not in m["cells"]]
            m["count"] = m.get("count", 1) + 1
            continue
        if key:
            index[key] = len(merged)
        merged.append(dict(f))
    return {"findings": merged}


# ---------------------------------------------------------------- report

CSS = """
body{font-family:system-ui,sans-serif;margin:24px;color:#222;max-width:1700px}
h1{font-size:22px} h2{font-size:17px;margin-top:36px;border-bottom:1px solid #ccc;padding-bottom:4px}
h3.fig{font-size:14px;margin:16px 0 6px}
table.summary{border-collapse:collapse;margin:12px 0} .summary td,.summary th{border:1px solid #ccc;padding:4px 10px;text-align:right}
.summary th:first-child,.summary td:first-child{text-align:left}
.chunk{display:grid;gap:12px;margin:16px 0;padding:12px;border:1px solid #ddd;border-radius:8px}
.text{white-space:pre-wrap;background:#fafafa;padding:8px;border-radius:6px;font-size:14px;line-height:1.5}
.col h3{font-size:13px;margin:0 0 6px;color:#555}
.item{font-size:13px;margin:0 0 8px;padding:6px;border-left:3px solid #4a7;background:#f6fbf7}
.item.style{border-color:#47a;background:#f4f7fc}
.item.notfound{border-color:#c44;background:#fdf3f3}
del{color:#b00} ins{color:#060;text-decoration:none;font-weight:600}
.item.style ins{color:#245}
.expl{color:#555} .none{color:#999;font-size:13px}
.issue{font-size:13px;margin:4px 0;padding:6px 8px;border-radius:6px}
.issue.error{background:#fdecec} .issue.warning{background:#fff6e0} .issue.info{background:#eef3fb} .issue.ok,.issue.summary{background:#eef8ef}
.struct{margin:8px 0 20px} .smodel{font-size:12px;color:#666;margin-bottom:4px}
.overall{font-size:14px;line-height:1.5;padding:8px 10px;background:#f4f7fc;border-radius:6px;margin-bottom:8px}
table.findings{border-collapse:collapse;font-size:13px;width:100%} .findings th,.findings td{border:1px solid #ddd;padding:6px 8px;text-align:left;vertical-align:top}
.findings th{background:#f6f6f6} .prio{font-size:11px;padding:2px 6px;border-radius:8px;background:#eee}
.prio.high{background:#fdecec} .prio.medium{background:#fff6e0} .prio.low{background:#eef3fb}
.tablewrap{overflow-x:auto;margin:6px 0 10px} table.doc{border-collapse:collapse;font-size:12px}
.doc th,.doc td{border:1px solid #ddd;padding:4px 6px;vertical-align:top;text-align:left}
.doc th{background:#f3f3f3} .doc td.rn{color:#999;border:none} .doc .flag{background:#fff3c4}
pre.outline{font-size:12px;background:#fafafa;padding:8px;border-radius:6px;white-space:pre-wrap}
.issue .where{display:block;color:#555;margin-top:2px;font-style:italic}
"""
LEVEL_WORD = {"error": "Error", "warning": "Warning", "info": "Note", "ok": "OK", "summary": "Summary"}


def md(text) -> str:
    """Escape text for HTML, then turn the model's **bold** and *italic* markdown into tags."""
    out = html.escape(str(text))
    out = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", out)
    out = re.sub(r"(?<![\w*])\*(?!\s)(.+?)(?<!\s)\*(?![\w*])", r"<i>\1</i>", out)
    return out


def render_items(items: list[dict], style: bool) -> str:
    if not items:
        return '<div class="none">no suggestions</div>'
    parts = []
    for c in items:
        cls = "item style" if style else "item"
        warn = ""
        if not c.get("found", True):
            cls += " notfound"
            warn = " <b>(text not found in passage: ignore)</b>"
        parts.append(
            f'<div class="{cls}"><del>{html.escape(c["original"])}</del> &rarr; '
            f'<ins>{html.escape(c["suggestion"])}</ins>{warn}<br>'
            f'<span class="expl">[{html.escape(c["type"])}] {md(c["explanation"])}</span></div>')
    return "".join(parts)


def render_issues(issues: list[dict]) -> str:
    out = []
    for i in issues:
        where = f'<span class="where">{html.escape(i["where"])}</span>' if i.get("where") else ""
        out.append(f'<div class="issue {i["level"]}"><b>{LEVEL_WORD[i["level"]]}:</b> '
                   f'{html.escape(i["message"])}{where}</div>')
    return "".join(out)


def render_structure(fname: str, per_model: dict) -> str:
    parts = [f'<h3 class="fig">{html.escape(fname)}</h3>']
    for model, r in per_model.items():
        parts.append(f'<div class="struct"><div class="smodel">{html.escape(model)}</div>')
        cls = "issue error" if r.get("error") else "overall"
        parts.append(f'<div class="{cls}">{md(r["overall"])}</div>')
        if r["findings"]:
            rows = "".join(
                f'<tr><td><span class="prio {html.escape(str(f.get("priority", "")))}">'
                f'{html.escape(str(f.get("priority", "")))}</span></td>'
                f'<td>{md(f.get("location", ""))}</td><td>{md(f.get("issue", ""))}</td>'
                f'<td>{md(f.get("suggestion", ""))}</td></tr>' for f in r["findings"])
            parts.append('<table class="findings"><tr><th>Priority</th><th>Where</th><th>Issue</th>'
                         f'<th>Suggestion</th></tr>{rows}</table>')
        if r.get("outline"):
            note = "" if r["n_headings"] else " &middot; no formatted headings found"
            if r.get("truncated"):
                note += (" &middot; <b>document too long: the end was cut off. Check sections separately or "
                         "raise --num-ctx</b>")
            parts.append(f'<details><summary>Outline the model saw ({r["n_headings"]} headings, '
                         f'{r["n_paragraphs"]} paragraphs{note})</summary>'
                         f'<pre class="outline">{html.escape(r["outline"])}</pre></details>')
        parts.append("</div>")
    return "".join(parts)


def render_table(label: str, t: dict, result: dict) -> str:
    flagged = {tuple(c) for f in result["findings"] for c in f.get("cells", [])}
    rows = t["rows"]
    shown = rows[:61]
    grid = []
    for r, row in enumerate(shown):
        tag = "th" if r == 0 else "td"
        cells = "".join(f'<{tag} class="{"flag" if (r, c) in flagged else ""}">{html.escape(v)}</{tag}>'
                        for c, v in enumerate(row))
        grid.append(f"<tr><td class='rn'>{'' if r == 0 else r}</td>{cells}</tr>")
    more = f"<p class='none'>{len(rows) - len(shown)} more rows not shown.</p>" if len(rows) > len(shown) else ""
    out = [f'<h3 class="fig">{html.escape(label)}</h3>',
           f'<div class="tablewrap"><table class="doc">{"".join(grid)}</table></div>{more}']
    if result["findings"]:
        trs = []
        for f in result["findings"]:
            if f["type"] == "consistency":
                change = md(f["suggestion"])
            elif f["original"]:
                warn = "" if f.get("found", True) else " <b>(not found in table: ignore)</b>"
                change = f'<del>{html.escape(f["original"])}</del> &rarr; <ins>{html.escape(f["suggestion"])}</ins>{warn}'
            else:
                change = ""
            count = f" (&times;{f['count']})" if f.get("count", 1) > 1 else ""
            trs.append(f'<tr><td>{html.escape(f["source"])}</td><td>{html.escape(f["where"])}{count}</td>'
                       f'<td>{change}</td><td>{md(f["explanation"])}</td></tr>')
        out.append('<table class="findings"><tr><th>Checker</th><th>Where</th><th>Change</th><th>Why</th></tr>'
                   + "".join(trs) + "</table>")
    else:
        out.append('<div class="none">no findings</div>')
    return "".join(out)


def write_report(results, checkers, timings, figure_issues, structure, table_results, out: Path, args):
    body = [f"<h1>Grammar Hermit report</h1><p>Language: {html.escape(args.language)} &middot; "
            f"document type: {html.escape(args.doc_type)} &middot; tasks: {html.escape(', '.join(args.tasks))} "
            f"&middot; generated {time.strftime('%Y-%m-%d %H:%M')} &middot; {len(results)} passages</p>"]
    for fname, (front, refs) in getattr(args, "skipped", {}).items():
        body.append(f"<p>{html.escape(fname)}: spelling and style checks skip {front} title-page paragraph(s) "
                    f"before 'Abstract' and {refs} paragraph(s) from 'References' on (use --include-front-matter / "
                    f"--include-references to check them).</p>")

    if structure:
        body.append("<h2>Structure feedback</h2><p>Based on the outline only (headings and the first sentence of "
                    "each paragraph). P numbers count paragraphs from the start of the document.</p>")
        for fname, per_model in structure.items():
            body.append(render_structure(fname, per_model))

    names_html = []
    for fname in sorted(set(args.unclear) | set(args.name_issues) | set(args.names_hidden)):
        unclear = args.unclear.get(fname, {})
        variants = args.name_issues.get(fname, [])
        hidden = args.names_hidden.get(fname, 0)
        if not (unclear or variants or hidden):
            continue
        part = [f'<h3 class="fig">{html.escape(fname)}</h3>']
        if hidden:
            part.append(f"<p>{hidden} spelling hit(s) on species names, genes and Latin terms were not reported "
                        f"(italic and Latin-looking, or abbreviated like <i>P. aeruginosa</i>).</p>")
        if variants:
            rows = "".join(f"<tr><td><i>{html.escape(v['rare'])}</i> ({v['rare_count']}&times;)</td>"
                           f"<td><i>{html.escape(v['common'])}</i> ({v['common_count']}&times;)</td></tr>"
                           for v in variants)
            part.append("<p><b>Possibly inconsistent spelling of names</b> (a rare spelling next to a frequent, "
                        "very similar one):</p><table class='findings'><tr><th>Rare spelling</th>"
                        f"<th>Usual spelling in this document</th></tr>{rows}</table>")
        if unclear:
            rows = "".join(f"<tr><td><i>{html.escape(t)}</i></td><td>{e['count']}</td>"
                           f"<td>{html.escape(', '.join(e['suggestions'][:3])) or '-'}</td></tr>"
                           for t, e in sorted(unclear.items(), key=lambda kv: -kv[1]["count"]))
            part.append("<p><b>Unknown terms</b>: italic words that are neither clearly a name nor a near-miss of "
                        "an English word. Check each once; if it's correct, add it to your word list "
                        "(<code>~/.hermit_words.txt</code>).</p><table class='findings'><tr><th>Term</th>"
                        f"<th>Times flagged</th><th>Spell checker suggests</th></tr>{rows}</table>")
        names_html.append("".join(part))
    if names_html:
        body.append("<h2>Names and unknown terms</h2>" + "".join(names_html))

    if figure_issues:
        body.append("<h2>Figure and table numbering</h2>")
        for fname, issues in figure_issues.items():
            body.append(f'<h3 class="fig">{html.escape(fname)}</h3>{render_issues(issues)}')

    if checkers:
        rows = []
        for name in checkers:
            total = sum(len(r["checks"].get(name, [])) for r in results)
            bad = sum(1 for r in results for c in r["checks"].get(name, []) if not c.get("found", True))
            rows.append(f"<tr><td>{html.escape(name)}</td><td>{total}</td><td>{bad}</td>"
                        f"<td>{timings.get(name, 0):.0f} s</td></tr>")
        body.append("<h2>Text suggestions</h2>"
                    "<table class='summary'><tr><th>Checker</th><th>Suggestions</th><th>Text not found</th>"
                    "<th>Time</th></tr>" + "".join(rows) + "</table>"
                    + (f"<p>{args.hidden_total} spelling hit(s) on acronyms, species names or word-list terms were hidden "
                       f"({len(args.words)} word-list terms loaded; use --check-acronyms to show acronyms).</p>"
                       if getattr(args, "hidden_total", 0) else "")
                    + "<p>Green entries are corrections, blue entries are style suggestions. Red entries quote "
                    "text that isn't in the passage, which means the model invented it.</p>")
        current_file = None
        for r in results:
            if r["file"] != current_file:
                current_file = r["file"]
                body.append(f"<h2>{html.escape(current_file)}</h2>")
            cols = [f'<div class="col"><h3>Passage {r["index"]}</h3>'
                    f'<div class="text">{html.escape(r["text"])}</div></div>']
            for name in checkers:
                cols.append(f'<div class="col"><h3>{html.escape(name)}</h3>'
                            f'{render_items(r["checks"].get(name, []), name.endswith("style"))}</div>')
            body.append(f'<div class="chunk" style="grid-template-columns:2fr {" ".join(["1fr"] * len(checkers))}">'
                        + "".join(cols) + "</div>")

    if table_results:
        body.append("<h2>Tables</h2><p>Tables are checked separately: spelling and grammar per cell (no style "
                    "suggestions), plus a consistency review of each whole table. Cells with findings are "
                    "highlighted.</p>")
        for fname, tlist in table_results.items():
            body.append(f"<h3>{html.escape(fname)}</h3>")
            for label, t, res in tlist:
                body.append(render_table(label, t, res))

    out.write_text(f"<!DOCTYPE html><html><head><meta charset='utf-8'><title>Grammar Hermit report</title>"
                   f"<style>{CSS}</style></head><body>{''.join(body)}</body></html>", encoding="utf-8")


# ---------------------------------------------------------------- main

# ---------------------------------------------------------------- findings file and Word copies

FINDINGS_FORMAT = 1


def findings_entry(path, meta, blocks, passages, structure, figure_issues, tables, model, body_start,
                   unclear_terms, name_variants, args) -> dict:
    """All findings for one .docx, in a form that can be saved as JSON."""
    return {
        "source": {"name": path.name, "path": str(path.resolve()), "sha256": meta["sha256"],
                   "bytes": len(meta["data"])},
        "n_blocks": len(blocks), "model": model, "body_start": body_start,
        "language": args.language, "doc_type": args.doc_type, "tasks": args.tasks,
        "passages": [{"index": r["index"], "blocks": r["blocks"], "checks": r["checks"]} for r in passages],
        "structure": structure, "figure_issues": figure_issues,
        "tables": [{"label": label, "rows": t["rows"],
                    "cell_blocks": [[r, c, idx] for (r, c), idx in t.get("cell_blocks", {}).items()],
                    "result": res} for label, t, res in tables],
        "unclear_terms": unclear_terms, "name_variants": name_variants,
    }


def write_findings(docs: list, out: Path) -> Path:
    """<report>_findings.json next to the report. It contains text from the documents: readable only by you."""
    path = out.with_name(out.stem + "_findings.json")
    data = {"grammar_hermit": __version__, "format": FINDINGS_FORMAT,
            "created": time.strftime("%Y-%m-%d %H:%M:%S"), "report": out.name, "documents": docs}
    fd = os.open(path, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    with os.fdopen(fd, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1, default=list)
    os.chmod(path, 0o600)
    return path


def write_word_copies(entry: dict, data: bytes, blocks, path: Path, out_dir: Path, which: str):
    """Write <name>_hermit_comments.docx and/or <name>_hermit_suggestions.docx from one findings entry.
    Each copy starts from a fresh read of `data` (the document as checked)."""
    if which == "none":
        return
    import hermit_docx
    tables = [(t["label"], {"rows": t["rows"], "cell_blocks": {(r, c): idx for r, c, idx in t["cell_blocks"]}},
               t["result"]) for t in entry["tables"]]
    passages = [dict(p, file=entry["source"]["name"]) for p in entry["passages"]]
    for kind in (["comments", "suggestions"] if which == "both" else [which]):
        target = out_dir / f"{path.stem}_hermit_{kind}.docx"
        if target.resolve() == path.resolve():
            sys.exit("Refusing to overwrite the original document.")
        _, _, meta = read_docx(path, data)
        if kind == "comments":
            stats = hermit_docx.annotate(
                meta, blocks, passages=passages, structure=entry["structure"],
                figure_issues=entry["figure_issues"], tables=tables, model=entry["model"],
                body_start=entry["body_start"], heading_level=heading_level, table_cell_prefix=TABLE_CELL,
                unclear_terms=entry["unclear_terms"], name_variants=entry["name_variants"], out_path=target)
        else:
            stats = hermit_docx.annotate_suggestions(meta, blocks, passages=passages, tables=tables,
                                                     model=entry["model"], out_path=target)
        print(f"Word copy ({kind}) written to {target.resolve()}  ({stats})")


def rebuild(args):
    """hermit --rebuild <report>_findings.json [--word-output ...] [document.docx]"""
    if args.word_output == "none":
        sys.exit("Nothing to do: --rebuild makes Word copies; choose --word-output both, comments or suggestions.")
    fpath = Path(args.rebuild)
    if not fpath.is_file():
        sys.exit(f"Findings file not found: {fpath}")
    try:
        data = json.loads(fpath.read_text(encoding="utf-8"))
        docs = data["documents"]
    except (ValueError, KeyError):
        sys.exit(f"{fpath.name} is not a Grammar Hermit findings file.")
    if data.get("format") != FINDINGS_FORMAT:
        sys.exit(f"{fpath.name} was written by Grammar Hermit {data.get('grammar_hermit', '?')} and can't be read "
                 f"by this version ({__version__}). Run the check again.")
    given = {Path(p).name: Path(p) for p in args.inputs}
    failed = 0
    for entry in docs:
        src = entry["source"]
        candidates = [given.get(src["name"]), Path(src["path"]), fpath.parent / src["name"]]
        path = next((c for c in candidates if c is not None and c.is_file()), None)
        if path is None:
            print(f"{src['name']}: document not found (looked in {Path(src['path']).parent} and {fpath.parent}). "
                  f"Give its path after the findings file.")
            failed += 1
            continue
        doc_bytes = path.read_bytes()
        if hashlib.sha256(doc_bytes).hexdigest() != src["sha256"]:
            print(f"{path.name}: the document has changed since the check ({data.get('created', '?')}), so the "
                  f"findings no longer fit it. Run the check again on the new version.")
            failed += 1
            continue
        blocks, _, _ = read_docx(path, doc_bytes)
        if len(blocks) != entry["n_blocks"]:
            print(f"{path.name}: the document reads differently than during the check (another Grammar Hermit "
                  f"version?). Run the check again.")
            failed += 1
            continue
        write_word_copies(entry, doc_bytes, blocks, path, fpath.parent, args.word_output)
    if failed:
        sys.exit(1)


def main():
    ap = argparse.ArgumentParser(prog="hermit", description="Grammar Hermit: offline proofreading of confidential documents (spelling, style, structure, tables, figure numbering).")
    ap.add_argument("--version", action="version", version=f"Grammar Hermit {__version__}")
    ap.add_argument("inputs", nargs="*", help=".docx/.txt/.md files or folders")
    ap.add_argument("--status", action="store_true",
                    help="show whether Grammar Hermit is busy (whose run, progress, how many are waiting) and exit")
    ap.add_argument("--tasks", nargs="+", choices=ALL_TASKS, default=["spelling", "figures"],
                    help="what to check (default: spelling figures)")
    ap.add_argument("--models", nargs="+", default=DEFAULT_MODELS,
                    help=f"Ollama model tag(s); several are compared side by side (default {DEFAULT_MODELS[0]})")
    ap.add_argument("--language", default="en-US", help="language code, e.g. en-US, en-GB, de-DE, de-CH (default en-US)")
    ap.add_argument("--doc-type", choices=list(DOC_TYPE_GUIDANCE), default="general",
                    help="tunes style and structure feedback: paper, review, grant or general (default general)")
    ap.add_argument("--context", default="", help='short description for style and structure feedback, e.g. "ERC grant, '
                                                  'reviewers are physicists"')
    ap.add_argument("--max-style", type=int, default=5, help="max style suggestions per passage (default 5)")
    ap.add_argument("--max-structure", type=int, default=8, help="max structure findings per document (default 8)")
    ap.add_argument("--picky", action="store_true",
                    help="LanguageTool picky mode (extra style rules); on automatically with the style task")
    ap.add_argument("--chunk-chars", type=int, default=1500, help="approx. characters per passage (default 1500)")
    ap.add_argument("--num-ctx", type=int, default=8192, help="model context window in tokens (default 8192)")
    ap.add_argument("--no-languagetool", action="store_true", help="skip LanguageTool")
    ap.add_argument("--wordlist", nargs="+", default=[], help="extra word list file(s) with correct terms, one per "
                    "line (always used: /opt/grammar-hermit/wordlist.txt and ~/.hermit_words.txt if they exist)")
    ap.add_argument("--include-front-matter", action="store_true",
                    help="also spell/style-check the title page (by default checking starts at 'Abstract')")
    ap.add_argument("--include-references", action="store_true",
                    help="also check the reference list (by default checking stops at 'References')")
    ap.add_argument("--no-tables", action="store_true", help="don't check tables")
    ap.add_argument("--word-output", choices=["both", "comments", "suggestions", "none"], default="both",
                    help="annotated Word copies next to the report: <name>_hermit_comments.docx (fixes tracked, "
                         "everything else as comments) and/or <name>_hermit_suggestions.docx (fixes and style "
                         "rewrites tracked); default both")
    ap.add_argument("--no-word-output", action="store_true", help="same as --word-output none")
    ap.add_argument("--rebuild", metavar="FINDINGS_JSON",
                    help="make the Word copies again from a run's <report>_findings.json, without the model "
                         "(use with --word-output); the document must be unchanged since that run")
    ap.add_argument("--check-acronyms", action="store_true",
                    help="also report acronyms (EV, QS, sRNA, ...) as possible spelling errors")
    ap.add_argument("--out", default="report.html", help="output HTML file (default report.html)")
    ap.add_argument("--ollama-url", default=OLLAMA_URL)
    ap.add_argument("--lt-url", default=LT_URL)
    args = ap.parse_args()
    if args.status:
        import hermit_queue
        hermit_queue.show_status()
        return
    if args.no_word_output:
        args.word_output = "none"
    if args.rebuild:
        rebuild(args)
        return
    if not args.inputs:
        ap.error("give at least one document (or use --status)")
    args.tasks = [t for t in ALL_TASKS if t in args.tasks]  # fixed order, no duplicates

    for url in (args.ollama_url, args.lt_url):
        if not re.match(r"^https?://(127\.0\.0\.1|localhost|\[::1\])(:\d+)?/?$", url):
            sys.exit(f"Refusing to send documents to a non-local address: {url}")

    files = collect_files(args.inputs)
    if not files:
        sys.exit("No input files found.")
    args.words = load_wordlist(args.wordlist)
    args.names, args.names_hidden, args.unclear, args.name_issues = {}, {}, {}, {}
    hidden_total = 0

    text_tasks = [t for t in args.tasks if t in ("spelling", "style")]
    use_lt = bool(text_tasks) and not args.no_languagetool
    picky = args.picky or "style" in args.tasks
    check_services(args, need_ollama=bool(text_tasks) or "structure" in args.tasks, need_lt=use_lt)

    results, figure_issues, all_blocks, skipped, doc_tables, metas, body_starts = [], {}, {}, {}, {}, {}, {}
    for f in files:
        blocks, tables, meta = read_document(f)
        if meta is not None:
            metas[f.name] = (f, meta)
        all_blocks[f.name] = blocks  # the structure review sees the whole document
        a, rs, re_ = body_range(blocks, not args.include_front_matter, not args.include_references)
        if a or rs < len(blocks):
            skipped[f.name] = (a, re_ - rs)
            print(f"  {f.name}: skipping {a} title-page paragraph(s) and {re_ - rs} reference paragraph(s)")
        body_starts[f.name] = a
        main_idx = list(range(a, rs)) + list(range(re_, len(blocks)))
        if meta is not None:  # italic words of the main text and tables: species names, genes, Latin terms
            index = hermit_names.NameIndex([w for i in main_idx for w in meta["italics"][i]])
            args.names[f.name] = index
            args.name_issues[f.name] = hermit_names.name_variants(index)
        if "figures" in args.tasks:
            fig_idx = list(range(0, rs)) + list(range(re_, len(blocks)))
            figure_issues[f.name] = check_figures([blocks[i] for i in fig_idx], fig_idx)
        if text_tasks:
            # tables are checked on their own
            prose = [(blocks[i][0], i) for i in main_idx if not blocks[i][1].startswith(TABLE_CELL)]
            for i, (chunk, idx) in enumerate(make_chunks_meta(prose, args.chunk_chars), 1):
                results.append({"file": f.name, "index": i, "text": chunk, "checks": {}, "blocks": idx})
            if not args.no_tables and "spelling" in text_tasks:
                keep = [t for t in tables if t["block"] >= a and not rs <= t["block"] < re_]
                if keep:
                    doc_tables[f.name] = keep
    n_tables = sum(len(v) for v in doc_tables.values())
    print(f"{len(files)} file(s), {len(results)} passage(s), {n_tables} table(s), tasks: {', '.join(args.tasks)}")

    checkers, timings, structure = [], {}, {}

    global QUEUE
    if bool(text_tasks) or "structure" in args.tasks:
        import hermit_queue
        QUEUE = hermit_queue.GpuQueue([str(f) for f in files])
        QUEUE.acquire()
        busy = hermit_queue.foreign_gpu_jobs()
        if busy:
            print("  Warning: other programs are using the graphics card: " + "; ".join(busy) + ".\n"
                  "  The model may not fit and the run can be much slower than usual.", flush=True)
    try:
        _run_checks(args, files, results, all_blocks, doc_tables, figure_issues, metas, body_starts, skipped,
                    text_tasks, use_lt, picky, checkers, timings, structure, hidden_total)
    finally:
        if QUEUE is not None:
            QUEUE.release()


def write_request_log(out: Path):
    """Write one line per model request to <report>_timing.csv and print a short summary per task."""
    import csv
    path = out.with_name(out.stem + "_timing.csv")
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(REQUEST_LOG[0].keys()))
        w.writeheader()
        w.writerows(REQUEST_LOG)
    print("Model requests (details in " + path.name + "):")
    for task in dict.fromkeys(e["task"] for e in REQUEST_LOG):
        rows = [e for e in REQUEST_LOG if e["task"] == task]
        secs = sum(e["seconds"] for e in rows)
        out_tok = sum(e["output_tokens"] for e in rows)
        gen = sum(e["output_seconds"] for e in rows)
        cut = sum(1 for e in rows if e["cut_off"])
        print(f"  {task:10} {len(rows):3} request(s), {secs / 60:5.1f} min, "
              f"{out_tok / max(len(rows), 1):5.0f} tokens written per request, "
              f"{(out_tok / gen) if gen else 0:4.1f} tokens/s{f', {cut} cut off' if cut else ''}")


def _check_vram(args, model):
    """After the first request: warn if the model doesn't fit entirely on the graphics card."""
    try:
        reply = requests.get(f"{args.ollama_url}/api/ps", timeout=5).json()
        for m in (reply.get("models", []) if isinstance(reply, dict) else []):
            if m.get("name", "").split(":")[0] == model.split(":")[0] and m.get("size"):
                share = m.get("size_vram", 0) / m["size"]
                if share < 0.95:
                    print(f"\n  Warning: only {share:.0%} of the model fits on the graphics card; the rest runs on the "
                          f"processor, which is much slower. Is the card busy with another program?", flush=True)
    except Exception:   # a check that must never stop a run
        pass


def _progress(text: str):
    if QUEUE is not None:
        QUEUE.update(text)


def _run_checks(args, files, results, all_blocks, doc_tables, figure_issues, metas, body_starts, skipped,
                text_tasks, use_lt, picky, checkers, timings, structure, hidden_total):
    vram_checked = False
    if "structure" in args.tasks:
        for model in args.models:
            for fname, blocks in all_blocks.items():
                print(f"  {model} \u00b7 structure  {fname}", end="", flush=True)
                CURRENT.update(task="structure", item=fname)
                _progress(f"structure ({fname})")
                t0 = time.time()
                try:
                    structure.setdefault(fname, {})[model] = check_structure_llm(blocks, model, args)
                    if not vram_checked:
                        _check_vram(args, model)
                        vram_checked = True
                except requests.RequestException as e:
                    structure.setdefault(fname, {})[model] = {"overall": f"Request failed: {e}", "findings": [],
                                                              "error": True, "outline": "", "n_headings": 0,
                                                              "n_paragraphs": 0}
                print(f"  ({time.time() - t0:.0f} s)")

    if use_lt:
        name = "LanguageTool (picky)" if picky else "LanguageTool"
        checkers.append(name)
        t0 = time.time()
        for n, r in enumerate(results, 1):
            print(f"\r  {name}  {n}/{len(results)}", end="", flush=True)
            _progress(f"LanguageTool {n}/{len(results)}")
            items, hidden = filter_terms(check_languagetool(r["text"], args.language, args.lt_url, picky),
                                         r["text"], args, True, r["file"])
            r["checks"][name] = items
            hidden_total += hidden
        timings[name] = time.time() - t0
        print()

    # one model at a time, so the GPU never has to hold two models at once
    for model in (args.models if text_tasks else []):
        for task in text_tasks:
            name = f"{model} · {task}"
            checkers.append(name)
            fn = check_spelling_llm if task == "spelling" else check_style_llm
            t0 = time.time()
            for n, r in enumerate(results, 1):
                print(f"\r  {name}  {n}/{len(results)}", end="", flush=True)
                CURRENT.update(task=task, item=f"{r['file']} passage {r['index']}")
                _progress(f"{task} {n}/{len(results)}")
                try:
                    items = fn(r["text"], model, args)
                    if not vram_checked:
                        _check_vram(args, model)
                        vram_checked = True
                    if task == "spelling":
                        items, hidden = filter_terms(items, r["text"], args, False, r["file"])
                        hidden_total += hidden
                    r["checks"][name] = items
                except requests.RequestException as e:
                    r["checks"][name] = error_item(f"Request failed: {e}")
            timings[name] = time.time() - t0
            print(f"  ({timings[name]:.0f} s)")

    table_results, hidden_box = {}, [0]
    for fname, tables in doc_tables.items():
        for n, t in enumerate(tables, 1):
            label = table_label(t, n)
            print(f"  tables  {fname}  {n}/{len(tables)}", end="", flush=True)
            CURRENT.update(task="table", item=f"{fname} table {n}")
            _progress(f"tables {n}/{len(tables)}")
            t0 = time.time()
            res = check_table(t, args, picky, use_lt, args.models, hidden_box, fname)
            table_results.setdefault(fname, []).append((label, t, res))
            print(f"  ({time.time() - t0:.0f} s)")
    hidden_total += hidden_box[0]

    out = Path(args.out)
    args.hidden_total = hidden_total
    args.skipped = skipped
    if QUEUE is not None:
        QUEUE.update("writing the report and the Word copies")
    write_report(results, checkers, timings, figure_issues, structure, table_results, out, args)

    # everything the Word copies need, so they can be made again later without the model (--rebuild)
    docs = []
    for fname, (path, meta) in metas.items():
        docs.append(findings_entry(path, meta, all_blocks[fname],
                                   passages=[r for r in results if r["file"] == fname],
                                   structure=structure.get(fname, {}),
                                   figure_issues=figure_issues.get(fname, []),
                                   tables=table_results.get(fname, []),
                                   model=args.models[0] if args.models else "",
                                   body_start=body_starts.get(fname, 0),
                                   unclear_terms=args.unclear.get(fname, {}),
                                   name_variants=args.name_issues.get(fname, []), args=args))
    if docs:
        fpath = write_findings(docs, out)
        print(f"Findings saved to {fpath.resolve()} (to make a Word copy again later: "
              f"hermit --rebuild {fpath.name} --word-output comments|suggestions)")
    for fname, (path, meta) in metas.items():
        entry = next(d for d in docs if d["source"]["name"] == path.name)
        entry = json.loads(json.dumps(entry, default=list))  # exactly what --rebuild would read back
        write_word_copies(entry, meta["data"], all_blocks[fname], path, out.parent, args.word_output)
    if hidden_total:
        names = sum(args.names_hidden.values())
        print(f"Hidden: {hidden_total} spelling hit(s) on acronyms, names or word-list terms"
              f"{f' ({names} species names / Latin terms)' if names else ''}")
    n_unclear = sum(len(v) for v in args.unclear.values())
    if n_unclear:
        print(f"Unknown terms: {n_unclear} (listed once each in the report; add correct ones to your word list)")
    if REQUEST_LOG:
        write_request_log(out)
    if figure_issues:
        errors = sum(1 for v in figure_issues.values() for i in v if i["level"] == "error")
        print(f"Figure/table check: {errors} error(s)")
    print(f"Report written to {out.resolve()}")


if __name__ == "__main__":
    main()
