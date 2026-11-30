# Grammar Hermit

**An offline proofreader for documents that must not leave your machine.**

Grammar Hermit checks unpublished manuscripts, grant proposals and other confidential documents on your own
Linux machine. It combines [LanguageTool](https://languagetool.org) with a local language model run by
[Ollama](https://ollama.com). For Word files it writes an **annotated copy of your document**, with fixes as
tracked changes and everything else as comments, plus an HTML overview. Nothing is uploaded anywhere, and
your original is never modified.

![The annotated Word copy of the demo document](docs/word-example.png)

## What it checks

| Check | How | Needs the GPU |
|---|---|---|
| **Spelling, grammar, punctuation** | LanguageTool and the local model, side by side | yes |
| **Style** | Alternative wording tuned to the document type: paper, review, grant or general. Never strengthens hedged claims. | yes |
| **Structure** | The model reviews the outline (headings + first sentence of each paragraph) against what a paper, review or grant should contain | yes |
| **Tables** | Each Word table is checked cell by cell, plus a consistency review ("xg" vs "× g", "1h30" vs "1 h 30 min", "LC-MS" vs "LCMS") | yes |
| **Figure and table numbering** | Rule-based: references without a caption, captions never referenced, gaps, duplicates, order of first mention | no |

It also knows what *not* to check:

- the title page (authors, affiliations) and the reference list are skipped automatically
- web links, email addresses and DOIs are ignored
- acronyms such as EV, QS, sRNA or C12-HSL aren't flagged as spelling errors
- your own field terms go in a word list

## The annotated Word copy

For every `.docx` it checks, Grammar Hermit writes `<name>_hermit.docx` next to the report. Open it in Word or
LibreOffice and work through it like a colleague's review:

| Finding | Appears as |
|---|---|
| Spelling, grammar and punctuation fixes | **Tracked changes** (author "Grammar Hermit"): accept or reject each one |
| Style suggestions | **Comments** with the proposed wording and the reason |
| Structure feedback | **Comments** on the heading or paragraph concerned |
| Figure and table numbering | **Comments** on the reference or caption |
| Table inconsistencies | **Comments** on the cell concerned |

How it handles tricky cases:

- **Formatting is kept.** Deleted text keeps its formatting (bold, italic, superscript, colour, font); inserted
  text takes the formatting of the text it replaces. Inserted punctuation takes the formatting of the following
  character, so a comma after an italic species name isn't italic, and inserted text never inherits
  superscript from a citation number.
- **Fixes are as small as possible**: "strains was isolated" becomes one tracked change on "was", not a
  rewrite of the sentence.
- **LanguageTool wins on overlaps.** If LanguageTool and the model fix the same words, LanguageTool's fix is
  tracked and the model's alternative is added as a comment.
- **Citations, cross-references and links are never edited.** Text inside fields (EndNote, Zotero, Mendeley,
  Word cross-references), hyperlinks, content controls and equations only gets comments.
- **Co-authors' work is respected.** Existing comments and tracked changes are kept. Paragraphs that contain
  someone else's pending tracked changes get comments only, no new tracked changes.
- **Short words aren't "corrected" automatically.** Spelling suggestions for words of up to three letters
  (often units or symbols, e.g. "xg") become comments.

Text in headers, footers, footnotes and text boxes isn't checked. Use `--no-word-output` to get only the HTML report.

## Why

Online grammar checkers and chatbots send your text to someone else's servers. For unpublished results,
grant proposals under review or anything covered by data-protection rules, that's often not allowed.
Grammar Hermit runs entirely on one machine with a mid-range GPU, and blocks its own services from the network.

## Requirements

- Ubuntu or Debian (tested on Ubuntu 22.04)
- An NVIDIA GPU with **12 GB** of memory or more (tested on an RTX 3060 12 GB) and a working driver (`nvidia-smi`)
- About **15 GB** of free disk space
- Internet access during installation only

## Installation

```bash
git clone https://github.com/filipejdvieira/grammar-hermit.git
cd grammar-hermit
sudo ./setup.sh
```

The installer sets up Ollama, downloads the model (Ministral 3 14B, about 9 GB), installs LanguageTool as a
local service, installs the `hermit` command for all users, and finally cuts Ollama and LanguageTool off from
the network. Options:

| Option | What it does |
|---|---|
| `--model TAG` | Use another Ollama model (default `ministral-3:14b`). It becomes the default for `hermit`. For GPUs with 6–8 GB use `ministral-3:3b` or `ministral-3:8b`. |
| `--skip-model` | Don't download a model (if you already have it) |
| `--no-network-block` | Leave the services' network access alone |

## Usage

```bash
# spelling + figure numbering (the default)
hermit paper.docx --language en-US

# everything, for a review article
hermit review.docx --tasks spelling style structure figures --doc-type review --language en-US

# a German grant proposal, with a line of context for the style suggestions
hermit antrag.docx --tasks spelling style --doc-type grant --language de-DE --context "DFG Sachbeihilfe"

# figure numbering only: takes seconds, no GPU needed
hermit paper.docx --tasks figures
```

Open the annotated `paper_hermit.docx` in Word, or `report.html` in a browser for an overview
(it also compares several models side by side if you pass more than one with `--models`). For long runs on a remote server, start them in the background:

```bash
nohup hermit paper.docx --tasks spelling style structure figures --out report.html > run.log 2>&1 &
tail -f run.log
```

### Main options

| Option | Default | What it does |
|---|---|---|
| `--tasks` | `spelling figures` | Any of `spelling`, `style`, `structure`, `figures` |
| `--doc-type` | `general` | `paper`, `review`, `grant` or `general`: tunes style and structure feedback |
| `--language` | `en-US` | `en-US`, `en-GB`, `de-DE`, `de-AT`, `de-CH`, `fr`, ... Use the spelling the document actually uses. |
| `--context` | empty | One line about the document, e.g. `"ERC grant, reviewers are physicists"` |
| `--wordlist` | none | Extra word list file(s) |
| `--include-front-matter` / `--include-references` | off | Also check the title page / reference list |
| `--no-tables` | off | Skip table checks |
| `--no-word-output` | off | Don't write the annotated Word copy |
| `--check-acronyms` | off | Report acronyms as possible spelling errors again |
| `--num-ctx` | 8192 | Model context window; use 4096 if the model doesn't fit on your GPU |

Run `hermit --help` for all options.

### Word lists

Terms that are correct but unknown to the checkers (species names, technical vocabulary) go in a word list,
one per line. Plurals are recognised automatically.

- `/opt/grammar-hermit/wordlist.txt`: shared by everyone on the machine
- `~/.hermit_words.txt`: personal

See `wordlist.example.txt`.

## How your data stays on the machine

- The tool only talks to `127.0.0.1` and refuses to run if pointed at any other address.
- Ollama and LanguageTool listen only on the local machine.
- The installer adds a systemd IP filter (`IPAddressDeny=any`, `IPAddressAllow=localhost`) to both services,
  so they can't reach the internet even if misconfigured. Other programs and users on the machine are not affected.
- Documents are only read; the report is written next to where you run the command.

## Shared servers

Grammar Hermit works well on a server several people share:

- requests queue up instead of competing for the GPU (`systemd/ollama-shared.conf`)
- the network block applies to the two services only, so logins (e.g. university directory accounts) and
  colleagues' work keep their network access. Don't block all outgoing traffic on such a server.
- if a run is unusually slow, check `nvidia-smi`: another job using GPU memory forces the model onto the CPU.

## Performance

On an RTX 3060 (12 GB) with Ministral 3 14B: the structure review takes about one minute, spelling and style
about 10–40 seconds per passage of 1,500 characters. A 30-page review with all checks takes roughly 30–60 minutes.
The figure check takes seconds.

## Measuring quality

`examples/demo_review.docx` is a short, fictional review with 22 planted errors, listed in
`examples/planted_errors.md`. Run it, tick off what was found, and you have a reproducible quality measure
(and a document you can show without revealing anything confidential).

## Results on the demo document

One run of `examples/demo_review.docx` (22 planted errors, see `examples/planted_errors.md`) with all checks:

| | Ministral 3 14B | Ministral 3 3B |
|---|---|---|
| Hardware | RTX 3060, 12 GB | RTX 3060 Laptop, 6 GB |
| Planted errors found | **18 of 22** | 16 of 22 |
| Overstated claim softened ("proves … always") | yes | no |
| Grammar error inside the table | found | missed |
| Missed | two filler phrases, a new result in the conclusion, partly the table capitalisation | the same, plus the overstated claim and the table error |
| Time for spelling + style | 50 s | 17 s |

LanguageTool and the model complement each other: in the 3B run, LanguageTool alone found three misspellings
the model missed; in both runs the model alone found agreement errors LanguageTool missed. False alarms were
mostly style preferences presented as corrections (e.g. "carried in" to "carried within" in a table cell).
With the 14B, the whole demo (all checks, including structure and the table) took about two minutes.
These are single runs on one short document; results vary between runs and documents.

## Limitations

- A 14B model is good at mechanical improvements and weaker on domain nuance. Treat style and structure
  feedback as suggestions; check that each one keeps your meaning.
- The structure review sees headings and first sentences only, and relies on Word heading styles.
- Captions inside text boxes can't be read by the figure check.
- Only `.docx`, `.txt` and `.md` are supported (no PDF). The annotated copy is made for `.docx` only.
- If you compare several models, only the first one's suggestions go into the Word copy.

## Troubleshooting

| Symptom | Fix |
|---|---|
| Very slow | `ollama ps` should say `100% GPU`; if not, free GPU memory or use `--num-ctx 4096` |
| A run never finishes | `pkill -f grammar_hermit.py && sudo systemctl restart ollama` |
| "Model(s) not installed" | `ollama list`, then pass the exact name with `--models` |
| "LanguageTool is not reachable" | `sudo systemctl status languagetool` |
| Correct terms flagged everywhere | add them to the word list |

## Related tools

- [LanguageTool](https://languagetool.org): the rule-based checker Grammar Hermit builds on
- [Harper](https://github.com/automattic/harper): a fast, private English grammar checker that runs on-device
- [Vale](https://vale.sh): an offline linter that enforces a written style guide

## Credits

Built on [Ollama](https://ollama.com), [Ministral 3](https://mistral.ai) by Mistral AI (Apache 2.0) and
[LanguageTool](https://languagetool.org) (LGPL, run as a separate local server).
Grammar Hermit was created by Filipe José Dias Vieira, with the help of an AI assistant (Claude by Anthropic).

## Licence

Copyright 2026 Filipe José Dias Vieira. Grammar Hermit is **source-available** under the
[PolyForm Strict License 1.0.0](https://polyformproject.org/licenses/strict/1.0.0/), see [LICENSE](LICENSE):

- **free for noncommercial use**: personal use, research, and use by universities, schools and public
  research organisations
- **no changes, redistribution or commercial use** without permission

For anything beyond that, or if you'd like to contribute, please get in touch via
[GitHub](https://github.com/filipejdvieira) or open an issue.
