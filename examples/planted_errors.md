# Planted errors in `demo_review.docx`

`demo_review.docx` is a short, entirely fictional review. It contains the errors below on purpose,
so you can demonstrate Grammar Hermit without using a real (confidential) document, and measure
how many errors it finds.

Run it with:

```bash
hermit examples/demo_review.docx --tasks spelling style structure figures --doc-type review --language en-US --out demo_report.html
```

Then open `demo_review_hermit_comments.docx` (or `demo_review_hermit_suggestions.docx`) in Word or LibreOffice, or `demo_report.html` in a
browser, and tick off each row: found by which checker, missed, or flagged something correct (false alarm).

| # | Where | Planted error | Expected fix | Should be caught by |
|---|---|---|---|---|
| 1 | Abstract | enviroment | environment | spelling |
| 2 | Abstract | recieve | receive | spelling |
| 3 | Introduction, para 1 | behaviour (British spelling in a US-English text) | behavior | spelling (LanguageTool) |
| 4 | Introduction, para 1 | It is important to note that ... | drop the phrase | style |
| 5 | Introduction, para 1 | In order to survive | To survive | style |
| 6 | Introduction, para 2 | However the rhizosphere | However, the rhizosphere | spelling (punctuation) |
| 7 | Introduction, para 2 | one 60-word sentence | split into two or three sentences | style |
| 8 | Section 2 | Several strains was isolated | were isolated | spelling (grammar) |
| 9 | Section 2 | Mutants ... produces | produce | spelling (grammar) |
| 10 | Section 2 | occured | occurred | spelling |
| 11 | Section 2 | These results proves | prove | spelling (grammar) |
| 12 | Section 2 | proves that AHL signaling always controls | overstated claim: "suggest", "can", "in these systems" | style |
| 13 | Section 2 | seperate | separate | spelling |
| 14 | Section 2 | Figure 3 is referenced but has no caption | add the caption or fix the reference | figures |
| 15 | Section 3 | Figure 2 has a caption but is never referenced | reference it in the text | figures |
| 16 | Section 3 | Due to the fact that | Because | style |
| 17 | Table 1 | 200 000 xg; 1h30 vs 200,000 × g; 1 h 30 min | one notation throughout | table consistency |
| 18 | Table 1 | LC-MS vs LCMS | one spelling throughout | table consistency |
| 19 | Table 1 | mutant produce less biofilm | mutants produce less biofilm (or: mutant produces) | table spelling |
| 20 | Table 1 | Finding column: lowercase vs uppercase first letters | consistent capitalisation | table consistency |
| 21 | Introduction | no explicit aim/scope of the review at the end | add an aim statement | structure |
| 22 | Conclusion | introduces a new, unpublished result | move to results or remove | structure |

Things that are correct and should **not** be flagged:

- the title page (author names, emails, ORCID, institutions) and the reference list, which are skipped
- acronyms: AHL, QS, EPS, LC-MS, TLC, UC
- "Fig. 4" in the reference list, which must not count for the figure check
