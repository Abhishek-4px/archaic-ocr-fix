# Archaic OCR fixer

Fixes OCR errors in scanned books where English sits next to Latin and the English is archaic ("hath", "doth", "saith"). A normal spellchecker is useless here: it flags every archaic word and lets real-word slips through.

## How it works

The book is its own dictionary. Any English word that appears 3+ times in the book is trusted. A rare token is only corrected toward a frequent word that is reachable by OCR-typical edits (`rn`↔`m`, `li`↔`h`, `c`↔`e`, `1`↔`l`, stray symbols, dropped letters, split and merged words). The Latin column is never touched. Rare tokens that are real words (`bad` vs `had`) are not auto-changed, they go into a review list for a person.

Outputs: `out/fixed.xlsx`, `out/fixed.json`, `out/report.html` (before/after diff of every record) and `out/review.docx` (real Word tracked changes, one comment per fix; plain OOXML written with the stdlib).

## Run

```bash
python3 -m venv .venv && .venv/bin/pip install -r requirements.txt
.venv/bin/python make_sample.py                         # regenerates sample.xlsx + truth.json
.venv/bin/python ocrfix.py sample.xlsx truth.json       # truth.json is optional, it only adds the score
```

Input format: a header row, then `id | latin | english`. Uses `/usr/share/dict/words` (macOS/Linux) to tell real words from non-words.

## Result

On the generated test set (500 records, 10,494 words, 648 injected OCR errors):

- word error rate 6.56% → 0.31%
- 620 automatic corrections, 618 correct, 2 wrong
- 28 remaining errors flagged for review instead of being guessed

## Limits

- **The test set is synthetic.** I generated archaic-sounding text and injected OCR-style noise myself, so these numbers say the method works on that kind of noise, not that it will hit 0.3% on a real scan. A real book needs a trial on 50-100 hand-checked records.
- Short ambiguous words (`thie` → `the` or `thine`) and real-word errors are the weak spot. Those need context, i.e. a language-model pass after this one.
- The trust threshold (3 occurrences) is fixed. A very short book would need a lower one.
