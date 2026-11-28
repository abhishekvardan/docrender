# LLM extraction benchmark

Decides whether a docrender LLM export (`toLLM`, v0.2 candidate) is worth building, by comparing
it with what developers would use instead:

| Contender | What it is |
|---|---|
| Quick script | `bench/quick.ts`: one popular library per format, written the way a developer would in an afternoon (SheetJS → CSV, unzip + `<a:t>` regex for PPTX, pdf.js text). |
| MarkItDown 0.1.9 | Microsoft's Office/PDF → Markdown converter for LLMs (Python). |
| docrender (all rows) | `bench/to-llm.ts` prototype on docrender's own parsers, every row included. |
| docrender (budget) | Same, but sheets over 60 rows become head + tail rows + a per-column profile. |

## Method

- **Ground truth** (`truth.py` → `truth.json`) comes from independent readers (openpyxl, python-pptx,
  pypdf), not from docrender: values as Excel/PowerPoint display them, chart series, slide titles,
  notes, table rows, PDF headings and table rows. 82 facts over three files.
- **A fact passes** when its values appear on one line, in order, as whole values (`3.14` does not
  match inside `3.14159`). Chart series pass as a row *or* as a table column, compared numerically
  (`26` = `26.0`), so a transposed table is not penalised.
- **Tokens** are an estimate (characters ÷ 4) unless `ANTHROPIC_API_KEY` is set and
  `@anthropic-ai/sdk` is installed, in which case `count_tokens` gives exact numbers, including for
  attaching the PDF natively.

Run: `python bench/truth.py`, then `MARKITDOWN_PY=<python with markitdown> npm run bench:llm`.
Results land in `RESULTS.md`; every extraction is in `out/<tool>/<file>.md` to read side by side.

## Current results (2026-11-26, after the token pass)

| | Facts | XLSX | PPTX | PDF | Total tokens (est.) |
|---|---|---|---|---|---|
| Quick script | 72/82 | 80,543 | 226 | 2,388 | 83,157 |
| MarkItDown 0.1.9 | 61/82 | 100,072 | 529 | 2,523 | 103,124 |
| docrender (all rows) | **82/82** | 78,287 | 477 | 702 | 79,466 |
| docrender (budget) | **82/82** | 841 | 477 | 702 | **2,020** |
| *(first run, for reference)* docrender all rows | 81/82 | 103,142 | 690 | 1,959 | 106,094 |

Attaching the PDF itself: ≈ 21,000 tokens (text plus up to 1,568 image tokens per page).

### What cut the tokens (no facts lost)

| Change | Effect |
|---|---|
| Tab-separated cells instead of ` \| ` | Spreadsheets and tables: no padding, no quoting (unlike CSV, `22,349,850` needs no quotes) |
| Row numbers only where rows skip (`@15<TAB>…`) | Rows stay citable; consecutive rows carry no number |
| No Markdown divider rows, `name: v v v` chart series | Smaller tables and charts |
| Chart fractions to 4 significant figures | The scatter chart was 40 points × 10 digits. **The one deliberate trade-off**: exact values still live in the source cells; whole numbers are untouched |
| Repeated page furniture removed (only in the page margins) | Footers/headers once, not per page |
| Long text repeated verbatim → `[repeats p.N]` | **Flatters this fixture**, which repeats the same paragraphs on every page: PDF is 2,228 tokens without it, 699 with it. Real documents gain only where they really repeat (boilerplate, disclaimers) |
| Big sheets profiled + `readRows(bytes, sheet, from, to)` | 80k → 841 tokens for the workbook; the model sees head, tail and a per-column profile and asks for any range it needs |

Also fixed in docrender itself: text formats such as `@" units"` were not applied to inline and
formula string cells (`128` instead of `128 units`); regression test added.

## What the first run showed

| | Facts | Tokens (est.) |
|---|---|---|
| Quick script | 72/82 | 83,157 |
| MarkItDown 0.1.9 | 61/82 | 103,124 |
| docrender (all rows) | 81/82 | 106,094 |
| docrender (budget) | 81/82 | 3,979 |

Where docrender wins:

1. **Spreadsheet values as displayed.** MarkItDown (via pandas) sends stored values: `-0.0357`
   for `-3.6%`, `66487137` for `$66M`, `0.75` for `3/4`, `1 day, 18:00:00` for `42:00`. The model gets
   a number but not what the format meant (percent, currency, scale, duration). 3/24 vs 23/24.
2. **Charts.** The quick script loses every chart (data lives in chart XML) and the slide notes.
   MarkItDown keeps PPTX charts but not XLSX ones.
3. **Big sheets on a budget.** A 5,000-row sheet becomes 7 rows plus a column profile (ranges,
   sums, distinct values): about 1k tokens instead of 80–100k, with every checked fact still there.
   The trade-off is real: rows 5–4,999 are not in the text, so questions about a specific middle
   row need a follow-up tool (for example `read_rows(sheet, from, to)`), which is the next thing to build.

Where it did not win in the first run (all three addressed by the token pass above):

- **Full output is the most verbose.** With every row, docrender is ~28% bigger than the quick
  script's CSV (row numbers and ` | ` separators). Fixable (CSV-style rows, row numbers only where
  needed), but today it is not the token-light option unless the budget is on.
- **PDF.** All three get 33/33 on this clean, single-column PDF; docrender saves ~5% by dropping the
  repeated footer. Not a differentiator on this file.
- **PPTX vs MarkItDown.** Both 25/25; MarkItDown is ~25% smaller.
- **Known docrender bug:** text format `@" units"` shows `128` instead of `128 units`.

## Caveats

- Three files, all generated by the docrender project's own fixture scripts, so they exercise
  things docrender was built to handle. Real-world files (scanned PDFs, multi-column layouts,
  messy spreadsheets) are needed before any public claim.
- Token counts are estimates until run with an API key.
- Fact checks test that the information is *present and readable*, not that a model answers
  correctly. A follow-up eval would ask a model questions over each extraction.
