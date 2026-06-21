# Workplan — Excel VBA Macro: Word-Style Tracked-Change Cell Comparison

**Objective:** Build a VBA macro that compares the text in two Excel cells and writes a single "redline" cell showing deletions (strikethrough, red) and insertions (underline, blue) — visually equivalent to Microsoft Word's Track Changes.

**Deliverable:** A `.bas` module (or `.xlsm` workbook with the module embedded) containing a parameterized core routine plus a UI wrapper, ready to import via the VBA editor.

---

## 0. Non-negotiable constraints the agent must internalize first

These determine the whole architecture. Get them wrong and the work is wasted.

1. **This cannot be a worksheet UDF.** A user-defined function (`=Compare(A1,B1)`) can only return a _value_; it cannot apply character-level font formatting to a cell. Rich-text redlining requires writing to a cell's `.Value` and then manipulating its `.Characters(start, length).Font` object. Therefore the deliverable **must be a `Sub` (macro)**, triggered by a button, a shortcut, or a `Worksheet_Change`/selection event — never a function.

2. **Formatting is a second pass.** Writing `.Value` (or `.Text`) **resets all character formatting**. The routine must: (a) assemble the full output string, (b) write it to the cell, (c) _then_ loop and apply font runs by character position. Formatting applied before the write is lost.

3. **Excel limits the number of formatting runs per cell.** A cell with hundreds of individually-colored character ranges gets slow and can silently drop formatting. The diff output must **merge adjacent tokens of the same status into a single run** before applying fonts. Do not apply one font call per word.

4. **Cell hard limits:** 32,767 characters per cell. Inputs near this length need a guard.

---

## 1. Scope & configuration

| Item        | Decision                                                                                                                |
| ----------- | ----------------------------------------------------------------------------------------------------------------------- |
| Inputs      | "Old" cell + "New" cell (text).                                                                                         |
| Output      | One "redline" cell. Convention: deletions then insertions at each change point (matches Word).                          |
| Granularity | **Word-level by default** (cleaner, matches Word); **character-level** as a configurable fallback (see §5 on Thai/CJK). |
| Diff core   | LCS dynamic programming → edit script. Cell text is small, so O(n·m) is fine; Myers is unnecessary complexity.          |
| Trigger     | Parameterized `Sub` core + thin UI wrapper (button or InputBox-driven cell selection).                                  |
| Styling     | Deleted = red + strikethrough; Inserted = blue + underline; Unchanged = automatic/black. Make colors named constants.   |

Open questions to confirm with the user before/early in build (don't block on them — pick the default and note the assumption):

- Case-sensitive comparison? (Default: case-sensitive.)
- Should whitespace-only differences be shown? (Default: yes.)
- Output to a fixed cell, the cell next to "New", or user-picked? (Default: user-picked via the wrapper.)

---

## 2. Architecture

```
modTrackChange (standard module)
├─ Public Sub CompareCellsUI()          ' wrapper: prompts/reads selection, calls core, handles errors
├─ Public Sub CompareCells(oldRng, newRng, outRng, Optional granularity, Optional caseSensitive)
├─ Private Function Tokenize(s, granularity) As Collection   ' returns tokens preserving delimiters
├─ Private Function DiffLCS(oldTok, newTok, caseSensitive) As Collection  ' returns edit script
├─ Private Sub RenderRedline(editScript, outRng)            ' builds string + applies merged font runs
└─ Constants: COL_DELETE, COL_INSERT, granularity enum, MAX_TOKENS guard
```

**Data shapes**

- _Token_: a string (a word + its trailing delimiter, or a single char).
- _Edit-script item_: `{op: KEEP|DELETE|INSERT, text: String}`.
- _Font run_ (built in RenderRedline): `{startPos, length, status}` after merging adjacent same-status items.

---

## 3. Algorithm detail (for the diff core)

1. **Tokenize** both strings.
   - Word mode: split into tokens where each token = run of non-space chars + following run of spaces (so concatenating all tokens reconstructs the original exactly — critical for faithful output). A regex via `RegExp` or a manual scan both work.
   - Char mode: each character is a token.
2. **LCS table.** Build `(n+1)×(m+1)` integer array of LCS lengths over the token arrays. Compare tokens case-insensitively if `caseSensitive = False` (lower-case a copy for comparison only; emit original text).
3. **Backtrack** from `(n,m)` to `(0,0)` to produce the edit script (KEEP/DELETE/INSERT). Build it in reverse, then flip.
4. **Normalize change blocks:** within each contiguous change region, emit all DELETEs before INSERTs so the redline reads "old struck-through, new added" like Word.
5. Hand the script to `RenderRedline`.

**Guard:** if `oldTok.Count * newTok.Count > MAX_TOKENS` (e.g. > ~250,000, i.e. roughly 500×500 tokens), warn the user and either fall back to char-mode off / abort gracefully. Prevents a frozen Excel on pathological inputs.

---

## 4. Rendering detail (RenderRedline)

1. Walk the edit script; concatenate every token's text into one `outString`, and simultaneously record `{startPos, length, status}` per item.
2. **Merge** consecutive items with the same status into single runs.
3. `Application.ScreenUpdating = False`.
4. Write `outRng.Value = outString`.
5. Clear/normalize base font on the cell (reset color, strikethrough=False, underline=none).
6. For each merged run where status ≠ KEEP:
   - `With outRng.Characters(Start:=run.startPos, Length:=run.length).Font`
   - DELETE → `.Color = COL_DELETE : .Strikethrough = True`
   - INSERT → `.Color = COL_INSERT : .Underline = xlUnderlineStyleSingle`
7. Re-enable `ScreenUpdating`.

`Characters()` is **1-based**; off-by-one here is the most likely bug — assert with a test that maps positions exactly.

---

## 5. Edge cases (build a test for each)

- Identical text → output equals input, no formatting.
- Old empty → entire New shown as insertion.
- New empty → entire Old shown as deletion.
- Pure insertion / pure deletion / replacement in the middle.
- Word reordering (LCS will show as delete+insert — acceptable; note it).
- Trailing/leading whitespace and double spaces (tokenizer must round-trip them).
- Case-only differences under both case modes.
- Very long inputs near 32,767 chars (guard + graceful message).
- **Non-space-delimited scripts (Thai, Chinese, Japanese):** word-mode whitespace tokenization produces one giant token and useless diffs. The macro should detect this is a risk or simply let the user switch to **character-level mode** for these. Worth surfacing in the wrapper as an option, since bilingual EN/TH documents are a realistic input.
- Numbers/dates as text (treated as plain strings — fine, but confirm no locale surprises).

---

## 6. Phased task breakdown (agent-executable)

**Phase 1 — Skeleton & I/O**

- Create `modTrackChange` with `Option Explicit`, constants, enum for granularity.
- Implement `CompareCellsUI` reading two cells (selection or `InputBox`) and an output cell.
- _Acceptance:_ selecting two cells and running the macro copies New's text verbatim into the output cell (no diff yet).

**Phase 2 — Tokenizer**

- Implement `Tokenize` for word and char modes with exact round-trip (concatenation reproduces input).
- _Acceptance:_ unit test asserts `Join(tokens) = original` for a corpus of tricky strings (double spaces, leading/trailing spaces, punctuation).

**Phase 3 — Diff core**

- Implement `DiffLCS` (table + backtrack + change-block normalization) with case-sensitivity flag.
- _Acceptance:_ a test harness (`Sub TestDiff`) prints the op stream for fixed cases (insert/delete/replace/identical) and matches expected.

**Phase 4 — Renderer**

- Implement `RenderRedline` with run-merging and the format-after-write order.
- _Acceptance:_ visual check on the canonical examples; deletions are red+strikethrough, insertions blue+underline, positions exact.

**Phase 5 — Hardening & UX**

- Add input guards (empty cells, oversized input, non-range selection), error handling (`On Error`), `ScreenUpdating` toggling, and a config block (colors, default granularity).
- Optionally: assign macro to a button on a sheet, and add a granularity toggle in the prompt.
- _Acceptance:_ all §5 edge-case tests pass; no unhandled errors on bad input.

**Phase 6 — Packaging**

- Export `.bas`; optionally ship an `.xlsm` with a demo sheet (sample Old/New pairs + button) and a one-paragraph usage note in cell comments or a Readme sheet.

---

## 7. Test plan (concrete cases)

| Old                   | New                   | Expected                                                |
| --------------------- | --------------------- | ------------------------------------------------------- |
| `the quick brown fox` | `the quick brown fox` | identical, no marks                                     |
| `the quick fox`       | `the quick brown fox` | `brown` inserted (underline)                            |
| `the quick brown fox` | `the quick fox`       | `brown` deleted (strikethrough)                         |
| `the quick brown fox` | `the slow brown fox`  | `quick` deleted + `slow` inserted                       |
| `` (empty)            | `hello world`         | whole string inserted                                   |
| `hello world`         | `` (empty)            | whole string deleted                                    |
| `Hello`               | `hello`               | no change (case-insensitive) / replace (case-sensitive) |

Add a `Sub RunAllTests` that loads these into a scratch sheet and runs the macro, so regressions are one click away.

---

## 8. Definition of done

- Importable module; runs on a clean workbook with macros enabled.
- All Phase-acceptance and §7 tests pass.
- Word/char granularity both work; colors and case-sensitivity are configurable constants/prompts.
- Graceful, message-boxed handling of empty/oversized/invalid input.
- No reliance on a UDF for formatting; redline is produced by a `Sub`.

---

### Notes for the agent

- Use late-bound `RegExp` (`CreateObject("VBScript.RegExp")`) or manual scanning — avoid requiring a reference the user must add manually.
- Keep the diff core free of any `Range`/UI calls so it is independently testable.
- `Characters()` indexing is 1-based; the output cell must be set to wrap text and a sensible row height for the redline to be visible.
