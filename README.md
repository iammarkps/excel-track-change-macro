# Excel tracked-change redline macro

`modTrackChange.bas` compares two cells and writes a Word-style rich-text
redline to a third cell:

- deleted text is red with strikethrough;
- inserted text is blue with a single underline;
- unchanged text uses the cell's automatic font color.

## Install and run

1. Save the workbook as an Excel Macro-Enabled Workbook (`.xlsm`).
2. Open the VBA editor (`Alt+F11` on Windows, or Tools > Macro > Visual Basic
   Editor on macOS).
3. Choose File > Import File and import `modTrackChange.bas`.
4. Run `CompareCellsUI` from Excel's macro dialog. Pick the Old, New, and
   output ranges when prompted, then answer the word/character and
   case-sensitivity questions.

## Compare many cells at once

`CompareCellsUI` accepts **ranges**, not just single cells. Select an Old block,
a New block, and an output block of the **same shape**; the macro redlines them
row by row and matches cells by position (Old cell *i* vs New cell *i* → output
cell *i*). The granularity and case-sensitivity questions are asked once for the
whole batch. A single cell is just a 1×1 range, so the original one-cell workflow
still works.

If a row can't be compared (an Excel error value, a merged cell, or text past the
size limits), that row is **skipped** and the rest continue; a summary at the end
reports how many succeeded and lists any skipped cells.

Prefer one dialog over the prompt sequence? Build the optional **Redline Compare**
form (see [form/FORM-SETUP.md](form/FORM-SETUP.md)) — three drag-pick range boxes
plus the options on a single screen, confirmed with one OK. It works on macOS.

To use the macro in every workbook without keeping a macro-enabled file open,
package it as an add-in (`.xlam`). See [ADDIN-SETUP.md](ADDIN-SETUP.md); it adds
**Redline Compare** and **Self-Tests** buttons to Excel's Review tab and keeps
your data files as plain `.xlsx`.

For a button or another macro, call the parameterized routines directly:

```vb
' One pair of cells:
CompareCells Range("A2"), Range("B2"), Range("C2"), tcWord, True

' A whole block, matched row by row:
CompareCellsRange Range("A2:A20"), Range("B2:B20"), Range("C2:C20"), tcWord, True
```

Use `tcCharacter` for character-level comparison. It is usually more useful
than whitespace-based word mode for Thai, Chinese, and Japanese text. The last
argument controls case sensitivity.

Run `RunAllTests` from the macro dialog to create a scratch worksheet containing
the documented examples. The tests verify output text, rich-text formatting,
tokenizer round trips, and the LCS size guard.

## Limits and behavior

- This is a `Sub`, not a worksheet function, because Excel UDFs cannot apply
  character-level formatting to another cell.
- Inputs are read from `Value2`. Format dates or numbers as text first when the
  displayed representation, rather than the underlying value, is significant.
- The output cell must differ from both input cells and cannot be merged.
- In batch mode the three ranges must be the same shape, the output range must
  not overlap an input, and a single run is capped at 10,000 cells.
- Comparisons requiring more than 250,000 LCS table entries are rejected to
  avoid freezing Excel. Output exceeding Excel's 32,767-character cell limit is
  also rejected.
- Word reordering is represented as deletion plus insertion.
