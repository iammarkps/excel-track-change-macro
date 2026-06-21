# Optional: the one-dialog "Redline Compare" form

The `.bas` module already does everything — `CompareCellsUI` walks you through
picking the Old, New, and output ranges and answers two quick questions. This
form replaces those five prompts with **a single dialog**: three range boxes you
drag-pick, a Word/Character choice, a case-sensitivity checkbox, and one **OK**.

A VBA UserForm is stored partly in a binary `.frx` file that can only be created
inside Excel, so it cannot be shipped as a plain text file in this repo. Build it
once with the steps below; it works on both macOS and Windows because the range
pickers use the standard range InputBox, not the Mac-incompatible `RefEdit`
control.

---

## Fast path (Windows only): generate it in one click

On **Windows** you can skip all the manual control-placement below — a macro
builds the entire form (controls, positions, and code) for you:

1. Import `BuildRedlineForm.bas` (in the repo root) **and** `modTrackChange.bas`
   into your project.
2. Turn on **File > Options > Trust Center > Trust Center Settings > Macro
   Settings > "Trust access to the VBA project object model"**, then click OK.
3. In the VBA editor, click inside `modBuildRedlineForm` and press **F5** (or run
   `BuildRedlineForm` from the macro dialog).
4. Done — `frmRedlineCompare` now exists, fully wired. Test with
   `frmRedlineCompare.Show`. You can delete `BuildRedlineForm.bas` afterward.

Then do **Step 3 (ribbon button)** below if you want the Review-tab button to open
the form. Skip everything else.

> **Mac:** Excel for Mac blocks programmatic VBE access, so this generator can't
> run there. Either build the form by hand (steps below), or run the generator on
> a Windows PC once, save the `.xlam`, and use that `.xlam` on your Mac — it works
> everywhere once built.

---

## Manual build (works on macOS too)

The rest of this guide places the controls by hand. Use it on a Mac, or on
Windows if you'd rather not enable the trust setting above.

## 1. Add the form

1. Open the VBA editor (`Alt+F11` on Windows, **Tools > Macro > Visual Basic
   Editor** on macOS) with `modTrackChange` already imported.
2. **Insert > UserForm**. In the Properties window set **(Name)** to
   `frmRedlineCompare` and **Caption** to `Redline Compare`.
3. From the Toolbox, drop these controls onto the form and set each **(Name)**.
   Exact positions don't matter; the names must match exactly.

   | Control type   | (Name)            | Caption / notes                 |
   | -------------- | ----------------- | ------------------------------- |
   | Label          | (any)             | `Old range:`                    |
   | TextBox        | `txtOld`          |                                 |
   | CommandButton  | `btnPickOld`      | `Pick…`                         |
   | Label          | (any)             | `New range:`                    |
   | TextBox        | `txtNew`          |                                 |
   | CommandButton  | `btnPickNew`      | `Pick…`                         |
   | Label          | (any)             | `Output range:`                 |
   | TextBox        | `txtOut`          |                                 |
   | CommandButton  | `btnPickOut`      | `Pick…`                         |
   | OptionButton   | `optWord`         | `Word`                          |
   | OptionButton   | `optChar`         | `Character`                     |
   | CheckBox       | `chkCaseSensitive`| `Case-sensitive`                |
   | CommandButton  | `btnOK`           | `OK`                            |
   | CommandButton  | `btnCancel`       | `Cancel`                        |

   A sensible layout: the three Label/TextBox/Pick rows stacked at the top, the
   two option buttons and the checkbox below them, and OK / Cancel at the bottom.

### Recommended layout

What it should look like (not to scale):

```
 ┌─ Redline Compare ─────────────────────────────┐
 │                                                │
 │  Old range:    [____________________] [Pick…] │
 │                                                │
 │  New range:    [____________________] [Pick…] │
 │                                                │
 │  Output range: [____________________] [Pick…] │
 │                                                │
 │              (◉) Word   ( ) Character          │
 │                                                │
 │              [✓] Case-sensitive                │
 │                                                │
 │                          [   OK   ] [ Cancel ] │
 └────────────────────────────────────────────────┘
```

Exact positions are optional, but if you want to match the picture, click each
control and set **Left / Top / Width / Height** (in points) in the Properties
panel. Set the form itself to **Width 360, Height 250** first.

| Control            | Left | Top | Width | Height |
| ------------------ | ---: | --: | ----: | -----: |
| Label `Old range:`     |  12 |  14 |  75 | 18 |
| `txtOld`               |  90 |  12 | 180 | 18 |
| `btnPickOld`           | 278 |  11 |  60 | 20 |
| Label `New range:`     |  12 |  44 |  75 | 18 |
| `txtNew`               |  90 |  42 | 180 | 18 |
| `btnPickNew`           | 278 |  41 |  60 | 20 |
| Label `Output range:`  |  12 |  74 |  75 | 18 |
| `txtOut`               |  90 |  72 | 180 | 18 |
| `btnPickOut`           | 278 |  71 |  60 | 20 |
| `optWord`              |  90 | 104 |  80 | 18 |
| `optChar`              | 180 | 104 | 100 | 18 |
| `chkCaseSensitive`     |  90 | 128 | 150 | 18 |
| `btnOK`                | 188 | 162 |  70 | 24 |
| `btnCancel`            | 268 | 162 |  70 | 24 |

Tip: `optWord` and `optChar` are OptionButtons, so Excel automatically makes them
mutually exclusive (picking one clears the other) as long as they sit directly on
the form (not inside separate frames).

## 2. Add the code

1. Right-click the form > **View Code**.
2. Delete anything in the code window, then paste the entire contents of
   `frmRedlineCompare.code.txt` (in this folder).

## 3. Wire the ribbon button to the form

So the **Redline Compare** ribbon button opens the form instead of the prompt
sequence, change `RibbonCompareCells` in `modTrackChange` from:

```vb
Public Sub RibbonCompareCells(ByVal control As IRibbonControl)
    CompareCellsUI
End Sub
```

to:

```vb
Public Sub RibbonCompareCells(ByVal control As IRibbonControl)
    frmRedlineCompare.Show
End Sub
```

(If you skip this step the button keeps working via the prompt sequence; you can
still open the form yourself with `frmRedlineCompare.Show` from the Immediate
window or another macro.)

## 4. Use it

1. **Review > Redline Compare** → the dialog opens (with the Old box prefilled
   from your current selection).
2. Click each **Pick…** button and drag-select the range, or type an address.
3. Choose **Word** or **Character**, tick **Case-sensitive** as needed, click
   **OK**. Every row is redlined in one pass; a summary reports how many
   succeeded and lists any skipped cells.

> The form resolves ranges within the active workbook (any sheet). To compare
> across two *different open workbooks*, use the prompt-based `CompareCellsUI` or
> call `CompareCellsRange` from code instead.

## Packaging into the add-in

When you build the `.xlam` (see `../ADDIN-SETUP.md`), the form is saved inside
the add-in automatically — import `modTrackChange.bas`, build the form once as
above, then save as `.xlam`. End users of the add-in get the dialog with no
extra steps.
