# Packaging as an Excel add-in (`.xlam`)

This turns the macro into an installed feature that loads in **every** workbook,
so you never open a macro-enabled file and your data files stay plain `.xlsx`.
You end up with two buttons on Excel's **Review** tab, in a group called
**Cell Redline**: *Redline Compare* and *Self-Tests*.

A `.xlam` is a binary Excel file, so it must be produced inside Excel — these are
the manual steps. Do them once; updating later is quick (see the last section).

> Add-in macros are hidden from the `Alt+F8` dialog by design. That is why this
> setup adds ribbon buttons — they are the intended way to launch add-in macros.
> (You can still run them with `Application.Run "CompareCellsUI"` from code.)

---

## Part 1 — Build the `.xlam`

1. Open Excel and start a new, blank workbook.
2. Open the VBA editor: **`Alt+F11`** (Windows) or **Tools > Macro > Visual Basic
   Editor** (macOS).
3. **File > Import File…** and import `modTrackChange.bas`. A `modTrackChange`
   module appears under **VBAProject (Book1)**. *(Optional: for the single-dialog
   drag-pick experience, also build the `frmRedlineCompare` form now — see
   [form/FORM-SETUP.md](form/FORM-SETUP.md). It saves into the `.xlam` with the
   rest.)*
4. Confirm the Office reference is present (needed for the ribbon callbacks):
   **Tools > References…** and check that **Microsoft Office x.0 Object Library**
   is ticked. It normally is. (If `IRibbonControl` later fails to compile, this
   is why.)
5. Back in Excel: **File > Save As**, set file type to **Excel Add-in (`.xlam`)**.
   Excel jumps to the default add-ins folder — keep it there. Name it, e.g.
   `TrackChange.xlam`. Save and close Excel.

At this point you have a working add-in, but **without** the ribbon buttons yet.
Add them in Part 2.

---

## Part 2 — Add the ribbon buttons

The ribbon definition lives in `ribbon/customUI14.xml` in this repo. It has to be
injected into the `.xlam` package. Pick one route.

### Route A — Office RibbonX Editor (recommended, easiest)

1. Install the free **Office RibbonX Editor**
   (https://github.com/fernandreu/office-ribbonx-editor/releases). Windows only.
2. Open your `TrackChange.xlam` in it.
3. Right-click the file in the left pane > **Insert Office 2010+ Custom UI Part**.
4. Paste the entire contents of `ribbon/customUI14.xml` into the new part,
   replacing any placeholder text.
5. **Save**. Close the editor.

### Route B — Manual ZIP injection (no extra tools; works on macOS too)

A `.xlam` is a ZIP archive. You will add the ribbon part and wire up two
references inside it.

1. Make a copy and rename `TrackChange.xlam` to `TrackChange.zip`.
2. Unzip it.
3. Create a folder `customUI` at the top level and copy this repo's
   `ribbon/customUI14.xml` into it as `customUI/customUI14.xml`.
4. Edit `[Content_Types].xml` (top level). Just before the closing
   `</Types>` tag, add:

   ```xml
   <Override PartName="/customUI/customUI14.xml" ContentType="application/xml"/>
   ```

5. Edit `_rels/.rels`. Just before the closing `</Relationships>` tag, add
   (the `Id` must be unique within that file — `rIdRibbon` is fine):

   ```xml
   <Relationship Id="rIdRibbon"
     Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility"
     Target="customUI/customUI14.xml"/>
   ```

6. Re-zip the **contents** (not the parent folder — `[Content_Types].xml` must be
   at the root of the archive). Rename the result back to `TrackChange.xlam`.

---

## Part 3 — Install / enable the add-in

1. Move the finished `TrackChange.xlam` to Excel's add-ins folder if it is not
   already there (Part 1 saved it there by default). Typical locations:
   - Windows: `%AppData%\Microsoft\AddIns\`
   - macOS: `~/Library/Group Containers/UBF8T346G9.Office/User Content/Add-Ins/`
2. In Excel: **File > Options > Add-ins**, set **Manage: Excel Add-ins**, click
   **Go…** (macOS: **Tools > Excel Add-ins**).
3. Tick **TrackChange** in the list and click **OK**.
4. Go to the **Review** tab. You should see the **Cell Redline** group with
   **Redline Compare** and **Self-Tests**.

---

## Part 4 — Use it

1. Open any workbook (plain `.xlsx` is fine).
2. **Review > Redline Compare**. Pick the old, new, and output ranges when
   prompted (single cells or equally-shaped blocks), then answer the
   word/character and case-sensitivity questions. If you built the optional form,
   the button instead opens a single dialog where you drag-pick all three ranges
   and set both options at once.
3. The redline lands in the output range, one row at a time; a summary reports
   how many succeeded and lists any skipped cells. Save the workbook normally —
   it stays a plain `.xlsx` because the macro lives in the add-in, not the
   workbook.

**Self-Tests** adds a "TrackChange Tests" sheet to the active workbook and
reports pass/fail — a quick way to confirm the install works.

---

## Updating the add-in later

If you change `modTrackChange.bas`:

1. Uncheck the add-in in **File > Options > Add-ins > Go…** (so it is not loaded).
2. Open the `.xlam` directly in Excel, open the VBA editor, remove the old
   `modTrackChange` module, and import the new `.bas`. Save and close.
3. Re-tick the add-in. (The ribbon part from Part 2 is preserved across code
   updates; you only redo Part 2 if you change `customUI14.xml`.)

---

## Troubleshooting

- **Buttons don't appear:** the ribbon part didn't inject correctly. In the
  RibbonX Editor use its **Validate** command, or in Excel turn on
  **File > Options > Advanced > General > "Show add-in user interface errors"** to
  see the parse error on startup.
- **Compile error "User-defined type not defined" on `IRibbonControl`:** add
  **Microsoft Office x.0 Object Library** in **Tools > References…** (Part 1,
  step 4), then re-save the `.xlam`.
- **Clicking a button does nothing / "cannot run the macro":** the `onAction`
  names in `customUI14.xml` (`RibbonCompareCells`, `RibbonRunTests`) must match
  the `Public Sub` names in the module exactly. They do in this repo; only an
  edit would break them.
