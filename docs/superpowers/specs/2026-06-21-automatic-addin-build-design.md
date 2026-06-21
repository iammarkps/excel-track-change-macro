# Automatic add-in build (Windows) — design

**Date:** 2026-06-21
**Status:** Approved, pending implementation plan

## Problem

Building `TrackChange.xlam` today is a multi-step manual process (see
`ADDIN-SETUP.md` and `form/FORM-SETUP.md`): open Excel, import `modTrackChange.bas`,
generate or hand-build the `frmRedlineCompare` form, save as `.xlam`, inject the
ribbon XML, then install. We want a single command on Windows that produces the
finished, installed-ready `.xlam`.

## Platform decision (settled)

The tool's defining feature is character-level rich text inside a single cell
(red strikethrough deletions, blue underline insertions), done in VBA via
`Range.Characters(start, length).Font`. The modern web Office Add-in (Office.js)
model has **no** equivalent — its Excel API formats only at whole-cell/`Range`
level — so migrating would mean a full rewrite that still loses the core feature.
We therefore stay on the VBA `.xlam` platform. A git-tracked `.bas` source plus a
COM-automation build script (and generating the form from code rather than
committing a binary `.frx`) is the realistic best practice for a VBA add-in.

## Scope (decisions)

- **Build contents:** module + form, with the ribbon button wired to the form.
  The `RibbonCompareCells` callback opens `frmRedlineCompare.Show` (not the prompt
  sequence).
- **Install step:** build and **copy** the `.xlam` into
  `%AppData%\Microsoft\AddIns\`, but do **not** auto-enable it. The user ticks the
  box once in File > Options > Add-ins > Go.
- **VBA trust setting:** **detect and instruct** only. The script reads
  `AccessVBOM` and, if it is off, prints the Trust Center path and stops. It never
  writes the registry.
- **Language:** PowerShell — the only option that cleanly does both Excel COM
  automation and OPC/ZIP package manipulation natively on Windows, no extra tools.
- **Platform:** Windows only (matches the requirement and the nature of COM-driven
  `.xlam` builds).

## Deliverable

A single `build.ps1` at the repo root, run from PowerShell in the repo directory.

## Flow

### 1. Preflight
- Verify `modTrackChange.bas`, `BuildRedlineForm.bas`, and
  `ribbon/customUI14.xml` exist relative to the script; abort with a clear message
  if any are missing.
- Determine the installed Excel version and read
  `HKCU:\Software\Microsoft\Office\<ver>\Excel\Security\AccessVBOM`. If it is not
  `1`, print the exact enable path ("File > Options > Trust Center > Trust Center
  Settings > Macro Settings > Trust access to the VBA project object model") and
  exit non-zero. No registry writes.

### 2. Drive Excel via COM
- Launch Excel (`New-Object -ComObject Excel.Application`), `Visible = $false`,
  `DisplayAlerts = $false`. Add a blank workbook.
- Build a **patched temp copy** of `modTrackChange.bas` in which the
  `RibbonCompareCells` body
  ```
  Public Sub RibbonCompareCells(ByVal control As IRibbonControl)
      CompareCellsUI
  End Sub
  ```
  has its single body line changed to `frmRedlineCompare.Show`. The repo source is
  never modified. The match is the exact 3-line block (unique in the file).
- Import the patched module into the workbook's `VBProject`.
- Import `BuildRedlineForm.bas`, run `modBuildRedlineForm.BuildRedlineForm`
  (reusing the existing, tested generator to create `frmRedlineCompare` with all
  controls and code-behind), then **remove** the `modBuildRedlineForm` component
  so the generator does not ship inside the add-in.
- Save the workbook As `.xlam` (`FileFormat = xlOpenXMLAddIn` / 55) to a temp path.

### 3. Inject the ribbon
- Open the saved `.xlam` as an OPC package via `System.IO.Packaging.Package`.
- Create the part `/customUI/customUI14.xml` with content type
  `application/xml`, write the contents of `ribbon/customUI14.xml` into it, and
  add a package relationship of type
  `http://schemas.microsoft.com/office/2007/relationships/ui/extensibility`
  targeting that part.
- Using the packaging API (not hand-editing `[Content_Types].xml` / `_rels/.rels`)
  so content types and relationships are managed correctly and idempotently.

### 4. Place it
- Copy the finished `.xlam` to `%AppData%\Microsoft\AddIns\TrackChange.xlam`
  (overwriting a prior build).
- Print the one remaining manual step: enable **TrackChange** in
  File > Options > Add-ins > Go.

## Error handling

- All COM work wrapped so Excel is **always** quit (and the COM object released)
  in a `finally`, even on failure — no orphaned `EXCEL.EXE`.
- VBE/import failures surfaced with a clear message; the most common cause
  (the trust setting) is called out explicitly.
- Temp files (patched `.bas`, temp `.xlam`) cleaned up in `finally`.
- Non-zero exit code on any failure so the script is scriptable/chainable.

## Out of scope

- Auto-enabling the add-in (writing the registry `OPEN` key).
- Auto-toggling the `AccessVBOM` trust setting.
- macOS support (COM/VBE automation is unavailable there; the produced `.xlam`
  still works on Mac once built on Windows).
- Any CI/headless build (COM automation needs an interactive desktop session).

## Testing / verification

- Run `build.ps1` on a Windows machine with Excel installed and `AccessVBOM`
  enabled; confirm `TrackChange.xlam` lands in the AddIns folder.
- Enable the add-in; confirm the **Cell Redline** group with **Redline Compare**
  and **Self-Tests** appears on the Review tab, that **Redline Compare** opens the
  form, and that **Self-Tests** passes.
- Re-run the script to confirm it overwrites cleanly (idempotent) and leaves no
  orphaned `EXCEL.EXE`.
- With `AccessVBOM` disabled, confirm the preflight prints instructions and exits
  without launching Excel.
</content>
</invoke>
