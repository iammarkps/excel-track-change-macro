<#
.SYNOPSIS
    Builds the TrackChange Excel add-in (.xlam) in one command, on Windows.

.DESCRIPTION
    Automates the manual steps in ADDIN-SETUP.md / form/FORM-SETUP.md:
      1. Imports modTrackChange.bas (with the ribbon button repointed at the form).
      2. Generates the frmRedlineCompare UserForm via BuildRedlineForm.bas, then
         drops the generator so it does not ship inside the add-in.
      3. Saves as a .xlam.
      4. Injects the ribbon (ribbon/customUI14.xml) into the package.
      5. Copies the finished .xlam into %AppData%\Microsoft\AddIns\.

    It does NOT auto-enable the add-in and does NOT change any registry trust
    setting -- it only detects whether "Trust access to the VBA project object
    model" is on and tells you how to enable it if it is off.

    Windows only: building a binary .xlam requires driving Excel through COM,
    which needs an interactive desktop session and a local Excel install.

.PARAMETER Name
    Output file name. Defaults to TrackChange.xlam. ".xlam" is appended if missing.

.EXAMPLE
    .\build.ps1

.EXAMPLE
    .\build.ps1 -Name MyRedline.xlam
#>
[CmdletBinding()]
param(
    [string]$Name = "TrackChange.xlam"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# --- constants ---------------------------------------------------------------
$xlOpenXMLAddIn = 55   # XlFileFormat for a macro-enabled add-in (.xlam)
$ribbonRelType  = "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility"

if (-not $Name.ToLowerInvariant().EndsWith(".xlam")) { $Name = "$Name.xlam" }

$root    = $PSScriptRoot
$modSrc  = Join-Path $root "modTrackChange.bas"
$genSrc  = Join-Path $root "BuildRedlineForm.bas"
$ribbon  = Join-Path $root "ribbon\customUI14.xml"

# --- state tracked for cleanup ----------------------------------------------
$excel    = $null
$wb       = $null
$tmpMod   = $null
$tmpGen   = $null
$tmpXlam  = $null
$exitCode = 0

function Write-Step([string]$msg) { Write-Host "==> $msg" -ForegroundColor Cyan }

try {
    # --- Step 1: preflight (sources) -----------------------------------------
    Write-Step "Checking source files"
    foreach ($f in @($modSrc, $genSrc, $ribbon)) {
        if (-not (Test-Path -LiteralPath $f)) {
            throw "Required source file not found: $f"
        }
    }

    # --- Step 2: launch Excel + trust check ----------------------------------
    Write-Step "Starting Excel"
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    $ver = $excel.Version   # e.g. "16.0"
    $secKey = "HKCU:\Software\Microsoft\Office\$ver\Excel\Security"
    $vbom = 0
    try {
        $sec = Get-ItemProperty -Path $secKey -ErrorAction Stop
        if ($sec.PSObject.Properties.Name -contains 'AccessVBOM') { $vbom = [int]$sec.AccessVBOM }
    } catch {
        $vbom = 0   # key/value missing => treated as disabled
    }
    if ($vbom -ne 1) {
        Write-Host ""
        Write-Host "Excel's VBA project object model is locked, so this build cannot" -ForegroundColor Yellow
        Write-Host "import code. Enable it once, then re-run this script:" -ForegroundColor Yellow
        Write-Host ""
        Write-Host "  File > Options > Trust Center > Trust Center Settings >"        -ForegroundColor Yellow
        Write-Host "  Macro Settings > tick 'Trust access to the VBA project object"  -ForegroundColor Yellow
        Write-Host "  model' > OK"                                                    -ForegroundColor Yellow
        Write-Host ""
        throw "Trust access to the VBA project object model is disabled."
    }

    # --- Step 3: build the VBProject -----------------------------------------
    Write-Step "Importing code and generating the form"
    $wb = $excel.Workbooks.Add()

    # Patch a temp copy of the module: point the ribbon button at the form.
    $modText = [System.IO.File]::ReadAllText($modSrc)
    $modPattern = '(?s)(Public Sub RibbonCompareCells\(ByVal control As IRibbonControl\)\r?\n)[ \t]*CompareCellsUI(\r?\n[ \t]*End Sub)'
    $modPatched = [regex]::Replace($modText, $modPattern, '${1}    frmRedlineCompare.Show${2}')
    if ($modPatched -eq $modText) {
        throw "Could not locate the RibbonCompareCells body in modTrackChange.bas to repoint at the form."
    }

    # Patch a temp copy of the generator: it runs headless, so it must not block
    # on a success MsgBox, and on failure it should raise an error (which COM
    # surfaces to us) rather than pop a modal error dialog.
    $genText = [System.IO.File]::ReadAllText($genSrc)
    $genSuccess = '(?s)[ \t]*MsgBox "Built ".*?"Form builder"\r?\n'
    $genPatched = [regex]::Replace($genText, $genSuccess, '')
    if ($genPatched -eq $genText) {
        throw "Could not locate the success MsgBox in BuildRedlineForm.bas to strip for headless use."
    }
    $genHandler = '(?s)[ \t]*MsgBox "Could not build the form: ".*?"Form builder"'
    $genPatched = [regex]::Replace($genPatched, $genHandler, '    Err.Raise Err.Number, "BuildRedlineForm", Err.Description')

    $tmpMod = Join-Path $env:TEMP ("modTrackChange_{0}.bas"   -f ([guid]::NewGuid().ToString("N")))
    $tmpGen = Join-Path $env:TEMP ("BuildRedlineForm_{0}.bas" -f ([guid]::NewGuid().ToString("N")))
    [System.IO.File]::WriteAllText($tmpMod, $modPatched)
    [System.IO.File]::WriteAllText($tmpGen, $genPatched)

    $vbproj = $wb.VBProject
    [void]$vbproj.VBComponents.Import($tmpMod)
    [void]$vbproj.VBComponents.Import($tmpGen)

    # Run the generator (creates frmRedlineCompare with all controls + code).
    [void]$excel.Run("BuildRedlineForm")

    # Drop the generator module so it does not ship inside the add-in.
    $vbproj.VBComponents.Remove($vbproj.VBComponents.Item("modBuildRedlineForm"))

    # --- Step 4: save as .xlam -----------------------------------------------
    Write-Step "Saving the add-in"
    $tmpXlam = Join-Path $env:TEMP ("TrackChange_{0}.xlam" -f ([guid]::NewGuid().ToString("N")))
    $wb.SaveAs($tmpXlam, $xlOpenXMLAddIn)
    $wb.Close($false)
    $wb = $null   # closed; don't double-close in finally

    # --- Step 5: inject the ribbon (OPC packaging) ---------------------------
    Write-Step "Injecting the ribbon"
    Add-Type -AssemblyName WindowsBase
    $pkg = $null
    try {
        $pkg = [System.IO.Packaging.Package]::Open(
            $tmpXlam, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite)
        $partUri = New-Object System.Uri("/customUI/customUI14.xml", [System.UriKind]::Relative)
        $part = $pkg.CreatePart($partUri, "application/xml")
        $bytes = [System.IO.File]::ReadAllBytes($ribbon)
        $stream = $part.GetStream([System.IO.FileMode]::Create)
        try { $stream.Write($bytes, 0, $bytes.Length) } finally { $stream.Close() }
        [void]$pkg.CreateRelationship($partUri, [System.IO.Packaging.TargetMode]::Internal, $ribbonRelType)
    }
    finally {
        if ($pkg) { $pkg.Close() }
    }

    # --- Step 6: place it ----------------------------------------------------
    Write-Step "Installing into the add-ins folder"
    $addinsDir = Join-Path $env:APPDATA "Microsoft\AddIns"
    if (-not (Test-Path -LiteralPath $addinsDir)) {
        New-Item -ItemType Directory -Path $addinsDir -Force | Out-Null
    }
    $dest = Join-Path $addinsDir $Name
    Copy-Item -LiteralPath $tmpXlam -Destination $dest -Force

    Write-Host ""
    Write-Host "Built: $dest" -ForegroundColor Green
    Write-Host ""
    Write-Host "One step left -- enable it in Excel:" -ForegroundColor Green
    Write-Host "  File > Options > Add-ins > Manage: Excel Add-ins > Go..."
    Write-Host "  tick '$([System.IO.Path]::GetFileNameWithoutExtension($Name))' > OK"
    Write-Host "Then the 'Cell Redline' group appears on the Review tab."
}
catch {
    Write-Host ""
    Write-Host "BUILD FAILED: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "(If this is an import/VBProject error, the most common cause is the" -ForegroundColor DarkYellow
    Write-Host " 'Trust access to the VBA project object model' setting being off.)"  -ForegroundColor DarkYellow
    $exitCode = 1
}
finally {
    if ($wb) { try { $wb.Close($false) } catch { } }
    if ($excel) {
        try { $excel.Quit() } catch { }
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) } catch { }
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    foreach ($t in @($tmpMod, $tmpGen, $tmpXlam)) {
        if ($t -and (Test-Path -LiteralPath $t)) { Remove-Item -LiteralPath $t -Force -ErrorAction SilentlyContinue }
    }
}

exit $exitCode
