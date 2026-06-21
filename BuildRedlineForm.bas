Attribute VB_Name = "modBuildRedlineForm"
Option Explicit

' =====================================================================
'  One-time form generator  --  WINDOWS ONLY
'
'  Builds the frmRedlineCompare UserForm (all controls, positions, and
'  code-behind) so you never hand-place a control. Run it once.
'
'  Requirements (Windows Excel):
'    1. modTrackChange must already be imported (the form calls into it).
'    2. Enable: File > Options > Trust Center > Trust Center Settings >
'       Macro Settings > tick "Trust access to the VBA project object
'       model". Without this the VBE is locked and step fails.
'
'  How to run:
'    Open the VBA editor, click anywhere in this module, press F5
'    (or run "BuildRedlineForm" from the macro dialog). Then show the
'    form with:  frmRedlineCompare.Show
'
'  Mac note: Excel for Mac does not allow programmatic VBE access, so
'  this cannot run there. Build the .xlam on a Windows machine with this
'  macro; the finished .xlam then works on Mac too. (On Mac without a PC,
'  use the manual steps in form/FORM-SETUP.md instead.)
'
'  Safe to delete this module after the form is built.
' =====================================================================

Private Const FORM_NAME As String = "frmRedlineCompare"

Public Sub BuildRedlineForm()
    Dim vbProj As Object
    Dim vbComp As Object
    Dim designer As Object

    On Error GoTo HandleError

    Set vbProj = Application.VBE.ActiveVBProject

    ' Remove any existing form of this name so re-runs start clean. Iterate
    ' rather than index by name: indexing a missing component raises "Subscript
    ' out of range", which a "Break on All Errors" VBE setting would surface as a
    ' modal dialog even inside On Error Resume Next (and hang a headless build).
    Dim existingComp As Object
    For Each existingComp In vbProj.VBComponents
        If existingComp.Name = FORM_NAME Then
            vbProj.VBComponents.Remove existingComp
            Exit For
        End If
    Next existingComp

    Set vbComp = vbProj.VBComponents.Add(3)        ' 3 = vbext_ct_MSForm
    vbComp.Name = FORM_NAME

    ' Form chrome: a clean white dialog in Office's Segoe UI font. These are
    ' cosmetic and a few property names vary by Excel build, so set them
    ' defensively - a miss here must not abort the build.
    On Error Resume Next
    vbComp.Properties("Caption") = "Redline Compare"
    vbComp.Properties("Width") = 398
    vbComp.Properties("Height") = 290
    vbComp.Properties("BackColor") = RGB(255, 255, 255)
    vbComp.Properties("Font").Name = "Segoe UI"
    vbComp.Properties("Font").Size = 9
    On Error GoTo HandleError

    Set designer = vbComp.designer

    Dim fraRanges As Object
    Dim fraOptions As Object
    Dim lblHint As Object
    Dim btnOK As Object
    Dim btnCancel As Object
    Dim btnPickOld As Object
    Dim btnPickNew As Object
    Dim btnPickOut As Object
    Dim pickGlyph As String

    ' Grid glyph built from a code point so this .bas stays pure ASCII (a literal
    ' non-ASCII char can be mangled on import). Echoes Excel's range-select icon.
    pickGlyph = ChrW(&H25A6)

    ' --- Ranges group: label / wide textbox / small range-pick icon per row --
    Set fraRanges = AddCtl(designer, False, "Forms.Frame.1", "fraRanges", _
                           "Ranges", 10, 8, 372, 110)
    AddCtl fraRanges, True, "Forms.Label.1", "lblOld", "Old range:", 10, 22, 72, 14, "O"
    AddCtl fraRanges, True, "Forms.TextBox.1", "txtOld", "", 86, 20, 252, 18
    Set btnPickOld = AddCtl(fraRanges, True, "Forms.CommandButton.1", "btnPickOld", pickGlyph, 342, 20, 20, 18)
    AddCtl fraRanges, True, "Forms.Label.1", "lblNew", "New range:", 10, 52, 72, 14, "N"
    AddCtl fraRanges, True, "Forms.TextBox.1", "txtNew", "", 86, 50, 252, 18
    Set btnPickNew = AddCtl(fraRanges, True, "Forms.CommandButton.1", "btnPickNew", pickGlyph, 342, 50, 20, 18)
    AddCtl fraRanges, True, "Forms.Label.1", "lblOut", "Output range:", 10, 82, 72, 14, "U"
    AddCtl fraRanges, True, "Forms.TextBox.1", "txtOut", "", 86, 80, 252, 18
    Set btnPickOut = AddCtl(fraRanges, True, "Forms.CommandButton.1", "btnPickOut", pickGlyph, 342, 80, 20, 18)

    ' The icon buttons have no text label, so give them a hover tip.
    On Error Resume Next
    btnPickOld.ControlTipText = "Pick range from sheet"
    btnPickNew.ControlTipText = "Pick range from sheet"
    btnPickOut.ControlTipText = "Pick range from sheet"
    On Error GoTo HandleError

    ' --- Options group -------------------------------------------------------
    Set fraOptions = AddCtl(designer, False, "Forms.Frame.1", "fraOptions", _
                            "Options", 10, 124, 372, 84)
    AddCtl fraOptions, True, "Forms.Label.1", "lblMode", "Comparison:", 10, 22, 76, 14
    AddCtl fraOptions, True, "Forms.OptionButton.1", "optWord", "Word", 90, 20, 86, 16, "W"
    AddCtl fraOptions, True, "Forms.OptionButton.1", "optChar", "Character", 184, 20, 130, 16, "H"
    AddCtl fraOptions, True, "Forms.CheckBox.1", "chkCaseSensitive", "Case-sensitive", 90, 44, 220, 16, "S"
    Set lblHint = AddCtl(fraOptions, True, "Forms.Label.1", "lblHint", _
                         "Tip: choose Character for Thai, Chinese, or Japanese.", 90, 64, 272, 14)

    ' --- Default OK / Cancel, bottom-right like a native dialog ---------------
    Set btnOK = AddCtl(designer, False, "Forms.CommandButton.1", "btnOK", "OK", 226, 218, 74, 24)
    Set btnCancel = AddCtl(designer, False, "Forms.CommandButton.1", "btnCancel", "Cancel", 306, 218, 74, 24)

    ' Polish that is safe to skip on any build lacking a given property.
    On Error Resume Next
    lblHint.ForeColor = RGB(112, 112, 112)
    lblHint.Font.Italic = True
    btnOK.Default = True
    btnCancel.Cancel = True
    On Error GoTo HandleError

    ' Code-behind
    With vbComp.CodeModule
        If .CountOfLines > 0 Then .DeleteLines 1, .CountOfLines
        .AddFromString FormCode()
    End With

    MsgBox "Built " & FORM_NAME & " with all controls and code." & vbCrLf & _
           "Show it with:  " & FORM_NAME & ".Show", _
           vbInformation, "Form builder"
    Exit Sub

HandleError:
    MsgBox "Could not build the form: " & Err.Description & vbCrLf & vbCrLf & _
           "Most likely causes:" & vbCrLf & _
           "  - 'Trust access to the VBA project object model' is OFF " & _
           "(File > Options > Trust Center > Trust Center Settings > Macro Settings)." & vbCrLf & _
           "  - You are running Excel for Mac (programmatic VBE not supported) " & _
           "- use form/FORM-SETUP.md instead.", _
           vbExclamation, "Form builder"
End Sub

' Adds one control and returns it. container is the form designer (inFrame
' False) or a Frame (inFrame True); the two expose different add methods. Font
' is forced to Segoe UI 9 to match Office. accel, when given, is the keyboard
' accelerator letter (MSForms uses an Accelerator property, not "&" in the
' caption); on a label it moves focus to the next control in tab order.
Private Function AddCtl(ByVal container As Object, ByVal inFrame As Boolean, _
                        ByVal progId As String, ByVal ctlName As String, _
                        ByVal caption As String, _
                        ByVal leftPos As Single, ByVal topPos As Single, _
                        ByVal widthPos As Single, ByVal heightPos As Single, _
                        Optional ByVal accel As String = "") As Object
    Dim ctl As Object
    If inFrame Then
        Set ctl = container.Add(progId, ctlName, True)
    Else
        Set ctl = container.Controls.Add(progId, ctlName, True)
    End If
    ctl.Left = leftPos
    ctl.Top = topPos
    ctl.Width = widthPos
    ctl.Height = heightPos
    If Len(caption) > 0 Then ctl.caption = caption

    ' Font and accelerator are cosmetic; never let them abort the build.
    On Error Resume Next
    ctl.Font.Name = "Segoe UI"
    ctl.Font.Size = 9
    If Len(accel) > 0 Then ctl.Accelerator = accel
    On Error GoTo 0

    Set AddCtl = ctl
End Function

' The form's code-behind, emitted as one string. Double quotes inside VBA
' string literals are written as "" per the language rules.
Private Function FormCode() As String
    Dim s As String

    s = s & "Option Explicit" & vbNewLine
    s = s & "" & vbNewLine
    s = s & "Private Sub UserForm_Initialize()" & vbNewLine
    s = s & "    optWord.Value = True" & vbNewLine
    s = s & "    optChar.Value = False" & vbNewLine
    s = s & "    chkCaseSensitive.Value = True" & vbNewLine
    s = s & "    On Error Resume Next" & vbNewLine
    s = s & "    If TypeName(Selection) = ""Range"" Then" & vbNewLine
    s = s & "        If Selection.Areas.Count = 1 Then txtOld.Text = Selection.Address(External:=True)" & vbNewLine
    s = s & "    End If" & vbNewLine
    s = s & "    On Error GoTo 0" & vbNewLine
    s = s & "End Sub" & vbNewLine
    s = s & "" & vbNewLine
    s = s & "Private Sub btnPickOld_Click()" & vbNewLine
    s = s & "    PickInto txtOld, ""Select the range containing the OLD text.""" & vbNewLine
    s = s & "End Sub" & vbNewLine
    s = s & "" & vbNewLine
    s = s & "Private Sub btnPickNew_Click()" & vbNewLine
    s = s & "    PickInto txtNew, ""Select the range containing the NEW text.""" & vbNewLine
    s = s & "End Sub" & vbNewLine
    s = s & "" & vbNewLine
    s = s & "Private Sub btnPickOut_Click()" & vbNewLine
    s = s & "    PickInto txtOut, ""Select a separate range for the redline OUTPUT.""" & vbNewLine
    s = s & "End Sub" & vbNewLine
    s = s & "" & vbNewLine
    s = s & "Private Sub PickInto(ByVal target As MSForms.TextBox, ByVal prompt As String)" & vbNewLine
    s = s & "    Dim picked As Range" & vbNewLine
    s = s & "    Me.Hide" & vbNewLine
    s = s & "    On Error Resume Next" & vbNewLine
    s = s & "    Set picked = Application.InputBox(Prompt:=prompt, Title:=""Redline Compare"", Type:=8)" & vbNewLine
    s = s & "    On Error GoTo 0" & vbNewLine
    s = s & "    If Not picked Is Nothing Then target.Text = picked.Address(External:=True)" & vbNewLine
    s = s & "    Me.Show" & vbNewLine
    s = s & "End Sub" & vbNewLine
    s = s & "" & vbNewLine
    s = s & "Private Sub btnCancel_Click()" & vbNewLine
    s = s & "    Unload Me" & vbNewLine
    s = s & "End Sub" & vbNewLine
    s = s & "" & vbNewLine
    s = s & "Private Sub btnOK_Click()" & vbNewLine
    s = s & "    Dim oldRng As Range" & vbNewLine
    s = s & "    Dim newRng As Range" & vbNewLine
    s = s & "    Dim outRng As Range" & vbNewLine
    s = s & "    Dim granularity As TrackChangeGranularity" & vbNewLine
    s = s & "    Set oldRng = ResolveRange(txtOld.Text, ""old"")" & vbNewLine
    s = s & "    If oldRng Is Nothing Then Exit Sub" & vbNewLine
    s = s & "    Set newRng = ResolveRange(txtNew.Text, ""new"")" & vbNewLine
    s = s & "    If newRng Is Nothing Then Exit Sub" & vbNewLine
    s = s & "    Set outRng = ResolveRange(txtOut.Text, ""output"")" & vbNewLine
    s = s & "    If outRng Is Nothing Then Exit Sub" & vbNewLine
    s = s & "    If optChar.Value Then" & vbNewLine
    s = s & "        granularity = tcCharacter" & vbNewLine
    s = s & "    Else" & vbNewLine
    s = s & "        granularity = tcWord" & vbNewLine
    s = s & "    End If" & vbNewLine
    s = s & "    Me.Hide" & vbNewLine
    s = s & "    RunRedlineBatch oldRng, newRng, outRng, granularity, chkCaseSensitive.Value" & vbNewLine
    s = s & "    Unload Me" & vbNewLine
    s = s & "End Sub" & vbNewLine
    s = s & "" & vbNewLine
    s = s & "Private Function ResolveRange(ByVal addressText As String, ByVal label As String) As Range" & vbNewLine
    s = s & "    Dim s As String" & vbNewLine
    s = s & "    Dim sheetName As String" & vbNewLine
    s = s & "    Dim cellPart As String" & vbNewLine
    s = s & "    Dim bracket As Long" & vbNewLine
    s = s & "    Dim bang As Long" & vbNewLine
    s = s & "    s = Trim$(addressText)" & vbNewLine
    s = s & "    If Len(s) = 0 Then" & vbNewLine
    s = s & "        MsgBox ""Please choose the "" & label & "" range."", vbExclamation, ""Redline Compare""" & vbNewLine
    s = s & "        Exit Function" & vbNewLine
    s = s & "    End If" & vbNewLine
    s = s & "    bang = InStrRev(s, ""!"")" & vbNewLine
    s = s & "    On Error Resume Next" & vbNewLine
    s = s & "    If bang > 0 Then" & vbNewLine
    s = s & "        sheetName = Left$(s, bang - 1)" & vbNewLine
    s = s & "        cellPart = Mid$(s, bang + 1)" & vbNewLine
    s = s & "        ' Address(External:=True) wraps a workbook+sheet that needs quoting" & vbNewLine
    s = s & "        ' as '[Book.xlsx]Sheet Name'. Unquote (doubled '' -> ') before" & vbNewLine
    s = s & "        ' stripping the workbook, so the leading and trailing ' both go." & vbNewLine
    s = s & "        If Len(sheetName) >= 2 And Left$(sheetName, 1) = ""'"" And Right$(sheetName, 1) = ""'"" Then" & vbNewLine
    s = s & "            sheetName = Mid$(sheetName, 2, Len(sheetName) - 2)" & vbNewLine
    s = s & "            sheetName = Replace(sheetName, ""''"", ""'"")" & vbNewLine
    s = s & "        End If" & vbNewLine
    s = s & "        bracket = InStr(sheetName, ""]"")" & vbNewLine
    s = s & "        If bracket > 0 Then sheetName = Mid$(sheetName, bracket + 1)" & vbNewLine
    s = s & "        Set ResolveRange = ActiveWorkbook.Worksheets(sheetName).Range(cellPart)" & vbNewLine
    s = s & "    Else" & vbNewLine
    s = s & "        Set ResolveRange = ActiveSheet.Range(s)" & vbNewLine
    s = s & "    End If" & vbNewLine
    s = s & "    On Error GoTo 0" & vbNewLine
    s = s & "    If ResolveRange Is Nothing Then MsgBox ""The "" & label & "" range '"" & addressText & ""' is not valid."", vbExclamation, ""Redline Compare""" & vbNewLine
    s = s & "End Function" & vbNewLine

    FormCode = s
End Function
