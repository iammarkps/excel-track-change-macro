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

    ' Remove any existing form of this name so re-runs start clean.
    On Error Resume Next
    vbProj.VBComponents.Remove vbProj.VBComponents(FORM_NAME)
    On Error GoTo HandleError

    Set vbComp = vbProj.VBComponents.Add(3)        ' 3 = vbext_ct_MSForm
    vbComp.Name = FORM_NAME

    ' Caption/size are cosmetic and the property names are not present on every
    ' Excel build, so set them defensively - a miss here must not abort the build.
    On Error Resume Next
    vbComp.Properties("Caption") = "Redline Compare"
    vbComp.Properties("Width") = 360
    vbComp.Properties("Height") = 250
    On Error GoTo HandleError

    Set designer = vbComp.designer

    ' Labels
    AddCtl designer, "Forms.Label.1", "lblOld", "Old range:", 12, 14, 78, 18
    AddCtl designer, "Forms.Label.1", "lblNew", "New range:", 12, 44, 78, 18
    AddCtl designer, "Forms.Label.1", "lblOut", "Output range:", 12, 74, 78, 18

    ' Range text boxes (no caption)
    AddCtl designer, "Forms.TextBox.1", "txtOld", "", 90, 12, 180, 18
    AddCtl designer, "Forms.TextBox.1", "txtNew", "", 90, 42, 180, 18
    AddCtl designer, "Forms.TextBox.1", "txtOut", "", 90, 72, 180, 18

    ' Pick buttons
    AddCtl designer, "Forms.CommandButton.1", "btnPickOld", "Pick...", 278, 11, 60, 20
    AddCtl designer, "Forms.CommandButton.1", "btnPickNew", "Pick...", 278, 41, 60, 20
    AddCtl designer, "Forms.CommandButton.1", "btnPickOut", "Pick...", 278, 71, 60, 20

    ' Options
    AddCtl designer, "Forms.OptionButton.1", "optWord", "Word", 90, 104, 80, 18
    AddCtl designer, "Forms.OptionButton.1", "optChar", "Character", 180, 104, 100, 18
    AddCtl designer, "Forms.CheckBox.1", "chkCaseSensitive", "Case-sensitive", 90, 128, 150, 18

    ' OK / Cancel
    AddCtl designer, "Forms.CommandButton.1", "btnOK", "OK", 188, 162, 70, 24
    AddCtl designer, "Forms.CommandButton.1", "btnCancel", "Cancel", 268, 162, 70, 24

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

Private Sub AddCtl(ByVal designer As Object, ByVal progId As String, _
                   ByVal ctlName As String, ByVal caption As String, _
                   ByVal leftPos As Single, ByVal topPos As Single, _
                   ByVal widthPos As Single, ByVal heightPos As Single)
    Dim ctl As Object
    Set ctl = designer.Controls.Add(progId, ctlName, True)
    ctl.Left = leftPos
    ctl.Top = topPos
    ctl.Width = widthPos
    ctl.Height = heightPos
    If Len(caption) > 0 Then ctl.caption = caption
End Sub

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
    s = s & "    bracket = InStr(s, ""]"")" & vbNewLine
    s = s & "    If bracket > 0 Then s = Mid$(s, bracket + 1)" & vbNewLine
    s = s & "    On Error Resume Next" & vbNewLine
    s = s & "    bang = InStrRev(s, ""!"")" & vbNewLine
    s = s & "    If bang > 0 Then" & vbNewLine
    s = s & "        sheetName = Left$(s, bang - 1)" & vbNewLine
    s = s & "        cellPart = Mid$(s, bang + 1)" & vbNewLine
    s = s & "        If Left$(sheetName, 1) = ""'"" And Right$(sheetName, 1) = ""'"" Then sheetName = Mid$(sheetName, 2, Len(sheetName) - 2)" & vbNewLine
    s = s & "        Set ResolveRange = ActiveWorkbook.Worksheets(sheetName).Range(cellPart)" & vbNewLine
    s = s & "    Else" & vbNewLine
    s = s & "        Set ResolveRange = ActiveSheet.Range(s)" & vbNewLine
    s = s & "    End If" & vbNewLine
    s = s & "    On Error GoTo 0" & vbNewLine
    s = s & "    If ResolveRange Is Nothing Then MsgBox ""The "" & label & "" range '"" & addressText & ""' is not valid."", vbExclamation, ""Redline Compare""" & vbNewLine
    s = s & "End Function" & vbNewLine

    FormCode = s
End Function
