Attribute VB_Name = "modTrackChange"
Option Explicit

' Excel stores RGB colors as BGR Long values.
Public Const TRACK_CHANGE_DELETE_COLOR As Long = 255          ' RGB(255, 0, 0)
Public Const TRACK_CHANGE_INSERT_COLOR As Long = 16711680     ' RGB(0, 0, 255)

Public Enum TrackChangeGranularity
    tcWord = 1
    tcCharacter = 2
End Enum

Private Const MODULE_NAME As String = "modTrackChange"
Private Const MAX_CELL_CHARACTERS As Long = 32767
Private Const MAX_LCS_CELLS As Double = 250000#

' Upper bound on cells processed in one batch, so a stray whole-column or
' whole-sheet selection cannot freeze Excel.
Private Const MAX_BATCH_CELLS As Long = 10000

Private Const OP_KEEP As Long = 0
Private Const OP_DELETE As Long = 1
Private Const OP_INSERT As Long = 2

' Prompts for the Old, New, and output ranges, then redlines them row by row.
' A single cell is just a 1x1 range, so this covers the single-cell case too.
'
' For the one-dialog drag-pick experience, build the frmRedlineCompare UserForm
' (see form/FORM-SETUP.md) and point RibbonCompareCells at it. Its OK button
' calls CompareCellsRange directly, so all the logic below is shared.
Public Sub CompareCellsUI()
    Dim oldRng As Range
    Dim newRng As Range
    Dim outRng As Range
    Dim granularity As TrackChangeGranularity
    Dim caseSensitive As Boolean
    Dim choice As VbMsgBoxResult

    On Error GoTo HandleError

    Set oldRng = PromptForRange( _
        "Select the range containing the old text.", "Tracked-change comparison")
    If oldRng Is Nothing Then Exit Sub

    Set newRng = PromptForRange( _
        "Select the range containing the new text." & vbCrLf & _
        "It must be the same shape as the old range.", "Tracked-change comparison")
    If newRng Is Nothing Then Exit Sub

    Set outRng = PromptForRange( _
        "Select a separate range for the redline output." & vbCrLf & _
        "It must be the same shape as the old range.", "Tracked-change comparison")
    If outRng Is Nothing Then Exit Sub

    choice = MsgBox( _
        "Use word-level comparison?" & vbCrLf & vbCrLf & _
        "Choose No for character-level comparison (recommended for Thai, Chinese, or Japanese text).", _
        vbQuestion Or vbYesNoCancel, "Comparison granularity")
    If choice = vbCancel Then Exit Sub
    If choice = vbYes Then
        granularity = tcWord
    Else
        granularity = tcCharacter
    End If

    choice = MsgBox("Should the comparison be case-sensitive?", _
                    vbQuestion Or vbYesNoCancel, "Case sensitivity")
    If choice = vbCancel Then Exit Sub
    caseSensitive = (choice = vbYes)

    RunRedlineBatch oldRng, newRng, outRng, granularity, caseSensitive
    Exit Sub

HandleError:
    MsgBox Err.Description, vbExclamation, "Unable to compare cells"
End Sub

' Shared entry point for the UI and the UserForm: runs the batch and reports a
' summary. Keeping this here means the form's code-behind stays a thin wrapper.
Public Sub RunRedlineBatch(ByVal oldRng As Range, _
                           ByVal newRng As Range, _
                           ByVal outRng As Range, _
                           ByVal granularity As TrackChangeGranularity, _
                           ByVal caseSensitive As Boolean)
    Dim succeeded As Long
    Dim failures As Collection

    On Error GoTo HandleError
    CompareCellsRange oldRng, newRng, outRng, granularity, caseSensitive, _
                      succeeded, failures
    MsgBox BuildBatchSummary(succeeded, failures, outRng), _
           IIf(failures.Count = 0, vbInformation, vbExclamation), _
           "Comparison complete"
    Exit Sub

HandleError:
    MsgBox Err.Description, vbExclamation, "Unable to compare cells"
End Sub

' Ribbon callbacks for the .xlam add-in. The buttons defined in
' customUI14.xml call these. The control argument is required by the ribbon
' callback signature even though it is unused. IRibbonControl comes from the
' "Microsoft Office x.0 Object Library", which Excel references by default.
Public Sub RibbonCompareCells(ByVal control As IRibbonControl)
    CompareCellsUI
End Sub

Public Sub RibbonRunTests(ByVal control As IRibbonControl)
    RunAllTests
End Sub

' Creates a rich-text redline in outRng. This must be called as a macro; a
' worksheet UDF cannot apply character-level formatting to another cell.
Public Sub CompareCells(ByVal oldRng As Range, _
                        ByVal newRng As Range, _
                        ByVal outRng As Range, _
                        Optional ByVal granularity As TrackChangeGranularity = tcWord, _
                        Optional ByVal caseSensitive As Boolean = True)
    Dim oldText As String
    Dim newText As String
    Dim oldTokens As Collection
    Dim newTokens As Collection
    Dim editScript As Collection

    ValidateSingleCell oldRng, "Old input"
    ValidateSingleCell newRng, "New input"
    ValidateSingleCell outRng, "Output"

    If SameCell(outRng, oldRng) Or SameCell(outRng, newRng) Then
        Err.Raise vbObjectError + 2100, MODULE_NAME, _
                  "The output cell must be different from both input cells."
    End If

    If granularity <> tcWord And granularity <> tcCharacter Then
        Err.Raise vbObjectError + 2101, MODULE_NAME, _
                  "Granularity must be tcWord or tcCharacter."
    End If

    oldText = ReadCellText(oldRng, "Old input")
    newText = ReadCellText(newRng, "New input")

    If Len(oldText) > MAX_CELL_CHARACTERS Or Len(newText) > MAX_CELL_CHARACTERS Then
        Err.Raise vbObjectError + 2102, MODULE_NAME, _
                  "An input exceeds Excel's 32,767-character cell limit."
    End If

    Set oldTokens = Tokenize(oldText, granularity)
    Set newTokens = Tokenize(newText, granularity)
    Set editScript = DiffLCS(oldTokens, newTokens, caseSensitive)
    RenderRedline editScript, outRng
End Sub

' Redlines three equally-shaped ranges row by row, reusing CompareCells per cell.
' Cells are matched by position: cell i of oldRng vs cell i of newRng into cell i
' of outRng. A failed cell is skipped (recorded in failures) so one bad row never
' aborts the batch. succeeded and failures are returned to the caller.
Public Sub CompareCellsRange(ByVal oldRng As Range, _
                             ByVal newRng As Range, _
                             ByVal outRng As Range, _
                             Optional ByVal granularity As TrackChangeGranularity = tcWord, _
                             Optional ByVal caseSensitive As Boolean = True, _
                             Optional ByRef succeeded As Long, _
                             Optional ByRef failures As Collection)
    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim subOut As Range
    Dim screenUpdatingWas As Boolean

    succeeded = 0
    Set failures = New Collection

    ValidateParallelRanges oldRng, newRng, outRng

    screenUpdatingWas = Application.ScreenUpdating
    On Error GoTo HandleError
    Application.ScreenUpdating = False

    For rowIndex = 1 To oldRng.Rows.Count
        For columnIndex = 1 To oldRng.Columns.Count
            Set subOut = outRng.Cells(rowIndex, columnIndex)

            On Error Resume Next
            CompareCells oldRng.Cells(rowIndex, columnIndex), _
                         newRng.Cells(rowIndex, columnIndex), _
                         subOut, granularity, caseSensitive
            If Err.Number <> 0 Then
                failures.Add subOut.Address(External:=False) & ": " & Err.Description
                Err.Clear
            Else
                succeeded = succeeded + 1
            End If
            On Error GoTo HandleError
        Next columnIndex
    Next rowIndex

    Application.ScreenUpdating = screenUpdatingWas
    Exit Sub

HandleError:
    Application.ScreenUpdating = screenUpdatingWas
    Err.Raise Err.Number, Err.Source, Err.Description
End Sub

' Confirms the three ranges are single areas of identical shape, that the output
' does not overlap an input, and that the batch is not unreasonably large.
Private Sub ValidateParallelRanges(ByVal oldRng As Range, _
                                   ByVal newRng As Range, _
                                   ByVal outRng As Range)
    Dim totalCells As Double

    RequireSingleArea oldRng, "Old input"
    RequireSingleArea newRng, "New input"
    RequireSingleArea outRng, "Output"

    If oldRng.Rows.Count <> newRng.Rows.Count _
       Or oldRng.Columns.Count <> newRng.Columns.Count Then
        Err.Raise vbObjectError + 2120, MODULE_NAME, _
                  "The old range (" & ShapeText(oldRng) & ") and new range (" & _
                  ShapeText(newRng) & ") must be the same shape."
    End If

    If oldRng.Rows.Count <> outRng.Rows.Count _
       Or oldRng.Columns.Count <> outRng.Columns.Count Then
        Err.Raise vbObjectError + 2121, MODULE_NAME, _
                  "The output range (" & ShapeText(outRng) & ") must be the same shape " & _
                  "as the inputs (" & ShapeText(oldRng) & ")."
    End If

    If RangesIntersect(outRng, oldRng) Or RangesIntersect(outRng, newRng) Then
        Err.Raise vbObjectError + 2122, MODULE_NAME, _
                  "The output range must not overlap the old or new range."
    End If

    totalCells = CDbl(oldRng.Rows.Count) * CDbl(oldRng.Columns.Count)
    If totalCells > MAX_BATCH_CELLS Then
        Err.Raise vbObjectError + 2123, MODULE_NAME, _
                  "The selection covers " & Format$(totalCells, "#,##0") & _
                  " cells, more than the " & Format$(MAX_BATCH_CELLS, "#,##0") & _
                  "-cell batch limit. Select a smaller block."
    End If
End Sub

Private Sub RequireSingleArea(ByVal rng As Range, ByVal argumentName As String)
    If rng Is Nothing Then
        Err.Raise vbObjectError + 2124, MODULE_NAME, argumentName & " is required."
    End If

    If rng.Areas.Count <> 1 Then
        Err.Raise vbObjectError + 2125, MODULE_NAME, _
                  argumentName & " must be a single rectangular range, " & _
                  "not a multi-area selection."
    End If
End Sub

Private Function ShapeText(ByVal rng As Range) As String
    ShapeText = rng.Rows.Count & " x " & rng.Columns.Count
End Function

Private Function RangesIntersect(ByVal leftRng As Range, ByVal rightRng As Range) As Boolean
    If Not (leftRng.Parent Is rightRng.Parent) Then Exit Function
    RangesIntersect = Not (Application.Intersect(leftRng, rightRng) Is Nothing)
End Function

' Turns the batch result into a user-facing message.
Private Function BuildBatchSummary(ByVal succeeded As Long, _
                                   ByVal failures As Collection, _
                                   ByVal outRng As Range) As String
    Const MAX_LISTED As Long = 10
    Dim message As String
    Dim index As Long

    If failures.Count = 0 Then
        BuildBatchSummary = succeeded & IIf(succeeded = 1, " redline", " redlines") & _
                            " written to " & outRng.Address(External:=True) & "."
        Exit Function
    End If

    message = succeeded & " succeeded; " & failures.Count & " skipped." & _
              vbCrLf & vbCrLf & "Skipped cells:"
    For index = 1 To failures.Count
        If index > MAX_LISTED Then
            message = message & vbCrLf & "  ... and " & _
                      (failures.Count - MAX_LISTED) & " more."
            Exit For
        End If
        message = message & vbCrLf & "  " & CStr(failures(index))
    Next index

    BuildBatchSummary = message
End Function

' Creates a scratch worksheet, exercises the documented cases, and checks both
' output text and per-character formatting. The sheet is retained for inspection.
Public Sub RunAllTests()
    Dim testSheet As Worksheet
    Dim cases As Variant
    Dim testCase As Variant
    Dim rowNumber As Long
    Dim passed As Long
    Dim failed As Long
    Dim editScript As Collection
    Dim reason As String
    Dim oldText As String
    Dim newText As String
    Dim expectedText As String
    Dim granularity As TrackChangeGranularity
    Dim caseSensitive As Boolean
    Dim screenUpdatingWas As Boolean
    Dim headers As Variant
    Dim columnIndex As Long
    Dim batchSucceeded As Long
    Dim batchFailures As Collection
    Dim batchReason As String

    On Error GoTo TestError
    screenUpdatingWas = Application.ScreenUpdating
    Application.ScreenUpdating = False

    RunCoreAssertions

    cases = Array( _
        Array("Identical", "the quick brown fox", "the quick brown fox", tcWord, True, "the quick brown fox"), _
        Array("Word insertion", "the quick fox", "the quick brown fox", tcWord, True, "the quick brown fox"), _
        Array("Word deletion", "the quick brown fox", "the quick fox", tcWord, True, "the quick brown fox"), _
        Array("Word replacement", "the quick brown fox", "the slow brown fox", tcWord, True, "the quick slow brown fox"), _
        Array("Old empty", "", "hello world", tcWord, True, "hello world"), _
        Array("New empty", "hello world", "", tcWord, True, "hello world"), _
        Array("Both empty", "", "", tcWord, True, ""), _
        Array("Case insensitive", "Hello", "hello", tcWord, False, "hello"), _
        Array("Case sensitive", "Hello", "hello", tcWord, True, "Hellohello"), _
        Array("Whitespace-only", "alpha  beta", "alpha beta", tcWord, True, _
              "alpha  alpha beta"), _
        Array("Formula-like text", "=SUM(A1:A2)", "=SUM(A1:A3)", tcWord, True, _
              "=SUM(A1:A2)=SUM(A1:A3)"), _
        Array("Character insertion", ChrW(&HE01) & ChrW(&HE02), _
              ChrW(&HE01) & ChrW(&HE04) & ChrW(&HE02), tcCharacter, True, _
              ChrW(&HE01) & ChrW(&HE04) & ChrW(&HE02)))

    Set testSheet = CreateTestSheet(ActiveWorkbook)
    headers = Array( _
        "Test", "Old", "New", "Mode", "Case sensitive", "Result", "Expected", "Status")
    For columnIndex = LBound(headers) To UBound(headers)
        testSheet.Cells(1, columnIndex + 1).Value2 = headers(columnIndex)
    Next columnIndex
    testSheet.Range("A1:H1").Font.Bold = True

    rowNumber = 2
    For Each testCase In cases
        oldText = CStr(testCase(1))
        newText = CStr(testCase(2))
        granularity = CLng(testCase(3))
        caseSensitive = CBool(testCase(4))
        expectedText = CStr(testCase(5))

        testSheet.Cells(rowNumber, 1).Value2 = CStr(testCase(0))
        testSheet.Range(testSheet.Cells(rowNumber, 2), _
                        testSheet.Cells(rowNumber, 7)).NumberFormat = "@"
        testSheet.Cells(rowNumber, 2).Value2 = oldText
        testSheet.Cells(rowNumber, 3).Value2 = newText
        If granularity = tcWord Then
            testSheet.Cells(rowNumber, 4).Value2 = "Word"
        Else
            testSheet.Cells(rowNumber, 4).Value2 = "Character"
        End If
        testSheet.Cells(rowNumber, 5).Value2 = caseSensitive
        testSheet.Cells(rowNumber, 7).Value2 = expectedText

        CompareCells testSheet.Cells(rowNumber, 2), _
                     testSheet.Cells(rowNumber, 3), _
                     testSheet.Cells(rowNumber, 6), _
                     granularity, caseSensitive

        Set editScript = DiffLCS(Tokenize(oldText, granularity), _
                                 Tokenize(newText, granularity), caseSensitive)
        reason = vbNullString
        If CStr(testSheet.Cells(rowNumber, 6).Value2) <> expectedText Then
            reason = "Unexpected output text"
        ElseIf Not RenderedCellIsValid(testSheet.Cells(rowNumber, 6), editScript, reason) Then
            ' RenderedCellIsValid supplies the failure reason.
        End If

        If Len(reason) = 0 Then
            testSheet.Cells(rowNumber, 8).Value2 = "PASS"
            testSheet.Cells(rowNumber, 8).Font.Color = RGB(0, 128, 0)
            passed = passed + 1
        Else
            testSheet.Cells(rowNumber, 8).Value2 = "FAIL: " & reason
            testSheet.Cells(rowNumber, 8).Font.Color = RGB(192, 0, 0)
            failed = failed + 1
        End If
        rowNumber = rowNumber + 1
    Next testCase

    ' Batch mode: a 3-row block in columns J/K -> L, with a deliberate error
    ' value in the middle row to exercise skip-and-continue.
    testSheet.Cells(1, 10).Value2 = "Batch Old"
    testSheet.Cells(1, 11).Value2 = "Batch New"
    testSheet.Cells(1, 12).Value2 = "Batch Out"
    testSheet.Range("J2:K4").NumberFormat = "@"
    testSheet.Cells(2, 10).Value2 = "alpha one"
    testSheet.Cells(2, 11).Value2 = "alpha two"
    testSheet.Cells(3, 10).Value2 = "ok before error"
    testSheet.Cells(3, 11).NumberFormat = "General"
    testSheet.Cells(3, 11).Formula = "=NA()"            ' forces this row to be skipped
    testSheet.Cells(4, 10).Value2 = "keep me"
    testSheet.Cells(4, 11).Value2 = "keep me too"

    CompareCellsRange testSheet.Range("J2:J4"), testSheet.Range("K2:K4"), _
                      testSheet.Range("L2:L4"), tcWord, True, _
                      batchSucceeded, batchFailures

    batchReason = vbNullString
    If batchSucceeded <> 2 Or batchFailures.Count <> 1 Then
        batchReason = "Expected 2 succeeded / 1 skipped, got " & batchSucceeded & _
                      " / " & batchFailures.Count
    Else
        Set editScript = DiffLCS(Tokenize("alpha one", tcWord), _
                                 Tokenize("alpha two", tcWord), True)
        If Not RenderedCellIsValid(testSheet.Range("L2"), editScript, batchReason) Then
            ' RenderedCellIsValid supplies the failure reason.
        End If
    End If

    testSheet.Cells(rowNumber, 1).Value2 = "Batch skip-and-continue"
    If Len(batchReason) = 0 Then
        testSheet.Cells(rowNumber, 8).Value2 = "PASS"
        testSheet.Cells(rowNumber, 8).Font.Color = RGB(0, 128, 0)
        passed = passed + 1
    Else
        testSheet.Cells(rowNumber, 8).Value2 = "FAIL: " & batchReason
        testSheet.Cells(rowNumber, 8).Font.Color = RGB(192, 0, 0)
        failed = failed + 1
    End If

    testSheet.Columns("A:H").AutoFit
    testSheet.Columns("B:C").ColumnWidth = 28
    testSheet.Columns("F:G").ColumnWidth = 36
    testSheet.Range("B:G").WrapText = True
    Application.ScreenUpdating = screenUpdatingWas
    testSheet.Activate

    MsgBox passed & " tests passed; " & failed & " failed." & vbCrLf & _
           "Core tokenizer and size-guard assertions also passed.", _
           IIf(failed = 0, vbInformation, vbExclamation), "Track-change tests"
    Exit Sub

TestError:
    Application.ScreenUpdating = screenUpdatingWas
    MsgBox Err.Description, vbCritical, "Track-change tests stopped"
End Sub

' Prompts for a single-area range via the drag-select InputBox (works on macOS,
' unlike the RefEdit control). Returns Nothing if the user cancels.
Private Function PromptForRange(ByVal prompt As String, _
                               ByVal title As String) As Range
    Dim candidate As Range

    Do
        Set candidate = Nothing
        On Error Resume Next
        Set candidate = Application.InputBox( _
            Prompt:=prompt, Title:=title, Type:=8)
        Err.Clear
        On Error GoTo 0

        If candidate Is Nothing Then Exit Function

        If candidate.Areas.Count = 1 Then
            Set PromptForRange = candidate
            Exit Function
        End If

        MsgBox "Select a single rectangular range, not a multi-area selection.", _
               vbExclamation, title
    Loop
End Function

Private Sub ValidateSingleCell(ByVal rng As Range, ByVal argumentName As String)
    If rng Is Nothing Then
        Err.Raise vbObjectError + 2103, MODULE_NAME, _
                  argumentName & " is required."
    End If

    If rng.Areas.Count <> 1 Or rng.Cells.CountLarge <> 1 Then
        Err.Raise vbObjectError + 2104, MODULE_NAME, _
                  argumentName & " must be exactly one cell."
    End If

    If rng.MergeCells Then
        Err.Raise vbObjectError + 2105, MODULE_NAME, _
                  argumentName & " cannot be a merged cell."
    End If
End Sub

Private Function SameCell(ByVal leftRng As Range, ByVal rightRng As Range) As Boolean
    Dim leftSheet As Object
    Dim rightSheet As Object

    Set leftSheet = leftRng.Parent
    Set rightSheet = rightRng.Parent
    If leftSheet Is rightSheet Then
        SameCell = (leftRng.Address = rightRng.Address)
    End If
End Function

Private Function ReadCellText(ByVal rng As Range, ByVal argumentName As String) As String
    If IsError(rng.Value2) Then
        Err.Raise vbObjectError + 2106, MODULE_NAME, _
                  argumentName & " contains an Excel error value."
    End If

    If IsEmpty(rng.Value2) Then
        ReadCellText = vbNullString
    Else
        ReadCellText = CStr(rng.Value2)
    End If
End Function

' In word mode, a token is a run of non-whitespace characters plus the
' whitespace following it. Leading whitespace is retained as its own token.
Private Function Tokenize(ByVal text As String, _
                          ByVal granularity As TrackChangeGranularity) As Collection
    Dim tokens As New Collection
    Dim position As Long
    Dim tokenStart As Long
    Dim textLength As Long

    textLength = Len(text)
    If textLength = 0 Then
        Set Tokenize = tokens
        Exit Function
    End If

    If granularity = tcCharacter Then
        For position = 1 To textLength
            tokens.Add Mid$(text, position, 1)
        Next position
        Set Tokenize = tokens
        Exit Function
    End If

    position = 1

    If IsWhitespace(Mid$(text, position, 1)) Then
        tokenStart = position
        Do While position <= textLength
            If Not IsWhitespace(Mid$(text, position, 1)) Then Exit Do
            position = position + 1
        Loop
        tokens.Add Mid$(text, tokenStart, position - tokenStart)
    End If

    Do While position <= textLength
        tokenStart = position

        Do While position <= textLength
            If IsWhitespace(Mid$(text, position, 1)) Then Exit Do
            position = position + 1
        Loop

        Do While position <= textLength
            If Not IsWhitespace(Mid$(text, position, 1)) Then Exit Do
            position = position + 1
        Loop

        tokens.Add Mid$(text, tokenStart, position - tokenStart)
    Loop

    Set Tokenize = tokens
End Function

Private Function IsWhitespace(ByVal character As String) As Boolean
    If Len(character) = 0 Then Exit Function

    Select Case AscW(character)
        Case 9, 10, 11, 12, 13, 32, 160
            IsWhitespace = True
    End Select
End Function

' Returns a Collection of two-element Variant arrays: Array(operation, text).
Private Function DiffLCS(ByVal oldTokens As Collection, _
                         ByVal newTokens As Collection, _
                         ByVal caseSensitive As Boolean) As Collection
    Dim oldCount As Long
    Dim newCount As Long
    Dim lcs() As Long
    Dim oldIndex As Long
    Dim newIndex As Long
    Dim reversed As New Collection
    Dim forward As New Collection

    oldCount = oldTokens.Count
    newCount = newTokens.Count

    If CDbl(oldCount) * CDbl(newCount) > MAX_LCS_CELLS Then
        Err.Raise vbObjectError + 2107, MODULE_NAME, _
                  "The comparison would require more than " & _
                  Format$(MAX_LCS_CELLS, "#,##0") & " LCS cells. " & _
                  "Use word mode, shorten the input, or compare smaller sections."
    End If

    ReDim lcs(0 To oldCount, 0 To newCount)

    For oldIndex = 1 To oldCount
        For newIndex = 1 To newCount
            If TokensEqual(CStr(oldTokens(oldIndex)), CStr(newTokens(newIndex)), _
                           caseSensitive) Then
                lcs(oldIndex, newIndex) = lcs(oldIndex - 1, newIndex - 1) + 1
            ElseIf lcs(oldIndex - 1, newIndex) >= lcs(oldIndex, newIndex - 1) Then
                lcs(oldIndex, newIndex) = lcs(oldIndex - 1, newIndex)
            Else
                lcs(oldIndex, newIndex) = lcs(oldIndex, newIndex - 1)
            End If
        Next newIndex
    Next oldIndex

    oldIndex = oldCount
    newIndex = newCount

    Do While oldIndex > 0 Or newIndex > 0
        If oldIndex > 0 And newIndex > 0 Then
            If TokensEqual(CStr(oldTokens(oldIndex)), CStr(newTokens(newIndex)), _
                           caseSensitive) Then
                ' For a case-insensitive match, retain the spelling from New.
                reversed.Add Array(OP_KEEP, CStr(newTokens(newIndex)))
                oldIndex = oldIndex - 1
                newIndex = newIndex - 1
            ElseIf lcs(oldIndex - 1, newIndex) >= lcs(oldIndex, newIndex - 1) Then
                reversed.Add Array(OP_DELETE, CStr(oldTokens(oldIndex)))
                oldIndex = oldIndex - 1
            Else
                reversed.Add Array(OP_INSERT, CStr(newTokens(newIndex)))
                newIndex = newIndex - 1
            End If
        ElseIf oldIndex > 0 Then
            reversed.Add Array(OP_DELETE, CStr(oldTokens(oldIndex)))
            oldIndex = oldIndex - 1
        Else
            reversed.Add Array(OP_INSERT, CStr(newTokens(newIndex)))
            newIndex = newIndex - 1
        End If
    Loop

    For oldIndex = reversed.Count To 1 Step -1
        forward.Add reversed(oldIndex)
    Next oldIndex

    Set DiffLCS = NormalizeChangeBlocks(forward)
End Function

Private Function TokensEqual(ByVal leftToken As String, _
                             ByVal rightToken As String, _
                             ByVal caseSensitive As Boolean) As Boolean
    If caseSensitive Then
        TokensEqual = (StrComp(leftToken, rightToken, vbBinaryCompare) = 0)
    Else
        TokensEqual = (StrComp(leftToken, rightToken, vbTextCompare) = 0)
    End If
End Function

' Word-style change blocks show all deleted text before all inserted text.
Private Function NormalizeChangeBlocks(ByVal editScript As Collection) As Collection
    Dim normalized As New Collection
    Dim deletions As Collection
    Dim insertions As Collection
    Dim item As Variant
    Dim blockItem As Variant
    Dim index As Long

    index = 1
    Do While index <= editScript.Count
        item = editScript(index)
        If CLng(item(0)) = OP_KEEP Then
            normalized.Add item
            index = index + 1
        Else
            Set deletions = New Collection
            Set insertions = New Collection

            Do While index <= editScript.Count
                item = editScript(index)
                If CLng(item(0)) = OP_KEEP Then Exit Do

                If CLng(item(0)) = OP_DELETE Then
                    deletions.Add item
                Else
                    insertions.Add item
                End If
                index = index + 1
            Loop

            For Each blockItem In deletions
                normalized.Add blockItem
            Next blockItem
            For Each blockItem In insertions
                normalized.Add blockItem
            Next blockItem
        End If
    Loop

    Set NormalizeChangeBlocks = normalized
End Function

Private Sub RenderRedline(ByVal editScript As Collection, ByVal outRng As Range)
    Dim runStarts() As Long
    Dim runLengths() As Long
    Dim runOperations() As Long
    Dim runCount As Long
    Dim item As Variant
    Dim itemText As String
    Dim operation As Long
    Dim itemStart As Long
    Dim mergeWithPrevious As Boolean
    Dim outText As String
    Dim outputLength As Long
    Dim nextPosition As Long
    Dim index As Long
    Dim screenUpdatingWas As Boolean
    Dim errorNumber As Long
    Dim errorDescription As String
    Dim errorSource As String

    If editScript.Count > 0 Then
        ReDim runStarts(1 To editScript.Count)
        ReDim runLengths(1 To editScript.Count)
        ReDim runOperations(1 To editScript.Count)
    End If

    For index = 1 To editScript.Count
        item = editScript(index)
        outputLength = outputLength + Len(CStr(item(1)))
        If outputLength > MAX_CELL_CHARACTERS Then
            Err.Raise vbObjectError + 2108, MODULE_NAME, _
                      "The redline would exceed Excel's 32,767-character cell limit."
        End If
    Next index

    If outputLength > 0 Then outText = Space$(outputLength)
    nextPosition = 1

    For index = 1 To editScript.Count
        item = editScript(index)
        operation = CLng(item(0))
        itemText = CStr(item(1))

        If Len(itemText) > 0 Then
            itemStart = nextPosition
            Mid$(outText, itemStart, Len(itemText)) = itemText
            nextPosition = nextPosition + Len(itemText)

            ' VBA's And does not short-circuit, so this must stay nested under
            ' the runCount test. A single combined condition would evaluate
            ' runOperations(0) and raise subscript-out-of-range on the first run.
            mergeWithPrevious = False
            If runCount > 0 Then
                mergeWithPrevious = (runOperations(runCount) = operation) And _
                    (runStarts(runCount) + runLengths(runCount) = itemStart)
            End If

            If mergeWithPrevious Then
                runLengths(runCount) = runLengths(runCount) + Len(itemText)
            Else
                runCount = runCount + 1
                runStarts(runCount) = itemStart
                runLengths(runCount) = Len(itemText)
                runOperations(runCount) = operation
            End If
        End If
    Next index

    screenUpdatingWas = Application.ScreenUpdating
    On Error GoTo RenderError
    Application.ScreenUpdating = False

    ' Writing the value resets rich-text formatting, so all formatting follows it.
    outRng.NumberFormat = "@"
    outRng.Value2 = outText
    With outRng.Font
        .ColorIndex = xlAutomatic
        .Strikethrough = False
        .Underline = xlUnderlineStyleNone
    End With

    For index = 1 To runCount
        If runOperations(index) = OP_DELETE Then
            With outRng.Characters(Start:=runStarts(index), _
                                   Length:=runLengths(index)).Font
                .Color = TRACK_CHANGE_DELETE_COLOR
                .Strikethrough = True
            End With
        ElseIf runOperations(index) = OP_INSERT Then
            With outRng.Characters(Start:=runStarts(index), _
                                   Length:=runLengths(index)).Font
                .Color = TRACK_CHANGE_INSERT_COLOR
                .Underline = xlUnderlineStyleSingle
            End With
        End If
    Next index

    outRng.WrapText = True
    outRng.EntireRow.AutoFit
    Application.ScreenUpdating = screenUpdatingWas
    Exit Sub

RenderError:
    errorNumber = Err.Number
    errorDescription = Err.Description
    errorSource = Err.Source
    On Error Resume Next
    Application.ScreenUpdating = screenUpdatingWas
    On Error GoTo 0
    Err.Raise errorNumber, errorSource, errorDescription
End Sub

Private Sub RunCoreAssertions()
    Dim samples As Variant
    Dim sample As Variant
    Dim tokens As Collection
    Dim rebuilt As String
    Dim tooManyTokens As String
    Dim index As Long
    Dim editScript As Collection
    Dim expectedError As Boolean

    samples = Array( _
        "", "plain", " leading", "trailing ", "two  spaces", _
        vbTab & "tabbed" & vbTab, "line one" & vbCrLf & "line two", _
        " punctuation, stays! ")

    For Each sample In samples
        Set tokens = Tokenize(CStr(sample), tcWord)
        rebuilt = JoinTokens(tokens)
        If rebuilt <> CStr(sample) Then
            Err.Raise vbObjectError + 2110, MODULE_NAME, _
                      "Tokenizer round-trip failed for: " & CStr(sample)
        End If

        Set tokens = Tokenize(CStr(sample), tcCharacter)
        rebuilt = JoinTokens(tokens)
        If rebuilt <> CStr(sample) Then
            Err.Raise vbObjectError + 2111, MODULE_NAME, _
                      "Character tokenizer round-trip failed."
        End If
    Next sample

    For index = 1 To 501
        tooManyTokens = tooManyTokens & "x "
    Next index

    On Error Resume Next
    Set editScript = DiffLCS(Tokenize(tooManyTokens, tcWord), _
                             Tokenize(tooManyTokens, tcWord), True)
    expectedError = (Err.Number = vbObjectError + 2107)
    Err.Clear
    On Error GoTo 0

    If Not expectedError Then
        Err.Raise vbObjectError + 2112, MODULE_NAME, _
                  "The LCS size guard did not reject an oversized comparison."
    End If
End Sub

Private Function JoinTokens(ByVal tokens As Collection) As String
    Dim token As Variant

    For Each token In tokens
        JoinTokens = JoinTokens & CStr(token)
    Next token
End Function

Private Function RenderedCellIsValid(ByVal outRng As Range, _
                                     ByVal editScript As Collection, _
                                     ByRef reason As String) As Boolean
    Dim item As Variant
    Dim itemText As String
    Dim operation As Long
    Dim position As Long
    Dim characterIndex As Long
    Dim characterFont As Font

    position = 1
    For Each item In editScript
        operation = CLng(item(0))
        itemText = CStr(item(1))

        For characterIndex = 1 To Len(itemText)
            Set characterFont = outRng.Characters( _
                Start:=position, Length:=1).Font

            Select Case operation
                Case OP_KEEP
                    If characterFont.Strikethrough Or _
                       characterFont.Underline <> xlUnderlineStyleNone Then
                        reason = "Unchanged character is marked at position " & position
                        Exit Function
                    End If
                Case OP_DELETE
                    If Not characterFont.Strikethrough Or _
                       characterFont.Color <> TRACK_CHANGE_DELETE_COLOR Then
                        reason = "Deletion formatting is wrong at position " & position
                        Exit Function
                    End If
                Case OP_INSERT
                    If characterFont.Underline <> xlUnderlineStyleSingle Or _
                       characterFont.Color <> TRACK_CHANGE_INSERT_COLOR Then
                        reason = "Insertion formatting is wrong at position " & position
                        Exit Function
                    End If
            End Select
            position = position + 1
        Next characterIndex
    Next item

    RenderedCellIsValid = True
End Function

Private Function CreateTestSheet(ByVal workbook As Workbook) As Worksheet
    Dim candidateName As String
    Dim suffix As Long

    candidateName = "TrackChange Tests"
    suffix = 1
    Do While WorksheetExists(workbook, candidateName)
        suffix = suffix + 1
        candidateName = "TrackChange Tests " & suffix
    Loop

    Set CreateTestSheet = workbook.Worksheets.Add( _
        After:=workbook.Worksheets(workbook.Worksheets.Count))
    CreateTestSheet.Name = candidateName
End Function

Private Function WorksheetExists(ByVal workbook As Workbook, _
                                 ByVal worksheetName As String) As Boolean
    Dim worksheet As Worksheet

    On Error Resume Next
    Set worksheet = workbook.Worksheets(worksheetName)
    On Error GoTo 0

    If worksheet Is Nothing Then
        WorksheetExists = False
    Else
        WorksheetExists = True
    End If
End Function
