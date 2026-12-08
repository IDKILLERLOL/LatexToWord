Attribute VB_Name = "LatexToWord"
Option Explicit

' Converts common LaTeX math delimiters/environments into native Word equations.
' Requires desktop Microsoft Word for Windows.

Private Const MAX_PATTERN_MATCHES As Long = 10000

Public Sub ConvertAllLatexToWordMath()
    Dim doc As Document
    Dim story As Range
    Dim nextStory As Range
    Dim converted As Long
    Dim failed As Long
    Dim oldScreenUpdating As Boolean
    Dim oldStatusBar As Variant
    Dim errorMessage As String

    If Documents.Count = 0 Then Exit Sub
    Set doc = ActiveDocument
    oldScreenUpdating = Application.ScreenUpdating
    oldStatusBar = Application.StatusBar

    On Error GoTo FatalError
    Application.ScreenUpdating = False
    Application.StatusBar = "Converting LaTeX equations..."

    ' Include the main story and linked stories such as headers and footers.
    For Each story In doc.StoryRanges
        Set nextStory = story
        Do While Not nextStory Is Nothing
            ConvertStory nextStory, converted, failed
            Set nextStory = nextStory.NextStoryRange
        Loop
    Next story

CleanExit:
    Application.ScreenUpdating = oldScreenUpdating
    Application.StatusBar = oldStatusBar
    MsgBox "LaTeX conversion finished." & vbCrLf & vbCrLf & _
           "Converted: " & converted & vbCrLf & _
           "Skipped/failed: " & failed & vbCrLf & vbCrLf & _
           "Review the document; Word supports only a subset of LaTeX.", _
           vbInformation, "LaTeX to Word"
    Exit Sub

FatalError:
    errorMessage = "Conversion stopped: " & Err.Number & " - " & Err.Description
    Application.ScreenUpdating = oldScreenUpdating
    Application.StatusBar = oldStatusBar
    MsgBox errorMessage & vbCrLf & _
           "Some earlier expressions may already have been converted.", _
           vbExclamation, "LaTeX to Word"
End Sub

Public Sub ConvertSelectedLatexToWordMath()
    Dim selectedRange As Range
    Dim converted As Long
    Dim failed As Long

    If Selection.Range.Start = Selection.Range.End Then
        MsgBox "Select text containing LaTeX expressions first.", _
               vbInformation, "LaTeX to Word"
        Exit Sub
    End If

    Set selectedRange = Selection.Range.Duplicate
    ConvertStory selectedRange, converted, failed
    MsgBox "Selected-text conversion finished." & vbCrLf & _
           "Converted: " & converted & vbCrLf & _
           "Skipped/failed: " & failed, vbInformation, "LaTeX to Word"
End Sub

Private Sub ConvertStory(ByVal story As Range, _
                         ByRef converted As Long, ByRef failed As Long)
    ' Longer constructs are handled before simpler delimiters.
    ' Matches are replaced right-to-left to preserve earlier offsets.
    ProcessPattern story, "\\begin\{(equation\*?|align\*?|aligned|gather\*?|gathered|multline\*?|split|cases|array|matrix|pmatrix|bmatrix|Bmatrix|vmatrix|Vmatrix)\}([\s\S]*?)\\end\{\1\}", 0, 2, converted, failed
    ProcessPattern story, "\\\\\[([\s\S]*?)\\\\\]", 0, 1, converted, failed
    ProcessPattern story, "\\\[([\s\S]*?)\\\]", 0, 1, converted, failed
    ProcessPattern story, "\\\\\(([\s\S]*?)\\\\\)", 0, 1, converted, failed
    ProcessPattern story, "\\\(([\s\S]*?)\\\)", 0, 1, converted, failed
    ProcessPattern story, "\$\$([\s\S]*?)\$\$", 0, 1, converted, failed
    ' Single-dollar math is deliberately restricted to one paragraph.
    ProcessPattern story, "(^|[^\\$])\$([^$\r\n]+)\$", 1, 2, converted, failed
End Sub

Private Sub ProcessPattern(ByVal story As Range, ByVal pattern As String, _
                           ByVal prefixGroup As Long, ByVal bodyGroup As Long, _
                           ByRef converted As Long, ByRef failed As Long)
    Dim regex As Object
    Dim matches As Object
    Dim matchItem As Object
    Dim i As Long
    Dim prefix As String
    Dim body As String
    Dim matchStart As Long
    Dim replaceRange As Range
    Dim mathRange As Range

    On Error GoTo PatternError
    Set regex = CreateObject("VBScript.RegExp")
    regex.Global = True
    regex.MultiLine = True
    regex.IgnoreCase = False
    regex.Pattern = pattern

    Set matches = regex.Execute(story.Text)
    If matches.Count = 0 Then Exit Sub
    If matches.Count > MAX_PATTERN_MATCHES Then
        failed = failed + matches.Count
        Exit Sub
    End If

    For i = matches.Count - 1 To 0 Step -1
        Set matchItem = matches(i)
        prefix = vbNullString
        If prefixGroup > 0 Then
            prefix = CStr(matchItem.SubMatches(prefixGroup - 1))
        End If
        body = CStr(matchItem.SubMatches(bodyGroup - 1))

        If Len(Trim$(body)) = 0 Then
            failed = failed + 1
        Else
            matchStart = story.Start + matchItem.FirstIndex
            Set replaceRange = story.Duplicate
            replaceRange.SetRange Start:=matchStart, End:=matchStart + matchItem.Length
            replaceRange.Text = prefix & body

            Set mathRange = story.Duplicate
            mathRange.SetRange Start:=matchStart + Len(prefix), _
                               End:=matchStart + Len(prefix) + Len(body)

            If TryBuildEquation(mathRange) Then
                converted = converted + 1
            Else
                failed = failed + 1
            End If
        End If
    Next i
    Exit Sub

PatternError:
    failed = failed + 1
    Err.Clear
End Sub

Private Function TryBuildEquation(ByVal equationRange As Range) As Boolean
    Dim equation As OMath

    On Error GoTo ConversionFailed
    equationRange.OMaths.Add equationRange
    If equationRange.OMaths.Count = 0 Then GoTo ConversionFailed

    Set equation = equationRange.OMaths(1)
    equation.BuildUp
    TryBuildEquation = True
    Exit Function

ConversionFailed:
    TryBuildEquation = False
    Err.Clear
End Function
