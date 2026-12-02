Attribute VB_Name = "Module1"

Option Explicit

Public Sub ConvertAllLatexToWordMath()

    Dim doc As Document
    Dim converted As Long
    Dim passCount As Long
    Dim affected As Long

    Set doc = ActiveDocument

    Application.ScreenUpdating = False

    Do

        affected = 0
        passCount = passCount + 1

        ' Standard delimiters
        affected = affected + ConvertMathPairs(doc, "\(", "\)")

        ' Double-backslash delimiters
        affected = affected + ConvertMathPairs(doc, "\\(", "\\)")

        converted = converted + affected

        If affected = 0 Then Exit Do
        If passCount >= 100 Then Exit Do

    Loop

    Application.ScreenUpdating = True

    MsgBox "Conversion finished!" & vbCrLf & _
           "Equations converted: " & converted & vbCrLf & _
           "Final affected count: " & affected & vbCrLf & _
           "Passes: " & passCount, _
           vbInformation, "LaTeX Converter"

End Sub


Private Function ConvertMathPairs( _
    ByVal doc As Document, _
    ByVal openTag As String, _
    ByVal closeTag As String) As Long

    Dim searchRange As Range
    Dim closeRange As Range
    Dim equationRange As Range
    Dim equationText As String
    Dim startPos As Long
    Dim endPos As Long
    Dim converted As Long

    Set searchRange = doc.Content

    With searchRange.Find
        .ClearFormatting
        .Text = openTag
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = False
    End With

    Do While searchRange.Find.Execute

        startPos = searchRange.Start

        Set closeRange = doc.Range( _
            searchRange.End, doc.Content.End)

        With closeRange.Find
            .ClearFormatting
            .Text = closeTag
            .Forward = True
            .Wrap = wdFindStop
            .MatchWildcards = False
        End With

        If Not closeRange.Find.Execute Then Exit Do

        endPos = closeRange.Start

        equationText = doc.Range( _
            searchRange.End, endPos).Text

        ' Remove escaped duplicate backslashes
        equationText = Replace(equationText, "\\", "\")

        ' Replace delimiters with equation text
        Set equationRange = doc.Range( _
            startPos, closeRange.End)

        equationRange.Text = equationText

        Set equationRange = doc.Range( _
            startPos, startPos + Len(equationText))

        On Error Resume Next

        equationRange.OMaths.Add equationRange

        If Err.Number = 0 Then

            equationRange.OMaths(1).BuildUp
            converted = converted + 1

        End If

        Err.Clear
        On Error GoTo 0

        Set searchRange = doc.Range( _
            equationRange.End, doc.Content.End)

    Loop

    ConvertMathPairs = converted

End Function


