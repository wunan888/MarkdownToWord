Attribute VB_Name = "modRenderer"
Option Explicit

Private DocRange As Range

Public Function GetInsertRange() As Range
    If DocRange Is Nothing Then
        Set DocRange = ActiveDocument.Range
        DocRange.Collapse wdCollapseEnd
    End If
    Set GetInsertRange = DocRange.Duplicate
End Function

Public Sub UpdateInsertRangeAfterTable(ByVal tbl As Table)
    If Not tbl Is Nothing Then
        Set DocRange = tbl.Range
        DocRange.Collapse wdCollapseEnd
        DocRange.InsertParagraphAfter
        DocRange.Collapse wdCollapseEnd
    End If
End Sub

' ----- 普通段落（支持粗体）-----
Public Sub RenderParagraph(ByVal txt As String)
    If Trim(txt) = "" Then Exit Sub
    Dim rng As Range
    Set rng = GetInsertRange()
    RenderFormattedText rng, txt
    rng.Style = "正文"
    rng.InsertParagraphAfter
    Set DocRange = rng.Duplicate
    DocRange.Collapse wdCollapseEnd
End Sub

Public Sub InsertEmptyParagraph()
    Dim rng As Range
    Set rng = GetInsertRange()
    rng.InsertParagraphAfter
    Set DocRange = rng.Duplicate
    DocRange.Collapse wdCollapseEnd
End Sub

' ----- 标题（支持粗体）-----
Public Sub RenderHeading(ByVal txt As String, ByVal level As Integer)
    Dim rng As Range
    Set rng = GetInsertRange()
    RenderFormattedText rng, txt
    Select Case level
        Case 1: rng.Style = "标题 1"
        Case 2: rng.Style = "标题 2"
        Case 3: rng.Style = "标题 3"
        Case Else: rng.Style = "标题 4"
    End Select
    If level = 1 And H1_PAGE_BREAK Then
        rng.ParagraphFormat.PageBreakBefore = True
    End If
    rng.InsertParagraphAfter
    Set DocRange = rng.Duplicate
    DocRange.Collapse wdCollapseEnd
End Sub

' ----- 列表（支持粗体）-----
Public Sub RenderListItem(ByVal txt As String)
    Dim rng As Range
    Set rng = GetInsertRange()
    txt = RemoveListMark(txt)
    If Left(txt, 4) = "[x] " Or Left(txt, 4) = "[ ] " Then
        txt = "? " & Mid(txt, 5)
    End If
    RenderFormattedText rng, txt
    rng.Style = "正文"
    rng.ListFormat.ApplyBulletDefault
    rng.InsertParagraphAfter
    Set DocRange = rng.Duplicate
    DocRange.Collapse wdCollapseEnd
End Sub

Private Function RemoveListMark(ByVal txt As String) As String
    If Left(txt, 2) = "- " Or Left(txt, 2) = "* " Or Left(txt, 2) = "+ " Then
        RemoveListMark = Mid(txt, 3)
    Else
        RemoveListMark = txt
    End If
End Function

' ----- 引用（支持粗体）-----
Public Sub RenderQuote(ByVal txt As String)
    Dim rng As Range
    Set rng = GetInsertRange()
    RenderFormattedText rng, txt
    rng.Style = "引用"
    With rng.ParagraphFormat
        .LeftIndent = CentimetersToPoints(1)
        .FirstLineIndent = 0
    End With
    rng.Font.Italic = True
    rng.InsertParagraphAfter
    Set DocRange = rng.Duplicate
    DocRange.Collapse wdCollapseEnd
End Sub

' ----- 代码块（不变）-----
Public Sub RenderCodeBlock(ByVal lines As Collection, ByVal lang As String)
    Dim rng As Range, text As String, item As Variant
    For Each item In lines
        text = text & item & vbCrLf
    Next
    Set rng = GetInsertRange()
    rng.text = text
    With rng.Font
        .Name = CODE_FONT
        .size = CODE_SIZE
    End With
    With rng.ParagraphFormat
        .LeftIndent = CentimetersToPoints(1)
        .SpaceBefore = 6
        .SpaceAfter = 6
    End With
    If CODE_BACKGROUND Then
        rng.Shading.BackgroundPatternColor = wdColorGray15
    End If
    rng.InsertParagraphAfter
    Set DocRange = rng.Duplicate
    DocRange.Collapse wdCollapseEnd
End Sub

' ----- 表格占位 -----
Public Sub RenderTable(ByVal rows As Collection)
    ' 不再使用
End Sub

