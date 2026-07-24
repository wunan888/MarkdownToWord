Attribute VB_Name = "modPasteMarkdown"
Option Explicit

' --------------------------------------------------------------------------
' CONFIGURATION（与 V9 全局配置保持一致）
' --------------------------------------------------------------------------
Private Const REMOVE_EMPTY_PARAGRAPHS_AFTER_PASTE As Boolean = False
Private Const CODE_STYLE_NAME As String = "Code"       ' 将与 V9 代码样式统一
Private Const TABLE_FONT_NAME As String = "宋体"       ' 使用 V9 正文字体
Private Const TABLE_FONT_SIZE As Long = 10

' --------------------------------------------------------------------------
' 公共入口：处理 Markdown 文本并插入到指定 Range（当前光标位置）
' --------------------------------------------------------------------------
Public Sub ProcessMarkdown(ByVal rng As Word.Range, ByVal mdText As String)
    If Len(Trim(mdText)) = 0 Then Exit Sub
    
    Dim doc As Word.Document
    Set doc = rng.Parent
    
    ' 关闭屏幕更新以提升性能
    Dim wasScreenUpdating As Boolean
    wasScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    
    On Error GoTo Cleanup
    
    ' 1. 插入纯文本到当前 Range
    rng.text = mdText
    
    ' 2. 确保代码样式存在
    EnsureCodeStyle doc
    
    ' 3. 规范化换行符：将手动换行（^l）转换为段落标记（^p）
    With rng.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .text = "^l"
        .Replacement.text = "^p"
        .Forward = True
        .Wrap = wdFindStop
        .Execute Replace:=wdReplaceAll
    End With
    
    ' 刷新 Range 以覆盖全文
    Set rng = doc.Range(rng.start, rng.End)
    
    ' 4. 按顺序处理 Markdown 元素（与 PasteMarkdown 相同）
    ProcessCodeBlocks rng
    ProcessMarkdownTables rng
    ProcessFormattingReverse rng
    
    ' 5. 可选删除空段落
    If REMOVE_EMPTY_PARAGRAPHS_AFTER_PASTE Then
        RemoveEmptyParagraphs rng
    End If
    
Cleanup:
    Application.ScreenUpdating = wasScreenUpdating
    If Err.Number <> 0 Then
        MsgBox "Markdown 处理失败: " & Err.Description, vbExclamation
    End If
End Sub

' --------------------------------------------------------------------------
' 辅助：确保代码样式存在（与 V9 的 CODE_FONT 一致）
' --------------------------------------------------------------------------
Private Sub EnsureCodeStyle(doc As Word.Document)
    Dim sty As Word.Style
    On Error Resume Next
    Set sty = doc.Styles(CODE_STYLE_NAME)
    On Error GoTo 0
    
    If sty Is Nothing Then
        Set sty = doc.Styles.Add(Name:=CODE_STYLE_NAME, Type:=wdStyleTypeParagraph)
    End If
    
    With sty
        .Font.Name = CODE_FONT          ' 使用 V9 全局常量
        .Font.Color = wdColorBlack
        .Font.size = CODE_SIZE
        .Shading.BackgroundPatternColor = wdColorGray15
        .NoSpaceBetweenParagraphsOfSameStyle = True
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 0
    End With
End Sub

' --------------------------------------------------------------------------
' 1. 处理代码块（围栏式 ``` ）
' --------------------------------------------------------------------------
Private Sub ProcessCodeBlocks(rng As Word.Range)
    Dim para As Word.Paragraph
    Dim inCode As Boolean
    Dim i As Long
    Dim txt As String
    Dim doc As Word.Document
    Set doc = rng.Parent
    
    Dim reFence As Object
    Set reFence = CreateObject("VBScript.RegExp")
    reFence.Pattern = "^\s*```"
    reFence.Global = False
    reFence.IgnoreCase = True
    
    inCode = False
    For i = 1 To rng.Paragraphs.Count
        If i > rng.Paragraphs.Count Then Exit For
        Set para = rng.Paragraphs(i)
        txt = para.Range.text
        
        If InStr(1, txt, "`", vbBinaryCompare) > 0 Then
            If reFence.Test(txt) Then
                para.Range.Delete
                inCode = Not inCode
                i = i - 1
                GoTo NextIter
            End If
        End If
        
        If inCode Then
            para.Style = doc.Styles(CODE_STYLE_NAME)
            para.Range.NoProofing = True
        End If
NextIter:
    Next i
End Sub

' --------------------------------------------------------------------------
' 2. 处理 Markdown 表格（管道表格）
' --------------------------------------------------------------------------
Private Sub ProcessMarkdownTables(rng As Word.Range)
    Dim i As Long, total As Long
    total = rng.Paragraphs.Count
    
    ' 从下往上遍历，避免索引偏移
    For i = total - 1 To 1 Step -1
        If i + 1 <= rng.Paragraphs.Count Then
            Dim headerText As String, separatorText As String
            headerText = CleanParaText(rng.Paragraphs(i).Range.text)
            separatorText = CleanParaText(rng.Paragraphs(i + 1).Range.text)
            
            If Not IsParagraphCode(rng.Paragraphs(i)) And Not IsParagraphCode(rng.Paragraphs(i + 1)) _
               And LooksLikeMarkdownTableRow(headerText) And IsMarkdownTableSeparator(separatorText) Then
                
                Dim startPara As Long, endPara As Long, j As Long
                startPara = i
                endPara = i + 1
                j = i + 2
                Do While j <= rng.Paragraphs.Count
                    If IsParagraphCode(rng.Paragraphs(j)) Then Exit Do
                    Dim rowText As String
                    rowText = CleanParaText(rng.Paragraphs(j).Range.text)
                    If LooksLikeMarkdownTableRow(rowText) Then
                        endPara = j
                        j = j + 1
                    Else
                        Exit Do
                    End If
                Loop
                
                ConvertMarkdownTableBlock rng, startPara, endPara
            End If
        End If
    Next i
End Sub

Private Sub ConvertMarkdownTableBlock(rng As Word.Range, startPara As Long, endPara As Long)
    Dim doc As Word.Document: Set doc = rng.Parent
    Dim rows As Collection: Set rows = New Collection
    Dim separatorCells As Variant, alignments As Variant, colCount As Long, i As Long
    Dim headerCells As Variant
    headerCells = SplitMarkdownTableRow(CleanParaText(rng.Paragraphs(startPara).Range.text))
    colCount = ArrayItemCount(headerCells)
    rows.Add headerCells
    
    separatorCells = SplitMarkdownTableRow(CleanParaText(rng.Paragraphs(startPara + 1).Range.text))
    
    For i = startPara + 2 To endPara
        Dim dataCells As Variant
        dataCells = SplitMarkdownTableRow(CleanParaText(rng.Paragraphs(i).Range.text))
        If ArrayItemCount(dataCells) > colCount Then colCount = ArrayItemCount(dataCells)
        rows.Add dataCells
    Next i
    
    alignments = GetMarkdownTableAlignments(separatorCells, colCount)
    
    Dim tableText As String
    tableText = BuildTabDelimitedTableText(rows, colCount)
    
    Dim blockStart As Long, blockEnd As Long
    blockStart = rng.Paragraphs(startPara).Range.start
    blockEnd = rng.Paragraphs(endPara).Range.End
    
    Dim blockRng As Word.Range
    Set blockRng = doc.Range(blockStart, blockEnd)
    blockRng.text = tableText
    Set blockRng = doc.Range(blockStart, blockStart + Len(tableText))
    
    Dim tbl As Word.Table
    Set tbl = blockRng.ConvertToTable(separator:=wdSeparateByTabs, NumColumns:=colCount, AutoFitBehavior:=wdAutoFitWindow)
    FormatMarkdownTable tbl, alignments
End Sub

Private Function BuildTabDelimitedTableText(rows As Collection, colCount As Long) As String
    Dim result As String, r As Long, c As Long
    For r = 1 To rows.Count
        Dim cells As Variant: cells = rows(r)
        For c = 0 To colCount - 1
            If c <= UBound(cells) Then result = result & CleanMarkdownTableCell(CStr(cells(c)))
            If c < colCount - 1 Then result = result & vbTab
        Next c
        result = result & vbCr
    Next r
    BuildTabDelimitedTableText = result
End Function

Private Sub FormatMarkdownTable(tbl As Word.Table, alignments As Variant)
    On Error Resume Next
    tbl.Borders.Enable = True
    tbl.AutoFitBehavior wdAutoFitWindow
    With tbl.Range
        .Font.Name = TABLE_FONT_NAME
        .Font.size = TABLE_FONT_SIZE
    End With
    With tbl.rows(1).Range
        .Font.Bold = True
        .Shading.BackgroundPatternColor = wdColorGray15
    End With
    Dim c As Long, cell As Word.cell
    For c = 1 To tbl.Columns.Count
        For Each cell In tbl.Columns(c).cells
            cell.Range.ParagraphFormat.Alignment = CLng(alignments(c - 1))
        Next cell
    Next c
    tbl.TopPadding = 3: tbl.BottomPadding = 3
    tbl.LeftPadding = 4: tbl.RightPadding = 4
    On Error GoTo 0
End Sub

Private Function CleanParaText(ByVal s As String) As String
    s = Replace(s, vbCr, ""): s = Replace(s, vbLf, "")
    CleanParaText = Trim(s)
End Function

Private Function IsParagraphCode(para As Word.Paragraph) As Boolean
    On Error Resume Next
    IsParagraphCode = (para.Style = CODE_STYLE_NAME)
    On Error GoTo 0
End Function

Private Function LooksLikeMarkdownTableRow(ByVal s As String) As Boolean
    s = Trim(s)
    If Len(s) = 0 Then LooksLikeMarkdownTableRow = False: Exit Function
    If InStr(1, s, "|", vbBinaryCompare) = 0 Then LooksLikeMarkdownTableRow = False: Exit Function
    If IsMarkdownTableSeparator(s) Then LooksLikeMarkdownTableRow = False: Exit Function
    Dim cells As Variant: cells = SplitMarkdownTableRow(s)
    LooksLikeMarkdownTableRow = (ArrayItemCount(cells) >= 2)
End Function

Private Function IsMarkdownTableSeparator(ByVal s As String) As Boolean
    s = Trim(s)
    If Len(s) = 0 Then IsMarkdownTableSeparator = False: Exit Function
    If InStr(1, s, "|", vbBinaryCompare) = 0 Then IsMarkdownTableSeparator = False: Exit Function
    Dim cells As Variant: cells = SplitMarkdownTableRow(s)
    If ArrayItemCount(cells) < 2 Then IsMarkdownTableSeparator = False: Exit Function
    Dim i As Long
    For i = LBound(cells) To UBound(cells)
        If Not IsMarkdownSeparatorCell(CStr(cells(i))) Then
            IsMarkdownTableSeparator = False: Exit Function
        End If
    Next i
    IsMarkdownTableSeparator = True
End Function

Private Function IsMarkdownSeparatorCell(ByVal s As String) As Boolean
    Dim t As String, core As String, i As Long
    t = Trim(s): t = Replace(t, " ", "")
    If Len(t) = 0 Then IsMarkdownSeparatorCell = False: Exit Function
    core = t
    If Left(core, 1) = ":" Then core = Mid(core, 2)
    If Len(core) > 0 Then
        If Right(core, 1) = ":" Then core = Left(core, Len(core) - 1)
    End If
    If Len(core) < 1 Then IsMarkdownSeparatorCell = False: Exit Function
    For i = 1 To Len(core)
        If Mid(core, i, 1) <> "-" Then
            IsMarkdownSeparatorCell = False: Exit Function
        End If
    Next i
    IsMarkdownSeparatorCell = True
End Function

Private Function SplitMarkdownTableRow(ByVal s As String) As Variant
    s = CleanParaText(s)
    If Left(s, 1) = "|" Then s = Mid(s, 2)
    If Right(s, 1) = "|" Then s = Left(s, Len(s) - 1)
    Dim arr() As String: ReDim arr(0 To 0)
    Dim idx As Long, current As String, i As Long, ch As String
    idx = 0: current = "": i = 1
    Do While i <= Len(s)
        ch = Mid(s, i, 1)
        If ch = "\" And i < Len(s) Then
            If Mid(s, i + 1, 1) = "|" Then
                current = current & "|": i = i + 2
            Else
                current = current & ch: i = i + 1
            End If
        ElseIf ch = "|" Then
            arr(idx) = Trim(current)
            idx = idx + 1: ReDim Preserve arr(0 To idx)
            current = "": i = i + 1
        Else
            current = current & ch: i = i + 1
        End If
    Loop
    arr(idx) = Trim(current)
    SplitMarkdownTableRow = arr
End Function

Private Function CleanMarkdownTableCell(ByVal s As String) As String
    s = Trim(s)
    s = Replace(s, vbTab, " ")
    s = Replace(s, "<br>", Chr(11))
    s = Replace(s, "<br/>", Chr(11))
    s = Replace(s, "<br />", Chr(11))
    s = Replace(s, "&amp;", "&")
    s = Replace(s, "&lt;", "<")
    s = Replace(s, "&gt;", ">")
    s = Replace(s, "&quot;", Chr(34))
    s = Replace(s, "&#39;", "'")
    CleanMarkdownTableCell = s
End Function

Private Function GetMarkdownTableAlignments(separatorCells As Variant, colCount As Long) As Variant
    Dim arr() As Long: ReDim arr(0 To colCount - 1)
    Dim i As Long
    For i = 0 To colCount - 1
        If i <= UBound(separatorCells) Then
            arr(i) = MarkdownAlignmentFromSeparator(CStr(separatorCells(i)))
        Else
            arr(i) = wdAlignParagraphLeft
        End If
    Next i
    GetMarkdownTableAlignments = arr
End Function

Private Function MarkdownAlignmentFromSeparator(ByVal s As String) As Long
    Dim t As String: t = Trim(s): t = Replace(t, " ", "")
    Dim leftColon As Boolean: leftColon = (Left(t, 1) = ":")
    Dim rightColon As Boolean: rightColon = (Right(t, 1) = ":")
    If leftColon And rightColon Then
        MarkdownAlignmentFromSeparator = wdAlignParagraphCenter
    ElseIf rightColon Then
        MarkdownAlignmentFromSeparator = wdAlignParagraphRight
    Else
        MarkdownAlignmentFromSeparator = wdAlignParagraphLeft
    End If
End Function

Private Function ArrayItemCount(arr As Variant) As Long
    ArrayItemCount = UBound(arr) - LBound(arr) + 1
End Function

' --------------------------------------------------------------------------
' 3. 格式化处理（标题、引用、列表、粗体、斜体、删除线、代码、链接）
' --------------------------------------------------------------------------
Private Sub ProcessFormattingReverse(rng As Word.Range)
    Dim i As Long, para As Word.Paragraph, paraRng As Word.Range, txt As String
    Dim total As Long, doc As Word.Document
    Set doc = rng.Parent
    
    ' 正则对象（后期绑定）
    Dim reHead As Object, reQuote As Object, reTask As Object
    Dim reListU As Object, reListO As Object, reInline As Object
    Dim reLink As Object, reStrike As Object
    
    Set reHead = CreateObject("VBScript.RegExp")
    reHead.Pattern = "^(#{1,6})\s+": reHead.Global = False
    
    Set reQuote = CreateObject("VBScript.RegExp")
    reQuote.Pattern = "^\s*>\s*": reQuote.Global = False
    
    Set reTask = CreateObject("VBScript.RegExp")
    reTask.Pattern = "^(\s*)[-\*\+]\s+\[([ xX])\]\s+": reTask.Global = False
    
    Set reListU = CreateObject("VBScript.RegExp")
    reListU.Pattern = "^(\s*)([-\*\+])\s+": reListU.Global = False
    
    Set reListO = CreateObject("VBScript.RegExp")
    reListO.Pattern = "^(\s*)(\d+)\.\s+": reListO.Global = False
    
    Set reInline = CreateObject("VBScript.RegExp")
    reInline.Global = True
    
    Set reLink = CreateObject("VBScript.RegExp")
    reLink.Pattern = "\[(.+?)\]\((https?:\/\/[^\s\)]+)\)": reLink.Global = True
    
    Set reStrike = CreateObject("VBScript.RegExp")
    reStrike.Pattern = "~~(.+?)~~": reStrike.Global = True
    
    total = rng.Paragraphs.Count
    For i = total To 1 Step -1
        Set para = rng.Paragraphs(i)
        If Not IsParagraphCode(para) Then
            Set paraRng = para.Range
            txt = paraRng.text
            If i Mod 50 = 0 Then doc.UndoClear
            
            If Len(txt) > 1 Then
                ' 块级元素
                If InStr(1, txt, "#", vbBinaryCompare) > 0 Then
                    If Left(LTrim(txt), 1) = "#" Then ApplyHeading paraRng, reHead
                End If
                If InStr(1, txt, ">", vbBinaryCompare) > 0 Then
                    If Left(LTrim(txt), 1) = ">" Then ApplyQuote paraRng, reQuote
                End If
                
                txt = paraRng.text
                If IsTaskListLine(txt, reTask) Then
                    ApplyTaskList paraRng, reTask
                ElseIf InStr(1, txt, "-", vbBinaryCompare) > 0 Or InStr(1, txt, "*", vbBinaryCompare) > 0 Or InStr(1, txt, "+", vbBinaryCompare) > 0 Then
                    ApplyListU paraRng, reListU
                ElseIf IsNumeric(Left(LTrim(txt), 1)) Then
                    ApplyListO paraRng, reListO
                End If
                
                ' 行内元素
                txt = paraRng.text
                If InStr(1, txt, "`", vbBinaryCompare) > 0 Then RunRegexInlineCode paraRng, reInline
                If InStr(1, txt, "*", vbBinaryCompare) > 0 Or InStr(1, txt, "_", vbBinaryCompare) > 0 Then RunRegexInlineFormat paraRng, reInline
                If InStr(1, txt, "[", vbBinaryCompare) > 0 Then RunRegexLink paraRng, reLink
                If InStr(1, txt, "~", vbBinaryCompare) > 0 Then RunRegexStrike paraRng, reStrike
            End If
        End If
    Next i
End Sub

' ----- 块级辅助函数 -----
Private Sub ApplyHeading(rng As Word.Range, re As Object)
    If re.Test(rng.text) Then
        Dim m As Object: Set m = re.Execute(rng.text)(0)
        Dim lvl As Long: lvl = Len(Trim(m.SubMatches(0)))
        If lvl > 6 Then lvl = 6
        Dim doc As Word.Document: Set doc = rng.Parent
        Dim styleName As String
        ' 先尝试英文样式，失败则用中文
        On Error Resume Next
        styleName = "Heading " & lvl
        Dim sty As Style
        Set sty = doc.Styles(styleName)
        If sty Is Nothing Then
            styleName = "标题 " & lvl
            Set sty = doc.Styles(styleName)
        End If
        On Error GoTo 0
        If Not sty Is Nothing Then
            doc.Range(rng.start, rng.start + m.Length).Delete
            rng.Style = doc.Styles(styleName)
        Else
            ' 如果样式仍不存在，则保留纯文本（不应用样式）
        End If
    End If
End Sub

Private Sub ApplyQuote(rng As Word.Range, re As Object)
    If re.Test(rng.text) Then
        Dim m As Object: Set m = re.Execute(rng.text)(0)
        Dim doc As Word.Document: Set doc = rng.Parent
        Dim styleName As String
        On Error Resume Next
        styleName = "Quote"
        Dim sty As Style
        Set sty = doc.Styles(styleName)
        If sty Is Nothing Then
            styleName = "引用"
            Set sty = doc.Styles(styleName)
        End If
        On Error GoTo 0
        If Not sty Is Nothing Then
            doc.Range(rng.start, rng.start + m.Length).Delete
            rng.Style = doc.Styles(styleName)
        End If
    End If
End Sub

Private Function IsTaskListLine(ByVal txt As String, re As Object) As Boolean
    IsTaskListLine = re.Test(txt)
End Function

Private Sub ApplyTaskList(rng As Word.Range, re As Object)
    If re.Test(rng.text) Then
        Dim m As Object: Set m = re.Execute(rng.text)(0)
        Dim ls As Long: ls = Len(m.SubMatches(0))
        Dim checkedMark As String
        If LCase(CStr(m.SubMatches(1))) = "x" Then
            checkedMark = ChrW(&H2611) & " "
        Else
            checkedMark = ChrW(&H2610) & " "
        End If
        Dim doc As Word.Document: Set doc = rng.Parent
        doc.Range(rng.start, rng.start + m.Length).Delete
        rng.InsertBefore checkedMark
        rng.ListFormat.ApplyBulletDefault
        Dim k As Long
        For k = 1 To (ls \ 2)
            rng.ListFormat.ListIndent
        Next k
    End If
End Sub

Private Sub ApplyListU(rng As Word.Range, re As Object)
    If re.Test(rng.text) Then
        Dim m As Object: Set m = re.Execute(rng.text)(0)
        Dim ls As Long: ls = Len(m.SubMatches(0))
        Dim doc As Word.Document: Set doc = rng.Parent
        doc.Range(rng.start, rng.start + m.Length).Delete
        rng.ListFormat.ApplyBulletDefault
        Dim k As Long
        For k = 1 To (ls \ 2)
            rng.ListFormat.ListIndent
        Next k
    End If
End Sub

Private Sub ApplyListO(rng As Word.Range, re As Object)
    If re.Test(rng.text) Then
        Dim m As Object: Set m = re.Execute(rng.text)(0)
        Dim ls As Long: ls = Len(m.SubMatches(0))
        Dim doc As Word.Document: Set doc = rng.Parent
        doc.Range(rng.start, rng.start + m.Length).Delete
        rng.ListFormat.ApplyNumberDefault
        Dim k As Long
        For k = 1 To (ls \ 2)
            rng.ListFormat.ListIndent
        Next k
    End If
End Sub

' ----- 行内格式辅助函数 -----
Private Sub RunRegexInlineCode(rng As Word.Range, re As Object)
    re.Pattern = "(`+)(.+?)\1"
    Dim mCol As Object, m As Object, startP As Long, markLen As Long
    Dim rWhole As Word.Range, doc As Word.Document
    Set doc = rng.Parent
    Do
        Set mCol = re.Execute(rng.text)
        If mCol.Count = 0 Then Exit Do
        Set m = mCol(mCol.Count - 1)
        markLen = Len(m.SubMatches(0))
        startP = rng.start + m.FirstIndex
        Set rWhole = doc.Range(startP, startP + m.Length)
        rWhole.Characters.Last.Delete markLen
        rWhole.Characters.First.Delete markLen
        rWhole.Font.Name = "Consolas"
        rWhole.Font.Color = wdColorBlack
        rWhole.Shading.BackgroundPatternColor = wdColorGray15
        rWhole.NoProofing = True
    Loop
End Sub

Private Sub RunRegexInlineFormat(rng As Word.Range, re As Object)
    Dim patterns As Variant, types As Variant, i As Long
    patterns = Array("(\*\*\*|___)(.+?)\1", "(\*\*|__)(.+?)\1", "(\*|_)(.+?)\1")
    types = Array(0, 1, 2)
    For i = 0 To 2
        re.Pattern = patterns(i)
        ApplyFormatSimple rng, re, CLng(types(i))
    Next i
End Sub

Private Sub RunRegexLink(rng As Word.Range, re As Object)
    Dim mCol As Object, m As Object, startP As Long
    Dim rWhole As Word.Range, doc As Word.Document, txt As String, url As String
    Set doc = rng.Parent
    Do
        Set mCol = re.Execute(rng.text)
        If mCol.Count = 0 Then Exit Do
        Set m = mCol(mCol.Count - 1)
        startP = rng.start + m.FirstIndex
        Set rWhole = doc.Range(startP, startP + m.Length)
        txt = m.SubMatches(0): url = m.SubMatches(1)
        rWhole.text = txt
        doc.Hyperlinks.Add Anchor:=rWhole, Address:=url, TextToDisplay:=txt
    Loop
End Sub

Private Sub RunRegexStrike(rng As Word.Range, re As Object)
    ApplyFormatSimple rng, re, 4
End Sub

Private Sub ApplyFormatSimple(rng As Word.Range, re As Object, fmtType As Long)
    Dim mCol As Object, m As Object, startP As Long, markLen As Long
    Dim rWhole As Word.Range, rMarker As Word.Range, doc As Word.Document
    Set doc = rng.Parent
    Do
        Set mCol = re.Execute(rng.text)
        If mCol.Count = 0 Then Exit Do
        Set m = mCol(mCol.Count - 1)
        markLen = Len(m.SubMatches(0))
        startP = rng.start + m.FirstIndex
        Set rWhole = doc.Range(startP, startP + m.Length)
        Set rMarker = doc.Range(rWhole.End - markLen, rWhole.End)
        rMarker.Delete
        Set rMarker = doc.Range(rWhole.start, rWhole.start + markLen)
        rMarker.Delete
        Select Case fmtType
            Case 0: rWhole.Font.Bold = True: rWhole.Font.Italic = True
            Case 1: rWhole.Font.Bold = True
            Case 2: rWhole.Font.Italic = True
            Case 4: rWhole.Font.StrikeThrough = True
        End Select
    Loop
End Sub

' --------------------------------------------------------------------------
' 清理空段落
' --------------------------------------------------------------------------
Private Sub RemoveEmptyParagraphs(rng As Word.Range)
    Dim i As Long, p As Word.Paragraph
    For i = rng.Paragraphs.Count To 1 Step -1
        Set p = rng.Paragraphs(i)
        If Len(p.Range.text) <= 1 And Not IsParagraphCode(p) Then
            p.Range.Delete
        End If
    Next i
End Sub

