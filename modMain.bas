Attribute VB_Name = "modMain"

Option Explicit

'============================================================
' 全局配置
'============================================================
Public Const VERSION As String = "v9.0"
Public Const BODY_FONT As String = "宋体"
Public Const BODY_SIZE As Single = 12
Public Const CODE_FONT As String = "Consolas"
Public Const CODE_SIZE As Single = 10
Public Const LINE_SPACING As Single = 1.5
Public Const H1_PAGE_BREAK As Boolean = True
Public Const CREATE_TOC As Boolean = True
Public Const CREATE_HEADER As Boolean = True
Public Const CREATE_FOOTER As Boolean = True
Public Const CODE_BACKGROUND As Boolean = True

'============================================================
' 主入口
'============================================================
Public Sub MarkdownToWord_v9()
    Dim startTime As Double
    startTime = Timer
    On Error GoTo ErrorHandler

    Call EnableFastMode
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "Markdown 转 Word v9.0"
    On Error GoTo ErrorHandler

    Dim mdText As String
    mdText = GetMarkdownSource()

    If mdText = "__CANCEL__" Then
        GoTo UserCanceled
    End If

    If Trim(mdText) = "" Then
        MsgBox "没有读取到Markdown内容。", vbExclamation
        GoTo SafeExit
    End If

    mdText = RemoveBOM(mdText)
    Call PrepareDocument
    
    ' ★★★ 使用 PasteMarkdown 处理内容（不再调用 ParseMarkdownDocument）★★★
    Dim rng As Range
    Set rng = ActiveDocument.Range
    rng.Collapse wdCollapseEnd
    ProcessMarkdown rng, mdText   ' 位于 modPasteMarkdown
    
    Call ApplyDocumentStyle

    If CREATE_TOC Then Call InsertDocumentTOC
    If CREATE_HEADER Or CREATE_FOOTER Then Call CreateHeaderFooter

SafeExit:
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    Call DisableFastMode
    Application.StatusBar = False
    MsgBox "Markdown转换完成！" & vbCrLf & _
           "版本：" & VERSION & vbCrLf & _
           "耗时：" & Format(Timer - startTime, "0.00") & " 秒", vbInformation
    Exit Sub

UserCanceled:
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    Call DisableFastMode
    Application.StatusBar = False
    Exit Sub

ErrorHandler:
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    Call DisableFastMode
    MsgBox "转换失败：" & vbCrLf & Err.Description & vbCrLf & "错误编号：" & Err.Number, vbCritical
End Sub

'============================================================
' 获取Markdown来源（新增剪贴板选项）
'============================================================
Private Function GetMarkdownSource() As String
    Dim choice As VbMsgBoxResult
    choice = MsgBox("请选择Markdown来源：" & vbCrLf & vbCrLf & _
                    "【是】读取 .md 文件" & vbCrLf & _
                    "【否】从剪贴板粘贴" & vbCrLf & _
                    "【取消】手工输入", _
                    vbYesNoCancel + vbQuestion, "Markdown v9.0")
    
    Select Case choice
        Case vbYes
            GetMarkdownSource = ReadMarkdownFile()
            If GetMarkdownSource = "__CANCEL_FILE__" Then GetMarkdownSource = "__CANCEL__"
        Case vbNo
            GetMarkdownSource = GetClipboardText()
            If GetMarkdownSource = "" Then
                MsgBox "剪贴板为空或包含非文本内容。", vbExclamation
                GetMarkdownSource = "__CANCEL__"
            End If
        Case vbCancel
            ' 手工输入
            On Error Resume Next
            Dim frm As Object
            Set frm = frmMDInput
            If Err.Number = 0 Then
                frmMDInput.Canceled = False
                frmMDInput.Show
                If frmMDInput.Canceled Then
                    GetMarkdownSource = "__CANCEL__"
                Else
                    GetMarkdownSource = frmMDInput.txtContent.text
                End If
                Unload frmMDInput
            Else
                MsgBox "手工输入窗体未找到，将切换到文件选择。", vbInformation
                GetMarkdownSource = ReadMarkdownFile()
                If GetMarkdownSource = "__CANCEL_FILE__" Then GetMarkdownSource = "__CANCEL__"
            End If
            On Error GoTo 0
    End Select
End Function

'============================================================
' 从剪贴板获取纯文本
'============================================================
Private Function GetClipboardText() As String
    Dim dataObj As Object
    Set dataObj = CreateObject("New:{1C3B4210-F441-11CE-B9EA-00AA006B1A69}")
    dataObj.GetFromClipboard
    On Error Resume Next
    GetClipboardText = dataObj.GetText
    On Error GoTo 0
End Function

'============================================================
' BOM处理
'============================================================
Public Function RemoveBOM(ByVal txt As String) As String
    If Len(txt) > 0 Then
        If AscW(Left(txt, 1)) = 65279 Then txt = Mid(txt, 2)
    End If
    RemoveBOM = txt
End Function

Private Sub EnableFastMode()
    With Application
        .ScreenUpdating = False
        .DisplayAlerts = False
        .StatusBar = "正在初始化..."
    End With
End Sub

Private Sub DisableFastMode()
    With Application
        .ScreenUpdating = True
        .DisplayAlerts = True
        .StatusBar = False
    End With
End Sub

Private Sub PrepareDocument()
    Dim doc As Document: Set doc = ActiveDocument
    Dim rng As Range: Set rng = doc.Range
    rng.Collapse wdCollapseEnd
    rng.InsertParagraphAfter
End Sub

Private Sub ApplyDocumentStyle()
    Dim sty As Style
    On Error Resume Next
    Set sty = ActiveDocument.Styles("正文")
    If Not sty Is Nothing Then
        With sty
            .Font.Name = BODY_FONT
            .Font.size = BODY_SIZE
            .ParagraphFormat.LineSpacingRule = wdLineSpaceMultiple
            .ParagraphFormat.LineSpacing = LINE_SPACING
        End With
    End If
End Sub

Private Sub InsertDocumentTOC()
    On Error GoTo ErrorHandler
    Dim rng As Range
    Set rng = ActiveDocument.Range
    rng.Collapse wdCollapseStart
    ActiveDocument.TablesOfContents.Add Range:=rng, UseHeadingStyles:=True
    Exit Sub
ErrorHandler:
    MsgBox "目录生成失败：" & Err.Description, vbExclamation
End Sub

Private Sub CreateHeaderFooter()
    On Error Resume Next
    Dim sec As Section
    For Each sec In ActiveDocument.Sections
        If CREATE_HEADER Then
            'sec.Headers(wdHeaderFooterPrimary).Range.Text = ""
        End If
        If CREATE_FOOTER Then
            sec.Footers(wdHeaderFooterPrimary).Range.Fields.Add _
                Range:=sec.Footers(wdHeaderFooterPrimary).Range, Type:=wdFieldPage
        End If
    Next
End Sub

