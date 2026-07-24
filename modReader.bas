Attribute VB_Name = "modReader"

Option Explicit

'============================================================
' MarkdownToWord v9.0
' 文件读取模块（仅负责读 .md 文件）
'============================================================

'============================================================
' 公共函数：读取 Markdown 文件（UTF-8）
'============================================================
Public Function ReadMarkdownFile() As String
    Dim filePath As String
    filePath = SelectMarkdownFile()
    If filePath = "" Then
        ReadMarkdownFile = "__CANCEL_FILE__"
        Exit Function
    End If
    ReadMarkdownFile = ReadUTF8Text(filePath)
End Function

'============================================================
' 选择文件对话框
'============================================================
Private Function SelectMarkdownFile() As String
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "选择 Markdown 文件"
        .Filters.Clear
        .Filters.Add "Markdown 文件", "*.md;*.markdown"
        .AllowMultiSelect = False
        If .Show <> -1 Then Exit Function
        SelectMarkdownFile = .SelectedItems(1)
    End With
End Function

'============================================================
' 读取 UTF-8 文本（使用 ADODB.Stream）
'============================================================
Private Function ReadUTF8Text(ByVal filePath As String) As String
    On Error GoTo TryFallback
    Dim stm As Object
    Set stm = CreateObject("ADODB.Stream")
    With stm
        .Type = 2          ' adTypeText
        .Charset = "utf-8"
        .Open
        .LoadFromFile filePath
        ReadUTF8Text = .ReadText
        .Close
    End With
    Set stm = Nothing
    ReadUTF8Text = RemoveBOM(ReadUTF8Text)
    Exit Function

TryFallback:
    ' 如果 ADODB.Stream 失败，尝试二进制方式读取
    ReadUTF8Text = ReadBinaryUTF8(filePath)
End Function

'============================================================
' 备用读取方法（二进制转文本）
'============================================================
Private Function ReadBinaryUTF8(ByVal filePath As String) As String
    Dim stm As Object
    On Error GoTo ErrorHandler
    Set stm = CreateObject("ADODB.Stream")
    With stm
        .Type = 1          ' adTypeBinary
        .Open
        .LoadFromFile filePath
        .Position = 0
        .Type = 2          ' 切换为文本模式
        .Charset = "utf-8"
        ReadBinaryUTF8 = .ReadText
        .Close
    End With
    Set stm = Nothing
    Exit Function

ErrorHandler:
    MsgBox "读取文件失败：" & Err.Description, vbCritical
    ReadBinaryUTF8 = ""
End Function

'============================================================
' 移除 BOM（字节顺序标记）
'============================================================
Public Function RemoveBOM(ByVal txt As String) As String
    If Len(txt) > 0 Then
        If AscW(Left(txt, 1)) = 65279 Then
            txt = Mid(txt, 2)
        End If
    End If
    RemoveBOM = txt
End Function

'============================================================
' 可选工具：获取文件大小（MB）
'============================================================
Public Function GetFileSizeMB(ByVal filePath As String) As Double
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FileExists(filePath) Then
        GetFileSizeMB = fso.GetFile(filePath).size / 1048576
    End If
End Function

'============================================================
' 可选工具：检查大文件（>50MB）
'============================================================
Public Function CheckLargeFile(ByVal filePath As String) As Boolean
    Dim size As Double
    size = GetFileSizeMB(filePath)
    If size > 50 Then
        If MsgBox("文件较大：" & Format(size, "0.0") & " MB，确定继续？", vbYesNo + vbQuestion) = vbYes Then
            CheckLargeFile = True
        End If
    Else
        CheckLargeFile = True
    End If
End Function

