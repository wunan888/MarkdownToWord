Attribute VB_Name = "modCode"
Option Explicit


'============================================================
' MarkdownToWord v9.0
'
' 代码块渲染模块
'
' 支持：
'
' 1. ```代码围栏
' 2. 语言识别
' 3. 等宽字体
' 4. 背景色
' 5. 缩进保持
'
'============================================================



'============================================================
' 代码块配置
'============================================================

Private Const CODE_STYLE_NAME As String = "Markdown Code"



'============================================================
' 初始化代码样式
'============================================================

Public Sub PrepareCodeStyle()


    Dim sty As Style


    On Error Resume Next


    Set sty = ActiveDocument.Styles(CODE_STYLE_NAME)



    If sty Is Nothing Then


        Set sty = ActiveDocument.Styles.Add( _
            CODE_STYLE_NAME, _
            wdStyleTypeParagraph)



    End If



    With sty


        .Font.Name = CODE_FONT


        .Font.size = CODE_SIZE



        .ParagraphFormat.LeftIndent = _
        CentimetersToPoints(1)



        .ParagraphFormat.SpaceBefore = 6


        .ParagraphFormat.SpaceAfter = 6



    End With



End Sub





'============================================================
' 渲染代码块
'============================================================

Public Sub RenderMarkdownCode( _
ByVal codeLines As Collection, _
ByVal language As String)



    PrepareCodeStyle



    Dim text As String


    Dim item As Variant



    For Each item In codeLines


        text = text & item & vbCrLf


    Next



    Dim rng As Range


    Set rng = ActiveDocument.Range


    rng.Collapse wdCollapseEnd



    rng.text = text



    rng.Style = CODE_STYLE_NAME



    ApplyCodeFont rng



    If CODE_BACKGROUND Then


        ApplyCodeBackground rng


    End If



    If language <> "" Then


        InsertCodeLanguage rng, language


    End If



    rng.Collapse wdCollapseEnd


    rng.InsertParagraphAfter



End Sub





'============================================================
' 字体
'============================================================

Private Sub ApplyCodeFont( _
ByVal rng As Range)



    With rng.Font


        .Name = CODE_FONT


        .size = CODE_SIZE



    End With



End Sub






'============================================================
' 背景
'============================================================

Private Sub ApplyCodeBackground( _
ByVal rng As Range)



    rng.Shading.BackgroundPatternColor = _
        wdColorGray15



End Sub






'============================================================
' 插入语言标签
'============================================================

Private Sub InsertCodeLanguage( _
ByVal rng As Range, _
ByVal lang As String)



    Dim label As Range


    Set label = rng.Duplicate



    label.Collapse wdCollapseStart



    label.InsertBefore _
        "[" & lang & "]" & vbCrLf



    label.Font.size = 9


    label.Font.Italic = True


End Sub






'============================================================
' 判断代码围栏
'============================================================

Public Function IsFenceStart( _
ByVal line As String) As Boolean



    line = Trim(line)



    IsFenceStart = _
    (Left(line, 3) = "```")



End Function






'============================================================
' 提取语言
'============================================================

Public Function GetCodeLanguage( _
ByVal line As String) As String



    line = Trim(line)



    If Len(line) > 3 Then


        GetCodeLanguage = _
        Trim(Mid(line, 4))


    Else


        GetCodeLanguage = ""


    End If



End Function






'============================================================
' 清理代码围栏
'============================================================

Public Function RemoveFence( _
ByVal line As String) As String



    If Left(Trim(line), 3) = "```" Then


        RemoveFence = _
        Mid(Trim(line), 4)



    Else


        RemoveFence = line



    End If



End Function





