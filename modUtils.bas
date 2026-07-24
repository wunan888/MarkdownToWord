Attribute VB_Name = "modUtils"
Option Explicit


'============================================================
' MarkdownToWord v9.0
'
' 通用工具模块
'
'============================================================



'============================================================
' 安全获取Word样式
'============================================================

Public Function GetOrCreateStyle( _
ByVal styleName As String, _
ByVal styleType As WdStyleType) As Style



    Dim sty As Style


    On Error Resume Next


    Set sty = ActiveDocument.Styles(styleName)



    On Error GoTo 0



    If sty Is Nothing Then


        Set sty = ActiveDocument.Styles.Add( _
                    Name:=styleName, _
                    Type:=styleType)


    End If



    Set GetOrCreateStyle = sty



End Function





'============================================================
' 安全文本清理
'============================================================

Public Function CleanMarkdownText( _
ByVal txt As String) As String



    txt = Replace(txt, Chr(160), " ")


    txt = Replace(txt, vbTab, "    ")



    CleanMarkdownText = Trim(txt)



End Function






'============================================================
' 判断Range是否有效
'============================================================

Public Function IsValidRange( _
ByVal rng As Range) As Boolean



    On Error Resume Next


    IsValidRange = _
    Not rng Is Nothing



End Function






'============================================================
' 获取文档末尾Range
'============================================================

Public Function GetEndRange() As Range



    Dim rng As Range


    Set rng = ActiveDocument.Range


    rng.Collapse wdCollapseEnd



    Set GetEndRange = rng



End Function






'============================================================
' 插入文本安全版
'============================================================

Public Sub SafeInsertText( _
ByVal rng As Range, _
ByVal txt As String)



    On Error Resume Next


    rng.InsertAfter txt


    rng.Collapse wdCollapseEnd



End Sub






'============================================================
' Word版本检测
'============================================================

Public Function GetWordVersion() As Double


    GetWordVersion = Val(Application.VERSION)



End Function





Public Function IsOffice2010OrLater() As Boolean


    IsOffice2010OrLater = _
    GetWordVersion >= 14



End Function






'============================================================
' 页码字段
'============================================================

Public Sub InsertPageNumber( _
ByVal rng As Range)



    rng.Fields.Add _
    Range:=rng, _
    Type:=wdFieldPage



End Sub





'============================================================
' 文档统计
'============================================================

Public Function GetDocumentInfo() As String



    Dim doc As Document


    Set doc = ActiveDocument



    GetDocumentInfo = _
    "字符数：" & _
    doc.Characters.Count & vbCrLf & _
    "段落数：" & _
    doc.Paragraphs.Count



End Function





'============================================================
' 调试日志
'============================================================

Public Sub DebugLog( _
ByVal msg As String)



#If VBA7 Then


    Debug.Print _
    Format(Now, "yyyy-mm-dd hh:nn:ss") _
    & " : " & msg


#Else


    Debug.Print msg


#End If



End Sub





