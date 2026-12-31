Attribute VB_Name = "modCaption"
Option Explicit

' ============================================================================
' 题注：正文/附录的图注、表注，续表，图/表引用
' 约定：
'   图2.1　题名 / 表2.1　题名（标签与编号之间不留空格，编号与题名一个全角空格）
'   正文：STYLEREF 1 \s + "." + SEQ 图/表 \* ARABIC \s 1
'   附录：STYLEREF "附录标题" \s + "." + SEQ 附录图/附录表 \* ARABIC \s 1
'   书签只包编号（2.1 / A.1），供 REF 交叉引用。
' ============================================================================

' ---------------------------------------------------------------------------
' 图注
' ---------------------------------------------------------------------------

Public Sub InsertFigureCaption(control As Object, Optional ByVal silent As Boolean = False, Optional ByVal titleIn As String = "")
    Dim p As Paragraph
    Dim cap As Paragraph
    Dim numText As String
    Dim bmName As String
    Dim title As String
    Dim ur As Object
    Dim prevUpdating As Boolean

    prevUpdating = True
    On Error GoTo EH
    If Not EnsureReady() Then Exit Sub
    Set p = GetSelectionParagraph()
    If p Is Nothing Then
        MsgBox "请把光标放在图片所在段落。", vbExclamation, "图注"
        Exit Sub
    End If

    If silent Then
        title = titleIn
    Else
        title = CaptionTitleFromContext(p)
    End If
    If Len(Trim$(title)) = 0 Then title = "图题"

    prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Set ur = StartUndo("插入图注")
    gDirty = True
    If IsFigureCaptionStyle(p.Style.NameLocal) Then
        Set cap = p
    ElseIf HasFigureAt(p) Then
        p.Range.InsertParagraphAfter
        Set cap = p.Next
    Else
        Set cap = p
    End If

    bmName = ExistingCaptionBookmark(cap, BM_FIG_PREFIX)
    BuildCaption cap, "图", STYLE_FIG_CAPTION, "SEQ 图 \* ARABIC \s 1", title
    numText = ExtractCaptionNumber(cap, "图")
    If Len(numText) = 0 Then
        FinishUndo ur, False
        Application.ScreenUpdating = prevUpdating
        MsgBox "未能读取图号，请点“更新域”后重试。", vbExclamation, "图注"
        Exit Sub
    End If
    If Len(bmName) = 0 Then bmName = GetUniqueBookmarkName(BM_FIG_PREFIX)
    If Not BookmarkText(bmName, cap.Range, numText) Then
        FinishUndo ur, False
        Application.ScreenUpdating = prevUpdating
        MsgBox "未能为图号建立引用书签。", vbExclamation, "图注"
        Exit Sub
    End If
    FinishUndo ur, True
    Application.ScreenUpdating = prevUpdating
    Exit Sub
EH:
    FinishUndo ur, False
    Application.ScreenUpdating = prevUpdating
    ReportError "插入图注", Err.Number, Err.Description
End Sub

' ---------------------------------------------------------------------------
' 子图注
' ---------------------------------------------------------------------------

' 插入子图题注：编号为 (a)、(b)...，不插入主图号，不进入插图清单。
Public Sub InsertSubfigureCaption(control As Object, Optional ByVal silent As Boolean = False, Optional ByVal titleIn As String = "")
    Dim p As Paragraph
    Dim cap As Paragraph
    Dim title As String
    Dim ur As Object
    Dim prevUpdating As Boolean

    prevUpdating = True
    On Error GoTo EH
    If Not EnsureReady() Then Exit Sub
    If Not StyleExists(STYLE_SUBFIG_CAPTION) Then
        MsgBox "当前文档缺少“子图注”样式，请用本模板新建文档。", vbExclamation, "子图注"
        Exit Sub
    End If

    Set p = GetSelectionParagraph()
    If p Is Nothing Then
        MsgBox "请把光标放在图片所在段落。", vbExclamation, "子图注"
        Exit Sub
    End If

    If silent Then
        title = titleIn
    Else
        title = CaptionTitleFromContext(p)
    End If
    If Len(Trim$(title)) = 0 Then title = "子图题"

    prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Set ur = StartUndo("插入子图注")
    gDirty = True
    If p.Style.NameLocal = STYLE_SUBFIG_CAPTION Then
        Set cap = p
    ElseIf HasFigureAt(p) Then
        p.Range.InsertParagraphAfter
        Set cap = p.Next
    Else
        Set cap = p
    End If

    BuildSubfigureCaption cap, "SEQ 子图 \* alphabetic", title
    FinishUndo ur, True
    Application.ScreenUpdating = prevUpdating
    Exit Sub
EH:
    FinishUndo ur, False
    Application.ScreenUpdating = prevUpdating
    ReportError "插入子图注", Err.Number, Err.Description
End Sub

' 如果当前选中的是子图注，把该子图注的 SEQ 域改为从 1 重新开始。
' 供“列表→重新开始于1”复用，返回 True 表示已处理。
Public Function RestartSubfigureAtSelection() As Boolean
    Dim p As Paragraph
    Dim f As Field
    Dim subCol As Collection
    Dim q As Paragraph
    Dim startPos As Long
    Dim prevUpdating As Boolean

    prevUpdating = True
    On Error GoTo EH
    If Selection.Paragraphs.Count = 0 Then Exit Function
    Set p = Selection.Paragraphs(1)
    If p.Style.NameLocal <> STYLE_SUBFIG_CAPTION Then Exit Function
    For Each f In p.Range.Fields
        If InStr(1, f.Code.Text, "SEQ 子图", vbTextCompare) > 0 Then
            prevUpdating = Application.ScreenUpdating
            Application.ScreenUpdating = False
            startPos = p.Range.Start
            f.Code.Text = " SEQ 子图 \r 1 \* alphabetic "
            f.Update
            ' 只局部刷新当前及之后的子图注域，不刷新整篇论文的全部域。
            Set subCol = New Collection
            CollectStyleParagraphs ActiveDocument, STYLE_SUBFIG_CAPTION, subCol
            For Each q In subCol
                If q.Range.Start >= startPos Then q.Range.Fields.Update
            Next q
            Application.ScreenUpdating = prevUpdating
            RestartSubfigureAtSelection = True
            Exit Function
        End If
    Next f
    Exit Function
EH:
    Application.ScreenUpdating = prevUpdating
    ReportError "重新开始子图编号", Err.Number, Err.Description
End Function

' 生成“(a)　题名”；字母来自可更新的 SEQ 子图 域。
Private Sub BuildSubfigureCaption(cap As Paragraph, ByVal seqField As String, ByVal title As String)
    cap.Style = ActiveDocument.Styles(STYLE_SUBFIG_CAPTION)
    ClearParagraphKeepingMark cap
    cap.Range.Select
    Selection.Collapse wdCollapseStart
    Selection.TypeText "("
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, _
                         Text:=seqField, PreserveFormatting:=False
    Selection.Collapse wdCollapseEnd
    Selection.TypeText ")" & "　" & title
    cap.Range.Fields.Update
End Sub

' 统计正文里已有的子图注数量。测试前先记下基数，避免把模板自带的示例子图注算进去。
Private Function CountSubfigureCaptions() As Long
    Dim p As Paragraph
    For Each p In ActiveDocument.Paragraphs
        If p.Style.NameLocal = STYLE_SUBFIG_CAPTION Then
            CountSubfigureCaptions = CountSubfigureCaptions + 1
        End If
    Next p
End Function

' 按顺序取第 n 个子图注，供测试使用。
Private Function FindTestSubCaption(ByVal n As Long) As Paragraph
    Dim p As Paragraph
    Dim k As Long

    For Each p In ActiveDocument.Paragraphs
        If p.Style.NameLocal = STYLE_SUBFIG_CAPTION Then
            k = k + 1
            If k = n Then
                Set FindTestSubCaption = p
                Exit Function
            End If
        End If
    Next p
End Function

' 测试：连续编号与 (a) 格式。
Public Function TestSubfigureCaption() As String
    Dim parts As String
    Dim p As Paragraph
    Dim base As Long

    On Error GoTo EH
    base = CountSubfigureCaptions()
    parts = AddTestSubCaption("甲")
    parts = parts & "|" & AddTestSubCaption("乙")
    parts = parts & "|" & AddTestSubCaption("丙")
    parts = parts & "|" & AddTestSubCaption("丁")
    parts = parts & "|" & AddTestSubCaption("戊")
    parts = parts & "|" & AddTestSubCaption("己")
    Set p = FindTestSubCaption(base + 3)
    p.Range.Select
    Selection.Collapse wdCollapseStart
    RestartListAtOne Nothing
    ActiveDocument.Fields.Update
    parts = parts & "|" & CleanText(p.Range.Text)
    Set p = FindTestSubCaption(base + 4)
    parts = parts & "|" & CleanText(p.Range.Text)
    TestSubfigureCaption = "ok|" & parts
    Exit Function
EH:
    TestSubfigureCaption = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function

Private Function AddTestSubCaption(ByVal title As String) As String
    Dim p As Paragraph
    Dim cap As Paragraph

    Set p = ActiveDocument.Content.Paragraphs.Add
    p.Range.InsertBefore title
    p.Range.Select
    InsertSubfigureCaption Nothing, True, title
    Set cap = Selection.Paragraphs(1)
    If cap.Range.Fields.Count <> 1 Then
        Err.Raise vbObjectError + 1601, , "子图注应只含 1 个 SEQ 域"
    End If
    If cap.Style.NameLocal <> STYLE_SUBFIG_CAPTION Then
        Err.Raise vbObjectError + 1603, , "子图注样式未应用"
    End If
    If InStr(1, cap.Range.Fields(1).Code.Text, "SEQ 子图", vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 1602, , "子图注域代码不是 SEQ 子图"
    End If
    AddTestSubCaption = CleanText(cap.Range.Text)
End Function

' ---------------------------------------------------------------------------
' 表注
' ---------------------------------------------------------------------------

Public Sub InsertTableCaption(control As Object, Optional ByVal silent As Boolean = False, Optional ByVal titleIn As String = "")
    Dim t As Table
    Dim p As Paragraph
    Dim cap As Paragraph
    Dim numText As String
    Dim bmName As String
    Dim title As String
    Dim ur As Object
    Dim prevUpdating As Boolean

    prevUpdating = True
    On Error GoTo EH
    If Not EnsureReady() Then Exit Sub
    Set p = GetSelectionParagraph()
    If p Is Nothing Then Exit Sub

    If silent Then
        title = titleIn
    Else
        title = CaptionTitleFromContext(p)
    End If
    If Len(Trim$(title)) = 0 Then title = "表题"

    prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Set ur = StartUndo("插入表注")
    gDirty = True
    If IsTableCaptionStyle(p.Style.NameLocal) Then
        Set cap = p
    ElseIf p.Range.Information(wdWithInTable) Then
        Set t = Selection.Tables(1)
        Set cap = InsertParagraphBeforeTable(t)
        If cap Is Nothing Then
            FinishUndo ur, False
            Application.ScreenUpdating = prevUpdating
            MsgBox "未能在表格上方插入表注段落。", vbExclamation, "表注"
            Exit Sub
        End If
    Else
        Set cap = p
    End If

    bmName = ExistingCaptionBookmark(cap, BM_TAB_PREFIX)
    BuildCaption cap, "表", STYLE_TAB_CAPTION, "SEQ 表 \* ARABIC \s 1", title
    numText = ExtractCaptionNumber(cap, "表")
    If Len(numText) = 0 Then
        FinishUndo ur, False
        Application.ScreenUpdating = prevUpdating
        MsgBox "未能读取表号，请点“更新域”后重试。", vbExclamation, "表注"
        Exit Sub
    End If
    If Len(bmName) = 0 Then bmName = GetUniqueBookmarkName(BM_TAB_PREFIX)
    If Not BookmarkText(bmName, cap.Range, numText) Then
        FinishUndo ur, False
        Application.ScreenUpdating = prevUpdating
        MsgBox "未能为表号建立引用书签。", vbExclamation, "表注"
        Exit Sub
    End If
    FinishUndo ur, True
    Application.ScreenUpdating = prevUpdating
    Exit Sub
EH:
    FinishUndo ur, False
    Application.ScreenUpdating = prevUpdating
    ReportError "插入表注", Err.Number, Err.Description
End Sub

' ---------------------------------------------------------------------------
' 续表：按设计不生成续表题注，仅保留 IsContinuedTableCaption 供旧稿只读识别。
' ---------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' 图/表引用
' ---------------------------------------------------------------------------

Public Sub InsertFigureReference(control As IRibbonControl)
    InsertNumberedReference "图", BM_FIG_PREFIX, "引用图", STYLE_FIG_CAPTION
End Sub

Public Sub InsertTableReference(control As IRibbonControl)
    InsertNumberedReference "表", BM_TAB_PREFIX, "引用表", STYLE_TAB_CAPTION
End Sub

Private Function ExistingCaptionBookmark(p As Paragraph, ByVal bmPrefix As String) As String
    Dim bm As Bookmark
    For Each bm In p.Range.Bookmarks
        If Left$(bm.Name, Len(bmPrefix)) = bmPrefix Then
            ExistingCaptionBookmark = bm.Name
            Exit Function
        End If
    Next bm
End Function

Public Function EnsureCaptionBookmark(p As Paragraph, ByVal label As String, _
                                      ByVal bmPrefix As String) As String
    Dim numText As String
    Dim bmName As String
    bmName = ExistingCaptionBookmark(p, bmPrefix)
    If Len(bmName) > 0 Then
        EnsureCaptionBookmark = bmName
        Exit Function
    End If
    numText = ExtractCaptionNumber(p, label)
    If Len(numText) = 0 Then Exit Function
    bmName = GetUniqueBookmarkName(bmPrefix)
    If BookmarkText(bmName, p.Range, numText) Then EnsureCaptionBookmark = bmName
End Function

' 按样式定向收集正文及附录中的图注/表注并按文档顺序排列（避免逐段遍历全文）。
Public Function CollectCaptionParagraphs(ByVal doc As Document, ByVal styleName As String, _
                                         ByRef outArr() As Paragraph) As Long
    Dim col As Collection
    Set col = New Collection
    CollectStyleParagraphs doc, styleName, col
    If styleName = STYLE_FIG_CAPTION Then
        CollectStyleParagraphs doc, STYLE_APP_FIG_CAPTION, col
    ElseIf styleName = STYLE_TAB_CAPTION Then
        CollectStyleParagraphs doc, STYLE_APP_TAB_CAPTION, col
    End If
    CollectCaptionParagraphs = CollectionToSortedParagraphs(col, outArr)
End Function

Private Sub InsertNumberedReference(ByVal prefixText As String, ByVal bmPrefix As String, _
                                    ByVal dlgTitle As String, ByVal styleName As String)
    Dim caps() As Paragraph
    Dim nCaps As Long
    Dim i As Long
    Dim p As Paragraph
    Dim numText As String
    Dim bmName As String
    Dim preview As String
    Dim k As Long
    Dim idx As Long
    Dim first As Boolean
    Dim prevUpdating As Boolean

    prevUpdating = True
    On Error GoTo EH
    If Not EnsureReady() Then Exit Sub

    prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    ResetPicker
    nCaps = CollectCaptionParagraphs(ActiveDocument, styleName, caps)
    For i = 1 To nCaps
        Set p = caps(i)
        numText = ExtractCaptionNumber(p, prefixText)
        If Len(numText) > 0 Then
            bmName = EnsureCaptionBookmark(p, prefixText, bmPrefix)
            If Len(bmName) > 0 Then
                preview = CleanText(p.Range.Text)
                If Len(preview) > 60 Then preview = Left$(preview, 60) & "…"
                AddPickerItem preview, bmName
            End If
        End If
    Next i
    Application.ScreenUpdating = prevUpdating

    If PickerItemCount() = 0 Then
        MsgBox "没有找到带编号的" & prefixText & "题注。" & vbCrLf & _
               "请先插入题注或更新域。", vbExclamation, dlgTitle
        Exit Sub
    End If
    If Not ShowPicker(dlgTitle, "勾选要引用的" & prefixText & "（可多选）：") Then Exit Sub

    first = True
    For k = 0 To gPickerSelectedCount - 1
        idx = gPickerSelected(k)
        bmName = gPickerItems(idx).Key
        If Len(bmName) > 0 Then
            If Not first Then Selection.TypeText "、"
            InsertRefField prefixText, bmName
            first = False
        End If
    Next k
    Exit Sub
EH:
    Application.ScreenUpdating = prevUpdating
    ReportError dlgTitle, Err.Number, Err.Description
End Sub

' ---------------------------------------------------------------------------
' 公共工具
' ---------------------------------------------------------------------------

' 段落里是否有插图。嵌入型图片计入 InlineShapes；而 Word 原生的
' wordprocessingShape（本模板的示例插图占位）即使 XML 写成 wp:inline，
' 在对象模型里也只出现在 ShapeRange 中，所以两种都要判断。
Private Function HasFigureAt(ByVal p As Paragraph) As Boolean
    On Error GoTo EH
    If p.Range.InlineShapes.Count > 0 Then
        HasFigureAt = True
    ElseIf p.Range.ShapeRange.Count > 0 Then
        HasFigureAt = True
    End If
    Exit Function
EH:
    HasFigureAt = False
End Function

' 取第一个插图所在段落：先按嵌入型图片找，找不到再按 ShapeRange 找。
Private Function FindFigureParagraph() As Paragraph
    Dim p As Paragraph

    On Error GoTo EH
    If ActiveDocument.InlineShapes.Count > 0 Then
        Set FindFigureParagraph = ActiveDocument.InlineShapes(1).Range.Paragraphs(1)
        Exit Function
    End If
    For Each p In ActiveDocument.Paragraphs
        If p.Range.ShapeRange.Count > 0 Then
            Set FindFigureParagraph = p
            Exit Function
        End If
    Next p
    Exit Function
EH:
    Set FindFigureParagraph = Nothing
End Function

Private Function CaptionTitleFromContext(ByVal p As Paragraph) As String
    Dim t As String
    Dim st As String

    If Selection.Type <> wdSelectionIP Then t = CleanText(Selection.Text)
    If Len(t) = 0 And Not HasFigureAt(p) Then t = CleanText(p.Range.Text)
    st = PrimaryStyleName(p.Style)
    If IsFigureCaptionStyle(st) Then
        t = StripExistingCaptionPrefix(t, "图")
    ElseIf IsTableCaptionStyle(st) Then
        t = StripExistingCaptionPrefix(t, "表")
    ElseIf st = STYLE_SUBFIG_CAPTION Then
        t = StripExistingSubfigurePrefix(t)
    End If
    CaptionTitleFromContext = t
End Function

' 重复点击图注/表注时剥离已有“图2.1　”/“表A.1　”前缀，避免叠加编号。
Private Function StripExistingCaptionPrefix(ByVal t As String, ByVal label As String) As String
    Dim sep As Long
    Dim numPart As String
    Dim i As Long
    Dim ch As String

    StripExistingCaptionPrefix = t
    If Left$(t, Len(label)) <> label Then Exit Function
    sep = InStr(Len(label) + 1, t, "　")
    If sep = 0 Then sep = InStr(Len(label) + 1, t, " ")
    If sep = 0 Then Exit Function
    numPart = Trim$(Mid$(t, Len(label) + 1, sep - Len(label) - 1))
    If Len(numPart) = 0 Then Exit Function
    For i = 1 To Len(numPart)
        ch = Mid$(numPart, i, 1)
        If Not ((ch >= "0" And ch <= "9") Or (ch >= "A" And ch <= "Z") Or _
                (ch >= "a" And ch <= "z") Or ch = "." Or ch = "-") Then Exit Function
    Next i
    StripExistingCaptionPrefix = CleanText(Mid$(t, sep + 1))
End Function

' 重复点击子图注时剥离已有“(a)　”前缀，避免叠加字母编号。
Private Function StripExistingSubfigurePrefix(ByVal t As String) As String
    Dim closePos As Long
    Dim inner As String

    StripExistingSubfigurePrefix = t
    If Left$(t, 1) <> "(" Then Exit Function
    closePos = InStr(2, t, ")")
    If closePos < 3 Or closePos > 5 Then Exit Function
    inner = Mid$(t, 2, closePos - 2)
    If inner Like "*[!A-Za-z0-9]*" Then Exit Function
    StripExistingSubfigurePrefix = CleanText(Mid$(t, closePos + 1))
End Function

Private Sub BuildCaption(cap As Paragraph, ByVal label As String, ByVal styleName As String, _
                         ByVal seqField As String, ByVal title As String)
    Dim chapterCode As String

    If IsAppendixAt(cap.Range) Then
        chapterCode = "STYLEREF ""附录标题"" \s"
        ' 附录题注用独立 SEQ 标识符：\c "图"/\c "表" 清单只收正文的
        ' SEQ 图 / SEQ 表，附录图表因此不会进入插图清单、附表清单。
        If label = "图" Then seqField = "SEQ 附录图 \* ARABIC \s 1"
        If label = "表" Then seqField = "SEQ 附录表 \* ARABIC \s 1"
        If styleName = STYLE_FIG_CAPTION Then styleName = STYLE_APP_FIG_CAPTION
        If styleName = STYLE_TAB_CAPTION Then styleName = STYLE_APP_TAB_CAPTION
    Else
        chapterCode = "STYLEREF 1 \s"
    End If

    cap.Style = ActiveDocument.Styles(styleName)
    ClearParagraphKeepingMark cap
    cap.Range.Select
    Selection.Collapse wdCollapseStart
    Selection.TypeText label
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, _
                         Text:=chapterCode, PreserveFormatting:=False
    Selection.Collapse wdCollapseEnd
    Selection.TypeText "."
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, _
                         Text:=seqField, PreserveFormatting:=False
    Selection.Collapse wdCollapseEnd
    Selection.TypeText "　" & title
    If styleName = STYLE_APP_FIG_CAPTION Or styleName = STYLE_APP_TAB_CAPTION Then RefreshAppendixSequences
    cap.Range.Fields.Update
End Sub

Private Function IsFigureCaptionStyle(ByVal name As String) As Boolean
    IsFigureCaptionStyle = (name = STYLE_FIG_CAPTION Or name = STYLE_APP_FIG_CAPTION)
End Function

Private Function IsTableCaptionStyle(ByVal name As String) As Boolean
    IsTableCaptionStyle = (name = STYLE_TAB_CAPTION Or name = STYLE_APP_TAB_CAPTION)
End Function

' 清空段落内容但保留段落标记
Private Sub ClearParagraphKeepingMark(p As Paragraph)
    Dim r As Range
    Set r = p.Range
    If r.End > r.Start Then r.MoveEnd wdCharacter, -1
    r.Text = ""
End Sub

' 在整张表格前插入一个空段落并返回它（不进入第一个单元格）
Private Function InsertParagraphBeforeTable(t As Table) As Paragraph
    Dim r As Range
    Dim prevP As Paragraph

    ' 若表格前紧邻普通段落（非另一张表格），在表前直接补一个空段落，O(1) 定位。
    If t.Range.Start > 0 Then
        Set r = ActiveDocument.Range(t.Range.Start - 1, t.Range.Start)
        If Not r.Information(wdWithInTable) Then
            r.Collapse wdCollapseStart
            r.InsertAfter vbCr
            Set prevP = t.Range.Paragraphs(1).Previous
            If Not prevP Is Nothing Then
                If Not prevP.Range.Information(wdWithInTable) Then
                    Set InsertParagraphBeforeTable = prevP
                    Exit Function
                End If
            End If
        End If
    End If

    ' 兜底（文档首表或两表紧邻）：在表格首行前插段落。
    t.Range.Select
    Selection.Collapse wdCollapseStart
    Selection.InsertParagraphBefore
    Selection.MoveUp Unit:=wdParagraph, Count:=1
    Set InsertParagraphBeforeTable = Selection.Paragraphs(1)
End Function

' 从题注段落取编号，如“图2.1　题名” -> 2.1
Public Function ExtractCaptionNumber(p As Paragraph, ByVal label As String) As String
    Dim txt As String
    Dim pos As Long
    Dim startPos As Long

    txt = CleanText(p.Range.Text)
    If Left$(txt, Len(label)) <> label Then Exit Function
    startPos = Len(label) + 1
    pos = InStr(startPos, txt, "　")
    If pos = 0 Then pos = InStr(startPos, txt, " ")
    If pos = 0 Then pos = Len(txt) + 1
    ExtractCaptionNumber = Trim$(Mid$(txt, startPos, pos - startPos))
End Function

' 旧稿只读识别：判断表注文本是否为续表题注。
Public Function IsContinuedTableCaption(ByVal text As String) As Boolean
    If Left$(text, 2) = "续表" Then
        IsContinuedTableCaption = True
    ElseIf Left$(text, 1) = "表" Then
        IsContinuedTableCaption = (Right$(Split(text, "　")(0), 3) = "（续）")
    End If
End Function

' 测试入口：列出表格题注可引用项（含为已有题注补书签）
Public Function TestTableReferenceItems() As String
    Dim caps() As Paragraph
    Dim nCaps As Long
    Dim i As Long
    Dim p As Paragraph
    Dim numText As String
    Dim bmName As String
    Dim n As Long
    Dim first As String
    On Error GoTo EH
    nCaps = CollectCaptionParagraphs(ActiveDocument, STYLE_TAB_CAPTION, caps)
    For i = 1 To nCaps
        Set p = caps(i)
        numText = ExtractCaptionNumber(p, "表")
        If Len(numText) > 0 Then
            bmName = EnsureCaptionBookmark(p, "表", BM_TAB_PREFIX)
            If Len(bmName) > 0 Then
                n = n + 1
                If Len(first) = 0 Then first = numText
            End If
        End If
    Next i
    TestTableReferenceItems = "ok|" & CStr(n) & "|" & first
    Exit Function
EH:
    TestTableReferenceItems = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function

' 测试入口：已有表注补书签后插入 REF 域
Public Function TestTableRefText() As String
    Dim p As Paragraph
    Dim bmName As String
    Dim r As Range
    Dim f As Field
    On Error GoTo EH
    For Each p In ActiveDocument.Paragraphs
        If IsTableCaptionStyle(p.Style.NameLocal) Then
            bmName = EnsureCaptionBookmark(p, "表", BM_TAB_PREFIX)
            If Len(bmName) > 0 Then
                Set p = ActiveDocument.Paragraphs.Add
                p.Range.Text = "引用：表"
                Set r = p.Range
                r.Collapse wdCollapseEnd
                Set f = ActiveDocument.Fields.Add(Range:=r, Type:=wdFieldEmpty, _
                                                  Text:="REF " & bmName & " \h", _
                                                  PreserveFormatting:=False)
                f.Update
                TestTableRefText = "ok|" & CleanText(p.Range.Text) & "|" & bmName
                Exit Function
            End If
        End If
    Next p
    TestTableRefText = "NO_CAPTION"
    Exit Function
EH:
    TestTableRefText = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function

' 测试入口：空白行直接插入图注/表注/子图注（无选中文字）
Public Function TestCaptionBlankLine() As String
    Dim p As Paragraph
    Dim out As String

    On Error GoTo EH
    Selection.EndOf Unit:=wdStory
    Set p = ActiveDocument.Paragraphs.Add
    p.Range.Select
    InsertFigureCaption Nothing, True, ""
    out = "图注=" & CleanText(p.Range.Text)

    Selection.EndOf Unit:=wdStory
    Set p = ActiveDocument.Paragraphs.Add
    p.Range.Select
    InsertTableCaption Nothing, True, ""
    out = out & "|表注=" & CleanText(p.Range.Text)

    Selection.EndOf Unit:=wdStory
    Set p = ActiveDocument.Paragraphs.Add
    p.Range.Select
    InsertSubfigureCaption Nothing, True, ""
    out = out & "|子图注=" & CleanText(p.Range.Text)

    TestCaptionBlankLine = "ok|" & out
    Exit Function
EH:
    TestCaptionBlankLine = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function

' 测试入口：附录表格题注（编号应带附录字母，如 表A.2）
Public Function TestAppendixTableCaption() As String
    Dim t As Table
    Dim cap As Paragraph

    On Error GoTo EH
    For Each t In ActiveDocument.Tables
        If IsAppendixAt(t.Range) Then
            Set cap = InsertParagraphBeforeTable(t)
            BuildCaption cap, "表", STYLE_TAB_CAPTION, "SEQ 表 \* ARABIC \s 1", "测试附录表题"
            TestAppendixTableCaption = "ok|" & CleanText(cap.Range.Text)
            Exit Function
        End If
    Next t
    TestAppendixTableCaption = "NO_APPENDIX_TABLE"
    Exit Function
EH:
    TestAppendixTableCaption = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function

' 测试入口：题注按钮点击路径（表格）
Public Function TestTableCaptionClick() As String
    Dim t As Table
    Dim cap As Paragraph

    On Error GoTo EH
    Set t = ActiveDocument.Tables(ActiveDocument.Tables.Count)
    t.Range.Select
    InsertTableCaption Nothing, True, "点击路径表题"
    Set cap = t.Range.Paragraphs(1).Previous
    TestTableCaptionClick = "ok|" & CStr(cap.Range.Information(wdWithInTable)) & "|" & CleanText(cap.Range.Text)
    Exit Function
EH:
    TestTableCaptionClick = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function
' 测试入口：图注按钮点击路径
Public Function TestFigureCaptionClick() As String
    Dim p As Paragraph
    Dim cap As Paragraph

    On Error GoTo EH
    Set p = FindFigureParagraph()
    If p Is Nothing Then
        TestFigureCaptionClick = "NO_IMAGE"
        Exit Function
    End If
    p.Range.Select
    InsertFigureCaption Nothing, True, "点击路径图题"
    Set cap = p.Next
    TestFigureCaptionClick = "ok|" & CleanText(cap.Range.Text)
    Exit Function
EH:
    TestFigureCaptionClick = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function

' 测试入口：图注不依赖图片
Public Function TestFigureCaptionTextOnly() As String
    Dim p As Paragraph
    On Error GoTo EH
    Selection.EndOf Unit:=wdStory
    Set p = ActiveDocument.Paragraphs.Add
    p.Range.Text = "无图图题"
    p.Range.Select
    InsertFigureCaption Nothing, True, "无图图题"
    TestFigureCaptionTextOnly = "ok|" & p.Style.NameLocal & "|" & CleanText(p.Range.Text)
    Exit Function
EH:
    TestFigureCaptionTextOnly = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function

' 测试入口：表注不依赖表格
Public Function TestTableCaptionTextOnly() As String
    Dim p As Paragraph
    On Error GoTo EH
    Selection.EndOf Unit:=wdStory
    Set p = ActiveDocument.Paragraphs.Add
    p.Range.Text = "无表表题"
    p.Range.Select
    InsertTableCaption Nothing, True, "无表表题"
    TestTableCaptionTextOnly = "ok|" & p.Style.NameLocal & "|" & CleanText(p.Range.Text)
    Exit Function
EH:
    TestTableCaptionTextOnly = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function
