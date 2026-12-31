Attribute VB_Name = "modFormat"
Option Explicit

' ============================================================================
' 排版对象：正文、强调、有序/无序列表、缩略语、参考文献样式、图片、三线表与代码
' ============================================================================

Public Sub ApplyBodyStyle(control As Object)
    Dim p As Paragraph
    On Error GoTo EH
    If Not EnsureReady() Then Exit Sub
    ' 对当前选中的全部段落套用正文样式；未选中时处理光标所在段落。
    For Each p In Selection.Paragraphs
        p.Style = ActiveDocument.Styles(wdStyleNormal)
    Next p
    Exit Sub
EH:
    ReportError "设置正文样式", Err.Number, Err.Description
End Sub

Public Sub ApplyEmphasis(control As Object)
    ApplyEmphasisByTag CStr(control.Tag)
End Sub

Public Sub ApplyEmphasisByTag(ByVal tag As String)
    Dim styleId As Variant
    On Error GoTo EH
    If Not EnsureReady() Then Exit Sub
    Select Case Trim$(tag)
        Case "Subtle Emphasis": styleId = wdStyleSubtleEmphasis
        Case "Emphasis": styleId = wdStyleEmphasis
        Case "Strong": styleId = wdStyleStrong
        Case Else
            MsgBox "未知的强调类型：" & tag, vbExclamation, "格式"
            Exit Sub
    End Select
    Selection.Range.Style = styleId
    Exit Sub
EH:
    ReportError "应用强调样式", Err.Number, Err.Description
End Sub

' 测试入口：对选中文字依次应用三种强调样式，并检查字符样式名。
Public Function TestApplyEmphasis() As String
    Dim tags As Variant
    Dim expected As Variant
    Dim p As Paragraph
    Dim r As Range
    Dim i As Long
    Dim actual As String
    On Error GoTo EH
    tags = Array("Subtle Emphasis", "Emphasis", "Strong")
    expected = Array(BuiltInStylePrimaryName(wdStyleSubtleEmphasis), _
                     BuiltInStylePrimaryName(wdStyleEmphasis), _
                     BuiltInStylePrimaryName(wdStyleStrong))
    For i = LBound(tags) To UBound(tags)
        Set p = ActiveDocument.Paragraphs.Add
        p.Range.InsertBefore "强调测试"
        Set r = p.Range
        r.End = r.Start + 2
        r.Select
        ApplyEmphasisByTag CStr(tags(i))
        actual = PrimaryStyleName(Selection.Range.Style)
        If actual <> CStr(expected(i)) Then
            TestApplyEmphasis = "FAIL|" & tags(i) & "|" & actual
            Exit Function
        End If
    Next i
    TestApplyEmphasis = "ok|3"
    Exit Function
EH:
    TestApplyEmphasis = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function

Public Sub ApplyListStyle(control As Object)
    ApplyListStyleByTag CStr(control.Tag)
End Sub

' 对当前选中的全部段落套用列表样式；未选中时处理光标所在段落。
Private Sub ApplyListStyleByTag(ByVal tag As String)
    Dim styleId As Long
    Dim p As Paragraph
    On Error GoTo EH
    If Not EnsureReady() Then Exit Sub
    Select Case tag
        Case "List Number": styleId = wdStyleListNumber
        Case "List Number 2": styleId = wdStyleListNumber2
        Case "List Number 3": styleId = wdStyleListNumber3
        Case "List Bullet": styleId = wdStyleListBullet
        Case "List Bullet 2": styleId = wdStyleListBullet2
        Case "List Bullet 3": styleId = wdStyleListBullet3
        Case Else
            MsgBox "未知列表样式：" & tag, vbExclamation, "结构"
            Exit Sub
    End Select
    For Each p In Selection.Paragraphs
        p.Style = ActiveDocument.Styles(styleId)
    Next p
    Exit Sub
EH:
    ReportError "设置列表样式", Err.Number, Err.Description
End Sub

Public Sub RestartListAtOne(control As Object)
    Dim p As Paragraph
    Dim styleName As String
    Dim lf As ListFormat
    Dim i As Long, n As Long
    Dim lefts() As Single, firsts() As Single
    Dim cuLefts() As Single, cuFirsts() As Single
    On Error GoTo EH
    If Not EnsureReady() Then Exit Sub
    If RestartSubfigureAtSelection() Then Exit Sub
    n = Selection.Paragraphs.Count
    If n = 0 Then Exit Sub
    styleName = PrimaryStyleName(Selection.Paragraphs(1).Style)
    Set lf = Selection.Range.ListFormat
    If lf.ListTemplate Is Nothing Then
        MsgBox "请先把选中段落套用有序或无序列表样式。", vbExclamation, "列表"
        Exit Sub
    End If
    ' Word 的 ApplyListTemplateWithLevel 会把选中段落左缩进重置为 0；
    ' 先保存缩进，重启后恢复，避免“编号归 1 但列表跑到页边”的原生 bug。
    ReDim lefts(1 To n)
    ReDim firsts(1 To n)
    ReDim cuLefts(1 To n)
    ReDim cuFirsts(1 To n)
    For i = 1 To n
        Set p = Selection.Paragraphs(i)
        p.Style = ActiveDocument.Styles(styleName)
        lefts(i) = p.LeftIndent
        firsts(i) = p.FirstLineIndent
        cuLefts(i) = p.CharacterUnitLeftIndent
        cuFirsts(i) = p.CharacterUnitFirstLineIndent
    Next i
    Set lf = Selection.Range.ListFormat
    lf.ApplyListTemplateWithLevel ListTemplate:=lf.ListTemplate, _
        ContinuePreviousList:=False, ApplyTo:=wdListApplyToWholeList
    For i = 1 To n
        Set p = Selection.Paragraphs(i)
        p.LeftIndent = lefts(i)
        p.FirstLineIndent = firsts(i)
        If cuLefts(i) > -100 And cuLefts(i) < 1000 Then
            p.CharacterUnitLeftIndent = cuLefts(i)
        End If
        If cuFirsts(i) > -100 And cuFirsts(i) < 1000 Then
            p.CharacterUnitFirstLineIndent = cuFirsts(i)
        End If
    Next i
    Exit Sub
EH:
    ReportError "重新开始编号", Err.Number, Err.Description
End Sub

' 继续编号：让选中列表接着上方同模板列表的编号，等价于 Word 的“继续编号”。
Public Sub ContinueListNumbering(control As Object)
    Dim p As Paragraph
    Dim styleName As String
    Dim lf As ListFormat
    Dim i As Long, n As Long
    Dim lefts() As Single, firsts() As Single
    Dim cuLefts() As Single, cuFirsts() As Single
    On Error GoTo EH
    If Not EnsureReady() Then Exit Sub
    n = Selection.Paragraphs.Count
    If n = 0 Then Exit Sub
    styleName = PrimaryStyleName(Selection.Paragraphs(1).Style)
    Set lf = Selection.Range.ListFormat
    If lf.ListTemplate Is Nothing Then
        MsgBox "请先把选中段落套用有序列表样式。", vbExclamation, "列表"
        Exit Sub
    End If
    If lf.ListType = wdListBullet Then
        StatusBar = "项目符号列表没有编号，无需继续。"
        Exit Sub
    End If
    ' 与“重新开始于1”相同：ApplyListTemplateWithLevel 会把选中段落左缩进
    ' 重置为 0；先保存缩进，继续后恢复，避免列表跑到页边。
    ReDim lefts(1 To n)
    ReDim firsts(1 To n)
    ReDim cuLefts(1 To n)
    ReDim cuFirsts(1 To n)
    For i = 1 To n
        Set p = Selection.Paragraphs(i)
        p.Style = ActiveDocument.Styles(styleName)
        lefts(i) = p.LeftIndent
        firsts(i) = p.FirstLineIndent
        cuLefts(i) = p.CharacterUnitLeftIndent
        cuFirsts(i) = p.CharacterUnitFirstLineIndent
    Next i
    Set lf = Selection.Range.ListFormat
    lf.ApplyListTemplateWithLevel ListTemplate:=lf.ListTemplate, _
        ContinuePreviousList:=True, ApplyTo:=wdListApplyToWholeList
    For i = 1 To n
        Set p = Selection.Paragraphs(i)
        p.LeftIndent = lefts(i)
        p.FirstLineIndent = firsts(i)
        If cuLefts(i) > -100 And cuLefts(i) < 1000 Then
            p.CharacterUnitLeftIndent = cuLefts(i)
        End If
        If cuFirsts(i) > -100 And cuFirsts(i) < 1000 Then
            p.CharacterUnitFirstLineIndent = cuFirsts(i)
        End If
    Next i
    StatusBar = "编号已继续。"
    Exit Sub
EH:
    ReportError "继续编号", Err.Number, Err.Description
End Sub

' 把范围内的列表编号值拼成 "1,2,3"，供测试使用。
Private Function ListValuesText(ByVal rng As Range) As String
    Dim p As Paragraph
    Dim s As String
    For Each p In rng.Paragraphs
        s = s & CStr(p.Range.ListFormat.ListValue) & ","
    Next p
    If Len(s) > 0 Then s = Left$(s, Len(s) - 1)
    ListValuesText = s
End Function

' 测试入口：继续编号与重新开始于1互为逆操作。
' 先建列表 A（编号 1,2,3），用正文段落隔开，再建列表 B（默认接着 A，为 4,5,6）；
' 对 B 先“重新开始于1”得到 1,2,3，再“继续编号”应恢复 4,5,6。
Public Function TestListNumberingAdjust() As String
    Dim i As Long
    Dim aStart As Long, bStart As Long, bEnd As Long
    Dim rng As Range
    Dim before As String, restarted As String, continued As String
    On Error GoTo EH
    Selection.EndOf Unit:=wdStory
    Selection.TypeParagraph
    aStart = Selection.Start
    For i = 1 To 3
        Selection.Style = ActiveDocument.Styles(wdStyleListNumber)
        Selection.TypeText "A" & CStr(i)
        Selection.TypeParagraph
    Next i
    Selection.Style = ActiveDocument.Styles(wdStyleNormal)
    Selection.TypeText "分隔"
    Selection.TypeParagraph
    bStart = Selection.Start
    For i = 1 To 3
        Selection.Style = ActiveDocument.Styles(wdStyleListNumber)
        Selection.TypeText "B" & CStr(i)
        Selection.TypeParagraph
    Next i
    bEnd = Selection.Start
    Set rng = ActiveDocument.Range(bStart, bEnd)
    rng.Select
    before = ListValuesText(rng)
    RestartListAtOne Nothing
    Set rng = ActiveDocument.Range(bStart, bEnd)
    rng.Select
    restarted = ListValuesText(rng)
    ContinueListNumbering Nothing
    Set rng = ActiveDocument.Range(bStart, bEnd)
    rng.Select
    continued = ListValuesText(rng)
    TestListNumberingAdjust = "ok|" & before & "|" & restarted & "|" & continued & _
        "|" & CStr(restarted = "1,2,3") & "|" & CStr(continued = before) & _
        "|" & CStr(before <> "1,2,3")
    Exit Function
EH:
    TestListNumberingAdjust = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function

' 缩略语条目：在“符号和缩略语说明”一章中插入或批量整理“缩略语 + 制表符 + 说明”。
' 支持单段与多段选区：空白行 → “缩略语<Tab>说明”；有文字无制表符 → 追加“<Tab>说明”；
' 已有制表符 → 只套用“符号说明条目”样式。
Public Sub InsertSymbolEntry(control As Object)
    Dim paras() As Paragraph
    Dim count As Long
    Dim i As Long
    Dim singlePara As Boolean
    Dim prevUpdating As Boolean
    Dim ur As Object

    prevUpdating = True
    On Error GoTo EH
    If Not EnsureReady() Then Exit Sub
    If Not StyleExists(STYLE_SYMBOL_ENTRY) Then
        MsgBox "模板中缺少样式：" & STYLE_SYMBOL_ENTRY, vbExclamation, "列表"
        Exit Sub
    End If
    count = Selection.Paragraphs.Count
    If count = 0 Then Exit Sub
    singlePara = (count = 1)

    ' 先快照所有选中段落，再自底向上修改，避免前段插入“<Tab>说明”导致后段滑出选区。
    ReDim paras(1 To count)
    For i = 1 To count
        Set paras(i) = Selection.Paragraphs(i)
    Next i

    prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Set ur = StartUndo("整理缩略语条目")
    gDirty = True
    For i = count To 1 Step -1
        ApplySymbolEntryToParagraph paras(i), singlePara
    Next i
    FinishUndo ur, True
    Application.ScreenUpdating = prevUpdating
    If singlePara Then
        StatusBar = "已整理为缩略语条目。"
    Else
        StatusBar = "已批量整理 " & CStr(count) & " 条缩略语条目。"
    End If
    Exit Sub
EH:
    FinishUndo ur, False
    Application.ScreenUpdating = prevUpdating
    ReportError "插入缩略语条目", Err.Number, Err.Description
End Sub

' 由 InsertSymbolEntry 与测试共用：按当前段落内容决定填充方式，再套样式。
Private Sub ApplySymbolEntryToParagraph(ByVal p As Paragraph, Optional ByVal moveCaret As Boolean = True)
    Dim r As Range
    Dim txt As String
    Set r = SymbolContentRange(p)
    txt = r.Text
    txt = Replace(Replace(Replace(txt, Chr$(13), ""), Chr$(7), ""), Chr$(11), "")
    If InStr(txt, vbTab) > 0 Then
        ' 已有“缩略语<Tab>说明”，只套样式。
    ElseIf Len(Trim$(txt)) = 0 Then
        r.Text = "缩略语" & vbTab & "说明"
    Else
        r.Text = txt & vbTab & "说明"
    End If
    p.Style = ActiveDocument.Styles(STYLE_SYMBOL_ENTRY)
    If moveCaret Then
        Set r = SymbolContentRange(p)
        r.Select
        Selection.Collapse wdCollapseEnd
    End If
End Sub

' 段落内容范围：去掉段落标记（表格末段可能同时带单元格标记）。
Private Function SymbolContentRange(ByVal p As Paragraph) As Range
    Dim r As Range
    Dim lastChar As String
    Set r = p.Range.Duplicate
    If r.Characters.Count = 0 Then
        Set SymbolContentRange = r
        Exit Function
    End If
    lastChar = r.Characters(r.Characters.Count).Text
    If InStr(lastChar, Chr$(13)) > 0 Or InStr(lastChar, Chr$(7)) > 0 Then
        r.MoveEnd Unit:=wdCharacter, Count:=-1
    End If
    Set SymbolContentRange = r
End Function

' 测试入口：三种情况依次验证（空行、有文字无制表符、已有制表符）。
Public Function TestSymbolEntry() As String
    Dim p As Paragraph
    Dim r As Range
    Dim t1 As String, t2 As String, t3 As String
    Dim okStyle As Boolean
    On Error GoTo EH
    Selection.EndOf Unit:=wdStory
    ' 说明：Paragraphs.Add 的返回值可能指向插入前的末段，统一按索引重取末段。
    ' 情况 1：空行
    Set p = ActiveDocument.Paragraphs.Add
    Set p = ActiveDocument.Paragraphs(ActiveDocument.Paragraphs.Count)
    Set r = SymbolContentRange(p)
    r.Text = ""
    ApplySymbolEntryToParagraph p
    t1 = Replace(Replace(p.Range.Text, Chr$(13), ""), Chr$(7), "")
    ' 情况 2：已有文字，无制表符
    Set p = ActiveDocument.Paragraphs.Add
    Set p = ActiveDocument.Paragraphs(ActiveDocument.Paragraphs.Count)
    Set r = SymbolContentRange(p)
    r.Text = "CPU"
    ApplySymbolEntryToParagraph p
    t2 = Replace(Replace(p.Range.Text, Chr$(13), ""), Chr$(7), "")
    ' 情况 3：已有制表符
    Set p = ActiveDocument.Paragraphs.Add
    Set p = ActiveDocument.Paragraphs(ActiveDocument.Paragraphs.Count)
    Set r = SymbolContentRange(p)
    r.Text = "GPU" & vbTab & "图形处理器"
    ApplySymbolEntryToParagraph p
    t3 = Replace(Replace(p.Range.Text, Chr$(13), ""), Chr$(7), "")
    okStyle = (PrimaryStyleName(p.Style) = STYLE_SYMBOL_ENTRY)
    TestSymbolEntry = "ok|" & t1 & "|" & t2 & "|" & t3 & "|" & CStr(okStyle)
    Exit Function
EH:
    TestSymbolEntry = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function

Public Function ReferenceStyleForTag(ByVal tag As String) As String
    If LCase$(Trim$(tag)) = "author-year" Then
        ReferenceStyleForTag = STYLE_REF_ENTRY_AY
    Else
        ReferenceStyleForTag = STYLE_REF_ENTRY
    End If
End Function

Public Sub ApplyReferenceList(control As Object)
    Dim p As Paragraph
    Dim styleName As String
    On Error GoTo EH
    If Not EnsureReady() Then Exit Sub
    If Not control Is Nothing Then
        styleName = ReferenceStyleForTag(CStr(control.Tag))
    Else
        styleName = STYLE_REF_ENTRY
    End If
    If Not StyleExists(styleName) Then
        MsgBox "模板中缺少样式：" & styleName, vbExclamation, "列表"
        Exit Sub
    End If
    For Each p In Selection.Paragraphs
        p.Style = ActiveDocument.Styles(styleName)
    Next p
    Exit Sub
EH:
    ReportError "转换为参考文献格式", Err.Number, Err.Description
End Sub

' 插入图片：嵌入型，套“图片”样式。若当前段已有正文文字，先在其后另起空段，避免误改正文段落样式。
Public Sub InsertPicture(control As Object)
    Dim p As Paragraph
    Dim txt As String

    On Error GoTo EH
    If Not EnsureReady() Then Exit Sub
    Set p = GetSelectionParagraph()
    If Not p Is Nothing Then
        txt = CleanText(p.Range.Text)
        If Len(txt) > 0 And p.Range.InlineShapes.Count = 0 And p.Range.ShapeRange.Count = 0 Then
            p.Range.InsertParagraphAfter
            p.Next.Range.Select
            Selection.Collapse wdCollapseStart
        End If
    End If
    If Dialogs(wdDialogInsertPicture).Show <> -1 Then Exit Sub
    If Selection.InlineShapes.Count = 0 Then Exit Sub
    Selection.Paragraphs(1).Style = ActiveDocument.Styles(STYLE_IMAGE)
    Exit Sub
EH:
    ReportError "插入图片", Err.Number, Err.Description
End Sub

' 表格规范化内核（不自建 UndoRecord，供 FormatThreeLineTable 与批量修复共用）。
' 先清理外部表格自带的直接框线与单元格多余段落缩进/段距，再套用“三线表”与“表格文字”。
Public Sub FormatThreeLineTableCore(ByVal t As Table)
    Dim c As Cell
    Dim p As Paragraph
    Dim cellStyle As Style

    On Error Resume Next
    t.Borders.Enable = False
    For Each c In t.Range.Cells
        c.Borders.Enable = False
    Next c
    t.Style = ActiveDocument.Styles(wdStyleNormalTable)
    t.Style = ActiveDocument.Styles("三线表")
    t.Rows.Alignment = wdAlignRowCenter
    t.Rows(1).HeadingFormat = True
    t.Rows.AllowBreakAcrossPages = False
    Set cellStyle = ActiveDocument.Styles("表格文字")
    If Not cellStyle Is Nothing Then
        For Each c In t.Range.Cells
            c.VerticalAlignment = wdCellAlignVerticalCenter
            For Each p In c.Range.Paragraphs
                p.Style = cellStyle
                p.Range.ParagraphFormat.Reset
            Next p
        Next c
    End If
    For Each c In t.Rows(1).Cells
        For Each p In c.Range.Paragraphs
            p.KeepWithNext = True
        Next p
    Next c
    On Error GoTo 0
End Sub

' 将指定表格规范化为模板三线表（带独立撤销记录与屏刷保护）。
Public Sub FormatThreeLineTable(ByVal t As Table)
    Dim prevUpdating As Boolean
    Dim ur As Object

    prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Set ur = StartUndo("规范化三线表")
    gDirty = True
    On Error GoTo EH
    FormatThreeLineTableCore t
    FinishUndo ur, True
    Application.ScreenUpdating = prevUpdating
    Exit Sub
EH:
    FinishUndo ur, False
    Application.ScreenUpdating = prevUpdating
    Err.Raise Err.Number, Err.Source, Err.Description
End Sub

' 插入表格：光标在已有表格内时询问是否格式化为规范三线表；否则弹出插入表格对话框并套用三线表。
Public Sub InsertTable(control As Object)
    Dim t As Table

    On Error GoTo EH
    If Not EnsureReady() Then Exit Sub
    If Selection.Information(wdWithInTable) And Selection.Tables.Count > 0 Then
        If MsgBox("光标当前位于已有表格内，是否将该表格格式化为规范三线表？", _
                  vbQuestion + vbYesNo, "三线表") = vbYes Then
            FormatThreeLineTable Selection.Tables(1)
            StatusBar = "已将当前表格格式化为三线表。"
        End If
        Exit Sub
    End If
    If Dialogs(wdDialogTableInsertTable).Show <> -1 Then Exit Sub
    If Selection.Tables.Count = 0 Then Exit Sub
    Set t = Selection.Tables(1)
    FormatThreeLineTable t
    Exit Sub
EH:
    ReportError "插入表格", Err.Number, Err.Description
End Sub

' 行内代码（字符样式，不改变所在段落的段前/段后距）
Public Sub InsertInlineCode(control As Object)
    On Error GoTo EH
    If Not EnsureReady() Then Exit Sub
    Selection.Style = ActiveDocument.Styles("行内代码")
    If Selection.Type = wdSelectionIP Then Selection.TypeText "Hello World!"
    Exit Sub
EH:
    ReportError "插入行内代码", Err.Number, Err.Description
End Sub

' 行间代码：支持选中多段代码批量套用“行间代码”样式；单个空段自动填入示例文字。
Public Sub InsertBlockCode(control As Object)
    Dim p As Paragraph
    Dim count As Long
    Dim prevUpdating As Boolean
    Dim ur As Object

    prevUpdating = True
    On Error GoTo EH
    If Not EnsureReady() Then Exit Sub
    count = Selection.Paragraphs.Count
    If count = 0 Then Exit Sub

    prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Set ur = StartUndo("插入行间代码")
    gDirty = True
    If count = 1 Then
        Set p = Selection.Paragraphs(1)
        p.Style = ActiveDocument.Styles("行间代码")
        If Len(CleanText(p.Range.Text)) = 0 Then p.Range.InsertBefore "Hello World!"
    Else
        For Each p In Selection.Paragraphs
            p.Style = ActiveDocument.Styles("行间代码")
        Next p
    End If
    FinishUndo ur, True
    Application.ScreenUpdating = prevUpdating
    Exit Sub
EH:
    FinishUndo ur, False
    Application.ScreenUpdating = prevUpdating
    ReportError "插入行间代码", Err.Number, Err.Description
End Sub

' 测试入口：正文按钮处理选中多段
Public Function TestBodyStyleSelection() As String
    Dim p As Paragraph
    Dim i As Long
    Dim startPos As Long
    Dim ok As Boolean

    On Error GoTo EH
    Selection.EndOf Unit:=wdStory
    startPos = Selection.Start
    For i = 1 To 3
        Selection.TypeParagraph
        Selection.TypeText "正文测试" & CStr(i)
    Next i
    Selection.SetRange startPos, ActiveDocument.Content.End
    ApplyBodyStyle Nothing
    ok = (Selection.Paragraphs.Count >= 3)
    For Each p In Selection.Paragraphs
        If PrimaryStyleName(p.Style) <> BuiltInStylePrimaryName(wdStyleNormal) Then ok = False
    Next p
    TestBodyStyleSelection = "ok|" & CStr(Selection.Paragraphs.Count) & "|" & CStr(ok)
    Exit Function
EH:
    TestBodyStyleSelection = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function

' 测试入口：代码样式与列表样式
Public Function TestCodeAndList() As String
    Dim p As Paragraph
    Dim inlineOk As Boolean
    Dim blockOk As Boolean
    Dim numOk As Boolean
    Dim bulOk As Boolean
    Dim selOk As Boolean
    Dim inlineStyle As String
    Dim blockStyle As String
    Dim blockText As String
    Dim i As Long
    Dim startPos As Long

    On Error GoTo EH
    Selection.EndOf Unit:=wdStory
    Set p = ActiveDocument.Paragraphs.Add
    p.Range.Text = "print(1)"
    p.Range.Select
    InsertInlineCode Nothing
    inlineStyle = p.Range.Characters(1).Style.NameLocal
    inlineOk = (inlineStyle = "行内代码")

    Selection.EndOf Unit:=wdStory
    Selection.TypeParagraph
    Set p = Selection.Paragraphs(1)
    InsertBlockCode Nothing
    blockStyle = PrimaryStyleName(p.Style)
    blockText = CleanText(p.Range.Text)
    blockOk = (blockStyle = "行间代码") And (InStr(blockText, "Hello World!") > 0)

    Selection.EndOf Unit:=wdStory
    Selection.TypeParagraph
    Set p = Selection.Paragraphs(1)
    p.Range.Text = "有序项"
    p.Style = ActiveDocument.Styles(wdStyleListNumber)
    numOk = (Len(p.Range.ListFormat.ListString) > 0)

    Selection.EndOf Unit:=wdStory
    Selection.TypeParagraph
    Set p = Selection.Paragraphs(1)
    p.Range.Text = "无序项"
    p.Style = ActiveDocument.Styles(wdStyleListBullet)
    bulOk = (Len(p.Range.ListFormat.ListString) > 0)

    ' 选中多个段落，一次点击按钮应全部套用列表样式；首行顶格、续行缩进 2 字符。
    Selection.EndOf Unit:=wdStory
    startPos = Selection.Start
    For i = 1 To 3
        Selection.TypeParagraph
        Selection.TypeText "列表项" & CStr(i)
    Next i
    Selection.SetRange startPos, ActiveDocument.Content.End
    ApplyListStyleByTag "List Number"
    selOk = (Selection.Paragraphs.Count >= 3)
    For Each p In Selection.Paragraphs
        If PrimaryStyleName(p.Style) <> BuiltInStylePrimaryName(wdStyleListNumber) Then selOk = False
        If Len(p.Range.ListFormat.ListString) = 0 Then selOk = False
        If p.Format.CharacterUnitLeftIndent <> 0 Then selOk = False
        If p.Format.CharacterUnitFirstLineIndent <> -2 Then selOk = False
    Next p

    TestCodeAndList = "ok|" & CStr(inlineOk) & "|" & CStr(blockOk) & "|" & _
        CStr(numOk) & "|" & CStr(bulOk) & "|" & CStr(selOk)
    Exit Function
EH:
    TestCodeAndList = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function
