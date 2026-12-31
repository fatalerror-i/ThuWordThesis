Attribute VB_Name = "modStructure"
Option Explicit

' ============================================================================
' 论文结构：章级分节、各级标题与附录标题样式、无编号章节与章节交叉引用
' ============================================================================

Public Sub InsertOtherSection(control As Object)
    Dim labels As Variant
    Dim i As Long
    Dim idx As Long
    Dim txt As String

    On Error GoTo EH
    If Not EnsureReady() Then Exit Sub

    labels = Array("摘　要", "Abstract", "目　录", "插图清单", "附表清单", _
                   "符号和缩略语说明", "参考文献", "致　谢", "声　明")
    If THU_UNDERGRADUATE Then
        ReDim Preserve labels(9)
        labels(9) = "在学期间参加课题的研究成果"
    Else
        ReDim Preserve labels(11)
        labels(9) = "个人简历、在学期间完成的相关学术成果"
        labels(10) = "指导教师（小组）评语"
        labels(11) = "答辩委员会决议书"
    End If
    ResetPicker
    For i = LBound(labels) To UBound(labels)
        AddPickerItem CStr(labels(i)), CStr(i)
    Next i
    If Not ShowPicker("插入论文其他章节", "选择要插入的章节：", False) Then Exit Sub
    If gPickerSelectedCount = 0 Then Exit Sub
    idx = gPickerSelected(0)
    txt = CStr(labels(idx))
    If THU_UNDERGRADUATE And idx <= 5 And idx <> 2 Then
        InsertSectionHeading "章标题（无编号、不进目录）", txt
    Else
        InsertSectionHeading "章标题（无编号）", txt
        If THU_UNDERGRADUATE And idx = 2 Then
            Selection.Paragraphs(1).OutlineLevel = wdOutlineLevelBodyText
        End If
    End If
    Exit Sub
EH:
    ReportError "插入其他章节", Err.Number, Err.Description
End Sub

' 是否为需要前置分节符（下一页）的章级标题样式。
Private Function IsChapterLevelStyleName(ByVal styleName As String) As Boolean
    Dim st As Style
    Dim primary As String
    On Error Resume Next
    Set st = ActiveDocument.Styles(styleName)
    On Error GoTo 0
    If st Is Nothing Then Exit Function
    primary = PrimaryStyleName(st)
    If IsBuiltInStyle(st, wdStyleHeading1) Or _
       primary = "附录标题" Or _
       primary = "章标题（无编号）" Or _
       primary = "章标题（无编号、不进目录）" Then
        IsChapterLevelStyleName = True
    End If
End Function

' 按章级样式配置新节的页码续接与研究生页眉 STYLEREF 域。
Public Sub ConfigureChapterSection(ByVal sec As Section, ByVal styleName As String)
    Dim st As Style
    Dim primary As String
    Dim prevSec As Section
    Dim hdr As HeaderFooter
    Dim hp As Paragraph
    Dim r As Range

    On Error Resume Next
    Set st = ActiveDocument.Styles(styleName)
    If st Is Nothing Then Exit Sub
    primary = PrimaryStyleName(st)

    ' 页码默认续接前节；仅当上一节为罗马数字且本节为编号章时切换阿拉伯数字从 1 起编。
    If sec.Index > 1 Then
        Set prevSec = ActiveDocument.Sections(sec.Index - 1)
        If IsBuiltInStyle(st, wdStyleHeading1) And _
           prevSec.Footers(wdHeaderFooterPrimary).PageNumbers.NumberStyle = wdPageNumberStyleUppercaseRoman Then
            sec.Footers(wdHeaderFooterPrimary).PageNumbers.NumberStyle = wdPageNumberStyleArabic
            sec.Footers(wdHeaderFooterPrimary).PageNumbers.RestartNumberingAtSection = True
            sec.Footers(wdHeaderFooterPrimary).PageNumbers.StartingNumber = 1
        Else
            sec.Footers(wdHeaderFooterPrimary).PageNumbers.RestartNumberingAtSection = False
        End If
    End If

    If THU_UNDERGRADUATE Then Exit Sub
    Set hdr = sec.Headers(wdHeaderFooterPrimary)
    hdr.LinkToPrevious = False
    hdr.Range.Text = ""
    Set hp = hdr.Range.Paragraphs(1)
    If primary = "章标题（无编号、不进目录）" Then
        hp.Style = ActiveDocument.Styles(wdStyleNormal)
        Exit Sub
    End If
    hp.Style = ActiveDocument.Styles(wdStyleHeader)
    Set r = hp.Range
    r.Collapse wdCollapseStart
    If IsBuiltInStyle(st, wdStyleHeading1) Then
        ActiveDocument.Fields.Add r, wdFieldEmpty, "STYLEREF 1 \n", False
        Set r = hp.Range
        If r.End > r.Start Then r.MoveEnd wdCharacter, -1
        r.Collapse wdCollapseEnd
        ActiveDocument.Fields.Add r, wdFieldEmpty, "STYLEREF 1", False
    ElseIf primary = "附录标题" Then
        ActiveDocument.Fields.Add r, wdFieldEmpty, "STYLEREF ""附录标题"" \n", False
        Set r = hp.Range
        If r.End > r.Start Then r.MoveEnd wdCharacter, -1
        r.Collapse wdCollapseEnd
        ActiveDocument.Fields.Add r, wdFieldEmpty, "STYLEREF ""附录标题""", False
    ElseIf primary = "章标题（无编号）" Then
        ActiveDocument.Fields.Add r, wdFieldEmpty, "STYLEREF ""章标题（无编号）""", False
    End If
    hdr.Range.Fields.Update
    On Error GoTo 0
End Sub

' 若章级标题段尚不在本节首段，则在其前自动插入下一页分节符，并保留段内书签。
Public Sub EnsureChapterSectionBefore(ByRef p As Paragraph, ByVal styleName As String)
    Dim sec As Section
    Dim oldStart As Long
    Dim bm As Bookmark
    Dim bmNames() As String
    Dim bmStarts() As Long
    Dim bmEnds() As Long
    Dim bmCount As Long
    Dim i As Long
    Dim breakRng As Range
    Dim breakPara As Paragraph

    If p.Range.Information(wdWithInTable) Then Exit Sub
    Set sec = p.Range.Sections(1)
    If p.Range.Start <= sec.Range.Start Then Exit Sub

    oldStart = p.Range.Start
    bmCount = 0
    For Each bm In p.Range.Bookmarks
        If bm.Range.StoryType = wdMainTextStory Then
            If bm.Range.Start >= p.Range.Start And bm.Range.Start < p.Range.End Then
                ReDim Preserve bmNames(0 To bmCount)
                ReDim Preserve bmStarts(0 To bmCount)
                ReDim Preserve bmEnds(0 To bmCount)
                bmNames(bmCount) = bm.Name
                bmStarts(bmCount) = bm.Range.Start
                bmEnds(bmCount) = bm.Range.End
                bmCount = bmCount + 1
            End If
        End If
    Next bm

    Set breakRng = ActiveDocument.Range(oldStart, oldStart)
    breakRng.InsertBreak Type:=wdSectionBreakNextPage
    ' 分节符段落可能继承原章标题样式，必须重置为“正文”，避免产生空白章标题污染目录与编号。
    Set breakPara = ActiveDocument.Range(oldStart, oldStart).Paragraphs(1)
    If breakPara.Range.Start = oldStart And Len(Replace(CleanText(breakPara.Range.Text), Chr$(12), "")) = 0 Then
        breakPara.Style = ActiveDocument.Styles(wdStyleNormal)
    End If
    Set p = ActiveDocument.Range(oldStart + 1, oldStart + 1).Paragraphs(1)

    For i = 0 To bmCount - 1
        ActiveDocument.Bookmarks.Add bmNames(i), _
            ActiveDocument.Range(bmStarts(i) + 1, bmEnds(i) + 1)
    Next i

    ConfigureChapterSection p.Range.Sections(1), styleName
    p.Range.Select
    Selection.Collapse wdCollapseStart
End Sub

' 插入分节符 + 指定标题样式段落，并选中占位文字（复用安全分节逻辑，不覆写已有文字或遗留标题分节段）。
Private Sub InsertSectionHeading(ByVal styleName As String, ByVal placeholder As String)
    Dim p As Paragraph
    Dim curP As Paragraph
    Dim ur As Object
    Dim prevUpdating As Boolean

    If Not StyleExists(styleName) Then
        MsgBox "模板中缺少样式：" & styleName, vbExclamation, "结构"
        Exit Sub
    End If

    prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Set ur = StartUndo("插入其他章节")
    gDirty = True
    On Error GoTo EH

    Set curP = GetSelectionParagraph()
    If Not curP Is Nothing Then
        If Len(CleanText(curP.Range.Text)) > 0 Then
            curP.Range.InsertParagraphAfter
            Set p = curP.Next
        Else
            Set p = curP
        End If
    Else
        Selection.TypeParagraph
        Set p = Selection.Paragraphs(1)
    End If

    p.Style = ActiveDocument.Styles(wdStyleNormal)
    p.Range.InsertBefore placeholder
    EnsureChapterSectionBefore p, styleName
    p.Style = ActiveDocument.Styles(styleName)
    ConfigureChapterSection p.Range.Sections(1), styleName
    p.Range.Select
    Selection.Collapse wdCollapseStart
    Selection.MoveEnd Unit:=wdCharacter, Count:=Len(placeholder)

    FinishUndo ur, True
    Application.ScreenUpdating = prevUpdating
    Exit Sub
EH:
    FinishUndo ur, False
    Application.ScreenUpdating = prevUpdating
    Err.Raise Err.Number, Err.Source, Err.Description
End Sub

Public Sub ApplyHeadingStyle(control As Object)
    ApplyHeadingStyleByName CStr(control.Tag)
End Sub

Public Function ApplyHeadingStyleByName(ByVal styleName As String) As Boolean
    Dim p As Paragraph
    Dim ur As Object
    Dim prevUpdating As Boolean

    prevUpdating = True
    On Error GoTo EH
    If Not EnsureReady() Then Exit Function
    If Len(styleName) = 0 Then Exit Function
    If Not StyleExists(styleName) Then
        MsgBox "模板中缺少样式：" & styleName, vbExclamation, "结构"
        Exit Function
    End If
    prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Set ur = StartUndo("设置标题格式")
    gDirty = True
    Set p = Selection.Paragraphs(1)
    If IsChapterLevelStyleName(styleName) Then
        EnsureChapterSectionBefore p, styleName
    End If
    p.Style = ActiveDocument.Styles(styleName)
    FinishUndo ur, True
    Application.ScreenUpdating = prevUpdating
    ApplyHeadingStyleByName = True
    Exit Function
EH:
    FinishUndo ur, False
    Application.ScreenUpdating = prevUpdating
    ReportError "设置标题格式", Err.Number, Err.Description
End Function

Public Sub InsertUnnumberedSubsection(control As Object)
    Dim p As Paragraph
    On Error GoTo EH
    If Not EnsureReady() Then Exit Sub
    Selection.TypeParagraph
    Set p = Selection.Paragraphs(1)
    p.Range.InsertBefore "章内无编号小节"
    p.Style = ActiveDocument.Styles(STYLE_UNNUM_SUBSECTION)
    p.Range.Select
    Selection.Collapse wdCollapseStart
    Selection.MoveEnd Unit:=wdCharacter, Count:=Len("章内无编号小节")
    Exit Sub
EH:
    ReportError "插入章内无编号小节", Err.Number, Err.Description
End Sub

' 测试入口：逐级设置标题样式
Public Function TestChapterReferenceItems() As String
    Dim p As Paragraph
    Dim n1 As Long, n2 As Long, n3 As Long, n4 As Long, na As Long
    Dim s1 As String, s2 As String, s3 As String, s4 As String

    On Error GoTo EH
    s1 = BuiltInStylePrimaryName(wdStyleHeading1)
    s2 = BuiltInStylePrimaryName(wdStyleHeading2)
    s3 = BuiltInStylePrimaryName(wdStyleHeading3)
    s4 = BuiltInStylePrimaryName(wdStyleHeading4)
    For Each p In ActiveDocument.Paragraphs
        Select Case PrimaryStyleName(p.Style)
            Case s1
                n1 = n1 + 1
            Case s2
                n2 = n2 + 1
            Case s3
                n3 = n3 + 1
            Case s4
                n4 = n4 + 1
            Case "附录标题"
                na = na + 1
        End Select
    Next p
    TestChapterReferenceItems = "ok|" & CStr(n1) & "|" & CStr(n2) & "|" & _
        CStr(n3) & "|" & CStr(n4) & "|" & CStr(na)
    Exit Function
EH:
    TestChapterReferenceItems = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function

Public Function TestChapterReferenceCode() As String
    TestChapterReferenceCode = "ok|" & ChapterReferenceFieldCode("THU_CH_0001") & _
        "|" & ChapterReferenceFieldCode("THU_CH_0002")
End Function

Public Function TestChapterReferenceSelection() As String
    Dim doc As Document
    Dim p As Paragraph
    Dim rng As Range
    Dim f As Field
    Dim firstIdx As Long
    Dim lastIdx As Long
    Dim i As Long
    Dim bmName As String
    Dim expected As String
    Dim currentText As String
    Dim resultText As String
    Dim h1Name As String

    On Error GoTo EH
    Set doc = ActiveDocument
    h1Name = BuiltInStylePrimaryName(wdStyleHeading1)

    For i = 1 To doc.Paragraphs.Count
        Set p = doc.Paragraphs(i)
        If PrimaryStyleName(p.Style) = h1Name Then
            If firstIdx = 0 Then firstIdx = i
            lastIdx = i
        End If
    Next i
    If firstIdx = 0 Then
        TestChapterReferenceSelection = "FAIL|no-heading"
        Exit Function
    End If

    Set p = ChapterParagraphAt(doc.Paragraphs(firstIdx).Range.Start)
    If PrimaryStyleName(p.Style) <> h1Name Then
        TestChapterReferenceSelection = "FAIL|resolve"
        Exit Function
    End If
    expected = GetHeadingListString(p)
    bmName = EnsureChapterBookmark(p)

    Set p = doc.Paragraphs(lastIdx)
    currentText = GetHeadingListString(p)

    Set rng = doc.Content
    rng.Collapse wdCollapseEnd
    rng.InsertAfter vbCr
    Set rng = doc.Content
    rng.Collapse wdCollapseEnd
    Set f = doc.Fields.Add(rng, wdFieldEmpty, ChapterReferenceFieldCode(bmName), False)
    f.Update
    resultText = CleanText(f.Result.Text)
    f.Delete

    TestChapterReferenceSelection = "ok|" & resultText & "|" & expected & "|" & _
        currentText & "|" & CStr(ActiveDocument.Bookmarks.Exists(bmName))
    Exit Function
EH:
    TestChapterReferenceSelection = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function

Public Function TestHeadingStyles() As String
    Dim names As Variant
    Dim i As Long
    Dim p As Paragraph
    Dim n As Long
    names = Array(BuiltInStylePrimaryName(wdStyleHeading1), _
                  BuiltInStylePrimaryName(wdStyleHeading2), _
                  BuiltInStylePrimaryName(wdStyleHeading3), _
                  BuiltInStylePrimaryName(wdStyleHeading4), _
                  "附录标题", "附录一级节标题", "附录二级节标题", "附录三级节标题")
    For i = LBound(names) To UBound(names)
        Set p = ActiveDocument.Paragraphs.Add
        p.Range.Select
        If Not ApplyHeadingStyleByName(CStr(names(i))) Then
            TestHeadingStyles = "FAIL|" & CStr(names(i))
            Exit Function
        End If
        Set p = Selection.Paragraphs(1)
        If PrimaryStyleName(p.Style) <> CStr(names(i)) Then
            TestHeadingStyles = "FAIL_STYLE|" & CStr(names(i)) & "|" & PrimaryStyleName(p.Style)
            Exit Function
        End If
        n = n + 1
    Next i
    TestHeadingStyles = "ok|" & CStr(n)
End Function

' 章节引用样式：标题 1-4 与附录标题（中英文 Word 均兼容）
Public Function IsChapterReferenceStyle(ByVal styleName As String) As Boolean
    If styleName = BuiltInStylePrimaryName(wdStyleHeading1) Or _
       styleName = BuiltInStylePrimaryName(wdStyleHeading2) Or _
       styleName = BuiltInStylePrimaryName(wdStyleHeading3) Or _
       styleName = BuiltInStylePrimaryName(wdStyleHeading4) Then
        IsChapterReferenceStyle = True
        Exit Function
    End If
    Select Case styleName
        Case "标题 1", "标题 2", "标题 3", "标题 4", _
             "Heading 1", "Heading 2", "Heading 3", "Heading 4", _
             "附录标题", "附录一级节标题", "附录二级节标题", "附录三级节标题"
            IsChapterReferenceStyle = True
    End Select
End Function

' 章节引用域：指向具体标题书签的 REF 编号域（与 Word 原生交叉引用同一机制）
Public Function ChapterReferenceFieldCode(ByVal bmName As String) As String
    ChapterReferenceFieldCode = "REF " & bmName & " \n \h"
End Function

' 取标题段落对应的书签；没有则新建，保证引用指向这一处标题而不是最近标题
Private Function EnsureChapterBookmark(p As Paragraph) As String
    Dim bm As Bookmark
    Dim r As Range
    Dim bmName As String

    For Each bm In p.Range.Bookmarks
        If Left$(bm.Name, Len(BM_CH_PREFIX)) = BM_CH_PREFIX Then
            If bm.Range.Start >= p.Range.Start And bm.Range.Start < p.Range.End Then
                EnsureChapterBookmark = bm.Name
                Exit Function
            End If
        End If
    Next bm

    bmName = GetUniqueBookmarkName(BM_CH_PREFIX)
    Set r = p.Range.Duplicate
    If r.End > r.Start Then r.MoveEnd wdCharacter, -1
    If r.Start >= r.End Then Set r = p.Range.Duplicate
    ActiveDocument.Bookmarks.Add bmName, r
    EnsureChapterBookmark = bmName
End Function

' 按标题段落的起始位置取回段落（picker 只保存段落起始位置）
Private Function ChapterParagraphAt(ByVal pos As Long) As Paragraph
    Dim p As Paragraph
    Set p = ActiveDocument.Range(pos, pos).Paragraphs(1)
    If p.Range.Start <> pos Then
        Set p = ActiveDocument.Range(pos, pos + 1).Paragraphs(1)
    End If
    Set ChapterParagraphAt = p
End Function

' 按样式定向收集全部可引用章节标题并按文档位置排序（避免长文档逐段遍历全文）。
Public Function CollectChapterReferenceParagraphs(ByVal doc As Document, _
                                                  ByRef outArr() As Paragraph) As Long
    Dim col As Collection
    Dim styleKeys As Variant
    Dim i As Long

    Set col = New Collection
    styleKeys = Array(wdStyleHeading1, wdStyleHeading2, wdStyleHeading3, wdStyleHeading4, _
                      "附录标题", "附录一级节标题", "附录二级节标题", "附录三级节标题")
    For i = LBound(styleKeys) To UBound(styleKeys)
        CollectStyleParagraphs doc, styleKeys(i), col
    Next i
    CollectChapterReferenceParagraphs = CollectionToSortedParagraphs(col, outArr)
End Function

' 引用章节：列出现有标题，选中后插入指向该标题书签的 REF 编号域
Public Sub InsertChapterReference(control As IRibbonControl)
    Dim p As Paragraph
    Dim headings() As Paragraph
    Dim nHeadings As Long
    Dim i As Long
    Dim code As String
    Dim key As String
    Dim pos As Long
    Dim idx As Long
    Dim first As Boolean
    Dim bmNames() As String
    Dim prevUpdating As Boolean

    prevUpdating = True
    On Error GoTo EH
    If Not EnsureReady() Then Exit Sub

    prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    ResetPicker
    nHeadings = CollectChapterReferenceParagraphs(ActiveDocument, headings)
    For i = 1 To nHeadings
        Set p = headings(i)
        AddPickerItem GetHeadingListString(p) & "　" & CleanText(p.Range.Text), CStr(p.Range.Start)
    Next i
    Application.ScreenUpdating = prevUpdating

    If PickerItemCount() = 0 Then
        MsgBox "没有找到章节标题。", vbInformation, "引用章节"
        Exit Sub
    End If
    If Not ShowPicker("引用章节", "选择要引用的章节（可多选）：") Then Exit Sub

    ' 先给选中的标题建好书签，再统一插域，避免插入过程中段落位置变化
    ReDim bmNames(0 To gPickerSelectedCount - 1)
    For idx = 0 To gPickerSelectedCount - 1
        key = gPickerItems(gPickerSelected(idx)).Key
        pos = CLng(key)
        Set p = ChapterParagraphAt(pos)
        bmNames(idx) = EnsureChapterBookmark(p)
    Next idx

    first = True
    For idx = 0 To gPickerSelectedCount - 1
        If Not first Then Selection.TypeText "、"
        code = ChapterReferenceFieldCode(bmNames(idx))
        Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, _
                             Text:=code, PreserveFormatting:=False
        Selection.Collapse wdCollapseEnd
        first = False
    Next idx
    Exit Sub
EH:
    Application.ScreenUpdating = prevUpdating
    ReportError "引用章节", Err.Number, Err.Description
End Sub

' 测试入口：附录各级标题编号
Public Function TestAppendixNumbering() As String
    Dim names As Variant
    Dim i As Long
    Dim p As Paragraph
    Dim s As String

    On Error GoTo EH
    names = Array("附录标题", "附录一级节标题", "附录二级节标题", "附录三级节标题")
    For i = LBound(names) To UBound(names)
        Set p = ActiveDocument.Paragraphs.Add
        p.Range.Select
        If Not ApplyHeadingStyleByName(CStr(names(i))) Then
            TestAppendixNumbering = "FAIL_STYLE|" & CStr(names(i))
            Exit Function
        End If
        Set p = Selection.Paragraphs(1)
        s = s & CStr(names(i)) & "=" & p.Range.ListFormat.ListString & ";"
    Next i
    TestAppendixNumbering = "ok|" & s
    Exit Function
EH:
    TestAppendixNumbering = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function
