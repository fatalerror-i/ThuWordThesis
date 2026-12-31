Attribute VB_Name = "modCheck"
Option Explicit

' ============================================================================
' 论文检查：只读核对正文与附录中的题注、交叉引用和格式规范。
'   1) 图片是否有对应图注 / 子图题注；2) 表格是否有对应表注；
'   3) 题注编号是否以域格式存在，图表题注是否可被引用；
'   4) 交叉引用与文献引用的目标是否存在；
'   5) 页面与断字、章级分节、标题前导空格/手写编号、非三线表、图片/公式/脚注样式偏差。
' 性能：文档级集合各枚举一次，段落只遍历一次且只读三个属性，关联在内存数组内完成。
' ============================================================================

Public Const CHECK_TITLE As String = "论文检查"

Public Sub RunTemplateCheck(control As IRibbonControl)
    Dim issues As Collection
    Dim notes As Collection

    On Error GoTo EH
    If Documents.Count = 0 Then
        MsgBox "请先打开一篇论文文档。", vbInformation, CHECK_TITLE
        Exit Sub
    End If
    Set issues = New Collection
    Set notes = New Collection
    RunCheckCore issues, notes
    ShowReport issues, notes
    Exit Sub
EH:
    MsgBox "检查未完成。" & vbCrLf & Err.Description, vbExclamation, CHECK_TITLE
End Sub

' ---------------------------------------------------------------------------
' 检查主流程：阶段 0 建索引，阶段 1 单次段落遍历，阶段 2 纯内存关联
' ---------------------------------------------------------------------------

Private Sub RunCheckCore(ByRef issues As Collection, ByRef notes As Collection)
    Dim doc As Document
    Dim n As Long
    Dim i As Long
    Dim j As Long
    Dim p As Paragraph
    Dim f As Field
    Dim bm As Bookmark
    Dim sh As Shape
    Dim ils As InlineShape
    Dim prop As DocumentProperty
    Dim code As String
    Dim seqId As String
    Dim pos As Long
    Dim bodyIdx As Long
    Dim bodyStart As Long
    Dim starts() As Long
    Dim styles() As String
    Dim texts() As String
    Dim seqOk() As Boolean
    Dim hasImage() As Boolean
    Dim bmAt() As String
    Dim bmExists As Object
    Dim bmCaption As Object
    Dim refTargets As Object
    Dim propExists As Object
    Dim refList As Collection
    Dim propList As Collection
    Dim h1Name As String
    Dim prevUpdating As Boolean

    prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error GoTo Cleanup
    Set doc = ActiveDocument
    Set bmExists = CreateObject("Scripting.Dictionary")
    Set bmCaption = CreateObject("Scripting.Dictionary")
    Set refTargets = CreateObject("Scripting.Dictionary")
    Set propExists = CreateObject("Scripting.Dictionary")
    Set refList = New Collection
    Set propList = New Collection
    h1Name = BuiltInStylePrimaryName(wdStyleHeading1)

    n = doc.Paragraphs.Count
    If n = 0 Then Exit Sub
    ReDim starts(1 To n)
    ReDim styles(1 To n)
    ReDim texts(1 To n)
    ReDim seqOk(1 To n)
    ReDim hasImage(1 To n)
    ReDim bmAt(1 To n)

    i = 0
    For Each p In doc.Paragraphs
        i = i + 1
        starts(i) = p.Range.Start
        styles(i) = PrimaryStyleName(p.Style)
        texts(i) = CleanText(p.Range.Text)
    Next p

    ' 正文 / 附录起点：首个「标题 1」章标题。它位于封面、目录与名单页之后，
    ' 又早于第一章内任何题注或图片；若以题注自身当分界，用户改写或删除
    ' 早期题注会令分界后移，使前面的表格与图片漏检。
    ' 找不到章标题时回退到首个题注/图片段，仍找不到才从全文第一段开始。
    bodyIdx = 0
    For i = 1 To n
        If styles(i) = h1Name Or styles(i) = "标题 1" Or styles(i) = "Heading 1" Then
            bodyIdx = i
            Exit For
        End If
    Next i
    If bodyIdx = 0 Then
        For i = 1 To n
            If IsCaptionStyle(styles(i)) Or styles(i) = STYLE_IMAGE _
               Or styles(i) = STYLE_SUBFIG_CAPTION Then
                bodyIdx = i
                Exit For
            End If
        Next i
    End If
    If bodyIdx = 0 Then bodyIdx = 1
    bodyStart = starts(bodyIdx)

    For Each f In doc.Fields
        If f.Code.StoryType = wdMainTextStory Then
            code = Trim$(f.Code.Text)
            pos = f.Code.Start
            j = ParaIndexAt(starts, n, pos)
            If Left$(UCase$(code), 4) = "SEQ " Then
                If j >= 1 And j <= n Then
                    seqId = FieldArgument(code)
                    If styles(j) = STYLE_SUBFIG_CAPTION Then
                        If seqId = "子图" Then seqOk(j) = True
                    ElseIf seqId = "图" Or seqId = "附录图" Or seqId = "表" Or seqId = "附录表" Then
                        seqOk(j) = True
                    End If
                End If
            ElseIf Left$(UCase$(code), 4) = "REF " Then
                refList.Add Array(FieldArgument(UCase$(code)), f.Result.Text)
                If j >= 1 And j <= n Then
                    If IsTabCaptionStyle(styles(j)) And IsContinuedTableCaption(texts(j)) Then
                        seqOk(j) = True
                    End If
                End If
            ElseIf Left$(UCase$(code), 11) = "DOCPROPERTY" And Len(CitationFieldIds(code)) = 0 Then
                propList.Add FieldArgument(UCase$(code))
            End If
        End If
    Next f
    ' 脚注中的 REF 交叉引用也纳入核对，避免漏检脚注里的失效引用。
    On Error Resume Next
    If doc.Footnotes.Count > 0 Then
        For Each f In doc.StoryRanges(wdFootnotesStory).Fields
            code = Trim$(f.Code.Text)
            If Left$(UCase$(code), 4) = "REF " Then
                refList.Add Array(FieldArgument(UCase$(code)), f.Result.Text)
            End If
        Next f
    End If
    On Error GoTo 0

    For Each bm In doc.Bookmarks
        If bm.Range.StoryType = wdMainTextStory Then
            bmExists(UCase$(bm.Name)) = True
            If Left$(bm.Name, Len(BM_FIG_PREFIX)) = BM_FIG_PREFIX _
               Or Left$(bm.Name, Len(BM_TAB_PREFIX)) = BM_TAB_PREFIX Then
                j = ParaIndexAt(starts, n, bm.Range.Start)
                If j >= 1 And j <= n Then
                    bmAt(j) = bm.Name
                    If Len(texts(j)) > 0 Then bmCaption(UCase$(bm.Name)) = Left$(texts(j), 36)
                End If
            End If
        End If
    Next bm

    On Error Resume Next
    For Each prop In doc.CustomDocumentProperties
        propExists(UCase$(prop.Name)) = True
    Next prop
    On Error GoTo 0

    For Each sh In doc.Shapes
        If sh.Anchor.StoryType = wdMainTextStory And sh.Anchor.Start >= bodyStart Then
            j = ParaIndexAt(starts, n, sh.Anchor.Start)
            If j >= 1 And j <= n Then hasImage(j) = True
        End If
    Next sh
    For Each ils In doc.InlineShapes
        If ils.Range.StoryType = wdMainTextStory And ils.Range.Start >= bodyStart Then
            j = ParaIndexAt(starts, n, ils.Range.Start)
            If j >= 1 And j <= n Then hasImage(j) = True
        End If
    Next ils

    CheckImages issues, n, styles, hasImage, bodyIdx
    CheckTables issues, doc, n, starts, styles, bodyStart
    CheckCaptionFields issues, n, styles, texts, seqOk, bmAt
    CheckReferences issues, doc, refList, propList, bmExists, refTargets, propExists
    CheckCitationTargets issues, doc
    CheckFormatting issues, doc, n, starts, styles, texts, hasImage, bodyIdx, bodyStart
    CheckUnreferenced notes, bmExists, refTargets, bmCaption
Cleanup:
    Application.ScreenUpdating = prevUpdating
End Sub

Private Sub CheckCitationTargets(ByRef issues As Collection, ByVal doc As Document)
    Dim f As Field
    Dim id As Variant
    Dim target As String
    Dim listCache As Object
    Dim validCache As Object

    Set listCache = CreateObject("Scripting.Dictionary")
    Set validCache = CreateObject("Scripting.Dictionary")
    For Each f In CitationFields(doc)
        For Each id In Split(CitationFieldIds(f.Code.Text), ";")
            target = Trim$(CStr(id))
            If Not CitationTargetExists(doc, target, listCache, validCache) Then
                AddIssue issues, "引用", "文献引用的条目已删除或不再是参考文献条目（ID " & target & "）。"
            End If
        Next id
    Next f
End Sub

' ---------------------------------------------------------------------------
' 两类题注配对：图片 -> 图注/子图注链，表格 -> 表注
' ---------------------------------------------------------------------------

Private Sub CheckImages(ByRef issues As Collection, ByVal n As Long, _
                        ByRef styles() As String, ByRef hasImage() As Boolean, _
                        ByVal bodyIdx As Long)
    Dim i As Long
    Dim j As Long
    Dim imgCount As Long
    Dim hasCaption As Boolean

    i = bodyIdx
    Do While i <= n
        If hasImage(i) Or styles(i) = STYLE_IMAGE Then
            imgCount = 0
            j = i
            Do While j <= n
                If hasImage(j) Or styles(j) = STYLE_IMAGE Then
                    imgCount = imgCount + 1
                    j = j + 1
                ElseIf styles(j) = STYLE_SUBFIG_CAPTION Then
                    j = j + 1
                Else
                    Exit Do
                End If
            Loop
            hasCaption = False
            If j <= n Then hasCaption = IsFigCaptionStyle(styles(j))
            If hasCaption Then
                i = j + 1
            Else
                AddIssue issues, "图注", CStr(imgCount) & " 张图片缺少图注：第 " & CStr(i) & " 段附近"
                i = j
            End If
        Else
            i = i + 1
        End If
    Loop
End Sub

' 用于并排子图排版的无框线图片容器表不要求表注。
' 先判边框再判图片，正常三线表在首行即短路，不访问 ShapeRange。
Public Function IsImageContainerTable(ByVal t As Table) As Boolean
    On Error GoTo Done
    If t.Borders(wdBorderTop).LineStyle <> wdLineStyleNone Then Exit Function
    If t.Borders(wdBorderBottom).LineStyle <> wdLineStyleNone Then Exit Function
    If t.Range.InlineShapes.Count > 0 Or t.Range.ShapeRange.Count > 0 Then
        IsImageContainerTable = True
    End If
Done:
End Function

Private Sub CheckTables(ByRef issues As Collection, ByVal doc As Document, ByVal n As Long, _
                        ByRef starts() As Long, ByRef styles() As String, _
                        ByVal bodyStart As Long)
    Dim t As Table
    Dim j As Long
    Dim cap As Long
    Dim hasCaption As Boolean

    For Each t In doc.Tables
        If t.Range.Start >= bodyStart And t.Range.StoryType = wdMainTextStory Then
            If Not IsImageContainerTable(t) Then
                j = ParaIndexAt(starts, n, t.Range.Start)
                cap = j - 1
                hasCaption = False
                If cap >= 1 Then hasCaption = IsTabCaptionStyle(styles(cap))
                If Not hasCaption Then
                    AddIssue issues, "表注", "表格缺少对应表注：第 " & CStr(j) & " 段"
                End If
            End If
        End If
    Next t
End Sub

Private Sub CheckCaptionFields(ByRef issues As Collection, ByVal n As Long, _
                               ByRef styles() As String, ByRef texts() As String, _
                               ByRef seqOk() As Boolean, ByRef bmAt() As String)
    Dim i As Long
    Dim category As String
    For i = 1 To n
        If styles(i) = STYLE_SUBFIG_CAPTION Then
            If Not seqOk(i) Then
                AddIssue issues, "图注", "子图注缺少编号域：第 " & CStr(i) & " 段"
            End If
        ElseIf IsCaptionStyle(styles(i)) Then
            category = "图注"
            If IsTabCaptionStyle(styles(i)) Then category = "表注"
            If Not seqOk(i) Then
                AddIssue issues, category, category & "编号缺少域：第 " & CStr(i) & " 段"
            End If
            If Not IsContinuedTableCaption(texts(i)) And Len(bmAt(i)) = 0 Then
                AddIssue issues, category, "缺少可引用的书签：第 " & CStr(i) & " 段 " & Left$(texts(i), 24)
            End If
        End If
    Next i
End Sub

' ---------------------------------------------------------------------------
' 引用目标是否存在，以及图表题注是否未被引用（后者只是提示）
' ---------------------------------------------------------------------------

Private Sub CheckReferences(ByRef issues As Collection, ByVal doc As Document, ByRef refList As Collection, _
                            ByRef propList As Collection, ByRef bmExists As Object, _
                            ByRef refTargets As Object, ByRef propExists As Object)
    Dim v As Variant
    Dim bmName As String
    Dim resultText As String
    Dim propName As String

    For Each v In refList
        bmName = CStr(v(0))
        resultText = CStr(v(1))
        If Len(bmName) = 0 Then
            AddIssue issues, "引用", "REF 域缺少书签名。"
        Else
            refTargets(UCase$(bmName)) = True
            If Not bmExists.Exists(UCase$(bmName)) Then
                AddIssue issues, "引用", "REF 指向的书签不存在：" & bmName
            ElseIf InStr(1, resultText, "错误", vbBinaryCompare) > 0 Or _
                   InStr(1, resultText, "Error!", vbTextCompare) > 0 Then
                AddIssue issues, "引用", "REF 域显示错误：" & bmName
            End If
        End If
    Next v

    For Each v In propList
        propName = CStr(v)
        If Len(propName) > 0 Then
            If Not propExists.Exists(propName) Then
                If Not BuiltInPropertyExists(doc, propName) Then
                    AddIssue issues, "引用", "DOCPROPERTY 指向的属性不存在：" & propName
                End If
            End If
        End If
    Next v
End Sub

' 判断某节是否为封面节（中文封面/英文封面），用于页面规范检查跳过封面并覆盖摘要至后置各节。
Private Function IsCoverSection(ByVal s As Section) As Boolean
    Dim st As String
    On Error GoTo Done
    If s.Range.Paragraphs.Count > 0 Then
        st = PrimaryStyleName(s.Range.Paragraphs(1).Style)
        If Left$(st, 2) = "封面" Or Left$(st, 4) = "英文封面" Then
            IsCoverSection = True
            Exit Function
        End If
    End If
    If s.Range.Tables.Count > 0 Then
        st = PrimaryStyleName(s.Range.Tables(1).Range.Paragraphs(1).Style)
        If Left$(st, 2) = "封面" Or Left$(st, 4) = "英文封面" Then
            IsCoverSection = True
            Exit Function
        End If
    End If
Done:
End Function

' 返回首个适用标准页面规范（A4、四边距3.0cm、无网格）的节序号：跳过封面/英文封面，覆盖名单、授权、摘要、目录、正文与附录。
Public Function DetectStandardPageSectionIndex(ByVal doc As Document) As Long
    Dim i As Long
    For i = 1 To doc.Sections.Count
        If Not IsCoverSection(doc.Sections(i)) Then
            DetectStandardPageSectionIndex = i
            Exit Function
        End If
    Next i
    DetectStandardPageSectionIndex = doc.Sections.Count
End Function

' 判断表格是否存在非三线表的直接框线（左/右/内竖出现可见线型，或 3 行及以上表格出现通栏内横线）。
' 注：2 行三线表唯一的水平内线即表头下 1 pt 线，其 wdBorderHorizontal 为单线属正常现象。
Public Function TableHasDirectNonThreeLineBorders(ByVal t As Table) As Boolean
    Dim ids As Variant
    Dim i As Long
    Dim ls As Long

    ids = Array(wdBorderLeft, wdBorderRight, wdBorderVertical)
    On Error Resume Next
    For i = LBound(ids) To UBound(ids)
        ls = t.Borders(CLng(ids(i))).LineStyle
        If ls > 0 And ls <> wdUndefined Then
            TableHasDirectNonThreeLineBorders = True
            Exit Function
        End If
    Next i
    If t.Rows.Count >= 3 Then
        ls = t.Borders(wdBorderHorizontal).LineStyle
        If ls > 0 And ls <> wdUndefined Then TableHasDirectNonThreeLineBorders = True
    End If
    On Error GoTo 0
End Function

' 检查表格全部单元格首段是否套用“表格文字”样式；返回首个偏离样式名。
Public Function TableHasNonStandardCellStyle(ByVal t As Table, Optional ByRef sampleStyle As String = "") As Boolean
    Dim c As Cell
    Dim st As String

    On Error Resume Next
    For Each c In t.Range.Cells
        st = PrimaryStyleName(c.Range.Paragraphs(1).Style)
        If st <> "表格文字" Then
            sampleStyle = st
            TableHasNonStandardCellStyle = True
            Exit Function
        End If
    Next c
    On Error GoTo 0
End Function

' ---------------------------------------------------------------------------
' 格式规范诊断（只读，明确指出当前样式/设置与规范样式/设置的差异）
' ---------------------------------------------------------------------------

Private Sub CheckFormatting(ByRef issues As Collection, ByVal doc As Document, ByVal n As Long, _
                            ByRef starts() As Long, ByRef styles() As String, _
                            ByRef texts() As String, ByRef hasImage() As Boolean, _
                            ByVal bodyIdx As Long, ByVal bodyStart As Long)
    Dim stdSecIdx As Long
    Dim s As Section
    Dim ps As PageSetup
    Dim secStarts() As Long
    Dim secCount As Long
    Dim i As Long
    Dim j As Long
    Dim h1Name As String, h2Name As String, h3Name As String, h4Name As String
    Dim fnStyleName As String
    Dim st As String
    Dim rawText As String
    Dim p As Paragraph
    Dim t As Table
    Dim om As Object
    Dim fn As Footnote
    Dim inlineBad As Long
    Dim inlineSampleFont As String
    Dim diffs As String
    Dim curTblStyle As String
    Dim badCellStyle As String
    Dim ch2 As String

    On Error Resume Next
    If Not doc.AutoHyphenation Then
        AddIssue issues, "格式", "文档自动断字当前为「关闭」→ 规范：开启自动断字（连续上限 2、全大写不拆）。"
    Else
        If doc.HyphenateCaps Then
            AddIssue issues, "格式", "全大写单词断字当前为「开启」→ 规范：关闭全大写单词断字。"
        End If
        If doc.ConsecutiveHyphensLimit <> 2 Then
            AddIssue issues, "格式", "连续断字行上限当前为 " & CStr(doc.ConsecutiveHyphensLimit) & " → 规范：2。"
        End If
    End If

    stdSecIdx = DetectStandardPageSectionIndex(doc)
    secCount = doc.Sections.Count
    ReDim secStarts(1 To secCount)
    For i = 1 To secCount
        Set s = doc.Sections(i)
        secStarts(i) = s.Range.Start
        If i >= stdSecIdx Then
            Set ps = s.PageSetup
            diffs = ""
            If ps.LayoutMode <> wdLayoutModeDefault Then diffs = diffs & "文档网格已开启、"
            If Abs(ps.PageWidth - CentimetersToPoints(21)) > 2 Or _
               Abs(ps.PageHeight - CentimetersToPoints(29.7)) > 2 Then diffs = diffs & "纸张非A4、"
            If Abs(ps.TopMargin - CentimetersToPoints(3)) > 2 Or _
               Abs(ps.BottomMargin - CentimetersToPoints(3)) > 2 Or _
               Abs(ps.LeftMargin - CentimetersToPoints(3)) > 2 Or _
               Abs(ps.RightMargin - CentimetersToPoints(3)) > 2 Then diffs = diffs & "页边距非3.0cm、"
            If Abs(ps.HeaderDistance - CentimetersToPoints(2.2)) > 2 Then diffs = diffs & "页眉距边界非2.2cm、"
            If Abs(ps.FooterDistance - CentimetersToPoints(1.5)) > 2 Then diffs = diffs & "页脚距边界非1.5cm、"
            If ps.Gutter > 1 Then diffs = diffs & "装订线非0、"
            If Len(diffs) > 0 Then
                AddIssue issues, "格式", "第 " & CStr(i) & " 节当前：" & Left$(diffs, Len(diffs) - 1) & _
                    " → 规范：A4、四边距 3.0 cm、页眉 2.2 cm / 页脚 1.5 cm、无网格。"
            End If
        End If
    Next i

    h1Name = BuiltInStylePrimaryName(wdStyleHeading1)
    h2Name = BuiltInStylePrimaryName(wdStyleHeading2)
    h3Name = BuiltInStylePrimaryName(wdStyleHeading3)
    h4Name = BuiltInStylePrimaryName(wdStyleHeading4)

    For i = bodyIdx To n
        st = styles(i)
        If st = h1Name Or st = "附录标题" Or st = "章标题（无编号）" Or st = "章标题（无编号、不进目录）" Then
            If Len(Replace(texts(i), Chr$(12), "")) > 0 And Not IsSectionStartPos(secStarts, secCount, starts(i)) Then
                AddIssue issues, "格式", "第 " & CStr(i) & " 段「" & Left$(texts(i), 20) & _
                    "」当前未位于分节开头 → 规范：章级标题前插入“分节符（下一页）”。"
            End If
        End If
        If st = h1Name Or st = h2Name Or st = h3Name Or st = h4Name Or _
           st = "附录标题" Or st = "附录一级节标题" Or st = "附录二级节标题" Or st = "附录三级节标题" Then
            Set p = doc.Range(starts(i), starts(i)).Paragraphs(1)
            rawText = Replace(Replace(p.Range.Text, Chr$(13), ""), Chr$(7), "")
            If Len(rawText) > 0 Then
                If Left$(rawText, 1) = " " Or Left$(rawText, 1) = ChrW(&H3000) Or Left$(rawText, 1) = vbTab Then
                    AddIssue issues, "格式", "第 " & CStr(i) & " 段标题「" & Left$(texts(i), 18) & _
                        "」当前含前导空格 → 规范：编号自带全角空格，标题文字不加前导空格。"
                ElseIf HasSuspectedManualHeadingNumber(st, h1Name, texts(i)) Then
                    AddIssue issues, "格式", "第 " & CStr(i) & " 段标题「" & Left$(texts(i), 20) & _
                        "」疑似含手写重复编号 → 规范：由标题样式自动生成编号，文字中不手写章/节号。"
                End If
            End If
        End If
        If hasImage(i) And st <> STYLE_IMAGE Then
            If Len(texts(i)) = 0 Or texts(i) = "/" Then
                Set p = doc.Range(starts(i), starts(i)).Paragraphs(1)
                If Not p.Range.Information(wdWithInTable) Then
                    AddIssue issues, "格式", "第 " & CStr(i) & " 段图片当前样式「" & st & _
                        "」→ 规范样式「图片」（居中、无首行缩进、与下段同页）。"
                End If
            End If
        End If
    Next i

    For Each t In doc.Tables
        If t.Range.Start >= bodyStart And t.Range.StoryType = wdMainTextStory Then
            If Not IsImageContainerTable(t) Then
                j = ParaIndexAt(starts, n, t.Range.Start)
                curTblStyle = PrimaryStyleName(t.Style)
                diffs = ""
                If curTblStyle <> "三线表" Then diffs = diffs & "样式「" & curTblStyle & "」、"
                If TableHasDirectNonThreeLineBorders(t) Then diffs = diffs & "含非三线直接框线、"
                If t.Rows.Count > 1 And Not t.Rows(1).HeadingFormat Then diffs = diffs & "未设跨页重复表头、"
                If t.Rows.AllowBreakAcrossPages <> 0 Then diffs = diffs & "允许跨页断行、"
                badCellStyle = ""
                If TableHasNonStandardCellStyle(t, badCellStyle) Then
                    diffs = diffs & "单元格当前「" & badCellStyle & "」、"
                End If
                If Len(diffs) > 0 Then
                    AddIssue issues, "格式", "第 " & CStr(j) & " 段表格当前：" & Left$(diffs, Len(diffs) - 1) & _
                        " → 规范：样式「三线表」+ 单元格「表格文字」+ 重复表头且禁跨页断行。"
                End If
            End If
        End If
    Next t

    inlineBad = 0
    For Each om In doc.OMaths
        If om.Range.Start >= bodyStart Then
            Set p = om.Range.Paragraphs(1)
            st = PrimaryStyleName(p.Style)
            If om.Type = wdOMathDisplay Then
                If st <> STYLE_FORMULA Then
                    j = ParaIndexAt(starts, n, p.Range.Start)
                    AddIssue issues, "格式", "第 " & CStr(j) & " 段行间公式当前样式「" & st & _
                        "」→ 规范样式「公式」（居中、段前后 6 pt、最小值行距 20 pt）。"
                End If
            ElseIf st <> STYLE_FORMULA Then
                If PrimaryStyleName(om.Range.Style) <> STYLE_INLINE_FORMULA And _
                   LCase$(om.Range.Font.Name) <> "xits math" Then
                    inlineBad = inlineBad + 1
                    If Len(inlineSampleFont) = 0 Then inlineSampleFont = om.Range.Font.Name
                End If
            End If
        End If
    Next om
    If inlineBad > 0 Then
        If Len(inlineSampleFont) = 0 Then inlineSampleFont = "默认公式字体"
        AddIssue issues, "格式", CStr(inlineBad) & " 处行内公式当前字体「" & inlineSampleFont & _
            "」→ 规范样式「行内公式」（XITS Math 12 pt）。"
    End If

    fnStyleName = BuiltInStylePrimaryName(wdStyleFootnoteText)
    For Each fn In doc.Footnotes
        Set p = fn.Range.Paragraphs(1)
        diffs = ""
        If Not fn.Reference.Font.Superscript Then diffs = diffs & "正文标记非上标、"
        If PrimaryStyleName(p.Style) <> fnStyleName Then diffs = diffs & "当前样式「" & PrimaryStyleName(p.Style) & "」、"
        ch2 = ""
        If Len(p.Range.Text) > 1 Then ch2 = Mid$(p.Range.Text, 2, 1)
        If ch2 <> ChrW(&H2002) Then diffs = diffs & "编号后缺半宽空格、"
        If Len(diffs) > 0 Then
            AddIssue issues, "格式", "脚注 #" & CStr(fn.Index) & " 当前：" & Left$(diffs, Len(diffs) - 1) & _
                " → 规范：正文上标、样式「脚注文本」+ 半宽空格。"
        End If
    Next fn
    On Error GoTo 0
End Sub

Private Function IsSectionStartPos(ByRef secStarts() As Long, ByVal secCount As Long, ByVal pos As Long) As Boolean
    Dim i As Long
    For i = 1 To secCount
        If secStarts(i) = pos Then
            IsSectionStartPos = True
            Exit Function
        ElseIf secStarts(i) > pos Then
            Exit Function
        End If
    Next i
End Function

Public Function HasSuspectedManualHeadingNumber(ByVal st As String, ByVal h1Name As String, ByVal txt As String) As Boolean
    If Len(txt) < 3 Then Exit Function
    If st = h1Name Then
        If Left$(txt, 1) = "第" And InStr(1, Left$(txt, 6), "章") > 0 Then HasSuspectedManualHeadingNumber = True
    ElseIf st = "附录标题" Then
        If Left$(txt, 2) = "附录" Then HasSuspectedManualHeadingNumber = True
    Else
        If txt Like "[0-9].[0-9]*" Or txt Like "[0-9][0-9].[0-9]*" Or txt Like "[A-Z].[0-9]*" Then
            HasSuspectedManualHeadingNumber = True
        End If
    End If
End Function

Private Sub CheckUnreferenced(ByRef notes As Collection, ByRef bmExists As Object, _
                              ByRef refTargets As Object, ByRef bmCaption As Object)
    Dim k As Variant
    Dim bmName As String
    Dim label As String
    For Each k In bmExists.Keys
        bmName = CStr(k)
        If Left$(bmName, Len(BM_FIG_PREFIX)) = BM_FIG_PREFIX _
           Or Left$(bmName, Len(BM_TAB_PREFIX)) = BM_TAB_PREFIX Then
            If Not refTargets.Exists(bmName) Then
                label = bmName
                If bmCaption.Exists(bmName) Then label = label & "（" & CStr(bmCaption(bmName)) & "）"
                notes.Add "图表题注未被引用：" & label
            End If
        End If
    Next k
End Sub

' ---------------------------------------------------------------------------
' 小工具
' ---------------------------------------------------------------------------

Private Function IsCaptionStyle(ByVal s As String) As Boolean
    IsCaptionStyle = (s = STYLE_FIG_CAPTION Or s = STYLE_APP_FIG_CAPTION _
                      Or s = STYLE_TAB_CAPTION Or s = STYLE_APP_TAB_CAPTION)
End Function

Private Function IsFigCaptionStyle(ByVal s As String) As Boolean
    IsFigCaptionStyle = (s = STYLE_FIG_CAPTION Or s = STYLE_APP_FIG_CAPTION)
End Function

Private Function IsTabCaptionStyle(ByVal s As String) As Boolean
    IsTabCaptionStyle = (s = STYLE_TAB_CAPTION Or s = STYLE_APP_TAB_CAPTION)
End Function

' 二分查找最后一个 Start <= pos 的段落序号；pos 落在正文之前时返回 0。
Private Function ParaIndexAt(ByRef starts() As Long, ByVal n As Long, ByVal pos As Long) As Long
    Dim lo As Long
    Dim hi As Long
    Dim mid As Long
    lo = 1
    hi = n
    Do While lo <= hi
        mid = (lo + hi) \ 2
        If starts(mid) <= pos Then
            ParaIndexAt = mid
            lo = mid + 1
        Else
            hi = mid - 1
        End If
    Loop
End Function

Private Function FieldArgument(ByVal code As String) As String
    Dim arg As String
    Dim stopAt As Long
    code = Replace(Replace(code, vbTab, " "), vbCr, "")
    stopAt = InStr(code, " ")
    If stopAt = 0 Then Exit Function
    arg = LTrim$(Mid$(code, stopAt + 1))
    If Left$(arg, 1) = Chr$(34) Then
        arg = Mid$(arg, 2)
        stopAt = InStr(arg, Chr$(34))
    Else
        stopAt = InStr(arg, " ")
    End If
    If stopAt > 0 Then arg = Left$(arg, stopAt - 1)
    FieldArgument = arg
End Function

Private Function BuiltInPropertyExists(ByVal doc As Document, ByVal name As String) As Boolean
    Dim prop As DocumentProperty
    ' Word 会在枚举内置属性时初始化部分文档属性。只查看域实际用到的名称。
    On Error Resume Next
    Set prop = doc.BuiltInDocumentProperties(name)
    BuiltInPropertyExists = Not (prop Is Nothing)
End Function

Private Sub AddIssue(ByRef issues As Collection, ByVal category As String, ByVal msg As String)
    issues.Add "[" & category & "] " & msg
End Sub

' ---------------------------------------------------------------------------
' 分组报告：硬错误单列，未引用的图表题注只作提示，不计为错误
' ---------------------------------------------------------------------------

Private Sub ShowReport(ByRef issues As Collection, ByRef notes As Collection)
    Dim dialog As New frmReferenceCheck
    dialog.LoadReport ReportGroups(issues, notes), issues.Count, notes.Count
    dialog.Show vbModal
End Sub

Private Function ReportGroups(ByRef issues As Collection, ByRef notes As Collection) As Variant
    ReportGroups = Array(ReportSection("图注（含子图注）", issues, "[图注] "), _
                         ReportSection("表注", issues, "[表注] "), _
                         ReportSection("引用", issues, "[引用] "), _
                         ReportSection("格式规范", issues, "[格式] "), _
                         ReportSection("未引用提示", notes))
End Function

Private Function ReportSection(ByVal title As String, ByRef entries As Collection, _
                               Optional ByVal prefix As String = "") As Variant
    Dim item As Variant
    Dim count As Long
    Dim lines As String
    For Each item In entries
        If Left$(CStr(item), Len(prefix)) = prefix Then
            count = count + 1
            lines = lines & vbCrLf & CStr(count) & ". " & Mid$(CStr(item), Len(prefix) + 1)
        End If
    Next item
    If count = 0 Then lines = vbCrLf & "无"
    ReportSection = Array(title, count, Mid$(lines, 3))
End Function

Private Function Summarize(ByRef issues As Collection, ByRef notes As Collection) As String
    Dim item As Variant
    Dim nFigure As Long
    Dim nTable As Long
    Dim nRef As Long
    Dim nFmt As Long
    For Each item In issues
        Select Case Left$(CStr(item), 4)
            Case "[图注]": nFigure = nFigure + 1
            Case "[表注]": nTable = nTable + 1
            Case "[引用]": nRef = nRef + 1
            Case "[格式]": nFmt = nFmt + 1
        End Select
    Next item
    Summarize = "图注=" & CStr(nFigure) & "|表注=" & CStr(nTable) _
                & "|引用=" & CStr(nRef) & "|格式=" & CStr(nFmt) _
                & "|提示=" & CStr(notes.Count)
End Function

' ---------------------------------------------------------------------------
' 测试入口
' ---------------------------------------------------------------------------

Public Function TestTemplateCheck() As String
    Dim issues As Collection
    Dim notes As Collection

    On Error GoTo EH
    Set issues = New Collection
    Set notes = New Collection
    RunCheckCore issues, notes
    TestTemplateCheck = Summarize(issues, notes)
    Exit Function
EH:
    TestTemplateCheck = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function

Public Function TestReferenceCheckReport() As String
    Dim issues As New Collection
    Dim notes As New Collection
    Dim group As Variant
    Dim title As String

    RunCheckCore issues, notes
    For Each group In ReportGroups(issues, notes)
        title = CStr(group(0))
        If title = "未引用提示" Then title = title & "（不计为错误）"
        TestReferenceCheckReport = TestReferenceCheckReport _
            & title & " · " & CStr(group(1)) & " 项" & vbCrLf & CStr(group(2)) & vbCrLf
    Next group
End Function

Public Function TestReferenceDialog() As String
    Dim issues As New Collection
    Dim notes As New Collection
    Dim dialog As New frmReferenceCheck
    Dim details As MSForms.TextBox
    Dim tabs As MSForms.MultiPage

    AddIssue issues, "表注", "检查示例"
    dialog.LoadReport ReportGroups(issues, notes), issues.Count, notes.Count
    Set tabs = dialog.mpResults
    Set details = tabs.Pages(tabs.Value).Controls("txtDetails")
    TestReferenceDialog = CStr(tabs.Pages.Count) & "|" & tabs.Pages(tabs.Value).Caption _
        & "|" & details.Text & "|" & CStr(details.Locked) _
        & "|" & CStr(InStr(dialog.FullReportText, "1. 检查示例") > 0)
    Unload dialog
End Function

' 在文档末尾一次性追加 extraParas 段，再测一次完整检查的耗时。
Public Function TestCheckLong(ByVal extraParas As Long) As String
    Dim parts() As String
    Dim k As Long
    Dim t0 As Double
    Dim elapsed As Double
    Dim issues As Collection
    Dim notes As Collection

    On Error GoTo EH
    If extraParas < 1 Then extraParas = 1
    If extraParas > 20000 Then extraParas = 20000
    ReDim parts(1 To extraParas)
    For k = 1 To extraParas
        parts(k) = "占位段落 " & CStr(k)
    Next k
    ActiveDocument.Content.InsertAfter vbCr & Join(parts, vbCr)

    Set issues = New Collection
    Set notes = New Collection
    t0 = Timer
    RunCheckCore issues, notes
    elapsed = Timer - t0
    If elapsed < 0 Then elapsed = elapsed + 86400#
    TestCheckLong = "elapsed=" & Replace$(CStr(Round(elapsed, 3)), ",", ".") _
                    & "|" & Summarize(issues, notes) _
                    & "|paras=" & CStr(ActiveDocument.Paragraphs.Count)
    Exit Function
EH:
    TestCheckLong = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function
