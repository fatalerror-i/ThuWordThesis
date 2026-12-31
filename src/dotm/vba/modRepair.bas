Attribute VB_Name = "modRepair"
Option Explicit

' ============================================================================
' 一键修复：面向“写了一半的论文套用模板并规范格式”的安全批量修复模块。
' 设计原则：
'   1) 先扫描差异再呈现：仅列出确实与规范不一致的项目，并明确指出“当前状态 → 目标规范”；
'      已符合规范的项目不出现、不动文档。
'   2) 严格跳过封面、英文封面、名单页和授权说明，以及用于并排子图的无框线图片容器表。
'   3) 整次修复包在单次 UndoRecord 内，支持 Ctrl+Z 一键撤销。
'   4) “清除正文直接格式”仅清除段落级多余缩进/行距/段距（保留行内加粗/斜体/上标），
'      在向导中默认不勾选，由作者自行决定。
' ============================================================================

Private Const REPAIR_TITLE As String = "一键修复"

' ---------------------------------------------------------------------------
' 功能区回调
' ---------------------------------------------------------------------------

' 批量修复向导：实时扫描文档偏差，在复选窗体中逐条展示“当前 → 规范”，勾选后一次性修复。
Public Sub RunRepairWizard(control As IRibbonControl)
    Dim items As Collection
    Dim it As Variant
    Dim keys As String
    Dim k As Long
    Dim idx As Long
    Dim key As String
    Dim prevUpdating As Boolean

    prevUpdating = True
    On Error GoTo EH
    If Not EnsureReady() Then Exit Sub

    prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Set items = ScanRepairItems(ActiveDocument)
    Application.ScreenUpdating = prevUpdating

    If items.Count = 0 Then
        MsgBox "文档正文与附录的页面、章节、图表、公式、脚注与交叉引用均已符合模板规范，无需修复。", _
               vbInformation, REPAIR_TITLE
        Exit Sub
    End If

    ResetPicker
    For Each it In items
        AddPickerItem CStr(it(1)), CStr(it(0)), CBool(it(2))
    Next it
    If Not ShowPicker("批量修复向导", _
                      "以下仅列出与模板规范不一致的项目（已合规项不显示）；勾选要修复的项目（支持 Ctrl+Z 一键撤销）：", _
                      True, "执行(R)") Then Exit Sub

    For k = 0 To gPickerSelectedCount - 1
        idx = gPickerSelected(k)
        key = gPickerItems(idx).Key
        If Len(key) > 0 Then
            If Len(keys) > 0 Then keys = keys & ","
            keys = keys & key
        End If
    Next k
    If Len(keys) = 0 Then Exit Sub
    ExecuteRepairKeys keys, False
    Exit Sub
EH:
    Application.ScreenUpdating = prevUpdating
    ReportError REPAIR_TITLE, Err.Number, Err.Description
End Sub

' 单项一键修复：来自“一键修复”下拉菜单的具体条目。
Public Sub RunRepairItem(control As IRibbonControl)
    Dim tag As String
    Dim keys As String

    On Error GoTo EH
    If Not EnsureReady() Then Exit Sub
    tag = LCase$(Trim$(CStr(control.Tag)))
    Select Case tag
        Case "page_hyphen": keys = "page_hyphen"
        Case "headings": keys = "headings"
        Case "figures_tables": keys = "figures,tables"
        Case "formulas_footnotes": keys = "formulas,footnotes"
        Case "crossrefs": keys = "crossrefs"
        Case "body_direct_fmt": keys = "body_direct_fmt"
        Case Else
            MsgBox "未知的修复项：" & tag, vbExclamation, REPAIR_TITLE
            Exit Sub
    End Select
    ExecuteRepairKeys keys, False
    Exit Sub
EH:
    ReportError REPAIR_TITLE, Err.Number, Err.Description
End Sub

' ---------------------------------------------------------------------------
' 正文起点定位：排除封面、名单页与授权说明
' ---------------------------------------------------------------------------

Private Function DetectBodyStart(ByVal doc As Document) As Long
    Dim col As Collection
    Dim p As Paragraph
    Dim minStart As Long

    minStart = -1
    Set col = New Collection
    CollectStyleParagraphs doc, wdStyleHeading1, col
    If col.Count > 0 Then
        DetectBodyStart = col(1).Range.Start
        Exit Function
    End If
    CollectStyleParagraphs doc, STYLE_FIG_CAPTION, col
    CollectStyleParagraphs doc, STYLE_TAB_CAPTION, col
    CollectStyleParagraphs doc, STYLE_IMAGE, col
    For Each p In col
        If minStart < 0 Or p.Range.Start < minStart Then minStart = p.Range.Start
    Next p
    If minStart >= 0 Then
        DetectBodyStart = minStart
    Else
        DetectBodyStart = 0
    End If
End Function

' ---------------------------------------------------------------------------
' 差异扫描：只返回确实与规范不一致的条目 Array(key, description, defaultChecked)
' ---------------------------------------------------------------------------

Public Function ScanRepairItems(ByVal doc As Document) As Collection
    Dim items As New Collection
    Dim bodyStart As Long
    Dim desc As String

    bodyStart = DetectBodyStart(doc)

    desc = DescribePageHyphenDiff(doc, bodyStart)
    If Len(desc) > 0 Then items.Add Array("page_hyphen", desc, True)

    desc = DescribeHeadingsDiff(doc, bodyStart)
    If Len(desc) > 0 Then items.Add Array("headings", desc, True)

    desc = DescribeFiguresDiff(doc, bodyStart)
    If Len(desc) > 0 Then items.Add Array("figures", desc, True)

    desc = DescribeTablesDiff(doc, bodyStart)
    If Len(desc) > 0 Then items.Add Array("tables", desc, True)

    desc = DescribeFormulasDiff(doc, bodyStart)
    If Len(desc) > 0 Then items.Add Array("formulas", desc, True)

    desc = DescribeFootnotesDiff(doc)
    If Len(desc) > 0 Then items.Add Array("footnotes", desc, True)

    desc = DescribeCrossRefsDiff(doc)
    If Len(desc) > 0 Then items.Add Array("crossrefs", desc, True)

    desc = DescribeHeadingManualNumDiff(doc, bodyStart)
    If Len(desc) > 0 Then items.Add Array("heading_manual_num", desc, False)

    desc = DescribeBodyDirectFmtDiff(doc, bodyStart)
    If Len(desc) > 0 Then items.Add Array("body_direct_fmt", desc, False)

    Set ScanRepairItems = items
End Function

Private Function DescribePageHyphenDiff(ByVal doc As Document, ByVal bodyStart As Long) As String
    Dim stdSecIdx As Long
    Dim s As Section
    Dim ps As PageSetup
    Dim diffs As String
    Dim badSecs As Long
    Dim secDetails As String

    On Error Resume Next
    If Not doc.AutoHyphenation Then diffs = diffs & "自动断字=关、"
    If doc.HyphenateCaps Then diffs = diffs & "全大写断字=开、"
    If doc.ConsecutiveHyphensLimit <> 2 Then
        diffs = diffs & "连续断字上限=" & CStr(doc.ConsecutiveHyphensLimit) & "、"
    End If

    stdSecIdx = DetectStandardPageSectionIndex(doc)
    For Each s In doc.Sections
        If s.Index >= stdSecIdx Then
            Set ps = s.PageSetup
            secDetails = ""
            If ps.LayoutMode <> wdLayoutModeDefault Then secDetails = secDetails & "网格已开/"
            If Abs(ps.PageWidth - CentimetersToPoints(21)) > 2 Or _
               Abs(ps.PageHeight - CentimetersToPoints(29.7)) > 2 Then secDetails = secDetails & "非A4/"
            If Abs(ps.TopMargin - CentimetersToPoints(3)) > 2 Or _
               Abs(ps.BottomMargin - CentimetersToPoints(3)) > 2 Or _
               Abs(ps.LeftMargin - CentimetersToPoints(3)) > 2 Or _
               Abs(ps.RightMargin - CentimetersToPoints(3)) > 2 Then secDetails = secDetails & "页边距非3.0cm/"
            If Abs(ps.HeaderDistance - CentimetersToPoints(2.2)) > 2 Then secDetails = secDetails & "页眉距非2.2cm/"
            If Abs(ps.FooterDistance - CentimetersToPoints(1.5)) > 2 Then secDetails = secDetails & "页脚距非1.5cm/"
            If ps.Gutter > 1 Then secDetails = secDetails & "装订线非0/"
            If Len(secDetails) > 0 Then
                badSecs = badSecs + 1
                If badSecs = 1 Then
                    diffs = diffs & "第" & CStr(s.Index) & "节(" & Left$(secDetails, Len(secDetails) - 1) & ")、"
                End If
            End If
        End If
    Next s
    If badSecs > 1 Then diffs = diffs & "共" & CStr(badSecs) & "节页面偏离、"
    On Error GoTo 0
    If Len(diffs) > 0 Then
        DescribePageHyphenDiff = "[页面与断字] 当前：" & Left$(diffs, Len(diffs) - 1) & _
            " → 规范：自动断字=开(上限2)、A4四边距3.0cm、无网格"
    End If
End Function

Private Function DescribeHeadingsDiff(ByVal doc As Document, ByVal bodyStart As Long) As String
    Dim col As Collection
    Dim p As Paragraph
    Dim missingBreak As Long
    Dim leadingSpace As Long
    Dim sampleBreak As String
    Dim rawText As String
    Dim parts As String

    Set col = New Collection
    CollectStyleParagraphs doc, wdStyleHeading1, col
    CollectStyleParagraphs doc, "附录标题", col
    CollectStyleParagraphs doc, "章标题（无编号）", col
    CollectStyleParagraphs doc, "章标题（无编号、不进目录）", col
    For Each p In col
        If p.Range.Start >= bodyStart And Not p.Range.Information(wdWithInTable) Then
            If Len(Replace(CleanText(p.Range.Text), Chr$(12), "")) > 0 And _
               p.Range.Start > p.Range.Sections(1).Range.Start Then
                missingBreak = missingBreak + 1
                If Len(sampleBreak) = 0 Then sampleBreak = Left$(CleanText(p.Range.Text), 12)
            End If
        End If
    Next p

    Set col = New Collection
    CollectStyleParagraphs doc, wdStyleHeading1, col
    CollectStyleParagraphs doc, wdStyleHeading2, col
    CollectStyleParagraphs doc, wdStyleHeading3, col
    CollectStyleParagraphs doc, wdStyleHeading4, col
    CollectStyleParagraphs doc, "附录标题", col
    CollectStyleParagraphs doc, "附录一级节标题", col
    CollectStyleParagraphs doc, "附录二级节标题", col
    CollectStyleParagraphs doc, "附录三级节标题", col
    For Each p In col
        If p.Range.Start >= bodyStart Then
            rawText = Replace(Replace(p.Range.Text, Chr$(13), ""), Chr$(7), "")
            If Len(rawText) > 0 Then
                If Left$(rawText, 1) = " " Or Left$(rawText, 1) = ChrW(&H3000) Or Left$(rawText, 1) = vbTab Then
                    leadingSpace = leadingSpace + 1
                End If
            End If
        End If
    Next p

    If missingBreak > 0 Then
        parts = CStr(missingBreak) & "处章级标题(如「" & sampleBreak & "」)未在节首"
    End If
    If leadingSpace > 0 Then
        If Len(parts) > 0 Then parts = parts & "；"
        parts = parts & CStr(leadingSpace) & "处标题含多余前导空格"
    End If
    If Len(parts) > 0 Then
        DescribeHeadingsDiff = "[章级标题与分节] 当前：" & parts & _
            " → 规范：章前补下一页分节符与页眉页码、清除前导空格"
    End If
End Function

Private Function DescribeFiguresDiff(ByVal doc As Document, ByVal bodyStart As Long) As String
    Dim seen As Object
    Dim stylesMap As Object
    Dim ils As InlineShape
    Dim sh As Shape
    Dim p As Paragraph
    Dim st As String
    Dim txt As String
    Dim nBad As Long

    Set seen = CreateObject("Scripting.Dictionary")
    Set stylesMap = CreateObject("Scripting.Dictionary")
    On Error Resume Next
    For Each ils In doc.InlineShapes
        If ils.Range.StoryType = wdMainTextStory And ils.Range.Start >= bodyStart Then
            Set p = ils.Range.Paragraphs(1)
            If Not seen.Exists(CStr(p.Range.Start)) Then
                seen(CStr(p.Range.Start)) = True
                st = PrimaryStyleName(p.Style)
                txt = CleanText(p.Range.Text)
                If st <> STYLE_IMAGE And Not p.Range.Information(wdWithInTable) And _
                   (Len(txt) = 0 Or txt = "/") Then
                    nBad = nBad + 1
                    stylesMap(st) = True
                End If
            End If
        End If
    Next ils
    For Each sh In doc.Shapes
        If sh.Anchor.StoryType = wdMainTextStory And sh.Anchor.Start >= bodyStart Then
            Set p = sh.Anchor.Paragraphs(1)
            If Not seen.Exists(CStr(p.Range.Start)) Then
                seen(CStr(p.Range.Start)) = True
                st = PrimaryStyleName(p.Style)
                txt = CleanText(p.Range.Text)
                If st <> STYLE_IMAGE And Not p.Range.Information(wdWithInTable) And _
                   (Len(txt) = 0 Or txt = "/") Then
                    nBad = nBad + 1
                    stylesMap(st) = True
                End If
            End If
        End If
    Next sh
    On Error GoTo 0
    If nBad > 0 Then
        DescribeFiguresDiff = "[图片样式] " & CStr(nBad) & "处图片段当前样式「" & _
            JoinDictKeys(stylesMap, " / ") & "」→ 规范样式「图片」（居中、无缩进、与下段同页）"
    End If
End Function

Private Function DescribeTablesDiff(ByVal doc As Document, ByVal bodyStart As Long) As String
    Dim t As Table
    Dim nBad As Long
    Dim stylesMap As Object
    Dim reasons As Object
    Dim st As String
    Dim cellSt As String
    Dim isBad As Boolean

    Set stylesMap = CreateObject("Scripting.Dictionary")
    Set reasons = CreateObject("Scripting.Dictionary")
    On Error Resume Next
    For Each t In doc.Tables
        If t.Range.StoryType = wdMainTextStory And t.Range.Start >= bodyStart Then
            If Not IsImageContainerTable(t) Then
                isBad = False
                st = PrimaryStyleName(t.Style)
                If st <> "三线表" Then
                    isBad = True
                    stylesMap(st) = True
                End If
                If TableHasDirectNonThreeLineBorders(t) Then
                    isBad = True
                    reasons("含非三线直接框线") = True
                End If
                If t.Rows.Count > 1 And Not t.Rows(1).HeadingFormat Then
                    isBad = True
                    reasons("未重复表头") = True
                End If
                If t.Rows.AllowBreakAcrossPages <> 0 Then
                    isBad = True
                    reasons("允许跨页断行") = True
                End If
                cellSt = ""
                If TableHasNonStandardCellStyle(t, cellSt) Then
                    isBad = True
                    reasons("单元格「" & cellSt & "」") = True
                End If
                If isBad Then nBad = nBad + 1
            End If
        End If
    Next t
    On Error GoTo 0
    If nBad > 0 Then
        Dim curDesc As String
        If stylesMap.Count > 0 Then curDesc = "样式「" & JoinDictKeys(stylesMap, "/") & "」"
        If reasons.Count > 0 Then
            If Len(curDesc) > 0 Then curDesc = curDesc & "、"
            curDesc = curDesc & JoinDictKeys(reasons, "/")
        End If
        DescribeTablesDiff = "[表格规范] " & CStr(nBad) & "张表当前：" & curDesc & _
            " → 规范样式「三线表」+「表格文字」+重复表头"
    End If
End Function

Private Function DescribeFormulasDiff(ByVal doc As Document, ByVal bodyStart As Long) As String
    Dim om As Object
    Dim p As Paragraph
    Dim st As String
    Dim dispBad As Long
    Dim inlineBad As Long
    Dim dispStyles As Object
    Dim inlineFonts As Object
    Dim fName As String
    Dim parts As String

    Set dispStyles = CreateObject("Scripting.Dictionary")
    Set inlineFonts = CreateObject("Scripting.Dictionary")
    On Error Resume Next
    For Each om In doc.OMaths
        If om.Range.Start >= bodyStart Then
            Set p = om.Range.Paragraphs(1)
            st = PrimaryStyleName(p.Style)
            If om.Type = wdOMathDisplay Then
                If st <> STYLE_FORMULA Then
                    dispBad = dispBad + 1
                    dispStyles(st) = True
                End If
            ElseIf st <> STYLE_FORMULA Then
                If PrimaryStyleName(om.Range.Style) <> STYLE_INLINE_FORMULA And _
                   LCase$(om.Range.Font.Name) <> "xits math" Then
                    inlineBad = inlineBad + 1
                    fName = om.Range.Font.Name
                    If Len(fName) = 0 Then fName = "默认字体"
                    inlineFonts(fName) = True
                End If
            End If
        End If
    Next om
    On Error GoTo 0
    If dispBad > 0 Then
        parts = CStr(dispBad) & "处行间公式当前样式「" & JoinDictKeys(dispStyles, "/") & "」→「公式」"
    End If
    If inlineBad > 0 Then
        If Len(parts) > 0 Then parts = parts & "；"
        parts = parts & CStr(inlineBad) & "处行内公式当前「" & JoinDictKeys(inlineFonts, "/") & "」→「行内公式」(XITS Math)"
    End If
    If Len(parts) > 0 Then DescribeFormulasDiff = "[公式样式] " & parts
End Function

Private Function DescribeFootnotesDiff(ByVal doc As Document) As String
    Dim fn As Footnote
    Dim p As Paragraph
    Dim fnStyleName As String
    Dim nBad As Long
    Dim reasons As Object
    Dim ch2 As String
    Dim isBad As Boolean

    If doc.Footnotes.Count = 0 Then Exit Function
    fnStyleName = BuiltInStylePrimaryName(wdStyleFootnoteText)
    Set reasons = CreateObject("Scripting.Dictionary")
    On Error Resume Next
    For Each fn In doc.Footnotes
        isBad = False
        Set p = fn.Range.Paragraphs(1)
        If Not fn.Reference.Font.Superscript Then
            isBad = True
            reasons("正文标记非上标") = True
        End If
        If PrimaryStyleName(p.Style) <> fnStyleName Then
            isBad = True
            reasons("样式「" & PrimaryStyleName(p.Style) & "」") = True
        End If
        ch2 = ""
        If Len(p.Range.Text) > 1 Then ch2 = Mid$(p.Range.Text, 2, 1)
        If ch2 <> ChrW(&H2002) Then
            isBad = True
            reasons("缺半宽空格") = True
        End If
        If isBad Then nBad = nBad + 1
    Next fn
    On Error GoTo 0
    If nBad > 0 Then
        DescribeFootnotesDiff = "[脚注格式] " & CStr(nBad) & "条脚注当前：" & _
            JoinDictKeys(reasons, "/") & " → 规范：正文上标、「脚注文本」+半宽空格"
    End If
End Function

Private Function DescribeCrossRefsDiff(ByVal doc As Document) As String
    Dim caps() As Paragraph
    Dim nCaps As Long
    Dim i As Long
    Dim missingBm As Long
    Dim brokenRef As Long
    Dim eqCol As Collection
    Dim p As Paragraph
    Dim f As Field
    Dim code As String
    Dim res As String
    Dim parts As String

    nCaps = CollectCaptionParagraphs(doc, STYLE_FIG_CAPTION, caps)
    For i = 1 To nCaps
        If Len(ExtractCaptionNumber(caps(i), "图")) > 0 And Not ParagraphHasBookmarkPrefix(caps(i), BM_FIG_PREFIX) Then
            missingBm = missingBm + 1
        End If
    Next i
    nCaps = CollectCaptionParagraphs(doc, STYLE_TAB_CAPTION, caps)
    For i = 1 To nCaps
        If Len(ExtractCaptionNumber(caps(i), "表")) > 0 And Not ParagraphHasBookmarkPrefix(caps(i), BM_TAB_PREFIX) Then
            missingBm = missingBm + 1
        End If
    Next i
    Set eqCol = New Collection
    CollectStyleParagraphs doc, STYLE_FORMULA, eqCol
    For Each p In eqCol
        If p.Range.OMaths.Count > 0 And p.Range.Fields.Count > 0 Then
            If Not ParagraphHasBookmarkPrefix(p, BM_EQ_PREFIX) Then missingBm = missingBm + 1
        End If
    Next p
    On Error Resume Next
    For Each f In doc.Fields
        code = UCase$(Trim$(f.Code.Text))
        If Left$(code, 4) = "REF " Then
            res = f.Result.Text
            If InStr(1, res, "错误", vbBinaryCompare) > 0 Or InStr(1, res, "Error!", vbTextCompare) > 0 Then
                brokenRef = brokenRef + 1
            End If
        End If
    Next f
    On Error GoTo 0
    If missingBm > 0 Then parts = CStr(missingBm) & "处题注/公式缺引用书签"
    If brokenRef > 0 Then
        If Len(parts) > 0 Then parts = parts & "；"
        parts = parts & CStr(brokenRef) & "处REF域显示错误"
    End If
    If Len(parts) > 0 Then
        DescribeCrossRefsDiff = "[交叉引用与编号] 当前：" & parts & _
            " → 规范：补建THU_*书签、修复附录域并更新全部目录与引用"
    End If
End Function

Private Function DescribeHeadingManualNumDiff(ByVal doc As Document, ByVal bodyStart As Long) As String
    Dim col As Collection
    Dim p As Paragraph
    Dim h1Name As String
    Dim st As String
    Dim txt As String
    Dim nBad As Long
    Dim sampleTxt As String

    h1Name = BuiltInStylePrimaryName(wdStyleHeading1)
    Set col = New Collection
    CollectStyleParagraphs doc, wdStyleHeading1, col
    CollectStyleParagraphs doc, wdStyleHeading2, col
    CollectStyleParagraphs doc, wdStyleHeading3, col
    CollectStyleParagraphs doc, wdStyleHeading4, col
    CollectStyleParagraphs doc, "附录标题", col
    CollectStyleParagraphs doc, "附录一级节标题", col
    CollectStyleParagraphs doc, "附录二级节标题", col
    CollectStyleParagraphs doc, "附录三级节标题", col
    For Each p In col
        If p.Range.Start >= bodyStart Then
            st = PrimaryStyleName(p.Style)
            txt = CleanText(p.Range.Text)
            If ManualHeadingPrefixLen(st, h1Name, txt) > 0 Then
                nBad = nBad + 1
                If Len(sampleTxt) = 0 Then sampleTxt = Left$(txt, 18)
            End If
        End If
    Next p
    If nBad > 0 Then
        DescribeHeadingManualNumDiff = "[标题手写编号(可选)] " & CStr(nBad) & "处标题(如「" & sampleTxt & _
            "」)含手写重复编号 → 规范：清除手写编号，由标题样式自动编号"
    End If
End Function

' 返回标题文字中疑似手写重复编号的前缀长度（不含有效标题文字则返回 0，避免清空标题）。
Private Function ManualHeadingPrefixLen(ByVal st As String, ByVal h1Name As String, ByVal rawText As String) As Long
    Dim i As Long
    Dim ch As String
    Dim pos As Long
    Dim hasDot As Boolean

    If Len(rawText) < 3 Then Exit Function
    If Not HasSuspectedManualHeadingNumber(st, h1Name, rawText) Then Exit Function

    If st = h1Name Then
        pos = InStr(1, Left$(rawText, 8), "章")
        If pos > 1 Then i = pos + 1
    ElseIf st = "附录标题" Then
        If Left$(rawText, 2) = "附录" Then
            i = 3
            Do While i <= Len(rawText) And (Mid$(rawText, i, 1) = " " Or Mid$(rawText, i, 1) = ChrW(&H3000))
                i = i + 1
            Loop
            If i <= Len(rawText) Then
                ch = UCase$(Mid$(rawText, i, 1))
                If ch >= "A" And ch <= "Z" Then
                    i = i + 1
                Else
                    Exit Function
                End If
            End If
        End If
    Else
        i = 1
        Do While i <= Len(rawText)
            ch = Mid$(rawText, i, 1)
            If (ch >= "0" And ch <= "9") Or (i = 1 And ch >= "A" And ch <= "Z") Then
                i = i + 1
            ElseIf ch = "." Then
                hasDot = True
                i = i + 1
            Else
                Exit Do
            End If
        Loop
        If Not hasDot Then Exit Function
    End If

    If i <= 1 Then Exit Function
    Do While i <= Len(rawText)
        Select Case Mid$(rawText, i, 1)
            Case " ", ChrW(&H3000), vbTab, "、", "."
                i = i + 1
            Case Else
                Exit Do
        End Select
    Loop
    If i - 1 < Len(rawText) Then ManualHeadingPrefixLen = i - 1
End Function

Private Function DescribeBodyDirectFmtDiff(ByVal doc As Document, ByVal bodyStart As Long) As String
    Dim col As Collection
    Dim p As Paragraph
    Dim nBad As Long
    Dim reasons As Object

    Set col = New Collection
    CollectStyleParagraphs doc, wdStyleNormal, col
    Set reasons = CreateObject("Scripting.Dictionary")
    For Each p In col
        If IsDeviantBodyParagraph(p, bodyStart, reasons) Then nBad = nBad + 1
    Next p
    If nBad > 0 Then
        DescribeBodyDirectFmtDiff = "[正文直接格式(可选)] " & CStr(nBad) & "段「正文」存在直接格式(" & _
            JoinDictKeys(reasons, "/") & ") → 重置为「正文」默认字体与段落格式(保留加粗/斜体/上标)"
    End If
End Function

Private Function HasBodyDirectFontOverride(ByVal p As Paragraph) As Boolean
    Dim f As Font
    Dim fnFE As String
    Dim sz As Single
    Dim clr As Long

    On Error GoTo Done
    Set f = p.Range.Font
    sz = f.Size
    If sz <> wdUndefined And Abs(sz - 12) > 0.5 Then
        HasBodyDirectFontOverride = True
        Exit Function
    End If
    clr = f.Color
    If clr <> wdUndefined And clr <> wdColorAutomatic And clr <> wdColorBlack And clr <> 0 Then
        HasBodyDirectFontOverride = True
        Exit Function
    End If
    fnFE = Trim$(f.NameFarEast)
    If Len(fnFE) > 0 And fnFE <> "宋体" And LCase$(fnFE) <> "simsun" Then
        HasBodyDirectFontOverride = True
        Exit Function
    End If
Done:
End Function

' 判断正文段是否存在偏离“正文”样式的直接段落格式或整段字体/字号/字色覆盖（不计对齐方式，以免误伤右对齐签名行）。
Private Function IsDeviantBodyParagraph(ByVal p As Paragraph, ByVal bodyStart As Long, _
                                        Optional ByVal reasons As Object = Nothing) As Boolean
    Dim pf As ParagraphFormat
    Dim bad As Boolean

    If p.Range.Start < bodyStart Then Exit Function
    If p.Range.Information(wdWithInTable) Then Exit Function
    If Len(CleanText(p.Range.Text)) = 0 Then Exit Function
    If p.Range.InlineShapes.Count > 0 Or p.Range.ShapeRange.Count > 0 Then Exit Function
    If p.Range.OMaths.Count > 0 Then Exit Function

    Set pf = p.Format
    If Abs(pf.SpaceBefore) > 0.2 Or Abs(pf.SpaceAfter) > 0.2 Then
        bad = True
        If Not reasons Is Nothing Then reasons("段距非0") = True
    End If
    If pf.LineSpacingRule <> wdLineSpaceAtLeast Or Abs(pf.LineSpacing - 20) > 0.5 Then
        bad = True
        If Not reasons Is Nothing Then reasons("行距非最小20pt") = True
    End If
    If Abs(pf.LeftIndent) > 0.5 Or Abs(pf.RightIndent) > 0.5 Then
        bad = True
        If Not reasons Is Nothing Then reasons("左右缩进非0") = True
    End If
    If Abs(pf.CharacterUnitFirstLineIndent - 2) > 0.15 And Abs(pf.FirstLineIndent - 24) > 1.5 Then
        bad = True
        If Not reasons Is Nothing Then reasons("首行缩进非2字符") = True
    End If
    If HasBodyDirectFontOverride(p) Then
        bad = True
        If Not reasons Is Nothing Then reasons("字体/字号/字色覆盖") = True
    End If
    IsDeviantBodyParagraph = bad
End Function

Private Function ParagraphHasBookmarkPrefix(ByVal p As Paragraph, ByVal prefix As String) As Boolean
    Dim bm As Bookmark
    For Each bm In p.Range.Bookmarks
        If Left$(bm.Name, Len(prefix)) = prefix And Not bm.Empty Then
            ParagraphHasBookmarkPrefix = True
            Exit Function
        End If
    Next bm
End Function

Private Function JoinDictKeys(ByVal dict As Object, ByVal sep As String) As String
    Dim k As Variant
    Dim out As String
    Dim n As Long
    For Each k In dict.Keys
        n = n + 1
        If n > 3 Then
            out = out & "等"
            Exit For
        End If
        If Len(out) > 0 Then out = out & sep
        out = out & CStr(k)
    Next k
    JoinDictKeys = out
End Function

' ---------------------------------------------------------------------------
' 执行器：单次 UndoRecord 原子批量修复
' ---------------------------------------------------------------------------

Public Function ExecuteRepairKeys(ByVal keysCsv As String, Optional ByVal silent As Boolean = False) As String
    Dim doc As Document
    Dim keySet As Object
    Dim part As Variant
    Dim bodyStart As Long
    Dim nPage As Long, nHead As Long, nManNum As Long, nFig As Long, nTab As Long
    Dim nForm As Long, nFn As Long, nRef As Long, nBody As Long
    Dim prevUpdating As Boolean
    Dim ur As Object
    Dim summary As String
    Dim totalFixed As Long

    prevUpdating = True
    On Error GoTo EH
    Set doc = ActiveDocument
    Set keySet = CreateObject("Scripting.Dictionary")
    For Each part In Split(keysCsv, ",")
        If Len(Trim$(CStr(part))) > 0 Then keySet(LCase$(Trim$(CStr(part)))) = True
    Next part
    If keySet.Count = 0 Then
        ExecuteRepairKeys = "ok|empty"
        Exit Function
    End If

    prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Set ur = StartUndo("一键修复格式")
    gDirty = True

    bodyStart = DetectBodyStart(doc)
    If keySet.Exists("page_hyphen") Then nPage = DoRepairPageAndHyphenation(doc, bodyStart)
    If keySet.Exists("headings") Then nHead = DoRepairHeadings(doc, bodyStart)
    If keySet.Exists("heading_manual_num") Then nManNum = DoRepairHeadingManualNum(doc, bodyStart)
    bodyStart = DetectBodyStart(doc)
    If keySet.Exists("figures") Then nFig = DoRepairFigures(doc, bodyStart)
    If keySet.Exists("tables") Then nTab = DoRepairTables(doc, bodyStart)
    If keySet.Exists("formulas") Then nForm = DoRepairFormulas(doc, bodyStart)
    If keySet.Exists("footnotes") Then nFn = DoRepairFootnotes(doc)
    If keySet.Exists("body_direct_fmt") Then nBody = DoRepairBodyDirectFmt(doc, bodyStart)
    If keySet.Exists("crossrefs") Then
        nRef = DoRepairCrossRefs(doc)
    ElseIf nHead > 0 Or nManNum > 0 Or nForm > 0 Then
        UpdateAllFieldsNow
    End If

    FinishUndo ur, True
    Application.ScreenUpdating = prevUpdating

    totalFixed = nPage + nHead + nManNum + nFig + nTab + nForm + nFn + nRef + nBody
    ExecuteRepairKeys = "ok|page=" & CStr(nPage) & "|headings=" & CStr(nHead) & _
        "|manualnum=" & CStr(nManNum) & "|figures=" & CStr(nFig) & "|tables=" & CStr(nTab) & _
        "|formulas=" & CStr(nForm) & "|footnotes=" & CStr(nFn) & _
        "|crossrefs=" & CStr(nRef) & "|body=" & CStr(nBody)

    If Not silent Then
        If totalFixed = 0 And Not keySet.Exists("crossrefs") Then
            MsgBox "所选项目均已符合模板规范，无需修改。", vbInformation, REPAIR_TITLE
        Else
            summary = "一键修复已完成（可按 Ctrl+Z 一次性撤销）：" & vbCrLf
            If nPage > 0 Then summary = summary & vbCrLf & "· 页面与断字：修正 " & CStr(nPage) & " 项"
            If nHead > 0 Then summary = summary & vbCrLf & "· 章级标题与分节：修正 " & CStr(nHead) & " 处"
            If nManNum > 0 Then summary = summary & vbCrLf & "· 标题手写编号：清理 " & CStr(nManNum) & " 处"
            If nFig > 0 Then summary = summary & vbCrLf & "· 图片样式：规范 " & CStr(nFig) & " 处"
            If nTab > 0 Then summary = summary & vbCrLf & "· 三线表：规范 " & CStr(nTab) & " 张"
            If nForm > 0 Then summary = summary & vbCrLf & "· 公式样式：规范 " & CStr(nForm) & " 处"
            If nFn > 0 Then summary = summary & vbCrLf & "· 脚注格式：修正 " & CStr(nFn) & " 条"
            If nBody > 0 Then summary = summary & vbCrLf & "· 正文直接格式：清理 " & CStr(nBody) & " 段"
            If keySet.Exists("crossrefs") Then
                summary = summary & vbCrLf & "· 交叉引用与编号：补建书签 " & CStr(nRef) & " 处并刷新全部目录与域"
            End If
            MsgBox summary, vbInformation, REPAIR_TITLE
        End If
    End If
    Exit Function
EH:
    FinishUndo ur, False
    Application.ScreenUpdating = prevUpdating
    ExecuteRepairKeys = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
    If Not silent Then ReportError REPAIR_TITLE, Err.Number, Err.Description
End Function

' ---------------------------------------------------------------------------
' 各项具体修复实现
' ---------------------------------------------------------------------------

Private Function DoRepairPageAndHyphenation(ByVal doc As Document, ByVal bodyStart As Long) As Long
    Dim stdSecIdx As Long
    Dim s As Section
    Dim ps As PageSetup
    Dim changed As Boolean
    Dim count As Long

    On Error Resume Next
    If Not doc.AutoHyphenation Then
        doc.AutoHyphenation = True
        count = count + 1
    End If
    If doc.HyphenateCaps Then
        doc.HyphenateCaps = False
        count = count + 1
    End If
    If doc.ConsecutiveHyphensLimit <> 2 Then
        doc.ConsecutiveHyphensLimit = 2
        count = count + 1
    End If

    stdSecIdx = DetectStandardPageSectionIndex(doc)
    For Each s In doc.Sections
        If s.Index >= stdSecIdx Then
            Set ps = s.PageSetup
            changed = False
            If ps.LayoutMode <> wdLayoutModeDefault Then
                ps.LayoutMode = wdLayoutModeDefault
                changed = True
            End If
            If Abs(ps.PageWidth - CentimetersToPoints(21)) > 2 Or _
               Abs(ps.PageHeight - CentimetersToPoints(29.7)) > 2 Then
                ps.PageWidth = CentimetersToPoints(21)
                ps.PageHeight = CentimetersToPoints(29.7)
                changed = True
            End If
            If Abs(ps.TopMargin - CentimetersToPoints(3)) > 2 Then
                ps.TopMargin = CentimetersToPoints(3)
                changed = True
            End If
            If Abs(ps.BottomMargin - CentimetersToPoints(3)) > 2 Then
                ps.BottomMargin = CentimetersToPoints(3)
                changed = True
            End If
            If Abs(ps.LeftMargin - CentimetersToPoints(3)) > 2 Then
                ps.LeftMargin = CentimetersToPoints(3)
                changed = True
            End If
            If Abs(ps.RightMargin - CentimetersToPoints(3)) > 2 Then
                ps.RightMargin = CentimetersToPoints(3)
                changed = True
            End If
            If Abs(ps.HeaderDistance - CentimetersToPoints(2.2)) > 2 Then
                ps.HeaderDistance = CentimetersToPoints(2.2)
                changed = True
            End If
            If Abs(ps.FooterDistance - CentimetersToPoints(1.5)) > 2 Then
                ps.FooterDistance = CentimetersToPoints(1.5)
                changed = True
            End If
            If ps.Gutter > 1 Then
                ps.Gutter = 0
                changed = True
            End If
            If changed Then count = count + 1
        End If
    Next s
    On Error GoTo 0
    DoRepairPageAndHyphenation = count
End Function

Private Function DoRepairHeadings(ByVal doc As Document, ByVal bodyStart As Long) As Long
    Dim col As Collection
    Dim arr() As Paragraph
    Dim n As Long
    Dim i As Long
    Dim p As Paragraph
    Dim st As String
    Dim rawText As String
    Dim trimCount As Long
    Dim r As Range
    Dim fixed As Long

    ' 1) 清除标题文字前多余空格（编号自带全角空格）
    Set col = New Collection
    CollectStyleParagraphs doc, wdStyleHeading1, col
    CollectStyleParagraphs doc, wdStyleHeading2, col
    CollectStyleParagraphs doc, wdStyleHeading3, col
    CollectStyleParagraphs doc, wdStyleHeading4, col
    CollectStyleParagraphs doc, "附录标题", col
    CollectStyleParagraphs doc, "附录一级节标题", col
    CollectStyleParagraphs doc, "附录二级节标题", col
    CollectStyleParagraphs doc, "附录三级节标题", col
    n = CollectionToSortedParagraphs(col, arr)
    For i = n To 1 Step -1
        Set p = arr(i)
        If p.Range.Start >= bodyStart Then
            rawText = Replace(Replace(p.Range.Text, Chr$(13), ""), Chr$(7), "")
            trimCount = 0
            Do While trimCount < Len(rawText)
                Select Case Mid$(rawText, trimCount + 1, 1)
                    Case " ", ChrW(&H3000), vbTab
                        trimCount = trimCount + 1
                    Case Else
                        Exit Do
                End Select
            Loop
            If trimCount > 0 Then
                Set r = doc.Range(p.Range.Start, p.Range.Start + trimCount)
                r.Delete
                fixed = fixed + 1
            End If
        End If
    Next i

    ' 2) 为未在节首的章级标题自底向上前置下一页分节符（避免破坏前段偏移）
    Set col = New Collection
    CollectStyleParagraphs doc, wdStyleHeading1, col
    CollectStyleParagraphs doc, "附录标题", col
    CollectStyleParagraphs doc, "章标题（无编号）", col
    CollectStyleParagraphs doc, "章标题（无编号、不进目录）", col
    n = CollectionToSortedParagraphs(col, arr)
    For i = n To 1 Step -1
        Set p = arr(i)
        If p.Range.Start >= bodyStart And Not p.Range.Information(wdWithInTable) Then
            If Len(Replace(CleanText(p.Range.Text), Chr$(12), "")) > 0 And _
               p.Range.Start > p.Range.Sections(1).Range.Start Then
                ' 若紧邻其前是手动分页符 Chr(12)，先删掉避免留出空白页。
                If p.Range.Start > 0 Then
                    Set r = doc.Range(p.Range.Start - 1, p.Range.Start)
                    If r.Text = Chr$(12) Then r.Delete
                End If
                st = PrimaryStyleName(p.Style)
                EnsureChapterSectionBefore p, st
                fixed = fixed + 1
            End If
        End If
    Next i
    DoRepairHeadings = fixed
End Function

Private Function DoRepairFigures(ByVal doc As Document, ByVal bodyStart As Long) As Long
    Dim seen As Object
    Dim ils As InlineShape
    Dim sh As Shape
    Dim p As Paragraph
    Dim txt As String
    Dim imgStyle As Style
    Dim fixed As Long

    If Not StyleExists(STYLE_IMAGE) Then Exit Function
    Set imgStyle = doc.Styles(STYLE_IMAGE)
    Set seen = CreateObject("Scripting.Dictionary")
    On Error Resume Next
    For Each ils In doc.InlineShapes
        If ils.Range.StoryType = wdMainTextStory And ils.Range.Start >= bodyStart Then
            Set p = ils.Range.Paragraphs(1)
            If Not seen.Exists(CStr(p.Range.Start)) Then
                seen(CStr(p.Range.Start)) = True
                txt = CleanText(p.Range.Text)
                If PrimaryStyleName(p.Style) <> STYLE_IMAGE And _
                   Not p.Range.Information(wdWithInTable) And (Len(txt) = 0 Or txt = "/") Then
                    p.Style = imgStyle
                    fixed = fixed + 1
                End If
            End If
        End If
    Next ils
    For Each sh In doc.Shapes
        If sh.Anchor.StoryType = wdMainTextStory And sh.Anchor.Start >= bodyStart Then
            Set p = sh.Anchor.Paragraphs(1)
            If Not seen.Exists(CStr(p.Range.Start)) Then
                seen(CStr(p.Range.Start)) = True
                txt = CleanText(p.Range.Text)
                If PrimaryStyleName(p.Style) <> STYLE_IMAGE And _
                   Not p.Range.Information(wdWithInTable) And (Len(txt) = 0 Or txt = "/") Then
                    p.Style = imgStyle
                    fixed = fixed + 1
                End If
            End If
        End If
    Next sh
    On Error GoTo 0
    DoRepairFigures = fixed
End Function

Private Function DoRepairHeadingManualNum(ByVal doc As Document, ByVal bodyStart As Long) As Long
    Dim col As Collection
    Dim arr() As Paragraph
    Dim n As Long
    Dim i As Long
    Dim p As Paragraph
    Dim h1Name As String
    Dim st As String
    Dim rawText As String
    Dim pLen As Long
    Dim r As Range
    Dim fixed As Long

    h1Name = BuiltInStylePrimaryName(wdStyleHeading1)
    Set col = New Collection
    CollectStyleParagraphs doc, wdStyleHeading1, col
    CollectStyleParagraphs doc, wdStyleHeading2, col
    CollectStyleParagraphs doc, wdStyleHeading3, col
    CollectStyleParagraphs doc, wdStyleHeading4, col
    CollectStyleParagraphs doc, "附录标题", col
    CollectStyleParagraphs doc, "附录一级节标题", col
    CollectStyleParagraphs doc, "附录二级节标题", col
    CollectStyleParagraphs doc, "附录三级节标题", col
    n = CollectionToSortedParagraphs(col, arr)
    For i = n To 1 Step -1
        Set p = arr(i)
        If p.Range.Start >= bodyStart Then
            st = PrimaryStyleName(p.Style)
            rawText = Replace(Replace(p.Range.Text, Chr$(13), ""), Chr$(7), "")
            pLen = ManualHeadingPrefixLen(st, h1Name, rawText)
            If pLen > 0 Then
                Set r = doc.Range(p.Range.Start, p.Range.Start + pLen)
                r.Delete
                fixed = fixed + 1
            End If
        End If
    Next i
    DoRepairHeadingManualNum = fixed
End Function

Private Function DoRepairTables(ByVal doc As Document, ByVal bodyStart As Long) As Long
    Dim t As Table
    Dim needsFix As Boolean
    Dim fixed As Long

    On Error Resume Next
    For Each t In doc.Tables
        If t.Range.StoryType = wdMainTextStory And t.Range.Start >= bodyStart Then
            If Not IsImageContainerTable(t) Then
                needsFix = (PrimaryStyleName(t.Style) <> "三线表") Or _
                           TableHasDirectNonThreeLineBorders(t) Or _
                           (t.Rows.Count > 1 And Not t.Rows(1).HeadingFormat) Or _
                           (t.Rows.AllowBreakAcrossPages <> 0) Or _
                           TableHasNonStandardCellStyle(t)
                If needsFix Then
                    FormatThreeLineTableCore t
                    fixed = fixed + 1
                End If
            End If
        End If
    Next t
    On Error GoTo 0
    DoRepairTables = fixed
End Function

Private Function DoRepairFormulas(ByVal doc As Document, ByVal bodyStart As Long) As Long
    Dim om As Object
    Dim p As Paragraph
    Dim st As String
    Dim inlineSt As Style
    Dim fixed As Long

    On Error Resume Next
    If StyleExists(STYLE_INLINE_FORMULA) Then Set inlineSt = doc.Styles(STYLE_INLINE_FORMULA)
    For Each om In doc.OMaths
        If om.Range.Start >= bodyStart Then
            Set p = om.Range.Paragraphs(1)
            st = PrimaryStyleName(p.Style)
            If om.Type = wdOMathDisplay Then
                If st <> STYLE_FORMULA Then
                    p.Style = doc.Styles(STYLE_FORMULA)
                    p.Format.Alignment = wdAlignParagraphCenter
                    p.Format.FirstLineIndent = 0
                    fixed = fixed + 1
                End If
            ElseIf st <> STYLE_FORMULA Then
                If PrimaryStyleName(om.Range.Style) <> STYLE_INLINE_FORMULA And _
                   LCase$(om.Range.Font.Name) <> "xits math" Then
                    If Not inlineSt Is Nothing Then
                        om.Range.Style = inlineSt
                    Else
                        om.Range.Font.Name = "XITS Math"
                        om.Range.Font.Size = 12
                    End If
                    fixed = fixed + 1
                End If
            End If
        End If
    Next om
    RefreshFormulaNumbers False
    On Error GoTo 0
    DoRepairFormulas = fixed
End Function

Private Function DoRepairFootnotes(ByVal doc As Document) As Long
    Dim fn As Footnote
    Dim p As Paragraph
    Dim fnStyleName As String
    Dim ch2 As String
    Dim needsFix As Boolean
    Dim fixed As Long

    If doc.Footnotes.Count = 0 Then Exit Function
    fnStyleName = BuiltInStylePrimaryName(wdStyleFootnoteText)
    On Error Resume Next
    For Each fn In doc.Footnotes
        Set p = fn.Range.Paragraphs(1)
        ch2 = ""
        If Len(p.Range.Text) > 1 Then ch2 = Mid$(p.Range.Text, 2, 1)
        needsFix = (Not fn.Reference.Font.Superscript) Or _
                   (PrimaryStyleName(p.Style) <> fnStyleName) Or _
                   (ch2 <> ChrW(&H2002))
        If needsFix Then
            NormalizeFootnoteParagraph fn
            NormalizeFootnoteReference fn
            EnsureFootnoteSpace fn
            fixed = fixed + 1
        End If
    Next fn
    On Error GoTo 0
    DoRepairFootnotes = fixed
End Function

Private Function DoRepairCrossRefs(ByVal doc As Document) As Long
    Dim caps() As Paragraph
    Dim nCaps As Long
    Dim i As Long
    Dim addedBm As Long

    nCaps = CollectCaptionParagraphs(doc, STYLE_FIG_CAPTION, caps)
    For i = 1 To nCaps
        If Len(ExtractCaptionNumber(caps(i), "图")) > 0 And _
           Not ParagraphHasBookmarkPrefix(caps(i), BM_FIG_PREFIX) Then
            If Len(EnsureCaptionBookmark(caps(i), "图", BM_FIG_PREFIX)) > 0 Then addedBm = addedBm + 1
        End If
    Next i
    nCaps = CollectCaptionParagraphs(doc, STYLE_TAB_CAPTION, caps)
    For i = 1 To nCaps
        If Len(ExtractCaptionNumber(caps(i), "表")) > 0 And _
           Not ParagraphHasBookmarkPrefix(caps(i), BM_TAB_PREFIX) Then
            If Len(EnsureCaptionBookmark(caps(i), "表", BM_TAB_PREFIX)) > 0 Then addedBm = addedBm + 1
        End If
    Next i
    UpdateAllFieldsNow
    DoRepairCrossRefs = addedBm
End Function

Private Function DoRepairBodyDirectFmt(ByVal doc As Document, ByVal bodyStart As Long) As Long
    Dim col As Collection
    Dim p As Paragraph
    Dim fixed As Long
    Dim hadFontOverride As Boolean

    Set col = New Collection
    CollectStyleParagraphs doc, wdStyleNormal, col
    On Error Resume Next
    For Each p In col
        If IsDeviantBodyParagraph(p, bodyStart) Then
            hadFontOverride = HasBodyDirectFontOverride(p)
            p.Range.ParagraphFormat.Reset
            If hadFontOverride Then
                ' 仅恢复字体、字号和字色为正文默认，保留行内加粗、斜体、上下标与下划线。
                With p.Range.Font
                    .NameFarEast = "宋体"
                    .NameAscii = "Times New Roman"
                    .NameOther = "Times New Roman"
                    .Size = 12
                    .Color = wdColorAutomatic
                End With
            End If
            fixed = fixed + 1
        End If
    Next p
    On Error GoTo 0
    DoRepairBodyDirectFmt = fixed
End Function

' ---------------------------------------------------------------------------
' 测试入口：返回当前文档扫描出的不一致条目数及每项描述（用于验证零误报与精准差异提示）
' ---------------------------------------------------------------------------

Public Function TestRepairScanSummary() As String
    Dim items As Collection
    Dim it As Variant
    Dim out As String

    On Error GoTo EH
    Set items = ScanRepairItems(ActiveDocument)
    out = "count=" & CStr(items.Count)
    For Each it In items
        out = out & "|" & CStr(it(0)) & ":" & CStr(it(2)) & ":" & CStr(it(1))
    Next it
    TestRepairScanSummary = out
    Exit Function
EH:
    TestRepairScanSummary = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function
