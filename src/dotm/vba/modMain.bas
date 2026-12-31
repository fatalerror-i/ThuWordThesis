Attribute VB_Name = "modMain"
Option Explicit

' ============================================================================
' 清华大学毕业论文模板（.dotm）主模块
' 说明：所有对外入口都做错误捕获；失败时中文提示，不把 Word 内部错误直接抛给作者。
' ============================================================================

Public Const STYLE_FORMULA As String = "公式"
Public Const STYLE_INLINE_FORMULA As String = "行内公式"
Public Const STYLE_FIG_CAPTION As String = "图注"
Public Const STYLE_SUBFIG_CAPTION As String = "子图注"
Public Const STYLE_TAB_CAPTION As String = "表注"
Public Const STYLE_APP_FIG_CAPTION As String = "附录图注"
Public Const STYLE_APP_TAB_CAPTION As String = "附录表注"
Public Const STYLE_UNNUM_SUBSECTION As String = "章内无编号小节"
Public Const STYLE_REF_ENTRY As String = "参考文献条目"
Public Const STYLE_REF_ENTRY_AY As String = "参考文献条目（著者出版年）"
Public Const STYLE_CITATION As String = "文献引用"
Public Const STYLE_IMAGE As String = "图片"
Public Const STYLE_SYMBOL_ENTRY As String = "符号说明条目"

Public Const BM_EQ_PREFIX As String = "THU_EQ_"
Public Const BM_FIG_PREFIX As String = "THU_FIG_"
Public Const BM_TAB_PREFIX As String = "THU_TAB_"
Public Const BM_CH_PREFIX As String = "THU_CH_"
Public Const BM_REF_ENTRY_PREFIX As String = "THU_REF_ENTRY_"
Public Const PROP_REF_NUM_PREFIX As String = "_THU_REF_NUM_"

Public gDirty As Boolean

' 旧版本模板生成的附录复位域缺少 \r，Word 会把 0 当作书签名并显示
' “错误!未定义书签”。这里记录当前文档是否已尝试修复，避免每次调用
' EnsureReady 都遍历全部域。
Private gRepairDocName As String
Private gRepairDone As Boolean
Private gBuiltInStyleDoc As String
Private gBuiltInStyleCache As Object

' ---------------------------------------------------------------------------
' 功能区回调：关于 / 阶段开关
' ---------------------------------------------------------------------------

Public Sub ShowAbout(control As IRibbonControl)
    MsgBox APP_TITLE & vbCrLf & vbCrLf & _
           "当前版本：" & APP_VERSION, vbInformation, "关于"
End Sub

Public Sub UpdateAllFields(control As IRibbonControl)
    On Error GoTo EH
    If Not EnsureReady() Then Exit Sub
    UpdateAllFieldsNow
    MsgBox "已更新目录、题注、公式编号与引用域。", vbInformation, "更新域"
    Exit Sub
EH:
    ReportError "更新域", Err.Number, Err.Description
End Sub

' 打开模板或启用宏时，先修复旧版附录复位域。
Public Sub AutoOpen()
    On Error Resume Next
    RepairAppendixResetFields True
    On Error GoTo 0
End Sub

Public Function EnsureReady() As Boolean
    If Documents.Count = 0 Then
        MsgBox "请先打开一篇论文文档。", vbExclamation, APP_TITLE
        Exit Function
    End If
    If ActiveDocument.ProtectionType <> wdNoProtection Then
        MsgBox "文档处于保护状态，请先停止保护再使用宏。", vbExclamation, APP_TITLE
        Exit Function
    End If
    If (Not gRepairDone) Or (ActiveDocument.FullName <> gRepairDocName) Then
        RepairAppendixResetFields True
        gRepairDocName = ActiveDocument.FullName
        gRepairDone = True
    End If
    EnsureReady = True
End Function

' 修复旧版模板写坏的附录复位域：
'   SEQ 表 0 \h  ->  SEQ 表 \r 0 \h（附录表/附录图复位域同理）
' Word 把 0 解释为书签名，书签不存在时显示“错误!未定义书签”。
Public Function RepairAppendixResetFields(Optional ByVal silent As Boolean = True) As Long
    Dim f As Field
    Dim code As String
    Dim fixedCode As String
    Dim parts() As String
    Dim ident As String
    Dim i As Long
    Dim n As Long

    On Error Resume Next
    For Each f In ActiveDocument.Fields
        code = f.Code.Text
        code = Replace(code, vbCr, " ")
        code = Replace(code, vbTab, " ")
        Do While InStr(code, "  ") > 0
            code = Replace(code, "  ", " ")
        Loop
        code = Trim$(code)
        If Left$(UCase$(code), 4) = "SEQ " Then
            parts = Split(code, " ")
            If UBound(parts) >= 2 Then
                ident = parts(1)
                If (ident = "表" Or ident = "图" Or ident = "式" Or _
                    ident = "附录表" Or ident = "附录图") And InStr(code, "\h") > 0 Then
                    If parts(2) = "0" And InStr(code, "\r") = 0 Then
                        fixedCode = "SEQ " & ident & " \r 0"
                        For i = 3 To UBound(parts)
                            fixedCode = fixedCode & " " & parts(i)
                        Next i
                        f.Code.Text = fixedCode
                    End If
                    ' 旧文件里可能已有“错误!未定义书签”的缓存结果；
                    ' 代码已正确时也要更新一次，清掉缓存。
                    If parts(2) = "0" Or InStr(code, "\r 0") > 0 Then
                        f.Update
                        n = n + 1
                    End If
                End If
            End If
        End If
    Next f
    On Error GoTo 0
    RepairAppendixResetFields = n
    If n > 0 And Not silent Then
        MsgBox "已修复 " & CStr(n) & " 个附录复位域。", vbInformation, "修复附录域"
    End If
End Function

' 按附录与对象类别重置首个编号域。重排对象时移走旧首项的复位开关。
' 先正向收集附录标题与重置章标题，划定各附录精确区间，仅遍历附录区间内的域（不扫正文域、不调慢速反向 Find）。
Public Sub RefreshAppendixSequences()
    Dim doc As Document
    Dim appCol As Collection
    Dim resetCol As Collection
    Dim appArr() As Paragraph
    Dim resetArr() As Paragraph
    Dim nApp As Long
    Dim nReset As Long
    Dim appStarts() As Long
    Dim appEnds() As Long
    Dim i As Long
    Dim j As Long
    Dim rStart As Long
    Dim seen As Object
    Dim appRng As Range
    Dim f As Field
    Dim code As String
    Dim ident As String
    Dim key As String
    Dim expected As String
    Dim legacyReset As Boolean

    Set doc = ActiveDocument
    Set appCol = New Collection
    CollectStyleParagraphs doc, "附录标题", appCol
    nApp = CollectionToSortedParagraphs(appCol, appArr)
    If nApp = 0 Then Exit Sub

    Set resetCol = New Collection
    CollectStyleParagraphs doc, wdStyleHeading1, resetCol
    CollectStyleParagraphs doc, "章标题（无编号）", resetCol
    CollectStyleParagraphs doc, "章标题（无编号、不进目录）", resetCol
    nReset = CollectionToSortedParagraphs(resetCol, resetArr)

    ReDim appStarts(1 To nApp)
    ReDim appEnds(1 To nApp)
    For i = 1 To nApp
        appStarts(i) = appArr(i).Range.Start
    Next i
    For i = 1 To nApp
        If i < nApp Then
            appEnds(i) = appStarts(i + 1)
        Else
            appEnds(i) = doc.Content.End
        End If
        For j = 1 To nReset
            rStart = resetArr(j).Range.Start
            If rStart > appStarts(i) And rStart < appEnds(i) Then
                If Not IsAppendixHeading(resetArr(j)) Then
                    appEnds(i) = rStart
                    Exit For
                End If
            End If
        Next j
    Next i

    Set seen = CreateObject("Scripting.Dictionary")
    ' 从后往前遍历各附录区间，修改后面附录域代码时不影响前面附录的字符偏移。
    For i = nApp To 1 Step -1
        If appEnds(i) > appStarts(i) Then
            Set appRng = doc.Range(appStarts(i), appEnds(i))
            For Each f In appRng.Fields
                code = ""
                On Error Resume Next
                code = f.Code.Text
                On Error GoTo 0
                code = Replace(Replace(code, vbCr, " "), vbTab, " ")
                Do While InStr(code, "  ") > 0
                    code = Replace(code, "  ", " ")
                Loop
                code = Trim$(code)
                If Left$(UCase$(code), 4) = "SEQ " Then
                    ident = Split(code, " ")(1)
                    If ident = "附录图" Or ident = "附录表" Or ident = "式" Then
                        legacyReset = (InStr(code, "\h") > 0 And InStr(code, "\r 0") > 0)
                        If legacyReset Or InStr(code, "\h") = 0 Then
                            key = CStr(i) & "|" & ident
                            If legacyReset Then
                                ' 旧模板把复位域放在附录导语中。用户在导语前插入对象时，
                                ' 只让该旧域复读当前值，避免导语之后再从 1 编号。
                                If seen.Exists(key) Then f.Code.Text = " SEQ " & ident & " \c \h "
                            ElseIf ident <> "式" Or HasAppendixNumberSource(f.Code.Paragraphs(1)) Then
                                expected = "SEQ " & ident
                                ' OMath 将直接赋值的 * 替换为乘号，SEQ 默认采用阿拉伯数字。
                                If ident <> "式" Then expected = expected & " \* ARABIC"
                                If seen.Exists(key) Then
                                    expected = expected & " \s 1"
                                Else
                                    expected = expected & " \r 1"
                                    seen.Add key, True
                                End If
                                If code <> expected Then f.Code.Text = " " & expected & " "
                            End If
                        End If
                    End If
                End If
            Next f
        End If
    Next i
End Sub

Private Function HasAppendixNumberSource(p As Paragraph) As Boolean
    Dim f As Field
    For Each f In p.Range.Fields
        If InStr(1, f.Code.Text, "STYLEREF ""附录标题""", vbTextCompare) > 0 Then
            HasAppendixNumberSource = True
            Exit Function
        End If
    Next f
End Function

' Word 每次更新 \c 图表目录域都会重新给条目加上 2 字符左缩进和 10pt 段后；
' 运行时更新域与导出后立即清回规则格式（宋体小四、固定 20 磅、无缩进）。
Public Sub NormalizeTablesOfFigures(ByVal doc As Document)
    Dim tof As TableOfFigures
    Dim st As Style
    Dim p As Paragraph
    Dim tofName As String

    On Error Resume Next
    Set st = doc.Styles(wdStyleTableOfFigures)
    If Not st Is Nothing Then
        tofName = PrimaryStyleName(st)
        With st.ParagraphFormat
            .LeftIndent = 0
            .FirstLineIndent = 0
            .CharacterUnitLeftIndent = 0
            .CharacterUnitFirstLineIndent = 0
            .SpaceBefore = 0
            .SpaceAfter = 0
            .LineSpacingRule = wdLineSpaceExactly
            .LineSpacing = 20
        End With
    End If
    For Each tof In doc.TablesOfFigures
        For Each p In tof.Range.Paragraphs
            If Len(tofName) > 0 And PrimaryStyleName(p.Style) = tofName Then
                With p.Format
                    .CharacterUnitLeftIndent = 0
                    .CharacterUnitFirstLineIndent = 0
                    .LeftIndent = 0
                    .FirstLineIndent = 0
                    .SpaceBefore = 0
                    .SpaceAfter = 0
                    .LineSpacingRule = wdLineSpaceExactly
                    .LineSpacing = 20
                End With
            End If
        Next p
    Next tof
    On Error GoTo 0
End Sub

Public Sub UpdateAllFieldsNow()
    Dim doc As Document
    Dim s As Section
    Dim hf As HeaderFooter
    Dim toc As TableOfContents
    Dim tof As TableOfFigures
    Dim f As Field
    Dim prevUpdating As Boolean

    Set doc = ActiveDocument
    prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error Resume Next
    RepairAppendixResetFields True
    RefreshAppendixSequences
    NormalizeFootnoteReferences
    doc.Fields.Update
    For Each s In doc.Sections
        For Each hf In s.Footers
            If hf.Exists And (s.Index = 1 Or Not hf.LinkToPrevious) Then hf.Range.Fields.Update
        Next hf
        For Each hf In s.Headers
            If hf.Exists And (s.Index = 1 Or Not hf.LinkToPrevious) Then hf.Range.Fields.Update
        Next hf
    Next s
    For Each toc In doc.TablesOfContents
        toc.Update
    Next toc
    For Each tof In doc.TablesOfFigures
        tof.Update
    Next tof
    NormalizeTablesOfFigures doc
    RefreshFormulaNumbers False
    For Each f In doc.Fields
        If Left$(UCase$(Trim$(f.Code.Text)), 11) = "REF THU_EQ_" Then f.Update
    Next f
    ' 脚注中的 REF 交叉引用同样需要刷新（放在公式编号刷新之后，覆盖图/表/章/公式引用）。
    If doc.Footnotes.Count > 0 Then
        doc.StoryRanges(wdFootnotesStory).Fields.Update
    End If
    On Error GoTo 0
    ' 文献引用单独更新。普通 F9 只更新其余 Word 域。
    RefreshCitationProperties
    NormalizeCitations
    Application.ScreenUpdating = prevUpdating
End Sub

Public Function GetSelectionParagraph() As Paragraph
    If Selection.Paragraphs.Count < 1 Then Exit Function
    Set GetSelectionParagraph = Selection.Paragraphs(1)
End Function

Public Function StyleExists(ByVal styleName As String) As Boolean
    Dim st As Style
    On Error Resume Next
    Set st = ActiveDocument.Styles(styleName)
    StyleExists = Not (st Is Nothing)
    On Error GoTo 0
End Function

Public Function PrimaryStyleName(ByVal st As Style) As String
    ' 内置样式 NameLocal 为“原名,替换名”，逻辑判断统一使用原名。
    PrimaryStyleName = Trim$(Split(st.NameLocal, ",")(0))
End Function

Public Function BuiltInStylePrimaryName(ByVal wdId As WdBuiltinStyle) As String
    Dim docKey As String
    Dim cacheKey As String
    Dim resolved As String

    On Error Resume Next
    docKey = ActiveDocument.FullName
    If gBuiltInStyleCache Is Nothing Or gBuiltInStyleDoc <> docKey Then
        Set gBuiltInStyleCache = CreateObject("Scripting.Dictionary")
        gBuiltInStyleDoc = docKey
    End If
    cacheKey = CStr(CLng(wdId))
    If gBuiltInStyleCache.Exists(cacheKey) Then
        BuiltInStylePrimaryName = CStr(gBuiltInStyleCache(cacheKey))
        Exit Function
    End If
    resolved = PrimaryStyleName(ActiveDocument.Styles(wdId))
    If Len(resolved) > 0 Then gBuiltInStyleCache(cacheKey) = resolved
    BuiltInStylePrimaryName = resolved
    On Error GoTo 0
End Function

' 按样式定向枚举正文中的段落（利用 Word 原生 Find，跳过非目标段，避免 O(P) 全文遍历）。
' 连续多段套用同一目标样式时，Word 一次 Find 会返回整块连续段落，这里逐段拆入 outCol。
Public Sub CollectStyleParagraphs(ByVal doc As Document, ByVal styleKey As Variant, _
                                  ByVal outCol As Collection)
    Dim st As Style
    Dim rng As Range
    Dim p As Paragraph
    Dim docEnd As Long
    Dim lastParaStart As Long
    Dim lastEnd As Long
    Dim nextPos As Long

    On Error Resume Next
    Set st = doc.Styles(styleKey)
    On Error GoTo 0
    If st Is Nothing Then Exit Sub

    docEnd = doc.Content.End
    If docEnd <= 0 Then Exit Sub
    Set rng = doc.Content
    With rng.Find
        .ClearFormatting
        .Style = st
        .Text = ""
        .Forward = True
        .Wrap = wdFindStop
    End With

    lastParaStart = -1
    lastEnd = -1
    Do While rng.Find.Execute
        For Each p In rng.Paragraphs
            If p.Range.Start > lastParaStart Then
                lastParaStart = p.Range.Start
                outCol.Add p
            End If
        Next p
        nextPos = rng.Paragraphs(rng.Paragraphs.Count).Range.End
        If nextPos <= lastEnd Or nextPos >= docEnd Then Exit Do
        lastEnd = nextPos
        rng.SetRange nextPos, docEnd
    Loop
End Sub

' 将段落集合转为按文档起始位置升序排列的 1 基数组（排序阶段纯内存比较，零 COM 调用）。
Public Function CollectionToSortedParagraphs(ByVal col As Collection, _
                                             ByRef outArr() As Paragraph) As Long
    Dim n As Long
    Dim i As Long
    Dim j As Long
    Dim starts() As Long
    Dim keyStart As Long
    Dim keyPara As Paragraph

    n = col.Count
    If n = 0 Then Exit Function
    ReDim outArr(1 To n)
    ReDim starts(1 To n)
    For i = 1 To n
        Set outArr(i) = col(i)
        starts(i) = outArr(i).Range.Start
    Next i
    For i = 2 To n
        keyStart = starts(i)
        Set keyPara = outArr(i)
        j = i - 1
        Do While j >= 1
            If starts(j) <= keyStart Then Exit Do
            starts(j + 1) = starts(j)
            Set outArr(j + 1) = outArr(j)
            j = j - 1
        Loop
        starts(j + 1) = keyStart
        Set outArr(j + 1) = keyPara
    Next i
    CollectionToSortedParagraphs = n
End Function

' 在 [0, limitPos) 范围内正向查找最后一个套用 styleKey 的段落起始位置；未找到返回 -1。
' 注意：Word 对空文本 + 样式的反向 Find(.Forward=False) 性能极差（比正向慢 10 倍以上），统一走正向。
Public Function LastStyleStartBefore(ByVal doc As Document, ByVal limitPos As Long, _
                                     ByVal styleKey As Variant) As Long
    Dim st As Style
    Dim rng As Range
    Dim pos As Long
    Dim nextPos As Long
    Dim lastEnd As Long

    LastStyleStartBefore = -1
    If limitPos <= 0 Then Exit Function
    On Error Resume Next
    Set st = doc.Styles(styleKey)
    On Error GoTo 0
    If st Is Nothing Then Exit Function

    If limitPos > doc.Content.End Then limitPos = doc.Content.End
    Set rng = doc.Range(0, limitPos)
    With rng.Find
        .ClearFormatting
        .Style = st
        .Text = ""
        .Forward = True
        .Wrap = wdFindStop
    End With
    lastEnd = -1
    Do While rng.Find.Execute
        pos = rng.Paragraphs(rng.Paragraphs.Count).Range.Start
        If pos < limitPos Then LastStyleStartBefore = pos
        nextPos = rng.Paragraphs(rng.Paragraphs.Count).Range.End
        If nextPos <= lastEnd Or nextPos >= limitPos Then Exit Do
        lastEnd = nextPos
        rng.SetRange nextPos, limitPos
    Loop
End Function

' 在 [startPos, endPos) 范围内正向探测是否存在指定样式（命中首个即停）。
Private Function HasStyleInRange(ByVal doc As Document, ByVal startPos As Long, _
                                 ByVal endPos As Long, ByVal styleKey As Variant) As Boolean
    Dim st As Style
    Dim rng As Range

    If startPos >= endPos Then Exit Function
    On Error Resume Next
    Set st = doc.Styles(styleKey)
    On Error GoTo 0
    If st Is Nothing Then Exit Function
    Set rng = doc.Range(startPos, endPos)
    With rng.Find
        .ClearFormatting
        .Style = st
        .Text = ""
        .Forward = True
        .Wrap = wdFindStop
    End With
    HasStyleInRange = rng.Find.Execute
End Function

Public Function IsBuiltInStyle(ByVal st As Style, ByVal wdId As WdBuiltinStyle) As Boolean
    Dim target As String
    target = BuiltInStylePrimaryName(wdId)
    If Len(target) > 0 Then IsBuiltInStyle = (PrimaryStyleName(st) = target)
End Function

Public Function IsChapterHeading(p As Paragraph) As Boolean
    Dim txt As String
    Dim st As String

    st = PrimaryStyleName(p.Style)
    txt = Trim$(CleanText(p.Range.Text))
    If IsBuiltInStyle(p.Style, wdStyleHeading1) Or _
       st = "标题 1" Or st = "Heading 1" Or st = "章标题" Then
        IsChapterHeading = True
        Exit Function
    End If
    If p.OutlineLevel = wdOutlineLevel1 Then
        If Left$(txt, 1) = "第" And InStr(txt, "章") > 0 Then IsChapterHeading = True
    End If
End Function

Public Function IsAppendixHeading(p As Paragraph) As Boolean
    Dim txt As String
    Dim st As String

    st = PrimaryStyleName(p.Style)
    txt = Trim$(CleanText(p.Range.Text))
    If st = "附录标题" Then
        IsAppendixHeading = True
        Exit Function
    End If
    If p.OutlineLevel = wdOutlineLevel1 And Left$(txt, 2) = "附录" Then
        IsAppendixHeading = True
    End If
End Function

' 用正向按样式查找判断 rng 是否处于附录区间，避免慢速反向 Find 与长文档 O(P) 遍历。
Public Function IsAppendixAt(rng As Range) As Boolean
    Dim doc As Document
    Dim limitPos As Long
    Dim appPos As Long
    Dim h1Pos As Long
    Dim h1Para As Paragraph

    On Error GoTo Done
    If rng Is Nothing Then Exit Function
    If rng.StoryType <> wdMainTextStory Then Exit Function
    Set doc = ActiveDocument
    limitPos = rng.Start
    If limitPos <= 0 Then Exit Function

    appPos = LastStyleStartBefore(doc, limitPos, "附录标题")
    If appPos < 0 Then
        h1Pos = LastStyleStartBefore(doc, limitPos, wdStyleHeading1)
        If h1Pos < 0 Then Exit Function
        Set h1Para = doc.Range(h1Pos, h1Pos).Paragraphs(1)
        If Not IsAppendixHeading(h1Para) Then Exit Function
        appPos = h1Pos
    End If

    If HasStyleInRange(doc, appPos + 1, limitPos, "章标题（无编号）") Then Exit Function
    If HasStyleInRange(doc, appPos + 1, limitPos, "章标题（无编号、不进目录）") Then Exit Function
    h1Pos = LastStyleStartBefore(doc, limitPos, wdStyleHeading1)
    If h1Pos > appPos Then
        Set h1Para = doc.Range(h1Pos, h1Pos).Paragraphs(1)
        If Not IsAppendixHeading(h1Para) Then Exit Function
    End If
    IsAppendixAt = True
Done:
End Function

Public Function CleanText(ByVal s As String) As String
    s = Replace(s, Chr$(13), "")
    s = Replace(s, Chr$(7), "")
    s = Replace(s, Chr$(11), "")
    s = Replace(s, Chr$(9), " ")
    s = Trim$(s)
    Do While Len(s) > 0
        If Left$(s, 1) <> ChrW(&H3000) Then Exit Do
        s = Trim$(Mid$(s, 2))
    Loop
    Do While Len(s) > 0
        If Right$(s, 1) <> ChrW(&H3000) Then Exit Do
        s = Trim$(Left$(s, Len(s) - 1))
    Loop
    CleanText = s
End Function

Public Function GetHeadingListString(p As Paragraph) As String
    Dim s As String
    On Error Resume Next
    s = p.Range.ListFormat.ListString
    On Error GoTo 0
    GetHeadingListString = Trim$(Replace(s, ChrW(&H3000), " "))
End Function

' 从“第2章”/“附录A”/“2”中取数字或字母；取不到返回空串
Public Function GetHeadingNumberText(p As Paragraph) As String
    Dim s As String
    Dim i As Long
    Dim ch As String
    Dim out As String

    s = GetHeadingListString(p)
    If Len(s) = 0 Then s = CleanText(p.Range.Text)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            out = out & ch
        ElseIf (ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z") Then
            out = out & UCase$(ch)
        End If
    Next i
    GetHeadingNumberText = out
End Function

Public Function GetUniqueBookmarkName(ByVal prefix As String) As String
    Dim i As Long
    Dim name As String
    i = 1
    Do
        name = prefix & Format$(i, "0000")
        If Not ActiveDocument.Bookmarks.Exists(name) Then
            GetUniqueBookmarkName = name
            Exit Function
        End If
        i = i + 1
    Loop While i < 10000
    GetUniqueBookmarkName = prefix & Format$(Timer * 1000, "0000")
End Function

' 在 rng 中查找 text，找到后把该段文本加书签；找不到返回 False
Public Function BookmarkText(ByVal bmName As String, rng As Range, ByVal text As String) As Boolean
    Dim r As Range
    Set r = rng.Duplicate
    With r.Find
        .ClearFormatting
        .Text = text
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = False
        .MatchCase = True
    End With
    If r.Find.Execute Then
        If ActiveDocument.Bookmarks.Exists(bmName) Then ActiveDocument.Bookmarks(bmName).Delete
        ActiveDocument.Bookmarks.Add bmName, r
        BookmarkText = True
    End If
End Function

Public Function StartUndo(ByVal name As String) As Object
    Dim ur As Object
    On Error Resume Next
    Set ur = Application.UndoRecord
    If Not ur Is Nothing Then ur.StartCustomRecord name
    Set StartUndo = ur
    On Error GoTo 0
End Function

Public Sub FinishUndo(ur As Object, ByVal ok As Boolean)
    On Error Resume Next
    If Not ur Is Nothing Then
        ur.EndCustomRecord
        If Not ok And gDirty Then ActiveDocument.Undo 1
    End If
    gDirty = False
    On Error GoTo 0
End Sub

Public Sub ReportError(ByVal procName As String, ByVal errNo As Long, ByVal errDesc As String)
    On Error Resume Next
    Application.ScreenUpdating = True
    MsgBox "操作失败：" & procName & vbCrLf & vbCrLf & _
           "错误 " & CStr(errNo) & "：" & errDesc & vbCrLf & vbCrLf & _
           "文档内容未被自动修复，请撤销（Ctrl+Z）后重试。", _
           vbCritical, APP_TITLE
End Sub

Public Sub InsertCrossReference(control As IRibbonControl)
    Dim tag As String

    On Error GoTo EH
    If Not EnsureReady() Then Exit Sub
    tag = LCase$(Trim$(control.Tag))
    Select Case tag
        Case "figure"
            InsertFigureReference control
        Case "table"
            InsertTableReference control
        Case "formula"
            RunInsertFormulaReference control
        Case "chapter"
            InsertChapterReference control
        Case Else
            MsgBox "未知的引用类型：" & control.Tag, vbExclamation, "引用"
    End Select
    Exit Sub
EH:
    ReportError "交叉引用", Err.Number, Err.Description
End Sub

' 构建冒烟测试入口：Application.Run("TestSmoke")
Public Function TestSmoke() As String
    Dim doc As Document
    Dim msg As String

    On Error GoTo EH
    If Documents.Count = 0 Then
        TestSmoke = "FAIL|no-document"
        Exit Function
    End If
    Set doc = ActiveDocument
    msg = "OK"
    msg = msg & "|cc=" & CStr(doc.ContentControls.Count)
    msg = msg & "|sections=" & CStr(doc.Sections.Count)
    msg = msg & "|styles=" & CStr(doc.Styles.Count)
    msg = msg & "|formula=" & CStr(StyleExists(STYLE_FORMULA))
    msg = msg & "|citation=" & CStr(StyleExists(STYLE_CITATION))
    msg = msg & "|refentry=" & CStr(StyleExists(STYLE_REF_ENTRY))
    msg = msg & "|macros=" & CStr(Application.Version)
    TestSmoke = msg
    Exit Function
EH:
    TestSmoke = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function

' 测试入口：修复旧版附录复位域
Public Function TestRepairAppendixResetFields() As String
    Dim p As Paragraph
    Dim f As Field
    Dim lastField As Field
    Dim n As Long

    On Error GoTo EH
    Selection.EndKey Unit:=wdStory
    Selection.TypeParagraph
    Set p = Selection.Paragraphs(1)
    p.Range.InsertBefore "附录复位域测试："
    Set f = ActiveDocument.Fields.Add(Range:=p.Range, Type:=wdFieldEmpty, _
                                      Text:="SEQ 表 0 \h", PreserveFormatting:=False)
    f.Update
    n = RepairAppendixResetFields(True)
    For Each f In p.Range.Fields
        Set lastField = f
    Next f
    TestRepairAppendixResetFields = "ok|" & CStr(n) & "|" & _
        CStr(InStr(p.Range.Text, "错误") = 0) & "|" & lastField.Code.Text
    Exit Function
EH:
    TestRepairAppendixResetFields = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function

' 长文档交叉引用扫描性能回归：末尾追加 extraParas 段占位正文后，
' 连续执行章节、图注、表注、公式、文献五类扫描及文末 IsAppendixAt，返回总耗时与命中数。
Public Function TestCrossRefScanLong(ByVal extraParas As Long) As String
    Dim doc As Document
    Dim parts() As String
    Dim k As Long
    Dim t0 As Double
    Dim elapsed As Double
    Dim chArr() As Paragraph
    Dim figArr() As Paragraph
    Dim tabArr() As Paragraph
    Dim nCh As Long
    Dim nFig As Long
    Dim nTab As Long
    Dim nEq As Long
    Dim nRef As Long
    Dim appEnd As Boolean
    Dim prevUpdating As Boolean

    prevUpdating = True
    On Error GoTo EH
    Set doc = ActiveDocument
    If extraParas < 1 Then extraParas = 1
    If extraParas > 20000 Then extraParas = 20000
    ReDim parts(1 To extraParas)
    For k = 1 To extraParas
        parts(k) = "性能占位段落 " & CStr(k)
    Next k
    doc.Content.InsertAfter vbCr & Join(parts, vbCr)

    prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    t0 = Timer
    nCh = CollectChapterReferenceParagraphs(doc, chArr)
    nFig = CollectCaptionParagraphs(doc, STYLE_FIG_CAPTION, figArr)
    nTab = CollectCaptionParagraphs(doc, STYLE_TAB_CAPTION, tabArr)
    nEq = PopulateFormulaReferencePicker(doc)
    nRef = PopulateCitationPicker(doc)
    appEnd = IsAppendixAt(doc.Range(doc.Content.End - 1, doc.Content.End))
    elapsed = Timer - t0
    If elapsed < 0 Then elapsed = elapsed + 86400#
    Application.ScreenUpdating = prevUpdating

    TestCrossRefScanLong = "elapsed=" & Replace$(CStr(Round(elapsed, 3)), ",", ".") & _
        "|ch=" & CStr(nCh) & "|fig=" & CStr(nFig) & "|tab=" & CStr(nTab) & _
        "|eq=" & CStr(nEq) & "|ref=" & CStr(nRef) & "|appEnd=" & CStr(appEnd)
    Exit Function
EH:
    Application.ScreenUpdating = prevUpdating
    TestCrossRefScanLong = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function
