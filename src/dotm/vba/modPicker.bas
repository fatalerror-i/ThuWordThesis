Attribute VB_Name = "modPicker"
Option Explicit

' ============================================================================
' 通用列表选择器：frmPicker（Word 风格、可调整大小、可滚动、可勾选）
' 用于文献引用、图/表/公式引用。构建时按 forms.json 创建窗体。
' ============================================================================

#If VBA7 Then
Private Declare PtrSafe Function FindWindowW Lib "user32" ( _
    ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr) As LongPtr
Private Declare PtrSafe Function GetWindowLongW Lib "user32" ( _
    ByVal hWnd As LongPtr, ByVal nIndex As Long) As Long
Private Declare PtrSafe Function SetWindowLongW Lib "user32" ( _
    ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare PtrSafe Function DrawMenuBar Lib "user32" ( _
    ByVal hWnd As LongPtr) As Long
#Else
Private Declare Function FindWindowW Lib "user32" ( _
    ByVal lpClassName As Long, ByVal lpWindowName As Long) As Long
Private Declare Function GetWindowLongW Lib "user32" ( _
    ByVal hWnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetWindowLongW Lib "user32" ( _
    ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function DrawMenuBar Lib "user32" ( _
    ByVal hWnd As Long) As Long
#End If

Private Const GWL_STYLE As Long = -16
Private Const WS_THICKFRAME As Long = &H40000

' 窗体尺寸限制（磅）
Public Const PICKER_MIN_WIDTH As Single = 420
Public Const PICKER_MIN_HEIGHT As Single = 300
Public Const PICKER_MAX_WIDTH As Single = 880
Public Const PICKER_MAX_HEIGHT As Single = 640

Private mPickerLastW As Single
Private mPickerLastH As Single
Private mPickerClamping As Boolean

Public Const DIALOG_MARGIN As Single = 12
Public Const DIALOG_BUTTON_WIDTH As Single = 78
Public Const DIALOG_BUTTON_HEIGHT As Single = 23

Public Type PickerItem
    Text As String
    Key As String
    Checked As Boolean
End Type

Public gPickerItems() As PickerItem
Public gPickerSelected() As Long
Public gPickerSelectedCount As Long
Public gPickerAccepted As Boolean
Public gPickerTitle As String
Public gPickerPrompt As String
Public gPickerMultiSelect As Boolean
Public gPickerOkCaption As String
Private mPickerCount As Long
Private mPickerCapacity As Long
Private mPickerChecked() As Boolean
Private mPickerVisibleIdx() As Long
Private mPickerVisibleCount As Long
Private mPickerLoading As Boolean

Public Sub ResetPicker()
    Erase gPickerItems
    Erase gPickerSelected
    Erase mPickerChecked
    Erase mPickerVisibleIdx
    mPickerCount = 0
    mPickerCapacity = 0
    gPickerSelectedCount = 0
    mPickerVisibleCount = 0
    gPickerAccepted = False
    gPickerMultiSelect = True
    gPickerTitle = "选择条目"
    gPickerPrompt = "请选择："
    gPickerOkCaption = "插入(I)"
End Sub

Public Sub AddPickerItem(ByVal text As String, ByVal key As String, _
                         Optional ByVal preChecked As Boolean = False)
    If mPickerCount >= mPickerCapacity Then
        If mPickerCapacity = 0 Then
            mPickerCapacity = 32
            ReDim gPickerItems(0 To mPickerCapacity - 1)
        Else
            mPickerCapacity = mPickerCapacity * 2
            ReDim Preserve gPickerItems(0 To mPickerCapacity - 1)
        End If
    End If
    gPickerItems(mPickerCount).Text = text
    gPickerItems(mPickerCount).Key = key
    gPickerItems(mPickerCount).Checked = preChecked
    mPickerCount = mPickerCount + 1
End Sub

Public Function PickerItemCount() As Long
    PickerItemCount = mPickerCount
End Function

' 返回 True 表示用户点了确认按钮；选中项在 gPickerSelected / gPickerSelectedCount
Public Function ShowPicker(ByVal title As String, ByVal prompt As String, _
                           Optional ByVal multiSelect As Boolean = True, _
                           Optional ByVal okCaption As String = "插入(I)") As Boolean
    Dim frm As Object

    gPickerTitle = title
    gPickerPrompt = prompt
    gPickerMultiSelect = multiSelect
    gPickerOkCaption = okCaption
    gPickerAccepted = False
    gPickerSelectedCount = 0
    Erase gPickerSelected

    On Error Resume Next
    Set frm = VBA.UserForms.Add("frmPicker")
    If Err.Number <> 0 Or frm Is Nothing Then
        Err.Clear
        ShowPicker = False
        Exit Function
    End If
    On Error GoTo 0
    frm.Show
    ShowPicker = gPickerAccepted
End Function

Public Sub LoadPickerForm(frm As Object)
    Dim total As Long
    Dim i As Long
    Dim lst As Object

    frm.Caption = gPickerTitle
    frm.Controls("lblPrompt").Caption = gPickerPrompt
    If Len(gPickerOkCaption) > 0 Then frm.Controls("btnOK").Caption = gPickerOkCaption
    Set lst = frm.Controls("lstItems")
    If gPickerMultiSelect Then
        lst.MultiSelect = fmMultiSelectMulti
    Else
        lst.MultiSelect = fmMultiSelectSingle
    End If
    total = PickerItemCount()
    If total > 0 Then
        ReDim mPickerChecked(0 To total - 1)
        For i = 0 To total - 1
            mPickerChecked(i) = gPickerItems(i).Checked
        Next i
    Else
        Erase mPickerChecked
    End If
    On Error Resume Next
    frm.Controls("txtFilter").Text = ""
    frm.Controls("btnSelectAll").Visible = gPickerMultiSelect
    frm.Controls("btnSelectNone").Visible = gPickerMultiSelect
    On Error GoTo 0
    FilterPickerList frm, ""
End Sub

Public Sub FilterPickerList(frm As Object, ByVal keyword As String)
    Dim lst As Object
    Dim i As Long
    Dim total As Long
    Dim q As String

    If mPickerLoading Then Exit Sub
    mPickerLoading = True
    SyncVisibleChecks frm
    Set lst = frm.Controls("lstItems")
    lst.Clear
    total = PickerItemCount()
    mPickerVisibleCount = 0
    If total > 0 Then ReDim mPickerVisibleIdx(0 To total - 1)
    q = Trim$(keyword)
    For i = 0 To total - 1
        If Len(q) = 0 Or InStr(1, gPickerItems(i).Text, q, vbTextCompare) > 0 Then
            lst.AddItem gPickerItems(i).Text
            mPickerVisibleIdx(mPickerVisibleCount) = i
            If mPickerChecked(i) Then lst.Selected(mPickerVisibleCount) = True
            mPickerVisibleCount = mPickerVisibleCount + 1
        End If
    Next i
    If lst.ListCount > 0 And Not mPickerChecked(mPickerVisibleIdx(0)) Then
        lst.ListIndex = 0
        lst.Selected(0) = False
    ElseIf lst.ListCount > 0 Then
        lst.ListIndex = 0
    End If
    UpdatePickerHorizontalScroll frm
    mPickerLoading = False
    UpdatePickerSelection frm
End Sub

' 估算可见项最大宽度，超出列表宽时设置 ColumnWidths 以启用横向滚动条。
Private Sub UpdatePickerHorizontalScroll(frm As Object)
    Dim lst As Object
    Dim i As Long
    Dim txt As String
    Dim k As Long
    Dim wPt As Single
    Dim maxW As Single

    On Error Resume Next
    Set lst = frm.Controls("lstItems")
    For i = 0 To mPickerVisibleCount - 1
        txt = gPickerItems(mPickerVisibleIdx(i)).Text
        wPt = 28
        For k = 1 To Len(txt)
            If AscW(Mid$(txt, k, 1)) > 255 Then
                wPt = wPt + 9.2
            Else
                wPt = wPt + 5.2
            End If
        Next k
        If wPt > maxW Then maxW = wPt
    Next i
    If maxW > lst.Width - 18 Then
        lst.ColumnWidths = CStr(CLng(maxW)) & " pt"
    Else
        lst.ColumnWidths = ""
    End If
    On Error GoTo 0
End Sub

Public Sub UpdatePickerDetail(frm As Object)
    Dim lst As Object
    Dim idx As Long
    Dim txt As String

    On Error Resume Next
    Set lst = frm.Controls("lstItems")
    idx = lst.ListIndex
    If idx >= 0 And idx < mPickerVisibleCount Then
        txt = gPickerItems(mPickerVisibleIdx(idx)).Text
    ElseIf mPickerVisibleCount > 0 Then
        txt = gPickerItems(mPickerVisibleIdx(0)).Text
    End If
    frm.Controls("lblDetail").Caption = txt
    On Error GoTo 0
End Sub

Public Sub PickerSetAllVisible(frm As Object, ByVal checked As Boolean)
    Dim lst As Object
    Dim i As Long

    If Not gPickerMultiSelect Then Exit Sub
    If mPickerVisibleCount <= 0 Then Exit Sub
    mPickerLoading = True
    Set lst = frm.Controls("lstItems")
    For i = 0 To mPickerVisibleCount - 1
        mPickerChecked(mPickerVisibleIdx(i)) = checked
        If i < lst.ListCount Then lst.Selected(i) = checked
    Next i
    mPickerLoading = False
    UpdatePickerSelection frm
End Sub

Private Sub SyncVisibleChecks(frm As Object)
    Dim lst As Object
    Dim i As Long
    Dim orig As Long

    If mPickerVisibleCount <= 0 Then Exit Sub
    Set lst = frm.Controls("lstItems")
    If Not gPickerMultiSelect Then
        For i = 0 To PickerItemCount() - 1
            mPickerChecked(i) = False
        Next i
    End If
    For i = 0 To mPickerVisibleCount - 1
        If i < lst.ListCount Then
            orig = mPickerVisibleIdx(i)
            mPickerChecked(orig) = lst.Selected(i)
        End If
    Next i
End Sub

Public Sub UpdatePickerSelection(frm As Object)
    Dim i As Long
    Dim total As Long
    Dim selected As Long
    Dim kw As String

    If mPickerLoading Then Exit Sub
    SyncVisibleChecks frm
    total = PickerItemCount()
    For i = 0 To total - 1
        If mPickerChecked(i) Then selected = selected + 1
    Next i
    On Error Resume Next
    kw = Trim$(CStr(frm.Controls("txtFilter").Text))
    On Error GoTo 0
    If Len(kw) > 0 Then
        frm.Controls("lblHint").Caption = "已选择 " & CStr(selected) & " 项（显示 " & _
            CStr(mPickerVisibleCount) & "/" & CStr(total) & " 项）"
    Else
        frm.Controls("lblHint").Caption = "已选择 " & CStr(selected) & " 项"
    End If
    With frm.Controls("btnOK")
        .Enabled = (selected > 0)
        .Default = .Enabled
    End With
    UpdatePickerDetail frm
End Sub

Public Sub AcceptPickerForm(frm As Object)
    Dim i As Long
    Dim total As Long
    Dim n As Long

    SyncVisibleChecks frm
    total = PickerItemCount()
    n = 0
    If total = 0 Then
        Erase gPickerSelected
        gPickerSelectedCount = 0
        gPickerAccepted = False
        Exit Sub
    End If
    ReDim gPickerSelected(total - 1)
    For i = 0 To total - 1
        If mPickerChecked(i) Then
            gPickerSelected(n) = i
            n = n + 1
        End If
    Next i
    gPickerSelectedCount = n
    gPickerAccepted = (n > 0)
End Sub

Public Sub ApplyWordDialogStyle(frm As Object)
    Dim c As Object

    frm.BackColor = vbButtonFace
    For Each c In frm.Controls
        c.Font.Name = "Microsoft YaHei UI"
        c.Font.Size = 9
        If TypeName(c) = "Label" Then
            c.ForeColor = vbButtonText
            c.BackStyle = fmBackStyleTransparent
        End If
    Next c
End Sub

Public Sub PickerApplyChrome(frm As Object)
    ApplyWordDialogStyle frm
    With frm.Controls("lstItems")
        .BackColor = vbWindowBackground
        .ForeColor = vbWindowText
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = vbButtonShadow
    End With
End Sub

' ---------------------------------------------------------------------------
' 窗口：加可拉伸边框（WS_THICKFRAME），并把宽高限制在最小/最大之间
' ---------------------------------------------------------------------------
Public Sub PickerMakeResizable(frm As Object)
#If VBA7 Then
    Dim hWnd As LongPtr
#Else
    Dim hWnd As Long
#End If
    Dim style As Long

    On Error Resume Next
    hWnd = FindWindowW(StrPtr("ThunderDFrame"), StrPtr(frm.Caption))
    If hWnd = 0 Then Exit Sub
    style = GetWindowLongW(hWnd, GWL_STYLE)
    If (style And WS_THICKFRAME) = 0 Then
        SetWindowLongW hWnd, GWL_STYLE, (style Or WS_THICKFRAME)
        DrawMenuBar hWnd
    End If
End Sub

Public Sub PickerClampSize(frm As Object)
    If mPickerClamping Then Exit Sub
    mPickerClamping = True
    On Error Resume Next
    If frm.Width > PICKER_MAX_WIDTH Then frm.Width = PICKER_MAX_WIDTH
    If frm.Width < PICKER_MIN_WIDTH Then frm.Width = PICKER_MIN_WIDTH
    If frm.Height > PICKER_MAX_HEIGHT Then frm.Height = PICKER_MAX_HEIGHT
    If frm.Height < PICKER_MIN_HEIGHT Then frm.Height = PICKER_MIN_HEIGHT
    mPickerClamping = False
End Sub

' ---------------------------------------------------------------------------
' 布局：内容区随窗口宽度伸缩；列表高度随窗口高度伸缩；按钮固定在右下角
' ---------------------------------------------------------------------------
Public Sub PickerLayout(frm As Object)
    Dim w As Single
    Dim h As Single
    Dim margin As Single
    Dim btnW As Single
    Dim gap As Single
    Dim btnTop As Single

    On Error Resume Next
    margin = DIALOG_MARGIN
    btnW = DIALOG_BUTTON_WIDTH
    gap = 6
    w = frm.InsideWidth
    h = frm.InsideHeight
    If w < 240 Or h < 180 Then Exit Sub

    btnTop = h - margin - DIALOG_BUTTON_HEIGHT
    frm.Controls("lblPrompt").Move margin, margin, w - 2 * margin, 16
    frm.Controls("lblFilter").Move margin, 34, 34, 16
    If gPickerMultiSelect Then
        frm.Controls("btnSelectNone").Move w - margin - 56, 31, 56, 20
        frm.Controls("btnSelectAll").Move w - margin - 56 - 4 - 48, 31, 48, 20
        frm.Controls("txtFilter").Move margin + 36, 31, w - 2 * margin - 36 - 114, 20
    Else
        frm.Controls("txtFilter").Move margin + 36, 31, w - 2 * margin - 36, 20
    End If
    frm.Controls("lstItems").Move margin, 57, w - 2 * margin, btnTop - 103
    frm.Controls("lblDetail").Move margin, btnTop - 40, w - 2 * margin, 32
    frm.Controls("btnCancel").Move w - margin - btnW, btnTop, btnW, DIALOG_BUTTON_HEIGHT
    frm.Controls("btnOK").Move w - margin - 2 * btnW - gap, btnTop, btnW, DIALOG_BUTTON_HEIGHT
    frm.Controls("lblHint").Move margin, btnTop + 5, _
        w - 3 * margin - 2 * btnW - gap, 16

    mPickerLastW = w
    mPickerLastH = h
    UpdatePickerHorizontalScroll frm
End Sub

Public Sub PickerSyncLayout(frm As Object)
    On Error Resume Next
    PickerClampSize frm
    If Abs(frm.InsideWidth - mPickerLastW) > 0.5 Or _
       Abs(frm.InsideHeight - mPickerLastH) > 0.5 Then
        PickerLayout frm
    End If
End Sub

Private Function PickerBoolText(ByVal value As Boolean) As String
    If value Then
        PickerBoolText = "True"
    Else
        PickerBoolText = "False"
    End If
End Function

' 测试入口：选择器窗体能否加载并填充条目
Public Function TestPickerForm() As String
    Dim frm As Object
    Dim lst As Object
    Dim initiallyEnabled As Boolean

    On Error GoTo EH
    ResetPicker
    gPickerTitle = "测试选择器"
    gPickerPrompt = "勾选："
    AddPickerItem "条目一", "1"
    AddPickerItem "条目二", "2"
    Set frm = VBA.UserForms.Add("frmPicker")
    Load frm
    LoadPickerForm frm
    Set lst = frm.Controls("lstItems")
    initiallyEnabled = frm.Controls("btnOK").Enabled
    lst.Selected(1) = True
    UpdatePickerSelection frm
    AcceptPickerForm frm
    TestPickerForm = "ok|" & CStr(lst.ListCount) & "|" & CStr(lst.ListStyle) & "|" & _
        PickerBoolText(initiallyEnabled) & "|" & PickerBoolText(frm.Controls("btnOK").Enabled) & "|" & _
        frm.Controls("lblHint").Caption & "|" & CStr(gPickerSelected(0))
    On Error Resume Next
    Unload frm
    Exit Function
EH:
    TestPickerForm = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function

' 测试入口：窗口尺寸限制与随窗口变化的布局
Public Function TestPickerLayout() As String
    Dim frm As Object
    Dim wMax As Single
    Dim wMin As Single
    Dim hMax As Single
    Dim listW As Single

    On Error GoTo EH
    ResetPicker
    AddPickerItem "条目一", "1"
    AddPickerItem "条目二", "2"
    Set frm = VBA.UserForms.Add("frmPicker")
    Load frm
    LoadPickerForm frm
    PickerApplyChrome frm

    frm.Width = PICKER_MAX_WIDTH + 300
    PickerSyncLayout frm
    wMax = frm.Width

    frm.Width = PICKER_MIN_WIDTH - 120
    PickerSyncLayout frm
    wMin = frm.Width

    frm.Height = PICKER_MAX_HEIGHT + 300
    PickerSyncLayout frm
    hMax = frm.Height

    frm.Width = 700
    frm.Height = 500
    PickerSyncLayout frm
    listW = frm.Controls("lstItems").Width

    TestPickerLayout = "ok|" & PickerBoolText(wMax <= PICKER_MAX_WIDTH) & "|" & _
        PickerBoolText(wMin >= PICKER_MIN_WIDTH) & "|" & _
        PickerBoolText(hMax <= PICKER_MAX_HEIGHT) & "|" & _
        PickerBoolText(listW > 600)

    On Error Resume Next
    Unload frm
    Exit Function
EH:
    TestPickerLayout = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function
