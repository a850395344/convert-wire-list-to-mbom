Option Explicit

' Console UI and public button macros for wire2mbom table macro.
Private mBusy As Boolean
Private mPrevScreen As Boolean
Private mPrevEvents As Boolean
Private mPrevAlerts As Boolean
Private mPrevCalc As Variant
Private mPrevStatus As Variant

Private Const UI_C_CANVAS As String = "F7F9FC"
Private Const UI_C_WHITE As String = "FFFFFF"
Private Const UI_C_ALT As String = "F3F6FA"
Private Const UI_C_PRIMARY As String = "0F5C63"
Private Const UI_C_SOFT As String = "E8F4F4"
Private Const UI_C_TEXT As String = "0F172A"
Private Const UI_C_SECOND As String = "52606D"
Private Const UI_C_WEAK As String = "8A97A8"
Private Const UI_C_BORDER As String = "E2E8F0"
Private Const UI_C_INFO As String = "2563EB"
Private Const UI_C_DANGER As String = "D14343"
Private Const UI_C_SUCCESS As String = "10B981"
Private Const UI_C_WARN As String = "F59E0B"

Private Const PLACEHOLDER_PROJECT As String = "自动取图纸号 / 车型，可手动修改"

Private Function UI_Color(ByVal h As String) As Long
    Dim r As Long, g As Long, b As Long
    r = CLng("&H" & Mid$(h, 1, 2))
    g = CLng("&H" & Mid$(h, 3, 2))
    b = CLng("&H" & Mid$(h, 5, 2))
    UI_Color = RGB(r, g, b)
End Function

Private Function UI_Sheet() As Worksheet
    Set UI_Sheet = ThisWorkbook.Worksheets(1)
End Function

Private Function UI_Text(ByVal ws As Worksheet, ByVal addr As String) As String
    Dim v As Variant
    v = ws.Range(addr).Value
    If IsError(v) Then UI_Text = "": Exit Function
    UI_Text = PyStrip(CStr(v))
End Function

Private Function UI_Joined(ByVal ws As Worksheet, ByVal addr As String) As String
    UI_Joined = Replace(NzText(ws.Range(addr).Value), vbCr, " ")
End Function

Private Function UI_IsFile(ByVal p As String) As Boolean
    Dim fso As Object
    If Len(p) = 0 Then Exit Function
    On Error GoTo SimpleDir
    Set fso = CreateObject("Scripting.FileSystemObject")
    UI_IsFile = fso.FileExists(p)
    Exit Function
SimpleDir:
    UI_IsFile = (Len(Dir$(p)) > 0)
End Function

Private Sub UI_PaintRange(ByVal ws As Worksheet, ByVal addr As String, ByVal fillHex As String, ByVal fontHex As String, Optional ByVal bold As Boolean = False, Optional ByVal italic As Boolean = False, Optional ByVal fontSize As Double = 0, Optional ByVal wrap As Boolean = False, Optional ByVal horizontal As Long = -4108, Optional ByVal indent As Long = 0)
    Dim rng As Range
    W2M_Trace "UI_PaintRange enter " & addr & " fill=" & fillHex & " font=" & fontHex & " indent=" & CStr(indent)
    Set rng = ws.Range(addr)
    If Len(fillHex) > 0 Then rng.Interior.Color = UI_Color(fillHex)
    W2M_Trace "UI_PaintRange fill ok"
    With rng.Font
        .Name = "Microsoft YaHei"
        W2M_Trace "UI_PaintRange font name ok"
        If Len(fontHex) > 0 Then .Color = UI_Color(fontHex)
        .Bold = bold
        .Italic = italic
        If fontSize > 0 Then .Size = fontSize
    End With
    W2M_Trace "UI_PaintRange font ok"
    rng.HorizontalAlignment = horizontal
    W2M_Trace "UI_PaintRange halign ok"
    rng.VerticalAlignment = -4108
    W2M_Trace "UI_PaintRange valign ok"
    rng.WrapText = wrap
    W2M_Trace "UI_PaintRange wrap ok"
    If indent > 0 Then
        W2M_Trace "UI_PaintRange setting indent"
        On Error Resume Next
        rng.IndentLevel = indent
        Err.Clear
        On Error GoTo 0
        W2M_Trace "UI_PaintRange indent attempted"
    End If
End Sub

Private Sub UI_SetValue(ByVal ws As Worksheet, ByVal addr As String, ByVal text As String)
    ws.Range(addr).NumberFormat = "@"
    ws.Range(addr).Value = text
End Sub

Private Sub UI_Pill(ByVal text As String, ByVal fillHex As String, ByVal fontHex As String)
    Dim ws As Worksheet
    Set ws = UI_Sheet()
    ws.Range("K2").Value = text
    UI_PaintRange ws, "K2:L2", fillHex, fontHex, True, False, 9, False, -4108, 0
    ws.Range("K2:L2").Borders.LineStyle = 0
End Sub

Private Sub UI_ActionStatus(ByVal text As String, ByVal fillHex As String, ByVal fontHex As String, Optional ByVal bold As Boolean = True, Optional ByVal wrap As Boolean = False)
    Dim ws As Worksheet
    W2M_Trace "UI_ActionStatus enter len=" & CStr(Len(text))
    Set ws = UI_Sheet()
    ws.Range("E25").Value = text
    W2M_Trace "UI_ActionStatus value set"
    UI_PaintRange ws, "E25:L26", fillHex, fontHex, bold, False, 10.5, wrap, -4131, 1
    W2M_Trace "UI_ActionStatus painted"
End Sub

Private Sub UI_Summary(ByVal line1 As String, ByVal line2 As String, ByVal line3 As String, Optional ByVal isError As Boolean = False)
    Dim ws As Worksheet
    Set ws = UI_Sheet()
    ws.Rows(31).RowHeight = IIf(isError, 32, 18)
    ws.Range("C31").Value = line1
    ws.Range("C32").Value = line2
    ws.Range("C33").Value = line3
    UI_PaintRange ws, "C31:L31", "", IIf(isError, UI_C_DANGER, UI_C_TEXT), True, False, 10, isError, -4131, 0
    UI_PaintRange ws, "C32:L32", "", IIf(isError, UI_C_SECOND, UI_C_TEXT), False, False, 10, True, -4131, 0
    UI_PaintRange ws, "C33:L33", "", IIf(isError, UI_C_WEAK, UI_C_SECOND), False, False, 10, True, -4131, 0
End Sub

Public Function UI_DeriveProject(ByVal meta As Object, ByVal srcPath As String) As String
    Dim raw As String, k As Variant, stem As String, fso As Object
    For Each k In Array("图纸号", "车型")
        raw = ""
        If meta.Exists(CStr(k)) Then raw = PyStrip(NzText(meta(CStr(k))))
        If Len(raw) > 0 And raw <> "-" Then
            If Not (LCase$(raw) = "none" Or raw = "未命名项目") Then
                UI_DeriveProject = raw
                Exit Function
            End If
        End If
    Next k
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    stem = fso.GetBaseName(srcPath)
    On Error GoTo 0
    If Len(stem) > 0 Then UI_DeriveProject = stem Else UI_DeriveProject = "未命名项目"
End Function

Public Function UI_CleanProject(ByVal raw As String) As String
    Dim s As String, i As Long, ch As String, code As Long, invalid As String
    s = PyStrip(raw)
    invalid = "\/:*?[]"
    For i = Len(s) To 1 Step -1
        ch = Mid$(s, i, 1)
        code = AscW(ch) And &HFFFF&
        If code < 32 Or InStr(1, invalid, ch, vbBinaryCompare) > 0 Then
            s = Left$(s, i - 1) & Mid$(s, i + 1)
        End If
    Next i
    Do While Len(s) > 0
        ch = Left$(s, 1)
        If ch = "'" Or IsPySpace(AscW(ch)) Then s = Mid$(s, 2) Else Exit Do
    Loop
    Do While Len(s) > 0
        ch = Right$(s, 1)
        If ch = "'" Or IsPySpace(AscW(ch)) Then s = Left$(s, Len(s) - 1) Else Exit Do
    Loop
    If Len(s) = 0 Then s = "未命名项目"
    If Len(s) > 24 Then s = Left$(s, 24)
    UI_CleanProject = s
End Function

Public Function UI_MakeSheetName(ByVal raw As String) As String
    Dim prefix As String, suffix As String
    suffix = "MBOM待核对"
    prefix = UI_CleanProject(raw)
    If Len(prefix) > 31 - Len(suffix) Then prefix = Left$(prefix, 31 - Len(suffix))
    UI_MakeSheetName = prefix & suffix
End Function

Private Sub UI_ProjectDisplay(ByVal text As String, ByVal isPlaceholder As Boolean)
    Dim ws As Worksheet
    Set ws = UI_Sheet()
    ws.Range("E22").Value = text
    UI_PaintRange ws, "E22:J22", UI_C_CANVAS, IIf(isPlaceholder, UI_C_WEAK, UI_C_TEXT), Not isPlaceholder, False, IIf(isPlaceholder, 10, 11), False, -4131, 1
End Sub

Private Sub UI_ResetWireTexts()
    Dim ws As Worksheet
    Set ws = UI_Sheet()
    ws.Range("C8").Value = "尚未选择线表文件"
    UI_PaintRange ws, "C8:J8", UI_C_WHITE, UI_C_SECOND, False, False, 11, False, -4131, 0
    ws.Range("C9").Value = "点击右侧「选择线表…」· 仅在本机只读解析，不修改源文件"
    UI_PaintRange ws, "C9:J9", UI_C_WHITE, UI_C_WEAK, False, False, 9, False, -4131, 0
End Sub

Private Sub UI_ResetEbomTexts()
    Dim ws As Worksheet
    Set ws = UI_Sheet()
    ws.Range("C12").Value = "未导入  ·  允许直接生成 MBOM，对应列保持 “-”"
    UI_PaintRange ws, "C12:J12", UI_C_WHITE, UI_C_SECOND, False, False, 10, False, -4131, 0
    ws.Range("C13").Value = "可选  ·  导入后按生产列自动补全端子 / Jetty 码 / 雨塞 / 处理方式 / 绝缘方式"
    UI_PaintRange ws, "C13:J13", UI_C_WHITE, UI_C_WEAK, False, False, 9, False, -4131, 0
End Sub

Private Sub UI_ResetPointsTexts()
    Dim ws As Worksheet
    Set ws = UI_Sheet()
    ws.Range("C16").Value = "未导入  ·  不启用搭铁连通分组，不按 GB 前缀兜底"
    UI_PaintRange ws, "C16:J16", UI_C_WHITE, UI_C_SECOND, False, False, 10, False, -4131, 0
    ws.Range("C17").Value = "可选  ·  导入后识别压接点、搭铁点、方向与看板级别"
    UI_PaintRange ws, "C17:J17", UI_C_WHITE, UI_C_WEAK, False, False, 9, False, -4131, 0
End Sub

Private Sub UI_InfoGood(ByVal addr As String, ByVal text As String)
    Dim ws As Worksheet, rr As String
    Set ws = UI_Sheet()
    rr = Replace(addr, "C", "C", 1, 1)
    ws.Range(addr).Value = text
    If addr = "C9" Then rr = "C9:J9"
    If addr = "C13" Then rr = "C13:J13"
    If addr = "C17" Then rr = "C17:J17"
    UI_PaintRange ws, rr, UI_C_SOFT, UI_C_PRIMARY, True, False, 9, False, -4131, 1
End Sub

Private Sub UI_InfoBad(ByVal addr As String, ByVal text As String)
    Dim ws As Worksheet, rr As String
    Set ws = UI_Sheet()
    ws.Range(addr).Value = text
    rr = Replace(addr, "C", "C", 1, 1)
    If addr = "C9" Then rr = "C9:J9"
    If addr = "C13" Then rr = "C13:J13"
    If addr = "C17" Then rr = "C17:J17"
    UI_PaintRange ws, rr, UI_C_DANGER, UI_C_DANGER, True, False, 9, False, -4131, 1
End Sub

' kind: 1 wirelist, 2 EBOM, 3 points. Returns True on successful preview.
Public Function UI_ImportPath(ByVal kind As Long, ByVal p As String) As Boolean
    Dim ws As Worksheet, rd As Object, maps As Object, pts As Object, meta As Object
    Dim info As String, rawProject As String, stateAddr As String, dispAddr As String, infoAddr As String
    Set ws = UI_Sheet()
    p = PyStrip(p)
    If Len(p) = 0 Then Exit Function
    stateAddr = "AA" & CStr(kind)
    UI_SetValue ws, stateAddr, p
    On Error GoTo ImportFailed
    Select Case kind
        Case 1
            dispAddr = "C8": infoAddr = "C9"
            ws.Range("C8").Value = p
    UI_PaintRange ws, "C8:J8", UI_C_WHITE, UI_C_TEXT, True, False, 10.5, False, -4131, 0
            UI_InfoGood "C9", "正在读取线表并识别表头…"
            Set rd = RD_Read(p, "auto_wirelist")
            If Not CBool(rd("ok")) Then
                UI_InfoBad "C9", "读取失败  ·  " & Replace(NzText(rd("error")), vbCr, " "): UI_InfoBad "C9", "读取失败  ·  " & Replace(NzText(rd("error")), vbCr, " ")
            Else
                Set meta = rd("meta")
                info = "已识别  ·  Sheet「" & meta("_sheet_name") & "」  ·  表头第 " & meta("_header_row") & " 行  ·  有效 " & rd("records").Count & " 行  ·  " & rd("variantCount") & " 个变体"
                UI_InfoGood "C9", info
                rawProject = UI_DeriveProject(meta, p)
                UI_ProjectDisplay rawProject, False
                UI_Pill "就绪", UI_C_SOFT, UI_C_PRIMARY
            End If
        Case 2
            infoAddr = "C13"
            ws.Range("C12").Value = p
    UI_PaintRange ws, "C12:J12", UI_C_WHITE, UI_C_TEXT, True, False, 10.5, False, -4131, 0
            UI_InfoGood "C13", "正在载入 EBOM 生产列…"
            Set maps = EB_Load(p)
            If Not CBool(maps("ok")) Then
                UI_InfoBad "C13", "载入失败  ·  " & Replace(NzText(maps("error")), vbCr, " ")
            Else
                info = "已载入  ·  " & maps("rows") & " 条材料记录  ·  端子点 " & maps("terminal_by_point").Count & "  ·  防水塞 " & maps("seal_by_pair").Count & "  ·  工艺点 " & maps("process_by_point").Count
                UI_InfoGood "C13", info
                UI_Pill "就绪", UI_C_SOFT, UI_C_PRIMARY
            End If
        Case 3
            infoAddr = "C17"
            ws.Range("C16").Value = p
    UI_PaintRange ws, "C16:J16", UI_C_WHITE, UI_C_TEXT, True, False, 10.5, False, -4131, 0
            UI_InfoGood "C17", "正在载入点位表…"
            Set pts = PT_Load(p)
            If Not CBool(pts("ok")) Then
                UI_InfoBad "C17", "载入失败  ·  " & Replace(NzText(pts("error")), vbCr, " ")
            Else
                info = "已载入  ·  压接点 " & pts("weld").Count & " 个  ·  搭铁点 " & pts("ground").Count & " 个"
                If pts.Exists("duplicates") Then info = info & "  ·  重复编号 " & pts("duplicates").Count & " 个"
                UI_InfoGood "C17", info
                UI_Pill "就绪", UI_C_SOFT, UI_C_PRIMARY
            End If
    End Select
    UI_ImportPath = True
    Exit Function
ImportFailed:
    Dim msg As String
    msg = "载入失败  ·  " & Err.Description
    Select Case kind
        Case 1: UI_InfoBad "C9", msg
        Case 2: UI_InfoBad "C13", msg
        Case 3: UI_InfoBad "C17", msg
    End Select
    UI_ImportPath = False
End Function

Private Sub UI_Pick(ByVal kind As Long)
    Dim ws As Worksheet, stateAddr As String, title As String, p As String
    Dim oldScreen As Boolean
    If mBusy Then Exit Sub
    On Error GoTo PickErr
    Set ws = UI_Sheet()
    stateAddr = "AA" & CStr(kind)
    Select Case kind
        Case 1: title = "选择线表（回路表）  ·  Windows 原生文件对话框"
        Case 2: title = "选择 EBOM（可选）  ·  Windows 原生文件对话框"
        Case 3: title = "选择点位表（可选）  ·  Windows 原生文件对话框"
    End Select
    p = FD_PickExcel(title, UV_InitialFile(ws.Range(stateAddr).Value, kind))
    If Len(p) = 0 Then
        mPrevStatus = Application.StatusBar
        Exit Sub
    End If
    oldScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False
    If kind = 1 Then
        ' clear stale previews for other kinds only when a new wirelist is selected? keep them
    End If
    UI_ImportPath kind, p
    Application.ScreenUpdating = oldScreen
    Exit Sub
PickErr:
    Application.ScreenUpdating = oldScreen
    UI_Pill "需处理", UI_C_DANGER, UI_C_DANGER
    UI_Summary "未完成导入：" & Err.Description, "请检查文件是否被占用或格式是否受支持后重试。", "", True
End Sub

Private Function UV_InitialFile(ByVal v As Variant, ByVal kind As Long) As String
    Dim p As String
    p = PyStrip(NzText(v))
    If Len(p) > 0 Then UV_InitialFile = p
End Function

Public Sub W2M_PickWirelist()
    UI_Pick 1
End Sub

Public Sub W2M_PickEbom()
    UI_Pick 2
End Sub

Public Sub W2M_PickPoints()
    UI_Pick 3
End Sub

' 下载点位表模板：弹原生保存框，默认保存到成品所在目录，内容与桌面软件一致。
Public Sub W2M_DownloadPointsTpl()
    Dim baseDir As String, initPath As String, target As Variant
    Dim n As Long, ok As Boolean, msg As String
    If mBusy Then Exit Sub
    On Error GoTo ErrHandler
    baseDir = ThisWorkbook.Path
    If Len(baseDir) = 0 Then baseDir = CurDir$
    initPath = baseDir & "\点位表模板.xlsx"
    n = 1
    Do While Len(Dir$(initPath)) > 0
        n = n + 1
        initPath = baseDir & "\点位表模板(" & n & ").xlsx"
    Loop
    target = Application.GetSaveAsFilename(InitialFileName:=initPath, _
        FileFilter:="Excel 工作簿 (*.xlsx), *.xlsx", Title:="下载点位表模板")
    If VarType(target) = vbBoolean Then Exit Sub  ' 用户取消
    ok = PT_ExportTemplate(CStr(target))
    If ok Then
        UI_InfoGood "C17", "点位表模板已保存  ·  " & CStr(target)
        UI_Pill "就绪", UI_C_SOFT, UI_C_PRIMARY
        MsgBox "点位表模板已保存到：" & vbLf & CStr(target), vbInformation, "下载点位表模板"
    Else
        UI_InfoBad "C17", "点位表模板保存失败  ·  请检查目标文件是否被占用"
        UI_Pill "需处理", UI_C_DANGER, UI_C_DANGER
    End If
    Exit Sub
ErrHandler:
    UI_InfoBad "C17", "点位表模板保存失败  ·  " & Replace(Err.Description, vbCr, " ")
End Sub

 ' ---------------------------------------------------------------- 复制粘贴输入（线表）
 ' 从「粘贴线表」工作表读取粘贴区数据，写入临时 .xlsx，走与「选择线表」完全相同的 RD_Read/PL_Run 处理路径，结果 100% 一致。
Public Sub W2M_PasteWirelist()
    Dim ws As Worksheet, srcWs As Object
    Dim wbTemp As Object, wsTemp As Object, vals As Variant
    Dim tempPath As String, lastR As Long, lastC As Long, r As Long, c As Long
    Dim oldScreen As Boolean
    On Error GoTo ErrHandler
    If mBusy Then Exit Sub
    Set ws = UI_Sheet()

    On Error Resume Next
    Set srcWs = ThisWorkbook.Worksheets("粘贴线表")
    On Error GoTo ErrHandler
    If srcWs Is Nothing Then
        UI_InfoBad "C42", "找不到「粘贴线表」工作表，请使用最新成品。"
        Exit Sub
    End If

    lastR = srcWs.UsedRange.Rows.Count
    lastC = srcWs.UsedRange.Columns.Count
    If lastR < 2 Then
        UI_InfoBad "C42", "粘贴区为空，请先把线表数据（含表头）粘贴到「粘贴线表」工作表的 A1。"
        Exit Sub
    End If

    tempPath = Environ$("TEMP") & "\w2m_paste_wirelist_" & Format$(Now, "yyyymmdd_hhnnss") & ".xlsx"
    Set wbTemp = Application.Workbooks.Add
    Set wsTemp = wbTemp.Worksheets(1)

    ' 从第 2 行开始复制（跳过第 1 行说明文本），写到 temp 的 A1，使布局与原始文件一致
    Dim pasteRng As Object
    Set pasteRng = srcWs.Range(srcWs.Cells(2, 1), srcWs.Cells(lastR, lastC))
    vals = pasteRng.Value2
    If IsArray(vals) Then
        wsTemp.Range("A1").Resize(UBound(vals, 1), UBound(vals, 2)).Value = vals
    Else
        wsTemp.Range("A1").Value = vals
    End If

    On Error Resume Next
    wbTemp.SaveAs Filename:=tempPath, FileFormat:=51
    wbTemp.Close False
    Set wbTemp = Nothing
    On Error GoTo ErrHandler

    W2M_Trace "W2M_PasteWirelist: temp=" & tempPath & " rows=" & CStr(lastR)
    UI_SetValue ws, "AA1", tempPath
    UI_Pill "就绪", UI_C_SOFT, UI_C_PRIMARY

    oldScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False
    UI_RunGeneration
    Application.ScreenUpdating = oldScreen

    ' 清理临时文件
    On Error Resume Next
    Kill tempPath
    On Error GoTo ErrHandler
    Exit Sub

ErrHandler:
    UI_InfoBad "C42", "粘贴线表导入失败：" & Replace(Err.Description, vbCr, " ")
    UI_Pill "需处理", UI_C_DANGER, UI_C_DANGER
End Sub

' ---------------------------------------------------------------- 复制粘贴输入（EBOM）
' 从「粘贴EBOM」工作表读取粘贴区数据，写入临时 .xlsx，作为 EBOM 路径存入 AA2。
Public Sub W2M_PasteEbom()
    Dim ws As Worksheet, srcWs As Object
    Dim wbTemp As Object, wsTemp As Object, vals As Variant
    Dim tempPath As String, lastR As Long, lastC As Long
    On Error GoTo ErrHandler
    If mBusy Then Exit Sub
    Set ws = UI_Sheet()

    On Error Resume Next
    Set srcWs = ThisWorkbook.Worksheets("粘贴EBOM")
    On Error GoTo ErrHandler
    If srcWs Is Nothing Then
        UI_InfoBad "C48", "找不到「粘贴EBOM」工作表，请使用最新成品。"
        Exit Sub
    End If

    lastR = srcWs.UsedRange.Rows.Count
    lastC = srcWs.UsedRange.Columns.Count
    If lastR < 2 Then
        UI_InfoBad "C48", "粘贴区为空，请先把 EBOM 数据（含表头）粘贴到「粘贴EBOM」工作表的 A1。"
        Exit Sub
    End If

    tempPath = Environ$("TEMP") & "\w2m_paste_ebom_" & Format$(Now, "yyyymmdd_hhnnss") & ".xlsx"
    Set wbTemp = Application.Workbooks.Add
    Set wsTemp = wbTemp.Worksheets(1)

    ' 从第 2 行开始复制（跳过第 1 行说明文本），写到 temp 的 A1，使布局与原始文件一致
    Dim pasteRng As Object
    Set pasteRng = srcWs.Range(srcWs.Cells(2, 1), srcWs.Cells(lastR, lastC))
    vals = pasteRng.Value2
    If IsArray(vals) Then
        wsTemp.Range("A1").Resize(UBound(vals, 1), UBound(vals, 2)).Value = vals
    Else
        wsTemp.Range("A1").Value = vals
    End If

    On Error Resume Next
    wbTemp.SaveAs Filename:=tempPath, FileFormat:=51
    wbTemp.Close False
    Set wbTemp = Nothing
    On Error GoTo ErrHandler

    W2M_Trace "W2M_PasteEbom: temp=" & tempPath & " rows=" & CStr(lastR)
    UI_SetValue ws, "AA2", tempPath
    UI_Pill "就绪", UI_C_SOFT, UI_C_PRIMARY
    UI_ActionStatus "○  EBOM 已粘贴  ·  请点「生成 MBOM」继续", UI_C_ALT, UI_C_SECOND, False, False
    Exit Sub

ErrHandler:
    UI_InfoBad "C48", "EBOM 粘贴导入失败：" & Replace(Err.Description, vbCr, " ")
    UI_Pill "需处理", UI_C_DANGER, UI_C_DANGER
End Sub

Public Sub W2M_ClearSelections()
    Dim ws As Worksheet
    On Error Resume Next
    Application.StatusBar = False
    Set ws = UI_Sheet()
    UI_SetValue ws, "AA1", ""
    UI_SetValue ws, "AA2", ""
    UI_SetValue ws, "AA3", ""
    UI_PaintRange ws, "AA1:AA3", "", "", False, False, 0, False, -4131, 0
    UI_ResetWireTexts
    UI_ResetEbomTexts
    UI_ResetPointsTexts
    UI_ProjectDisplay PLACEHOLDER_PROJECT, True
    UI_ActionStatus "○  等待导入      先选择线表；EBOM 与点位表按需添加", UI_C_ALT, UI_C_SECOND, False, False
    UI_Pill "等待导入", UI_C_ALT, UI_C_SECOND
    UI_Summary "尚未生成 MBOM。", "选择线表后可生成；校验信息会与源线表、输出行保持可追溯。", "结果页以「待核对」命名，仅作为核对底稿，不表示已批准投产。", False
    ThisWorkbook.Worksheets(1).Activate
End Sub

Public Sub UI_Progress(ByVal pct As Long, ByVal msg As String)
    On Error Resume Next
    Dim ws As Worksheet, fillCols As Long, endCol As Long
    W2M_Trace "UI_Progress " & CStr(pct) & " " & msg
    Set ws = UI_Sheet()
    If pct < 0 Then pct = 0
    If pct > 100 Then pct = 100
    UI_Pill "转换中", UI_C_SOFT, UI_C_INFO
    ws.Range("E25").Value = "◌  正在转换  ·  " & CStr(pct) & "%  ·  " & msg
    UI_PaintRange ws, "E25:L26", UI_C_SOFT, UI_C_PRIMARY, True, False, 10.5, False, -4131, 1
    ' 单元格条形进度条（E24:L24，宽 7 列）：整条为淡灰轨道，按 pct 填充主色/成功色
    fillCols = Int(7 * pct / 100)
    If fillCols < 0 Then fillCols = 0
    If pct > 0 And fillCols = 0 Then fillCols = 1
    If fillCols > 7 Then fillCols = 7
    UI_PaintRange ws, "E24:L24", IIf(pct = 100, UI_C_SUCCESS, UI_C_WEAK), "", False, False, 0, False, -4131, 0
    If fillCols > 0 Then
        endCol = 4 + fillCols  ' E(5) 起算：1→E...7→L
        UI_PaintRange ws, "E24:" & Chr(64 + endCol) & "24", IIf(pct = 100, UI_C_SUCCESS, UI_C_PRIMARY), "", False, False, 0, False, -4131, 0
    End If
    Application.StatusBar = "wire2mbom  |  " & CStr(pct) & "%  |  " & msg
    DoEvents
End Sub

Private Sub UI_ShowFailure(ByVal msg As String)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = UI_Sheet()
    UI_Pill "需处理", UI_C_DANGER, UI_C_DANGER
    UI_ActionStatus "×  转换未完成  ·  请核对下方提示并修正后重试", UI_C_DANGER, UI_C_DANGER, True, False
    UI_Summary msg, "请检查所选文件是否为受支持的 Excel 工作簿、是否含有效表头与必需字段。", "未生成新的结果页；已生成的原结果页不会被本次失败覆盖。", True
    UI_SetValue ws, "AA4", "ERROR: " & msg
    Application.StatusBar = "wire2mbom  |  " & msg
End Sub

Private Function UI_RunGeneration() As String
    Dim ws As Worksheet, srcPath As String, ebomPath As String, pointsPath As String
    Dim userProject As String, rawProject As String, target As String
    Dim res As Object, render As Object, errText As String
    Dim rowsCount As Long, warns As Long, errs As Long, issues As Long, totalIssues As Long
    Dim totalGroups As Long, crimpTotal As Long, aggCount As Long, variantCount As Long
    Dim ebomPhrase As String
    Dim i As Long
    If mBusy Then UI_RunGeneration = "忙碌": Exit Function
    mBusy = True
    On Error GoTo ErrHandler
    Set ws = UI_Sheet()
    mPrevScreen = Application.ScreenUpdating
    mPrevEvents = Application.EnableEvents
    mPrevAlerts = Application.DisplayAlerts
    mPrevCalc = Application.Calculation
    mPrevStatus = Application.StatusBar
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = -4135
    srcPath = UI_Text(ws, "AA1")
    ebomPath = UI_Text(ws, "AA2")
    pointsPath = UI_Text(ws, "AA3")
    userProject = PyStrip(NzText(ws.Range("E22").Value))
    If userProject = PLACEHOLDER_PROJECT Then userProject = ""
    If Len(srcPath) = 0 Then
        errText = "未选择线表文件：请先点击「选择线表…」。"
        UI_ShowFailure errText
        GoTo CleanExit
    End If
    W2M_Trace "PL_Run start: " & srcPath
    Set res = PL_Run(srcPath, ebomPath, pointsPath, "auto_wirelist")
    W2M_Trace "PL_Run returned ok=" & CStr(res("ok")) & " err=" & NzText(res("error"))
    If Not CBool(res("ok")) Then
        errText = NzText(res("error"))
        UI_ShowFailure errText
        GoTo CleanExit
    End If
    If Len(userProject) = 0 Then
        rawProject = UI_DeriveProject(res("meta"), srcPath)
    Else
        rawProject = userProject
    End If
    rawProject = UI_CleanProject(rawProject)
    target = UI_MakeSheetName(rawProject)
    res.Add "targetSheetName", target
    UI_Progress 92, "写入工作表 2 与核对辅助页"
    Set render = EX_Render(res)
    If Not CBool(render("ok")) Then
        errText = "结果页写入失败：" & NzText(render("error"))
        UI_ShowFailure errText
        GoTo CleanExit
    End If
    ' 生成后刷新版本日志工作表（索引 >= 2 的页会被 EX_Render 重建）
    W2M_ShowChangelog
    rowsCount = res("rows").Count
    W2M_Trace "UI success: rowsCount=" & CStr(rowsCount)
    variantCount = CLng(res("variantCount"))
    aggCount = res("aggregation").Count
    W2M_Trace "UI success: counts variants=" & CStr(variantCount) & " agg=" & CStr(aggCount)
    totalGroups = 0
    If res("stats").Exists("总组数") Then totalGroups = CLng(res("stats")("总组数"))
    W2M_Trace "UI success: totalGroups=" & CStr(totalGroups)
    crimpTotal = 0
    If res("stats").Exists("crimp") Then
        crimpTotal = CLng(res("stats")("crimp")("端子1")) + CLng(res("stats")("crimp")("端子2"))
    End If
    W2M_Trace "UI success: crimpTotal=" & CStr(crimpTotal)
    totalIssues = res("issues").Count
    W2M_Trace "UI success: totalIssues=" & CStr(totalIssues)
    For i = 1 To totalIssues
        Select Case CStr(res("issues")(i)("level"))
            Case "warn": warns = warns + 1
            Case "error": errs = errs + 1
        End Select
    Next i
    If res("stats").Exists("ebom") Then ebomPhrase = "EBOM 已补全" Else ebomPhrase = "未导入 EBOM（对应列保持 “-”）"
    Application.ScreenUpdating = mPrevScreen
    UI_Progress 100, "完成"
    W2M_Trace "UI success: progress100 done"
    UI_Pill "待核对", UI_C_SOFT, UI_C_PRIMARY
    W2M_Trace "UI success: pill done"
    UI_ActionStatus "●  转换完成 · 待核对      输出 " & rowsCount & " 行  /  " & (warns + errs) & " 条校验提示", UI_C_SOFT, UI_C_PRIMARY, True, False
    W2M_Trace "UI success: action status done"
    UI_ProjectDisplay rawProject, False
    W2M_Trace "UI success: project display done"
    UI_Summary "工作表「" & target & "」已生成，请进入工作表 2 逐行核对。", _
        "输出 " & rowsCount & " 行  ·  " & variantCount & " 个变体  ·  物料汇总 " & aggCount & " 项  ·  " & totalGroups & " 个分组", _
        "校验提示 " & totalIssues & " 条（警告 " & warns & " / 错误 " & errs & "）  ·  合压 siehe 改写 " & crimpTotal & " 处  ·  " & ebomPhrase, False
    W2M_Trace "UI success: summary done"
    UI_SetValue ws, "AA4", "OK: " & target & " | rows=" & rowsCount & " | issues=" & totalIssues
    W2M_Trace "UI success: AA4 done"
    UI_RunGeneration = "OK: " & target
    W2M_Trace "UI success: return value assigned"
    Application.StatusBar = "wire2mbom  |  已生成 " & target
    On Error Resume Next
    ThisWorkbook.Worksheets(target).Activate
    On Error GoTo 0
    W2M_Trace "UI success: result sheet activated"
    GoTo CleanExit

ErrHandler:
    errText = Err.Description
    W2M_Trace "UI_RunGeneration ErrHandler: " & CStr(Err.Number) & " " & errText
    Err.Clear
    On Error Resume Next
    UI_ShowFailure "转换异常：" & errText
    On Error GoTo 0
    If Len(errText) = 0 Then errText = "未知错误"
    UI_RunGeneration = "ERROR: " & errText
CleanExit:
    On Error Resume Next
    If Not IsEmpty(mPrevCalc) Then Application.Calculation = mPrevCalc
    If Not IsEmpty(mPrevStatus) Then Application.StatusBar = mPrevStatus
    Application.EnableEvents = mPrevEvents
    Application.DisplayAlerts = mPrevAlerts
    Application.ScreenUpdating = mPrevScreen
    mBusy = False
    On Error GoTo 0
End Function

Public Sub W2M_Generate()
    UI_RunGeneration
End Sub

Public Function W2M_TestGenerate(ByVal srcPath As String, Optional ByVal ebomPath As String = "", Optional ByVal pointsPath As String = "", Optional ByVal projectName As String = "", Optional ByVal refreshPreview As Boolean = False) As String
    Dim ws As Worksheet
    Set ws = UI_Sheet()
    UI_SetValue ws, "AA1", srcPath
    UI_SetValue ws, "AA2", ebomPath
    UI_SetValue ws, "AA3", pointsPath
    If Len(projectName) > 0 Then
        ws.Range("E22").Value = projectName
    Else
        ws.Range("E22").Value = PLACEHOLDER_PROJECT
    End If
    If refreshPreview Then
        If Len(srcPath) > 0 Then UI_ImportPath 1, srcPath
        If Len(ebomPath) > 0 Then UI_ImportPath 2, ebomPath
        If Len(pointsPath) > 0 Then UI_ImportPath 3, pointsPath
        If Len(projectName) > 0 Then ws.Range("E22").Value = projectName
    End If
    W2M_TestGenerate = UI_RunGeneration()
End Function

' 版本日志工作表：从成品同目录的 CHANGELOG.md 读取；文件缺失时用内嵌简版。
' 不改动索引 1 的控制台页；工作表名「版本日志」固定，已存在则删除重建。
Public Sub W2M_ShowChangelog()
    Dim ws As Worksheet, old As Worksheet, s As Object
    Dim path As String, src As String, parts As Variant
    Dim linePart As Variant, lineText As String
    Dim r As Long, oldAlerts As Boolean, nRows As Long
    On Error GoTo ErrHandler
    ' 1) 读取 CHANGELOG.md（UTF-8）；失败用内嵌简版
    ' WPS 的 Application 没有 PathSeparator 属性（会报 #450），用字面路径分隔符。
    path = ThisWorkbook.Path & "\" & "CHANGELOG.md"
    src = ""
    On Error Resume Next
    Set s = CreateObject("ADODB.Stream")
    If Not s Is Nothing Then
        s.Open
        s.Type = 2
        s.Charset = "utf-8"
        s.LoadFromFile path
        src = s.ReadText
        s.Close
        Set s = Nothing
    End If
    On Error GoTo ErrHandler
    If Len(PyStrip(src)) = 0 Then
        Set parts = W2M_ChangelogFallback()
    Else
        src = Replace(src, vbCrLf, vbLf)
        src = Replace(src, vbCr, vbLf)
        parts = Split(src, vbLf)
    End If
    ' 2) 删除旧版本日志页（关确认框），新建放最后
    ' 查找已有「版本日志」页（若有则覆盖内容，避免 WPS 下删除中文工作表页的兼容问题）；无则新建放最后。
    Set ws = Nothing
    For Each old In ThisWorkbook.Worksheets
        If StrComp(old.Name, "版本日志", vbTextCompare) = 0 Then
            Set ws = old
            Exit For
        End If
    Next old
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add
        ws.Name = "版本日志"
    End If
    On Error Resume Next
    ws.Cells.Clear
    ws.Tab.Color = UI_Color(UI_C_PRIMARY)
    ' WPS 对少数单元格/页面属性支持不全（如 438 方法和数据成员未找到）：
    ' 逐项宽容写入，失败只跳过该项，保证「版本日志」页与正文仍完整生成。
    On Error Resume Next
    ws.Columns("A").ColumnWidth = 118#
    ' 3) 标题区
    On Error GoTo ErrHandler
    ws.Range("A1").Value = "wire2mbom 版本日志"
    ws.Range("A1").Font.Name = "Microsoft YaHei"
    ws.Range("A1").Font.Size = 18
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Color = UI_Color(UI_C_PRIMARY)
    ws.Range("A2").Value = "来源：CHANGELOG.md（成品同目录）  ·  表格宏 v1.0.2  ·  作者主页 dream.learnpro.com.cn"
    ws.Range("A2").Font.Name = "Microsoft YaHei"
    ws.Range("A2").Font.Size = 9
    ws.Range("A2").Font.Color = UI_Color(UI_C_WEAK)
    ws.Range("A2").HorizontalAlignment = -4131
    ws.Rows(1).RowHeight = 30#
    ws.Rows(2).RowHeight = 16#
    ' 4) 正文逐行写入
    r = 3
    For Each linePart In parts
        lineText = CStr(linePart)
        ws.Cells(r, 1).NumberFormat = "@"
        ws.Cells(r, 1).Value = lineText
        ws.Cells(r, 1).WrapText = True
        ws.Cells(r, 1).Font.Name = "Microsoft YaHei"
        ws.Cells(r, 1).VerticalAlignment = -4108
        If Left$(PyStrip(lineText), 3) = "###" Then
            ws.Cells(r, 1).Font.Size = 10
            ws.Cells(r, 1).Font.Bold = True
            ws.Cells(r, 1).Font.Color = UI_Color(UI_C_TEXT)
            ws.Rows(r).RowHeight = 18#
        ElseIf Left$(PyStrip(lineText), 2) = "##" Then
            ws.Cells(r, 1).Font.Size = 12
            ws.Cells(r, 1).Font.Bold = True
            ws.Cells(r, 1).Font.Color = UI_Color(UI_C_PRIMARY)
            ws.Rows(r).RowHeight = 24#
        ElseIf Left$(PyStrip(lineText), 1) = "#" Then
            ' 大标题（CHANGELOG 首行）跳过，页面已有自己的标题
            ws.Rows(r).RowHeight = 6#
        ElseIf Len(PyStrip(lineText)) = 0 Then
            ws.Rows(r).RowHeight = 8#
        Else
            ws.Cells(r, 1).Font.Size = 10
            ws.Cells(r, 1).Font.Color = UI_Color(UI_C_TEXT)
            nRows = (Len(lineText) + 114) \ 115
            If nRows < 1 Then nRows = 1
            ws.Rows(r).RowHeight = 15# * nRows
        End If
        r = r + 1
    Next linePart
    ' 5) 底部返回操作台提示
    ws.Cells(r + 1, 1).NumberFormat = "@"
    ws.Cells(r + 1, 1).Value = "← 点击工作表标签「操作台」返回"
    ws.Cells(r + 1, 1).Font.Name = "Microsoft YaHei"
    ws.Cells(r + 1, 1).Font.Size = 9
    ws.Cells(r + 1, 1).Font.Color = UI_Color(UI_C_WEAK)
    ws.Activate
    ' 生成完毕后回到控制台，避免用户打开后停留在版本日志页
    ThisWorkbook.Worksheets(1).Activate
    On Error GoTo ErrHandler
    W2M_Trace "W2M_ShowChangelog rows=" & CStr(r - 3)
    Exit Sub
ErrHandler:
    W2M_Trace "W2M_ShowChangelog error #" & CStr(Err.Number) & ": " & Err.Description
    On Error Resume Next
    Application.DisplayAlerts = oldAlerts
    On Error GoTo 0
End Sub

' 版本日志的内嵌简版（文件缺失时使用）。
Private Function W2M_ChangelogFallback() As Collection
    Dim lines As Collection, arr As Variant, i As Long
    Set lines = New Collection
    arr = Array( _
        "（无法读取成品同目录 CHANGELOG.md，以下为内嵌简版）", _
        "", _
        "## 表格宏 v1.0.2 — 2026-12-17", _
        "### 压接线过桥线与 EBOM 工艺补全", _
        "- 普通压接线按共享压接点并查集连通成大组（含 A&B 过桥线），按配置列回路号集合拆分组复制，不再单独成组。", _
        "- EBOM 处理方式补全取消 BDS 前缀限制：非 GB 压接点（SP/SC/SPAU）有端子记录即补写，同值保留、缺侧占位。", _
        "- 桌面版默认优先 auto_wirelist；旧用户目录自动补齐内置模板与别名；VBA 细微同步。", _
        "### 控制台 UI 增强", _
        "- 底部补作者主页 https://dream.learnpro.com.cn 与 Gitee/GitHub 公开地址。", _
        "- 保存在底部的 M 段下载点位表模板按钮，生成与桌面 write_template 一致的三页签模板。", _
        "- 生成时 E24:L24 单元格条形进度条，100% 变成功色。", _
        "### 回归与验收", _
        "- 双绞压接线跨配置组复制仅首次计入物料汇总（_src 去重）。", _
        "- pytest 32 passed；run_tests.py 23/23；三样本 not_dup==有效线数==聚合物料数。")
    For i = LBound(arr) To UBound(arr)
        lines.Add CStr(arr(i))
    Next i
    Set W2M_ChangelogFallback = lines
End Function

Public Sub W2M_OnOpen()
    On Error Resume Next
    Dim w As Object
    Application.StatusBar = False
    For Each w In ThisWorkbook.Windows
        w.DisplayGridlines = False
    Next w
    ThisWorkbook.Worksheets(1).Activate
End Sub
