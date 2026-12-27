Option Explicit

' wire2mbom · 操作台界面交互与按钮宏入口（mUI）
' 职责：文件导入/粘贴调度、多工作表手选、会话级解析缓存、W1/W2/W3 完整初始看板强校验、进度状态栏刷新与调用流水线/导出。
' 注：矩阵MBOM转PLMMBOM（mExtract.bas）与检查更新（mUpdater.bas）均仅由员工手动点击按钮触发，不随打开或生成自动运行。
Private mBusy As Boolean
Private mPrevScreen As Boolean
Private mPrevEvents As Boolean
Private mPrevAlerts As Boolean
Private mPrevCalc As Variant
Private mPrevStatus As Variant

' Session parse cache: avoid re-opening and re-scanning files on Generate.
Private mCacheWirePath As String
Private mCacheWireSheet As String
Private mCacheWireStamp As String
Private mCacheWireRes As Object

Private mCacheEbomPath As String
Private mCacheEbomSheet As String
Private mCacheEbomStamp As String
Private mCacheEbomRes As Object

Private mCachePointsPath As String
Private mCachePointsStamp As String
Private mCachePointsRes As Object
Private mPasteWireTemp As String
Private mPasteEbomTemp As String

Private Const UI_C_CANVAS As String = "F4F6F9"
Private Const UI_C_WHITE As String = "FFFFFF"
Private Const UI_C_ALT As String = "EEF2F6"
Private Const UI_C_TRACK As String = "E2E8F0"
Private Const UI_C_PRIMARY As String = "1E3A5F"
Private Const UI_C_SOFT As String = "EBF1F6"
Private Const UI_C_TEXT As String = "1E293B"
Private Const UI_C_SECOND As String = "475569"
Private Const UI_C_WEAK As String = "7C8B9E"
Private Const UI_C_BORDER As String = "DDE3EA"
Private Const UI_C_INFO As String = "1D4ED8"
Private Const UI_C_DANGER As String = "B91C1C"
Private Const UI_C_DANGER_SOFT As String = "FBEAEA"
Private Const UI_C_SUCCESS As String = "1E3A5F"
Private Const UI_C_WARN As String = "D97706"

Private Const PROJECT_CELL As String = "D30"
Private Const PROJECT_RANGE As String = "D30:I30"
Private Const PLACEHOLDER_PROJECT As String = "自动取图纸号 / 车型，可手动修改"
Private Const W1_CELL As String = "D33"
Private Const W1_RANGE As String = "D33:F33"
Private Const PH_W1 As String = "必填 · 如 W1T09Y1100001"
Private Const W2_CELL As String = "G33"
Private Const W2_RANGE As String = "G33:I33"
Private Const PH_W2 As String = "必填 · 如 W2T09Y1100001"
Private Const W3_CELL As String = "J33"
Private Const W3_RANGE As String = "J33:L33"
Private Const PH_W3 As String = "必填 · 如 W3T09Y1100001"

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

Private Function UI_FileStamp(ByVal p As String) As String
    On Error Resume Next
    If Len(p) = 0 Then Exit Function
    UI_FileStamp = CStr(FileDateTime(p)) & "|" & CStr(FileLen(p))
    If Err.Number <> 0 Then
        Err.Clear
        UI_FileStamp = ""
    End If
    On Error GoTo 0
End Function

Private Sub UI_InvalidateCache(ByVal kind As Long)
    Select Case kind
        Case 1
            mCacheWirePath = "": mCacheWireSheet = "": mCacheWireStamp = "": Set mCacheWireRes = Nothing
        Case 2
            mCacheEbomPath = "": mCacheEbomSheet = "": mCacheEbomStamp = "": Set mCacheEbomRes = Nothing
        Case 3
            mCachePointsPath = "": mCachePointsStamp = "": Set mCachePointsRes = Nothing
    End Select
End Sub

Private Sub UI_PaintRange(ByVal ws As Worksheet, ByVal addr As String, ByVal fillHex As String, ByVal fontHex As String, Optional ByVal bold As Boolean = False, Optional ByVal italic As Boolean = False, Optional ByVal fontSize As Double = 0, Optional ByVal wrap As Boolean = False, Optional ByVal horizontal As Long = -4108, Optional ByVal indent As Long = 0)
    Dim rng As Range
    Set rng = ws.Range(addr)
    If Len(fillHex) > 0 Then rng.Interior.Color = UI_Color(fillHex)
    With rng.Font
        .Name = "Microsoft YaHei"
        If Len(fontHex) > 0 Then .Color = UI_Color(fontHex)
        .Bold = bold
        .Italic = italic
        If fontSize > 0 Then .Size = fontSize
    End With
    rng.HorizontalAlignment = horizontal
    rng.VerticalAlignment = -4108
    rng.WrapText = wrap
    If indent > 0 Then
        On Error Resume Next
        rng.IndentLevel = indent
        Err.Clear
        On Error GoTo 0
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
    Set ws = UI_Sheet()
    ws.Range("E36").Value = text
    UI_PaintRange ws, "E36:J37", fillHex, fontHex, bold, False, 9.5, True, -4131, 1
End Sub

Private Sub UI_Summary(ByVal line1 As String, ByVal line2 As String, ByVal line3 As String, Optional ByVal isError As Boolean = False)
    Dim ws As Worksheet
    Set ws = UI_Sheet()
    ws.Rows(42).RowHeight = IIf(isError, 32, 19)
    ws.Range("C42").Value = line1
    ws.Range("C43").Value = line2
    ws.Range("C44").Value = line3
    UI_PaintRange ws, "C42:L42", "", IIf(isError, UI_C_DANGER, UI_C_TEXT), True, False, 10, isError, -4131, 0
    UI_PaintRange ws, "C43:L43", "", IIf(isError, UI_C_SECOND, UI_C_TEXT), False, False, 10, True, -4131, 0
    UI_PaintRange ws, "C44:L44", "", IIf(isError, UI_C_WEAK, UI_C_SECOND), False, False, 9.5, True, -4131, 0
End Sub

Private Sub UI_ResetKanbanInputs()
    Dim ws As Worksheet
    Set ws = UI_Sheet()
    UI_SetValue ws, W1_CELL, PH_W1
    UI_PaintRange ws, W1_RANGE, UI_C_WHITE, UI_C_WEAK, False, False, 10, False, -4108, 0
    UI_SetValue ws, W2_CELL, PH_W2
    UI_PaintRange ws, W2_RANGE, UI_C_WHITE, UI_C_WEAK, False, False, 10, False, -4108, 0
    UI_SetValue ws, W3_CELL, PH_W3
    UI_PaintRange ws, W3_RANGE, UI_C_WHITE, UI_C_WEAK, False, False, 10, False, -4108, 0
End Sub

Private Function UI_ReadKanbanStarts(ByVal ws As Worksheet, ByRef outDict As Object, ByRef outErr As String, ByRef firstBadCell As String) As Boolean
    Dim specs As Variant, i As Long, lv As String, cellAddr As String, rngAddr As String, ph As String
    Dim raw As String, norm As String, sp As String, sd As String, pErr As String
    Dim missingList As String, formatErr As String
    Set outDict = NewDict()
    outErr = "": firstBadCell = "": missingList = "": formatErr = ""
    specs = Array(Array("1", W1_CELL, W1_RANGE, PH_W1), Array("2", W2_CELL, W2_RANGE, PH_W2), Array("3", W3_CELL, W3_RANGE, PH_W3))
    For i = 0 To 2
        lv = CStr(specs(i)(0))
        cellAddr = CStr(specs(i)(1))
        rngAddr = CStr(specs(i)(2))
        ph = CStr(specs(i)(3))
        raw = PyStrip(NzText(ws.Range(cellAddr).Value))
        If Len(raw) = 0 Or raw = ph Or Left$(raw, 2) = "必填" Then
            If Len(missingList) > 0 Then missingList = missingList & "、"
            missingList = missingList & "W" & lv
            If Len(firstBadCell) = 0 Then firstBadCell = cellAddr
            UI_PaintRange ws, rngAddr, UI_C_DANGER_SOFT, UI_C_DANGER, True, False, 10, False, -4108, 0
        Else
            norm = UCase$(raw)
            If KC_ParseStart(lv, norm, sp, sd, pErr) Then
                UI_SetValue ws, cellAddr, norm
                UI_PaintRange ws, rngAddr, UI_C_WHITE, UI_C_TEXT, True, False, 10.5, False, -4108, 0
                outDict.Add lv, norm
            Else
                If Len(formatErr) = 0 Then formatErr = pErr
                If Len(firstBadCell) = 0 Then firstBadCell = cellAddr
                UI_PaintRange ws, rngAddr, UI_C_DANGER_SOFT, UI_C_DANGER, True, False, 10, False, -4108, 0
            End If
        End If
    Next i
    If Len(missingList) > 0 Then
        outErr = "请先在首页「03 项目、初始看板与生成」分别填写完整的 " & missingList & " 初始看板号（如 W1T09Y1100001 / W2T09Y1100001 / W3T09Y1100001）。"
        UI_ReadKanbanStarts = False
        Exit Function
    End If
    If Len(formatErr) > 0 Then
        outErr = formatErr
        UI_ReadKanbanStarts = False
        Exit Function
    End If
    UI_ReadKanbanStarts = True
End Function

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
    If Left$(stem, 19) = "w2m_paste_wirelist_" Then
        UI_DeriveProject = "粘贴线表"
    ElseIf Len(stem) > 0 Then
        UI_DeriveProject = stem
    Else
        UI_DeriveProject = "未命名项目"
    End If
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
    ws.Range(PROJECT_CELL).Value = text
    UI_PaintRange ws, PROJECT_RANGE, UI_C_CANVAS, IIf(isPlaceholder, UI_C_WEAK, UI_C_TEXT), Not isPlaceholder, False, IIf(isPlaceholder, 10, 11), False, -4131, 1
End Sub

Private Sub UI_ResetWireTexts()
    Dim ws As Worksheet
    Set ws = UI_Sheet()
    ws.Range("C9").Value = "尚未选择线表文件"
    UI_PaintRange ws, "C9:J9", UI_C_WHITE, UI_C_SECOND, False, False, 10.5, False, -4131, 0
    ws.Range("C10").Value = "点击右侧「选择线表…」选择回路表"
    UI_PaintRange ws, "C10:J10", UI_C_WHITE, UI_C_WEAK, False, False, 9, False, -4131, 0
End Sub

Private Sub UI_ResetEbomTexts()
    Dim ws As Worksheet
    Set ws = UI_Sheet()
    ws.Range("C13").Value = "未导入  ·  允许直接生成 MBOM，对应列保持 “-”"
    UI_PaintRange ws, "C13:J13", UI_C_WHITE, UI_C_SECOND, False, False, 10, False, -4131, 0
    ws.Range("C14").Value = "导入后自动识别 A 型（横向矩阵）/ B 型（纵向堆叠）"
    UI_PaintRange ws, "C14:J14", UI_C_WHITE, UI_C_WEAK, False, False, 9, False, -4131, 0
End Sub

Private Sub UI_ResetPointsTexts()
    Dim ws As Worksheet
    Set ws = UI_Sheet()
    ws.Range("C17").Value = "未导入  ·  仅在需要搭铁连通分组时添加"
    UI_PaintRange ws, "C17:H17", UI_C_WHITE, UI_C_SECOND, False, False, 10, False, -4131, 0
    ws.Range("C18").Value = "右侧可下载标准三页签模板（压接 / 搭铁 / 填写说明）"
    UI_PaintRange ws, "C18:H18", UI_C_WHITE, UI_C_WEAK, False, False, 9, False, -4131, 0
End Sub

Private Sub UI_ResetPasteTexts()
    Dim ws As Worksheet
    Set ws = UI_Sheet()
    ws.Range("C25").Value = "未触发  ·  支持标准 19 列回路表及任意别名模板"
    UI_PaintRange ws, "C25:E25", UI_C_WHITE, UI_C_WEAK, False, False, 9, False, -4131, 0
    ws.Range("H25").Value = "未载入  ·  自动识别 A型/B型，保留可多次复用"
    UI_PaintRange ws, "H25:J25", UI_C_WHITE, UI_C_WEAK, False, False, 9, False, -4131, 0
End Sub

Private Function UI_InfoRange(ByVal addr As String) As String
    Select Case addr
        Case "C10": UI_InfoRange = "C10:J10"
        Case "C14": UI_InfoRange = "C14:J14"
        Case "C18": UI_InfoRange = "C18:H18"
        Case "C25": UI_InfoRange = "C25:E25"
        Case "H25": UI_InfoRange = "H25:J25"
        Case Else: UI_InfoRange = addr
    End Select
End Function

Private Sub UI_InfoGood(ByVal addr As String, ByVal text As String)
    Dim ws As Worksheet, rr As String
    Set ws = UI_Sheet()
    rr = UI_InfoRange(addr)
    ws.Range(addr).Value = text
    UI_PaintRange ws, rr, UI_C_SOFT, UI_C_PRIMARY, True, False, 9, False, -4131, 1
End Sub

Private Sub UI_InfoBad(ByVal addr As String, ByVal text As String)
    Dim ws As Worksheet, rr As String
    Set ws = UI_Sheet()
    rr = UI_InfoRange(addr)
    ws.Range(addr).Value = text
    UI_PaintRange ws, rr, UI_C_DANGER_SOFT, UI_C_DANGER, True, False, 9, False, -4131, 1
End Sub

' kind: 1 wirelist, 2 EBOM, 3 points. Returns True on successful preview.
Public Function UI_ImportPath(ByVal kind As Long, ByVal p As String, Optional ByVal allowPrompt As Boolean = False, Optional ByVal sheetNameArg As String = "") As Boolean
    Dim ws As Worksheet, rd As Object, maps As Object, pts As Object, meta As Object
    Dim info As String, rawProject As String, stateAddr As String, sheetAddr As String
    Dim prevPath As String, prevSheet As String, chosenSheet As String, fmtLabel As String
    Dim wireCnt As Long
    Dim prevCalc As Variant, prevEvents As Boolean, prevScreen As Boolean, savedApp As Boolean

    Set ws = UI_Sheet()
    p = PyStrip(p)
    If Len(p) = 0 Then Exit Function
    stateAddr = "AA" & CStr(kind)
    sheetAddr = "AA" & CStr(kind + 4)
    prevPath = UI_Text(ws, stateAddr)
    prevSheet = UI_Text(ws, sheetAddr)

    On Error GoTo ImportFailed
    prevCalc = Application.Calculation
    prevEvents = Application.EnableEvents
    prevScreen = Application.ScreenUpdating
    savedApp = True
    Application.Calculation = -4135
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    Select Case kind
        Case 1
            Set rd = RD_Read(p, "auto_wirelist", sheetNameArg, allowPrompt)
            If rd.Exists("cancelled") Then
                If CBool(rd("cancelled")) Then GoTo RestoreSilent
            End If
            UI_SetValue ws, stateAddr, p
            ws.Range("C9").Value = p
            UI_PaintRange ws, "C9:J9", UI_C_WHITE, UI_C_TEXT, True, False, 10.5, False, -4131, 0
            If Not CBool(rd("ok")) Then
                UI_InvalidateCache 1
                UI_SetValue ws, sheetAddr, ""
                UI_InfoBad "C10", "读取失败  ·  " & Replace(NzText(rd("error")), vbCr, " ")
                UI_Pill "需处理", UI_C_DANGER_SOFT, UI_C_DANGER
                GoTo CleanFail
            Else
                Set meta = rd("meta")
                chosenSheet = NzText(meta("_sheet_name"))
                UI_SetValue ws, sheetAddr, chosenSheet
                mCacheWirePath = p
                mCacheWireSheet = chosenSheet
                mCacheWireStamp = UI_FileStamp(p)
                Set mCacheWireRes = rd
                info = "已识别  ·  Sheet「" & chosenSheet & "」  ·  表头第 " & meta("_header_row") & " 行  ·  有效 " & rd("records").Count & " 行  ·  " & rd("variantCount") & " 个配置"
                UI_InfoGood "C10", info
                rawProject = UI_DeriveProject(meta, p)
                UI_ProjectDisplay rawProject, False
                UI_Pill "就绪", UI_C_SOFT, UI_C_PRIMARY
                UI_ActionStatus "○  已就绪  ·  可点击「生成 MBOM」开始转换", UI_C_ALT, UI_C_PRIMARY, True, False
            End If
        Case 2
            Set maps = EB_Load(p, sheetNameArg, allowPrompt)
            If maps.Exists("cancelled") Then
                If CBool(maps("cancelled")) Then GoTo RestoreSilent
            End If
            UI_SetValue ws, stateAddr, p
            ws.Range("C13").Value = p
            UI_PaintRange ws, "C13:J13", UI_C_WHITE, UI_C_TEXT, True, False, 10, False, -4131, 0
            If Not CBool(maps("ok")) Then
                UI_InvalidateCache 2
                UI_SetValue ws, sheetAddr, ""
                UI_InfoBad "C14", "载入失败  ·  " & Replace(NzText(maps("error")), vbCr, " ")
                UI_Pill "需处理", UI_C_DANGER_SOFT, UI_C_DANGER
                GoTo CleanFail
            Else
                chosenSheet = NzText(maps("sheetName"))
                fmtLabel = NzText(maps("formatType"))
                If Len(fmtLabel) = 0 Then fmtLabel = "B"
                UI_SetValue ws, sheetAddr, chosenSheet
                mCacheEbomPath = p
                mCacheEbomSheet = chosenSheet
                mCacheEbomStamp = UI_FileStamp(p)
                Set mCacheEbomRes = maps
                wireCnt = 0
                If maps.Exists("wire_by_circuit") Then wireCnt = maps("wire_by_circuit").Count
                info = "已载入 [" & fmtLabel & "型 · " & chosenSheet & "]  ·  导线 " & wireCnt & "  ·  端子点 " & maps("terminal_by_point").Count & "  ·  防水塞 " & maps("seal_by_pair").Count & "  ·  工艺点 " & maps("process_by_point").Count
                UI_InfoGood "C14", info
                UI_Pill "就绪", UI_C_SOFT, UI_C_PRIMARY
            End If
        Case 3
            UI_SetValue ws, stateAddr, p
            ws.Range("C17").Value = p
            UI_PaintRange ws, "C17:H17", UI_C_WHITE, UI_C_TEXT, True, False, 10, False, -4131, 0
            Set pts = PT_Load(p)
            If Not CBool(pts("ok")) Then
                UI_InvalidateCache 3
                UI_InfoBad "C18", "载入失败  ·  " & Replace(NzText(pts("error")), vbCr, " ")
                UI_Pill "需处理", UI_C_DANGER_SOFT, UI_C_DANGER
                GoTo CleanFail
            Else
                mCachePointsPath = p
                mCachePointsStamp = UI_FileStamp(p)
                Set mCachePointsRes = pts
                info = "已载入  ·  压接点 " & pts("weld").Count & " 个  ·  搭铁点 " & pts("ground").Count & " 个"
                If pts.Exists("duplicates") Then info = info & "  ·  重复编号 " & pts("duplicates").Count & " 个"
                UI_InfoGood "C18", info
                UI_Pill "就绪", UI_C_SOFT, UI_C_PRIMARY
            End If
    End Select

    UI_ImportPath = True
    GoTo RestoreApp

RestoreSilent:
    UI_SetValue ws, stateAddr, prevPath
    UI_SetValue ws, sheetAddr, prevSheet
    UI_ImportPath = False
    GoTo RestoreApp

CleanFail:
    UI_ImportPath = False
    GoTo RestoreApp

ImportFailed:
    Dim msg As String
    msg = "载入失败  ·  " & Err.Description
    UI_InvalidateCache kind
    Select Case kind
        Case 1: UI_InfoBad "C10", msg
        Case 2: UI_InfoBad "C14", msg
        Case 3: UI_InfoBad "C18", msg
    End Select
    UI_Pill "需处理", UI_C_DANGER_SOFT, UI_C_DANGER
    UI_ImportPath = False

RestoreApp:
    On Error Resume Next
    If savedApp Then
        Application.Calculation = prevCalc
        Application.EnableEvents = prevEvents
        Application.ScreenUpdating = prevScreen
    End If
    On Error GoTo 0
End Function

Private Sub UI_Pick(ByVal kind As Long)
    Dim ws As Worksheet, stateAddr As String, title As String, p As String
    If mBusy Then Exit Sub
    On Error GoTo PickErr
    Set ws = UI_Sheet()
    stateAddr = "AA" & CStr(kind)
    Select Case kind
        Case 1: title = "选择线表（回路表）  ·  Windows 原生文件对话框"
        Case 2: title = "选择 EBOM（可选，支持 A/B 型）  ·  Windows 原生文件对话框"
        Case 3: title = "选择点位表（可选）  ·  Windows 原生文件对话框"
    End Select
    p = FD_PickExcel(title, UV_InitialFile(ws.Range(stateAddr).Value, kind))
    If Len(p) = 0 Then
        mPrevStatus = Application.StatusBar
        Exit Sub
    End If
    UI_ImportPath kind, p, True, ""
    Exit Sub
PickErr:
    UI_Pill "需处理", UI_C_DANGER_SOFT, UI_C_DANGER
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
    Dim n As Long, ok As Boolean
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
        UI_InfoGood "C18", "点位表模板已保存  ·  " & CStr(target)
        UI_Pill "就绪", UI_C_SOFT, UI_C_PRIMARY
        MsgBox "点位表模板已保存到：" & vbLf & CStr(target), vbInformation, "下载点位表模板"
    Else
        UI_InfoBad "C18", "点位表模板保存失败  ·  请检查目标文件是否被占用"
        UI_Pill "需处理", UI_C_DANGER_SOFT, UI_C_DANGER
    End If
    Exit Sub
ErrHandler:
    UI_InfoBad "C18", "点位表模板保存失败  ·  " & Replace(Err.Description, vbCr, " ")
    UI_Pill "需处理", UI_C_DANGER_SOFT, UI_C_DANGER
End Sub

' 把粘贴工作表中的非空区域写入临时 .xlsx；支持从 A1 整表覆盖，或保留提示横幅粘贴到后续行。
Private Function UI_PasteSheetToTemp(ByVal sheetName As String, ByVal prefix As String, ByRef outDataRows As Long, ByRef errOut As String) As String
    Dim srcWs As Object, wbTemp As Object, wsTemp As Object
    Dim lastCellR As Object, lastCellC As Object, pasteRng As Object
    Dim vals As Variant, tempPath As String, firstText As String, secondText As String
    Dim startRow As Long, lastR As Long, lastC As Long

    outDataRows = 0
    errOut = ""
    On Error Resume Next
    Set srcWs = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    If srcWs Is Nothing Then
        errOut = "找不到「" & sheetName & "」工作表，请使用最新成品。"
        Exit Function
    End If

    On Error Resume Next
    Set lastCellR = srcWs.Cells.Find(What:="*", After:=srcWs.Cells(1, 1), LookIn:=-4163, LookAt:=2, SearchOrder:=1, SearchDirection:=2)
    Set lastCellC = srcWs.Cells.Find(What:="*", After:=srcWs.Cells(1, 1), LookIn:=-4163, LookAt:=2, SearchOrder:=2, SearchDirection:=2)
    On Error GoTo 0
    If lastCellR Is Nothing Or lastCellC Is Nothing Then
        errOut = "粘贴区为空，请先把数据（含表头）粘贴到「" & sheetName & "」工作表。"
        Exit Function
    End If
    lastR = CLng(lastCellR.Row)
    lastC = CLng(lastCellC.Column)

    firstText = PyStrip(NzText(srcWs.Cells(1, 1).Value2))
    secondText = PyStrip(NzText(srcWs.Cells(2, 1).Value2))
    If Left$(firstText, 1) = "↓" Then
        If Left$(secondText, 6) = "B型填各配置" Then
            startRow = 3
        Else
            startRow = 2
        End If
    Else
        startRow = 1
    End If

    If lastR < startRow + 1 Then
        errOut = "「" & sheetName & "」有效数据不足，请粘贴表头与至少 1 行数据。"
        Exit Function
    End If
    outDataRows = lastR - startRow

    tempPath = Environ$("TEMP") & "\" & prefix & "_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & CStr(CLng(Timer * 100)) & ".xlsx"
    Set wbTemp = Application.Workbooks.Add
    Set wsTemp = wbTemp.Worksheets(1)
    Set pasteRng = srcWs.Range(srcWs.Cells(startRow, 1), srcWs.Cells(lastR, lastC))
    vals = pasteRng.Value2
    wsTemp.Range("A1").Resize(lastR - startRow + 1, lastC).NumberFormat = "@"
    If IsArray(vals) Then
        wsTemp.Range("A1").Resize(UBound(vals, 1), UBound(vals, 2)).Value = vals
    Else
        wsTemp.Range("A1").Value = vals
    End If

    wbTemp.SaveAs Filename:=tempPath, FileFormat:=51
    wbTemp.Close False
    Set wbTemp = Nothing
    UI_PasteSheetToTemp = tempPath
End Function

' ---------------------------------------------------------------- 复制粘贴输入（线表）
Public Sub W2M_PasteWirelist()
    Dim ws As Worksheet, tempPath As String, errMsg As String, genRes As String
    Dim nRows As Long, oldScreen As Boolean
    On Error GoTo ErrHandler
    If mBusy Then Exit Sub
    Set ws = UI_Sheet()

    tempPath = UI_PasteSheetToTemp("粘贴线表", "w2m_paste_wirelist", nRows, errMsg)
    If Len(tempPath) = 0 Then
        UI_InfoBad "C25", errMsg
        UI_Pill "需处理", UI_C_DANGER_SOFT, UI_C_DANGER
        Exit Sub
    End If

    If Len(mPasteWireTemp) > 0 And StrComp(mPasteWireTemp, tempPath, vbTextCompare) <> 0 Then
        On Error Resume Next
        Kill mPasteWireTemp
        On Error GoTo ErrHandler
    End If
    mPasteWireTemp = tempPath
    UI_InvalidateCache 1
    UI_SetValue ws, "AA1", tempPath
    UI_SetValue ws, "AA5", ""
    ws.Range("C9").Value = "来自工作表「粘贴线表」（共 " & CStr(nRows) & " 行）"
    UI_PaintRange ws, "C9:J9", UI_C_WHITE, UI_C_TEXT, True, False, 10.5, False, -4131, 0
    UI_InfoGood "C10", "已切换为粘贴输入  ·  正在读取表头并生成 MBOM…"
    UI_InfoGood "C25", "正在读取 " & CStr(nRows) & " 行数据并生成…"
    UI_ProjectDisplay PLACEHOLDER_PROJECT, True
    UI_Pill "就绪", UI_C_SOFT, UI_C_PRIMARY

    oldScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False
    genRes = UI_RunGeneration()
    Application.ScreenUpdating = oldScreen

    If Left$(genRes, 3) = "OK:" Then
        UI_InfoGood "C10", "已从「粘贴线表」生成  ·  共读取 " & CStr(nRows) & " 行"
        UI_InfoGood "C25", "已生成  ·  本次读取 " & CStr(nRows) & " 行（可改参数后直接再点「生成 MBOM」）"
    Else
        UI_InfoBad "C25", "生成未完成  ·  临时线表已保留，补填看板/修正后可直接点「生成 MBOM」"
    End If
    Exit Sub

ErrHandler:
    UI_InfoBad "C25", "粘贴线表导入失败：" & Replace(Err.Description, vbCr, " ")
    UI_Pill "需处理", UI_C_DANGER_SOFT, UI_C_DANGER
End Sub

' ---------------------------------------------------------------- 复制粘贴输入（EBOM）
Public Sub W2M_PasteEbom()
    Dim ws As Worksheet, maps As Object
    Dim tempPath As String, errMsg As String, info As String, fmtLabel As String
    Dim nRows As Long, wireCnt As Long
    On Error GoTo ErrHandler
    If mBusy Then Exit Sub
    Set ws = UI_Sheet()

    tempPath = UI_PasteSheetToTemp("粘贴EBOM", "w2m_paste_ebom", nRows, errMsg)
    If Len(tempPath) = 0 Then
        UI_InfoBad "H25", errMsg
        UI_Pill "需处理", UI_C_DANGER_SOFT, UI_C_DANGER
        Exit Sub
    End If

    Set maps = EB_Load(tempPath, "", False)
    If Not CBool(maps("ok")) Then
        On Error Resume Next
        Kill tempPath
        On Error GoTo ErrHandler
        UI_InvalidateCache 2
        UI_InfoBad "H25", "EBOM 解析失败：" & Replace(NzText(maps("error")), vbCr, " ")
        UI_InfoBad "C14", "载入失败  ·  " & Replace(NzText(maps("error")), vbCr, " ")
        UI_Pill "需处理", UI_C_DANGER_SOFT, UI_C_DANGER
        Exit Sub
    End If

    If Len(mPasteEbomTemp) > 0 And StrComp(mPasteEbomTemp, tempPath, vbTextCompare) <> 0 Then
        On Error Resume Next
        Kill mPasteEbomTemp
        On Error GoTo ErrHandler
    End If
    mPasteEbomTemp = tempPath
    UI_SetValue ws, "AA2", tempPath
    UI_SetValue ws, "AA6", NzText(maps("sheetName"))
    mCacheEbomPath = tempPath
    mCacheEbomSheet = NzText(maps("sheetName"))
    mCacheEbomStamp = UI_FileStamp(tempPath)
    Set mCacheEbomRes = maps

    fmtLabel = NzText(maps("formatType"))
    If Len(fmtLabel) = 0 Then fmtLabel = "B"
    wireCnt = 0
    If maps.Exists("wire_by_circuit") Then wireCnt = maps("wire_by_circuit").Count
    info = "已载入 [" & fmtLabel & "型 · 粘贴区]  ·  导线 " & wireCnt & "  ·  端子点 " & maps("terminal_by_point").Count & "  ·  防水塞 " & maps("seal_by_pair").Count & "  ·  工艺点 " & maps("process_by_point").Count
    ws.Range("C13").Value = "来自工作表「粘贴EBOM」（共 " & CStr(nRows) & " 行）"
    UI_PaintRange ws, "C13:J13", UI_C_WHITE, UI_C_TEXT, True, False, 10, False, -4131, 0
    UI_InfoGood "C14", info
    UI_InfoGood "H25", "已载入 [" & fmtLabel & "型] " & maps("rows") & " 条 · 导线 " & wireCnt & " · 端子 " & maps("terminal_by_point").Count
    UI_Pill "就绪", UI_C_SOFT, UI_C_PRIMARY
    UI_ActionStatus "○  EBOM 已粘贴（" & fmtLabel & "型） ·  请点击「生成 MBOM」或「粘贴线表并生成」", UI_C_ALT, UI_C_PRIMARY, True, False
    Exit Sub

ErrHandler:
    UI_InfoBad "H25", "EBOM 粘贴导入失败：" & Replace(Err.Description, vbCr, " ")
    UI_Pill "需处理", UI_C_DANGER_SOFT, UI_C_DANGER
End Sub

Public Sub W2M_ClearSelections()
    Dim ws As Worksheet
    On Error Resume Next
    Application.StatusBar = False
    Set ws = UI_Sheet()
    If Len(mPasteWireTemp) > 0 Then Kill mPasteWireTemp
    mPasteWireTemp = ""
    If Len(mPasteEbomTemp) > 0 Then Kill mPasteEbomTemp
    mPasteEbomTemp = ""
    UI_InvalidateCache 1
    UI_InvalidateCache 2
    UI_InvalidateCache 3
    UI_SetValue ws, "AA1", ""
    UI_SetValue ws, "AA2", ""
    UI_SetValue ws, "AA3", ""
    UI_SetValue ws, "AA5", ""
    UI_SetValue ws, "AA6", ""
    UI_SetValue ws, "AA7", ""
    UI_PaintRange ws, "AA1:AA7", "", "", False, False, 0, False, -4131, 0
    UI_ResetWireTexts
    UI_ResetEbomTexts
    UI_ResetPointsTexts
    UI_ResetPasteTexts
    UI_ProjectDisplay PLACEHOLDER_PROJECT, True
    UI_ResetKanbanInputs
    UI_PaintRange ws, "E35:L35", UI_C_WHITE, "", False, False, 0, False, -4131, 0
    UI_ActionStatus "○  等待导入  ·  先选择或粘贴线表，并在上方填写 W1 / W2 / W3 完整初始看板", UI_C_ALT, UI_C_SECOND, False, False
    UI_Pill "等待导入", UI_C_ALT, UI_C_SECOND
    UI_Summary "尚未生成 MBOM。", "导入或粘贴线表后可生成；校验信息会与源线表、输出行保持全量可追溯。", "结果页以「待核对」命名，仅作为核对底稿，不表示已批准投产。", False
    ThisWorkbook.Worksheets(1).Activate
End Sub

Public Sub UI_Progress(ByVal pct As Long, ByVal msg As String)
    On Error Resume Next
    Dim ws As Worksheet, fillCols As Long, endCol As Long
    Set ws = UI_Sheet()
    If pct < 0 Then pct = 0
    If pct > 100 Then pct = 100
    UI_Pill "转换中", UI_C_SOFT, UI_C_INFO
    ws.Range("E36").Value = "◌  正在转换  ·  " & CStr(pct) & "%  ·  " & msg
    UI_PaintRange ws, "E36:J37", UI_C_SOFT, UI_C_PRIMARY, True, False, 9.5, True, -4131, 1
    fillCols = Int(8 * pct / 100)
    If fillCols < 0 Then fillCols = 0
    If pct > 0 And fillCols = 0 Then fillCols = 1
    If fillCols > 8 Then fillCols = 8
    UI_PaintRange ws, "E35:L35", UI_C_TRACK, "", False, False, 0, False, -4131, 0
    If fillCols > 0 Then
        endCol = 4 + fillCols
        UI_PaintRange ws, "E35:" & Chr(64 + endCol) & "35", UI_C_PRIMARY, "", False, False, 0, False, -4131, 0
    End If
    Application.StatusBar = "wire2mbom  |  " & CStr(pct) & "%  |  " & msg
    DoEvents
End Sub

Private Sub UI_ShowFailure(ByVal msg As String)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = UI_Sheet()
    UI_Pill "需处理", UI_C_DANGER_SOFT, UI_C_DANGER
    UI_PaintRange ws, "E35:L35", UI_C_WHITE, "", False, False, 0, False, -4131, 0
    UI_ActionStatus "×  转换未完成  ·  请核对下方提示并修正后重试", UI_C_DANGER_SOFT, UI_C_DANGER, True, False
    UI_Summary msg, "请检查所选文件是否为受支持的 Excel 工作簿、是否含有效表头与必需字段。", "未生成新的结果页；已生成的原结果页不会被本次失败覆盖。", True
    UI_SetValue ws, "AA4", "ERROR: " & msg
    Application.StatusBar = "wire2mbom  |  " & msg
End Sub

Private Function UI_RunGeneration() As String
    Dim ws As Worksheet, srcPath As String, ebomPath As String, pointsPath As String
    Dim wireSheet As String, ebomSheet As String
    Dim cRd As Object, cEbom As Object, cPts As Object
    Dim userProject As String, rawProject As String, target As String
    Dim res As Object, render As Object, errText As String
    Dim rowsCount As Long, warns As Long, errs As Long, totalIssues As Long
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
    wireSheet = UI_Text(ws, "AA5")
    ebomSheet = UI_Text(ws, "AA6")
    userProject = PyStrip(NzText(ws.Range(PROJECT_CELL).Value))
    If userProject = PLACEHOLDER_PROJECT Then userProject = ""
    If Len(srcPath) = 0 Then
        errText = "未选择线表文件：请先点击「选择线表…」或使用「粘贴线表并生成」。"
        UI_ShowFailure errText
        GoTo CleanExit
    End If
    Dim kbStarts As Object, kbErr As String, badCell As String
    If Not UI_ReadKanbanStarts(ws, kbStarts, kbErr, badCell) Then
        errText = kbErr
        UI_ShowFailure errText
        On Error Resume Next
        ThisWorkbook.Worksheets(1).Activate
        If Len(badCell) > 0 Then ws.Range(badCell).Select
        On Error GoTo ErrHandler
        UI_RunGeneration = "ERROR: " & errText
        GoTo CleanExit
    End If

    ' Reuse cached parsed objects when file + sheet + timestamp match.
    Set cRd = Nothing
    If Not mCacheWireRes Is Nothing Then
        If mCacheWirePath = srcPath And mCacheWireSheet = wireSheet And mCacheWireStamp = UI_FileStamp(srcPath) Then
            Set cRd = mCacheWireRes
        End If
    End If
    Set cEbom = Nothing
    If Len(ebomPath) > 0 And Not mCacheEbomRes Is Nothing Then
        If mCacheEbomPath = ebomPath And mCacheEbomSheet = ebomSheet And mCacheEbomStamp = UI_FileStamp(ebomPath) Then
            Set cEbom = mCacheEbomRes
        End If
    End If
    Set cPts = Nothing
    If Len(pointsPath) > 0 And Not mCachePointsRes Is Nothing Then
        If mCachePointsPath = pointsPath And mCachePointsStamp = UI_FileStamp(pointsPath) Then
            Set cPts = mCachePointsRes
        End If
    End If

    W2M_Trace "PL_Run start: " & srcPath
    Set res = PL_Run(srcPath, ebomPath, pointsPath, "auto_wirelist", wireSheet, ebomSheet, cRd, cEbom, cPts, kbStarts)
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
    rowsCount = res("rows").Count
    variantCount = CLng(res("variantCount"))
    aggCount = res("aggregation").Count
    totalGroups = 0
    If res("stats").Exists("总组数") Then totalGroups = CLng(res("stats")("总组数"))
    crimpTotal = 0
    If res("stats").Exists("crimp") Then
        crimpTotal = CLng(res("stats")("crimp")("端子1")) + CLng(res("stats")("crimp")("端子2"))
    End If
    totalIssues = res("issues").Count
    For i = 1 To totalIssues
        Select Case CStr(res("issues")(i)("level"))
            Case "warn": warns = warns + 1
            Case "error": errs = errs + 1
        End Select
    Next i
    If res("stats").Exists("ebom") Then ebomPhrase = "EBOM 已补全" Else ebomPhrase = "未导入 EBOM（对应列保持 “-”）"
    Application.ScreenUpdating = mPrevScreen
    UI_Progress 100, "完成"
    UI_Pill "待核对", UI_C_SOFT, UI_C_PRIMARY
    UI_ActionStatus "●  转换完成 · 待核对      输出 " & rowsCount & " 行  /  " & (warns + errs) & " 条校验提示", UI_C_SOFT, UI_C_PRIMARY, True, False
    UI_ProjectDisplay rawProject, False
    UI_Summary "工作表「" & target & "」已生成，请进入结果页逐行核对（版本日志已保留在末尾）。", _
        "输出 " & rowsCount & " 行  ·  " & variantCount & " 个配置  ·  物料汇总 " & aggCount & " 项  ·  " & totalGroups & " 个分组", _
        "校验提示 " & totalIssues & " 条（警告 " & warns & " / 错误 " & errs & "）  ·  合压识别 " & crimpTotal & " 处  ·  " & ebomPhrase, False
    UI_SetValue ws, "AA4", "OK: " & target & " | rows=" & rowsCount & " | issues=" & totalIssues
    UI_RunGeneration = "OK: " & target
    Application.StatusBar = "wire2mbom  |  已生成 " & target
    On Error Resume Next
    ThisWorkbook.Worksheets(target).Activate
    On Error GoTo 0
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

Public Function W2M_TestGenerate(ByVal srcPath As String, Optional ByVal ebomPath As String = "", Optional ByVal pointsPath As String = "", Optional ByVal projectName As String = "", Optional ByVal refreshPreview As Boolean = False, Optional ByVal wireSheet As String = "", Optional ByVal ebomSheet As String = "", Optional ByVal w1Start As String = "", Optional ByVal w2Start As String = "", Optional ByVal w3Start As String = "") As String
    Dim ws As Worksheet
    Set ws = UI_Sheet()
    UI_InvalidateCache 1
    UI_InvalidateCache 2
    UI_InvalidateCache 3
    UI_SetValue ws, "AA1", srcPath
    UI_SetValue ws, "AA2", ebomPath
    UI_SetValue ws, "AA3", pointsPath
    UI_SetValue ws, "AA5", wireSheet
    UI_SetValue ws, "AA6", ebomSheet
    If Len(w1Start) > 0 Then UI_SetValue ws, W1_CELL, w1Start
    If Len(w2Start) > 0 Then UI_SetValue ws, W2_CELL, w2Start
    If Len(w3Start) > 0 Then UI_SetValue ws, W3_CELL, w3Start
    If Len(projectName) > 0 Then
        ws.Range(PROJECT_CELL).Value = projectName
    Else
        ws.Range(PROJECT_CELL).Value = PLACEHOLDER_PROJECT
    End If
    If refreshPreview Then
        If Len(srcPath) > 0 Then UI_ImportPath 1, srcPath, False, wireSheet
        If Len(ebomPath) > 0 Then UI_ImportPath 2, ebomPath, False, ebomSheet
        If Len(pointsPath) > 0 Then UI_ImportPath 3, pointsPath, False, ""
        If Len(projectName) > 0 Then ws.Range(PROJECT_CELL).Value = projectName
    End If
    W2M_TestGenerate = UI_RunGeneration()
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
