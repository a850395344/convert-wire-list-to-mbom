Option Explicit

' wire2mbom 表格宏 · 按配置列展开提取（v1.1.1 业务闭环版，合并升级自 ExtractHeadersToEColumn）
' 仅在员工手动点击操作台「矩阵MBOM转横版MBOM」按钮或手动执行 ExtractHeadersToEColumn 时运行，不会在「生成 MBOM」时自动执行。
' 核心逻辑：
'   1) 配置标记识别：大写 X、小写 x、数字 1（含文本 "1"）；
'   2) F 列（线束型号Jetty码）前缀联动：若源表 F 列为以 "-" 结尾的半截前缀（如 3ZC-T09Y1-），自动拼为「前缀 + 当前配置零件号」；
'   3) 真配置列过滤：排除 AR 右侧的非配置辅助列（看板号 / 差异 / 备注 / 说明 / 版本 / 序号等）及非矩阵列，防误提取；
'   4) 自动跳过分隔行与空/无效行（材料名称与图纸号均为空/"-"）；
'   5) 未勾选任何配置行（含辅料漏标）告警 + 逐配置行数对账页【提取对账】；
'   6) 可选「一配置一工作表」拆分导出（交互时弹窗选择；静默调用时通过 splitByConfig 参数控制）。

Private Const EXT_FIXED_COLS As Long = 43&
Private Const EXT_OUT_SHEET As String = "提取结果"
Private Const EXT_RECON_SHEET As String = "提取对账"
Private Const EXT_HEADER_BG As Long = &H5F3A1E&      ' #1E3A5F
Private Const EXT_SOFT_BG As Long = &HF6F1EB&        ' #EBF1F6
Private Const EXT_ALT_BG As Long = &HFCFAF8&         ' #F8FAFC
Private Const EXT_BORDER_COLOR As Long = &HEAE3DD&   ' #DDE3EA
Private Const EXT_STRONG_BORDER As Long = &HE1D5CB&  ' #CBD5E1
Private Const EXT_TEXT_COLOR As Long = &H3B291E&     ' #1E293B
Private Const EXT_SECOND_COLOR As Long = &H695547&   ' #475569
Private Const EXT_WARN_TEXT As Long = &H12349A&      ' #9A3412

Private Function EXT_IsReservedSheet(ByVal nm As String) As Boolean
    Select Case nm
        Case "操作台", "粘贴线表", "粘贴EBOM", "版本日志", _
             "缺项清单", "合压待确认", "源数据缺项", "物料汇总", "来源追溯", "生成说明", _
             EXT_OUT_SHEET, EXT_RECON_SHEET
            EXT_IsReservedSheet = True
    End Select
End Function

Private Function EXT_LastColInRow1(ByVal ws As Worksheet) As Long
    Dim hit As Range
    On Error Resume Next
    Set hit = ws.Rows(1).Find(What:="*", After:=ws.Cells(1, 1), LookIn:=-4163, LookAt:=2, SearchOrder:=2, SearchDirection:=2)
    On Error GoTo 0
    If Not hit Is Nothing Then
        EXT_LastColInRow1 = CLng(hit.Column)
    Else
        EXT_LastColInRow1 = CLng(ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column)
    End If
End Function

Private Function EXT_LastDataRow(ByVal ws As Worksheet) As Long
    Dim colIdx As Variant, hit As Range, r As Long, m As Long
    m = 1
    For Each colIdx In Array(1&, 11&, 12&)
        Set hit = Nothing
        On Error Resume Next
        Set hit = ws.Columns(CLng(colIdx)).Find(What:="*", After:=ws.Cells(1, CLng(colIdx)), LookIn:=-4163, LookAt:=2, SearchOrder:=1, SearchDirection:=2)
        On Error GoTo 0
        If Not hit Is Nothing Then
            r = CLng(hit.Row)
        Else
            r = CLng(ws.Cells(ws.Rows.Count, CLng(colIdx)).End(xlUp).Row)
        End If
        If r > m Then m = r
    Next colIdx
    EXT_LastDataRow = m
End Function

' 分块写入二维数组（每块 1000 行），规避 32 位 Excel/WPS 一次性 Value2 赋大数组触发「溢出(6)」或内存不足
Private Sub EXT_WriteMatrixChunked(ByVal ws As Worksheet, ByRef arr As Variant, ByVal totalRows As Long, ByVal nCols As Long, Optional ByVal chunkSize As Long = 1000&)
    Dim rStart As Long, rEnd As Long, nChunk As Long, r As Long, c As Long
    Dim buf() As Variant
    If totalRows <= 0 Or nCols <= 0 Then Exit Sub
    ws.Range(ws.Cells(1, 1), ws.Cells(totalRows, nCols)).NumberFormat = "@"
    If totalRows <= chunkSize Then
        ws.Range("A1").Resize(totalRows, nCols).Value2 = arr
        Exit Sub
    End If
    rStart = 1
    Do While rStart <= totalRows
        rEnd = rStart + chunkSize - 1
        If rEnd > totalRows Then rEnd = totalRows
        nChunk = rEnd - rStart + 1
        ReDim buf(1 To nChunk, 1 To nCols)
        For r = 1 To nChunk
            For c = 1 To nCols
                buf(r, c) = arr(rStart + r - 1, c)
            Next c
        Next r
        ws.Cells(rStart, 1).Resize(nChunk, nCols).Value2 = buf
        rStart = rEnd + 1
    Loop
End Sub

Private Function EXT_CellStr(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    If IsArray(v) Or IsObject(v) Then Exit Function
    EXT_CellStr = CStr(v)
End Function

Private Function EXT_IsExtractable(ByVal ws As Worksheet) As Boolean
    Dim lastCol As Long, lastRow As Long, h5 As String
    If ws Is Nothing Then Exit Function
    If EXT_IsReservedSheet(ws.Name) Then Exit Function
    lastCol = EXT_LastColInRow1(ws)
    lastRow = EXT_LastDataRow(ws)
    If lastCol < EXT_FIXED_COLS + 1 Or lastRow < 2 Then Exit Function
    h5 = PyStrip(EXT_CellStr(ws.Cells(1, 5).Value2))
    If InStr(1, h5, "线束型号", vbBinaryCompare) > 0 Or ws.Name = "Sheet1" Then
        EXT_IsExtractable = True
    End If
End Function

' 识别配置标记：大写 X、小写 x、数字 1（含文本 "1"），忽略首尾空白。
Public Function EXT_IsConfigMark(ByVal v As Variant) As Boolean
    Dim t As Long, s As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    If IsArray(v) Or IsObject(v) Then Exit Function
    t = VarType(v)
    If t = vbBoolean Then Exit Function
    If t = vbDouble Or t = vbSingle Or t = vbCurrency Or t = vbDecimal _
       Or t = vbLong Or t = vbInteger Or t = vbByte Or t = 20 Then
        On Error Resume Next
        EXT_IsConfigMark = (CDbl(v) = 1#)
        If Err.Number <> 0 Then Err.Clear: EXT_IsConfigMark = False
        On Error GoTo 0
        Exit Function
    End If
    s = UCase$(PyStrip(CStr(v)))
    If s = "X" Or s = "1" Then EXT_IsConfigMark = True
End Function

Private Function EXT_IsNeutralMark(ByVal v As Variant) As Boolean
    Dim t As Long, s As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then
        EXT_IsNeutralMark = True
        Exit Function
    End If
    If IsArray(v) Or IsObject(v) Then Exit Function
    t = VarType(v)
    If t = vbBoolean Then
        EXT_IsNeutralMark = (Not CBool(v))
        Exit Function
    End If
    If t = vbDouble Or t = vbSingle Or t = vbCurrency Or t = vbDecimal _
       Or t = vbLong Or t = vbInteger Or t = vbByte Or t = 20 Then
        On Error Resume Next
        EXT_IsNeutralMark = (CDbl(v) = 0#)
        If Err.Number <> 0 Then Err.Clear: EXT_IsNeutralMark = False
        On Error GoTo 0
        Exit Function
    End If
    s = UCase$(PyStrip(CStr(v)))
    Select Case s
        Case "", "-", "/", "0", "N", "NO", "否", "FALSE"
            EXT_IsNeutralMark = True
    End Select
End Function

Private Function EXT_IsExcludedHeader(ByVal hdr As String) As Boolean
    Dim u As String, kw As Variant
    u = UCase$(PyStrip(hdr))
    If Len(u) = 0 Then
        EXT_IsExcludedHeader = True
        Exit Function
    End If
    For Each kw In Array("看板", "备注", "差异", "说明", "版本", "版次", "序号", "行号", "状态", "变更", "来源", "对比", "确认", "原因", "建议", "共用")
        If InStr(1, u, CStr(kw), vbBinaryCompare) > 0 Then
            EXT_IsExcludedHeader = True
            Exit Function
        End If
    Next kw
End Function

Private Function EXT_IsAuxMat(ByVal matName As String) As Boolean
    Dim s As String
    s = PyStrip(matName)
    If s = "端子" Or s = "收缩管" Or s = "胶带" Or s = "热缩管" Then EXT_IsAuxMat = True
End Function

' 分隔行：第 4 列有日期（非空非 "-"），且其余 1..43 列全为空或 "-"。
Private Function EXT_IsSeparatorRow(ByRef srcArr As Variant, ByVal r As Long) As Boolean
    Dim d4 As String, c As Long, s As String
    d4 = PyStrip(EXT_CellStr(srcArr(r, 4)))
    If Len(d4) = 0 Or d4 = "-" Then Exit Function
    For c = 1 To EXT_FIXED_COLS
        If c <> 4 Then
            s = PyStrip(EXT_CellStr(srcArr(r, c)))
            If Len(s) > 0 And s <> "-" Then Exit Function
        End If
    Next c
    EXT_IsSeparatorRow = True
End Function

' 空/无效行：材料名称（K 列）和 图纸号（L 列）均为空或 "-"。
Private Function EXT_IsInvalidRow(ByRef srcArr As Variant, ByVal r As Long) As Boolean
    Dim mat As String, drw As String
    mat = PyStrip(EXT_CellStr(srcArr(r, 11)))
    drw = PyStrip(EXT_CellStr(srcArr(r, 12)))
    If (Len(mat) = 0 Or mat = "-") And (Len(drw) = 0 Or drw = "-") Then
        EXT_IsInvalidRow = True
    End If
End Function

' 若源表 F 列（线束型号Jetty码）为以 "-" 结尾的半截前缀（如 "3ZC-T09Y1-"），拼为「前缀 + 配置零件号」。
Private Function EXT_CombineJetty(ByVal rawJetty As String, ByVal cfgHeader As String, ByRef didCombine As Boolean) As String
    Dim s As String
    s = PyStrip(rawJetty)
    If Len(s) > 1 Then
        If Right$(s, 1) = "-" Then
            EXT_CombineJetty = s & cfgHeader
            didCombine = True
            Exit Function
        End If
    End If
    EXT_CombineJetty = rawJetty
End Function

Private Function EXT_ColLetter(ByVal colNum As Long) As String
    Dim n As Long, remN As Long, out As String
    n = colNum
    Do While n > 0
        remN = (n - 1) Mod 26
        out = Chr$(65 + remN) & out
        n = (n - 1) \ 26
    Loop
    EXT_ColLetter = out
End Function

Private Function EXT_CleanSheetName(ByVal raw As String, ByVal fallback As String) As String
    Dim s As String, ch As Variant
    s = PyStrip(raw)
    For Each ch In Array("\", "/", "?", "*", "[", "]", ":")
        s = Replace(s, CStr(ch), "_")
    Next ch
    If Len(s) = 0 Then s = fallback
    If Len(s) > 31 Then s = Left$(s, 31)
    EXT_CleanSheetName = s
End Function

Private Function EXT_SheetExists(ByVal wb As Workbook, ByVal nm As String) As Boolean
    Dim sh As Worksheet
    On Error Resume Next
    Set sh = wb.Worksheets(nm)
    On Error GoTo 0
    If Not sh Is Nothing Then EXT_SheetExists = True
End Function

Private Function EXT_UniqueSheetName(ByVal wb As Workbook, ByVal baseName As String) As String
    Dim clean As String, cand As String, k As Long, suffix As String
    clean = EXT_CleanSheetName(baseName, "配置")
    cand = clean
    k = 1
    Do While EXT_SheetExists(wb, cand) Or EXT_IsReservedSheet(cand)
        suffix = "_" & CStr(k)
        If Len(clean) + Len(suffix) > 31 Then
            cand = Left$(clean, 31 - Len(suffix)) & suffix
        Else
            cand = clean & suffix
        End If
        k = k + 1
    Loop
    EXT_UniqueSheetName = cand
End Function

Private Function EXT_LatestResultSheetName() As String
    Dim wsCtrl As Worksheet, st As String, p1 As Long, p2 As Long, sh As Worksheet
    On Error Resume Next
    Set wsCtrl = ThisWorkbook.Worksheets(1)
    On Error GoTo 0
    If Not wsCtrl Is Nothing Then
        st = PyStrip(EXT_CellStr(wsCtrl.Range("AA4").Value2))
        If Left$(st, 4) = "OK: " Then
            p1 = 5
            p2 = InStr(p1, st, " |", vbBinaryCompare)
            If p2 > p1 Then
                EXT_LatestResultSheetName = PyStrip(Mid$(st, p1, p2 - p1))
                Exit Function
            End If
        End If
    End If
    For Each sh In ThisWorkbook.Worksheets
        If Not EXT_IsReservedSheet(sh.Name) Then
            If InStr(1, sh.Name, "MBOM待核对", vbBinaryCompare) > 0 Then
                EXT_LatestResultSheetName = sh.Name
                Exit Function
            End If
        End If
    Next sh
End Function

Private Function EXT_ResolveSourceSheet(ByVal preferredName As String) As Worksheet
    Dim sh As Worksheet, candName As String
    If Len(preferredName) > 0 Then
        On Error Resume Next
        Set sh = ThisWorkbook.Worksheets(preferredName)
        On Error GoTo 0
        If Not sh Is Nothing Then
            If EXT_IsExtractable(sh) Then
                Set EXT_ResolveSourceSheet = sh
                Exit Function
            End If
        End If
        Exit Function
    End If

    On Error Resume Next
    If TypeOf ActiveSheet Is Worksheet Then
        Set sh = ActiveSheet
        If EXT_IsExtractable(sh) Then
            Set EXT_ResolveSourceSheet = sh
            Exit Function
        End If
    End If
    On Error GoTo 0

    candName = EXT_LatestResultSheetName()
    If Len(candName) > 0 Then
        Set sh = Nothing
        On Error Resume Next
        Set sh = ThisWorkbook.Worksheets(candName)
        On Error GoTo 0
        If Not sh Is Nothing Then
            If EXT_IsExtractable(sh) Then
                Set EXT_ResolveSourceSheet = sh
                Exit Function
            End If
        End If
    End If

    Set sh = Nothing
    On Error Resume Next
    Set sh = ThisWorkbook.Worksheets("MBOM")
    On Error GoTo 0
    If Not sh Is Nothing Then
        If EXT_IsExtractable(sh) Then
            Set EXT_ResolveSourceSheet = sh
            Exit Function
        End If
    End If

    Set sh = Nothing
    On Error Resume Next
    Set sh = ThisWorkbook.Worksheets("Sheet1")
    On Error GoTo 0
    If Not sh Is Nothing Then
        If EXT_IsExtractable(sh) Then
            Set EXT_ResolveSourceSheet = sh
            Exit Function
        End If
    End If
End Function

Private Sub EXT_StyleDetailSheet(ByVal ws As Worksheet, ByVal totalDataRows As Long)
    Dim tblRng As Range, hdrRng As Range, c As Long
    Set tblRng = ws.Range("A1").Resize(totalDataRows + 1, EXT_FIXED_COLS)
    With tblRng
        .Font.Name = "微软雅黑"
        .Font.Size = 10
        .Font.Color = EXT_TEXT_COLOR
        .VerticalAlignment = -4108
        .Borders.LineStyle = 1
        .Borders.Weight = 2
        .Borders.Color = EXT_BORDER_COLOR
    End With
    Set hdrRng = ws.Range("A1").Resize(1, EXT_FIXED_COLS)
    With hdrRng
        .Interior.Color = EXT_HEADER_BG
        .Font.Color = vbWhite
        .Font.Bold = True
        .HorizontalAlignment = -4108
        .WrapText = True
    End With
    ws.Rows(1).RowHeight = 26
    If totalDataRows > 0 Then
        ws.Range(ws.Cells(2, 1), ws.Cells(totalDataRows + 1, EXT_FIXED_COLS)).RowHeight = 19
    End If
    Dim fitRows As Long
    fitRows = totalDataRows + 1
    If fitRows > 500 Then fitRows = 500
    On Error Resume Next
    ws.Range("A1").Resize(fitRows, EXT_FIXED_COLS).Columns.AutoFit
    For c = 1 To EXT_FIXED_COLS
        If ws.Columns(c).ColumnWidth > 42 Then ws.Columns(c).ColumnWidth = 42
        If ws.Columns(c).ColumnWidth < 7 Then ws.Columns(c).ColumnWidth = 7
    Next c
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    tblRng.AutoFilter
    On Error GoTo 0
    On Error Resume Next
    ws.Activate
    Application.ActiveWindow.FreezePanes = False
    ws.Range("A2").Select
    Application.ActiveWindow.FreezePanes = True
    Application.ActiveWindow.DisplayGridlines = False
    On Error GoTo 0
End Sub

Private Sub EXT_WriteTableBox(ByVal ws As Worksheet, ByVal startRow As Long, ByVal nRows As Long, ByVal nCols As Long, ByVal isHeader As Boolean)
    Dim rng As Range
    Set rng = ws.Range(ws.Cells(startRow, 1), ws.Cells(startRow + nRows - 1, nCols))
    With rng
        .Font.Name = "微软雅黑"
        .Font.Size = 10
        .VerticalAlignment = -4108
        .Borders.LineStyle = 1
        .Borders.Weight = 2
        .Borders.Color = EXT_BORDER_COLOR
    End With
    If isHeader Then
        With rng
            .Interior.Color = EXT_HEADER_BG
            .Font.Color = vbWhite
            .Font.Bold = True
            .HorizontalAlignment = -4108
        End With
        ws.Rows(startRow).RowHeight = 24
    End If
End Sub

' 主入口：可由操作台按钮、ExtractHeadersToEColumn、W2M_ExtractSplitByConfig 或自动化脚本调用。
Public Function EXT_Extract(Optional ByVal sourceSheetName As String = "", Optional ByVal silent As Boolean = False, Optional ByVal splitByConfig As Boolean = False) As String
    Dim wsSource As Worksheet, wsDest As Worksheet, wsRecon As Worksheet, wsCfg As Worksheet, wsLog As Worksheet
    Dim lastRow As Long, lastCol As Long, startCol As Long, endCol As Long
    Dim srcArr As Variant, outArr() As Variant, cfgArr() As Variant
    Dim isValidRow() As Boolean
    Dim cfgCols As Collection, cfgNames As Collection, cfgCounts As Collection
    Dim cfgWireCounts As Collection, cfgAuxCounts As Collection, cfgSheetNames As Collection
    Dim excludedCols As Collection, unassignedList As Collection, invalidRowNums As Collection
    Dim col As Long, r As Long, c As Long, k As Long, destRow As Long, cfgDestRow As Long
    Dim hdr As String, srcName As String, msg As String, errMsg As String, cellTxt As String
    Dim nonEmpty As Long, posMarks As Long, validMarks As Long
    Dim sepCount As Long, invalidCount As Long, validDataCount As Long
    Dim totalOut As Long, cfgHit As Long, cfgWire As Long, cfgAux As Long, maxCfgCnt As Long
    Dim rowMatched As Boolean, combinedJettyCount As Long, didCombine As Boolean
    Dim prevScreen As Boolean, prevAlerts As Boolean, prevEvents As Boolean, saved As Boolean
    Dim splitFlag As Boolean, askRes As VbMsgBoxResult, splitSheetsMade As Long
    Dim oldSplitList As Collection, sh As Worksheet, shTag As String
    Dim curRow As Long, uItem As Variant, tipText As String, i As Long
    Dim exclTxt As String, invTxt As String, perCfgMsg As String
    Dim cfgTotal As Long, cfgSheetName As String, fJetty As String
    Dim warnBg As Long, reconSummaryRow As Long, warnFlag As Boolean
    Dim sumItems As Variant, failAt As String, errNum As Long, cfgCntDiag As Long

    failAt = "初始化"
    On Error GoTo FailH
    warnBg = RGB(255, 247, 237)

    failAt = "定位源工作表"
    Set wsSource = EXT_ResolveSourceSheet(PyStrip(sourceSheetName))
    If wsSource Is Nothing Then
        msg = "未找到包含配置列（AR 列及右侧）的 MBOM 工作表，请先生成 MBOM 或切换到目标工作表后再点击。"
        If Not silent Then MsgBox msg, vbExclamation, "矩阵MBOM转横版MBOM"
        EXT_Extract = "ERROR: " & msg
        Exit Function
    End If

    failAt = "检测行列边界"
    srcName = wsSource.Name
    lastRow = EXT_LastDataRow(wsSource)
    lastCol = EXT_LastColInRow1(wsSource)
    startCol = EXT_FIXED_COLS + 1   ' AR 列（第 44 列）
    endCol = lastCol
    If endCol < startCol Or lastRow < 2 Then
        msg = "工作表「" & srcName & "」没有检测到配置列（AR 列及右侧）或数据行为空。"
        If Not silent Then MsgBox msg, vbExclamation, "矩阵MBOM转横版MBOM"
        EXT_Extract = "ERROR: " & msg
        Exit Function
    End If
    If CDbl(lastRow) * CDbl(endCol) > 2500000# Then
        msg = "工作表「" & srcName & "」探测范围过大（" & CStr(lastRow) & " 行 × " & CStr(endCol) & " 列），请删除多余空白行或右侧无效列后重试。"
        If Not silent Then MsgBox msg, vbExclamation, "矩阵MBOM转横版MBOM"
        EXT_Extract = "ERROR: " & msg
        Exit Function
    End If

    failAt = "读取源表数组"
    ' 一次性读取源表二维数组
    srcArr = wsSource.Range(wsSource.Cells(1, 1), wsSource.Cells(lastRow, endCol)).Value2

    failAt = "识别有效行与分隔行"
    ' 1) 识别有效数据行、分隔行、空/无效行
    ReDim isValidRow(1 To lastRow)
    Set invalidRowNums = New Collection
    sepCount = 0
    invalidCount = 0
    validDataCount = 0
    For r = 2 To lastRow
        If EXT_IsSeparatorRow(srcArr, r) Then
            sepCount = sepCount + 1
        ElseIf EXT_IsInvalidRow(srcArr, r) Then
            invalidCount = invalidCount + 1
            invalidRowNums.Add CStr(r)
        Else
            isValidRow(r) = True
            validDataCount = validDataCount + 1
        End If
    Next r

    failAt = "识别配置矩阵列"
    ' 2) 过滤 AR 右侧真正的配置矩阵列（排除看板/差异/备注/说明等非配置列）
    Set cfgCols = New Collection
    Set cfgNames = New Collection
    Set excludedCols = New Collection
    For col = startCol To endCol
        hdr = PyStrip(EXT_CellStr(srcArr(1, col)))
        If Len(hdr) = 0 Then
            ' 空白表头静默跳过
        ElseIf EXT_IsExcludedHeader(hdr) Then
            excludedCols.Add EXT_ColLetter(col) & ":" & hdr & "（列名排除）"
        Else
            nonEmpty = 0
            posMarks = 0
            validMarks = 0
            For r = 2 To lastRow
                If isValidRow(r) Then
                    cellTxt = PyStrip(EXT_CellStr(srcArr(r, col)))
                    If Len(cellTxt) > 0 And cellTxt <> "-" Then
                        nonEmpty = nonEmpty + 1
                        If EXT_IsConfigMark(srcArr(r, col)) Then
                            posMarks = posMarks + 1
                            validMarks = validMarks + 1
                        ElseIf EXT_IsNeutralMark(srcArr(r, col)) Then
                            validMarks = validMarks + 1
                        End If
                    End If
                End If
            Next r
            ' 注意：VBA 的 And 不会短路求值，必须先判断 nonEmpty > 0 再做除法，否则全空/全"-"列会触发 0/0 溢出(6)！
            If nonEmpty > 0 And posMarks > 0 Then
                If (CDbl(validMarks) / CDbl(nonEmpty)) >= 0.8 Then
                    cfgCols.Add col
                    cfgNames.Add hdr
                Else
                    excludedCols.Add EXT_ColLetter(col) & ":" & hdr & "（非配置标记列）"
                End If
            Else
                excludedCols.Add EXT_ColLetter(col) & ":" & hdr & "（无有效配置标记）"
            End If
        End If
    Next col

    cfgCntDiag = cfgCols.Count
    If cfgCols.Count = 0 Then
        msg = "在工作表「" & srcName & "」AR 列及右侧未识别到有效配置矩阵列（需含 X / x / 1 标记且非看板/差异/备注列）。"
        If Not silent Then MsgBox msg, vbExclamation, "矩阵MBOM转横版MBOM"
        EXT_Extract = "ERROR: " & msg
        Exit Function
    End If

    ' 交互模式下询问是否同时按配置拆分独立工作表
    splitFlag = splitByConfig
    If (Not silent) And (Not splitByConfig) Then
        askRes = MsgBox( _
            "已从「" & srcName & "」识别到 " & CStr(cfgCols.Count) & " 个配置列（排除 " & CStr(excludedCols.Count) & " 个非配置列）。" & vbCrLf & vbCrLf & _
            "是否同时为每个配置单独拆分生成独立工作表？" & vbCrLf & _
            "· 选「是」：生成【提取结果】+【提取对账】+ 各配置独立工作表" & vbCrLf & _
            "· 选「否」：仅生成【提取结果】+【提取对账】", _
            vbYesNoCancel + vbQuestion + vbDefaultButton2, "矩阵MBOM转横版MBOM")
        If askRes = vbCancel Then
            EXT_Extract = "CANCELLED"
            Exit Function
        End If
        splitFlag = (askRes = vbYes)
    End If

    failAt = "统计配置命中与漏标行"
    ' 3) 统计各配置命中行数、漏标未勾选行（如辅料忘填 x）
    Set cfgCounts = New Collection
    Set cfgWireCounts = New Collection
    Set cfgAuxCounts = New Collection
    Set unassignedList = New Collection
    totalOut = 0
    maxCfgCnt = 0

    For k = 1 To cfgCols.Count
        col = CLng(cfgCols(k))
        cfgHit = 0
        cfgWire = 0
        cfgAux = 0
        For r = 2 To lastRow
            If isValidRow(r) Then
                If EXT_IsConfigMark(srcArr(r, col)) Then
                    cfgHit = cfgHit + 1
                    If EXT_IsAuxMat(EXT_CellStr(srcArr(r, 11))) Then
                        cfgAux = cfgAux + 1
                    Else
                        cfgWire = cfgWire + 1
                    End If
                End If
            End If
        Next r
        cfgCounts.Add cfgHit
        cfgWireCounts.Add cfgWire
        cfgAuxCounts.Add cfgAux
        totalOut = totalOut + cfgHit
        If cfgHit > maxCfgCnt Then maxCfgCnt = cfgHit
    Next k

    For r = 2 To lastRow
        If isValidRow(r) Then
            rowMatched = False
            For k = 1 To cfgCols.Count
                col = CLng(cfgCols(k))
                If EXT_IsConfigMark(srcArr(r, col)) Then
                    rowMatched = True
                    Exit For
                End If
            Next k
            If Not rowMatched Then
                If EXT_IsAuxMat(EXT_CellStr(srcArr(r, 11))) Then
                    tipText = "辅料未勾选配置（将漏提取）"
                Else
                    tipText = "导线/物料未勾选配置"
                End If
                unassignedList.Add Array( _
                    CStr(r), _
                    PyStrip(EXT_CellStr(srcArr(r, 11))), _
                    PyStrip(EXT_CellStr(srcArr(r, 12))), _
                    PyStrip(EXT_CellStr(srcArr(r, 13))), _
                    PyStrip(EXT_CellStr(srcArr(r, 8))), _
                    PyStrip(EXT_CellStr(srcArr(r, 9))), _
                    PyStrip(EXT_CellStr(srcArr(r, 10))), _
                    tipText)
            End If
        End If
    Next r

    If totalOut = 0 Then
        msg = "在工作表「" & srcName & "」识别到的配置列中未找到标记为 X / x / 1 的有效数据行。"
        If Not silent Then MsgBox msg, vbInformation, "矩阵MBOM转横版MBOM"
        EXT_Extract = "EMPTY: " & srcName & " | configs=" & CStr(cfgCols.Count)
        Exit Function
    End If

    If CDbl(totalOut) + 1# > CDbl(wsSource.Rows.Count) Then
        msg = "展开后共 " & CStr(totalOut) & " 行，超过当前工作表最大行数上限（" & CStr(wsSource.Rows.Count) & "），请减少配置列或分批拆分。"
        If Not silent Then MsgBox msg, vbExclamation, "矩阵MBOM转横版MBOM"
        EXT_Extract = "ERROR: " & msg
        Exit Function
    End If

    failAt = "构造提取结果数组"
    ' 4) 构造【提取结果】长表数组（同步联动 F 列半截 Jetty 前缀）
    ReDim outArr(1 To totalOut + 1, 1 To EXT_FIXED_COLS)
    For c = 1 To EXT_FIXED_COLS
        outArr(1, c) = srcArr(1, c)
    Next c

    destRow = 2
    combinedJettyCount = 0
    For k = 1 To cfgCols.Count
        col = CLng(cfgCols(k))
        hdr = CStr(cfgNames(k))
        For r = 2 To lastRow
            If isValidRow(r) Then
                If EXT_IsConfigMark(srcArr(r, col)) Then
                    For c = 1 To EXT_FIXED_COLS
                        outArr(destRow, c) = srcArr(r, c)
                    Next c
                    outArr(destRow, 5) = hdr
                    didCombine = False
                    fJetty = EXT_CombineJetty(EXT_CellStr(srcArr(r, 6)), hdr, didCombine)
                    outArr(destRow, 6) = fJetty
                    If didCombine Then combinedJettyCount = combinedJettyCount + 1
                    destRow = destRow + 1
                End If
            End If
        Next r
    Next k

    prevScreen = Application.ScreenUpdating
    prevAlerts = Application.DisplayAlerts
    prevEvents = Application.EnableEvents
    saved = True
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False

    failAt = "清理旧提取工作表"
    ' 清理旧的提取结果 / 提取对账 / 之前拆分出的配置页（通过 AA1 批注 "W2M_EXT_SPLIT" 识别，绝不误删用户表）
    Set oldSplitList = New Collection
    For Each sh In ThisWorkbook.Worksheets
        If sh.Name = EXT_OUT_SHEET Or sh.Name = EXT_RECON_SHEET Then
            oldSplitList.Add sh.Name
        Else
            shTag = ""
            On Error Resume Next
            shTag = CStr(sh.Range("AA1").NoteText)
            If Err.Number <> 0 Then shTag = "": Err.Clear
            On Error GoTo FailH
            If shTag = "W2M_EXT_SPLIT" Then oldSplitList.Add sh.Name
        End If
    Next sh
    For i = 1 To oldSplitList.Count
        On Error Resume Next
        ThisWorkbook.Worksheets(CStr(oldSplitList(i))).Delete
        On Error GoTo FailH
    Next i

    failAt = "分块写入提取结果"
    ' 写入【提取结果】（按 1000 行分块写，规避 32 位 Excel/WPS 溢出）
    Set wsDest = ThisWorkbook.Worksheets.Add(After:=wsSource)
    wsDest.Name = EXT_OUT_SHEET
    On Error Resume Next
    wsDest.Tab.Color = EXT_HEADER_BG
    On Error GoTo FailH
    EXT_WriteMatrixChunked wsDest, outArr, totalOut + 1, EXT_FIXED_COLS, 1000&
    failAt = "设置提取结果样式"
    EXT_StyleDetailSheet wsDest, totalOut

    ' 5) 可选：一配置一工作表拆分
    Set cfgSheetNames = New Collection
    splitSheetsMade = 0
    If splitFlag Then
        For k = 1 To cfgCols.Count
            col = CLng(cfgCols(k))
            hdr = CStr(cfgNames(k))
            cfgTotal = CLng(cfgCounts(k))
            If cfgTotal > 0 Then
                ReDim cfgArr(1 To cfgTotal + 1, 1 To EXT_FIXED_COLS)
                For c = 1 To EXT_FIXED_COLS
                    cfgArr(1, c) = srcArr(1, c)
                Next c
                cfgDestRow = 2
                For r = 2 To lastRow
                    If isValidRow(r) Then
                        If EXT_IsConfigMark(srcArr(r, col)) Then
                            For c = 1 To EXT_FIXED_COLS
                                cfgArr(cfgDestRow, c) = srcArr(r, c)
                            Next c
                            cfgArr(cfgDestRow, 5) = hdr
                            didCombine = False
                            cfgArr(cfgDestRow, 6) = EXT_CombineJetty(EXT_CellStr(srcArr(r, 6)), hdr, didCombine)
                            cfgDestRow = cfgDestRow + 1
                        End If
                    End If
                Next r
                cfgSheetName = EXT_UniqueSheetName(ThisWorkbook, hdr)
                Set wsCfg = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
                wsCfg.Name = cfgSheetName
                On Error Resume Next
                wsCfg.Tab.Color = EXT_STRONG_BORDER
                wsCfg.Range("AA1").AddComment "W2M_EXT_SPLIT"
                On Error GoTo FailH
                failAt = "分块写入拆分表_" & cfgSheetName
                EXT_WriteMatrixChunked wsCfg, cfgArr, cfgTotal + 1, EXT_FIXED_COLS, 1000&
                EXT_StyleDetailSheet wsCfg, cfgTotal
                cfgSheetNames.Add cfgSheetName
                splitSheetsMade = splitSheetsMade + 1
            Else
                cfgSheetNames.Add "-"
            End If
        Next k
    Else
        For k = 1 To cfgCols.Count
            cfgSheetNames.Add "-"
        Next k
    End If

    failAt = "写入提取对账页"
    ' 6) 写入【提取对账】页
    Set wsRecon = ThisWorkbook.Worksheets.Add(After:=wsDest)
    wsRecon.Name = EXT_RECON_SHEET
    On Error Resume Next
    wsRecon.Tab.Color = EXT_SECOND_COLOR
    On Error GoTo FailH
    wsRecon.Range("A1:H1").NumberFormat = "@"

    wsRecon.Range("A1:H1").Merge
    wsRecon.Range("A1").Value = "矩阵MBOM转横版MBOM · 对账报告（来源：" & srcName & "）"
    With wsRecon.Range("A1:H1")
        .Font.Name = "微软雅黑"
        .Font.Size = 12
        .Font.Bold = True
        .Font.Color = EXT_HEADER_BG
        .Interior.Color = EXT_SOFT_BG
        .HorizontalAlignment = -4131
        .VerticalAlignment = -4108
        .IndentLevel = 1
    End With
    wsRecon.Rows(1).RowHeight = 30
    wsRecon.Rows(2).RowHeight = 8

    wsRecon.Cells(3, 1).Value = "统计项"
    wsRecon.Cells(3, 2).Value = "结果"
    wsRecon.Cells(3, 3).Value = "说明"
    wsRecon.Range("C3:H3").Merge
    EXT_WriteTableBox wsRecon, 3, 1, 8, True

    exclTxt = "无"
    If excludedCols.Count > 0 Then
        exclTxt = ""
        For i = 1 To excludedCols.Count
            If i > 1 Then exclTxt = exclTxt & "；"
            exclTxt = exclTxt & CStr(excludedCols(i))
        Next i
    End If
    invTxt = "无"
    If invalidRowNums.Count > 0 Then
        invTxt = "源行号："
        For i = 1 To invalidRowNums.Count
            If i > 20 Then invTxt = invTxt & " …等共 " & CStr(invalidRowNums.Count) & " 行": Exit For
            If i > 1 Then invTxt = invTxt & "、"
            invTxt = invTxt & CStr(invalidRowNums(i))
        Next i
    End If

    reconSummaryRow = 4
    sumItems = Array( _
        Array("来源工作表", srcName, "识别标记：大写 X / 小写 x / 文本 ""1"" / 数字 1"), _
        Array("有效配置列数", CStr(cfgCols.Count), "已自动剔除 AR 右侧非配置辅助列"), _
        Array("排除的 AR+ 非配置列", CStr(excludedCols.Count), exclTxt), _
        Array("有效源数据行", CStr(validDataCount), "已跳过分隔行 " & CStr(sepCount) & " 行、空/无效行 " & CStr(invalidCount) & " 行（" & invTxt & "）"), _
        Array("展开总提取行数", CStr(totalOut), "已写入【提取结果】；F 列前缀联动拼接 " & CStr(combinedJettyCount) & " 行"), _
        Array("未勾选任何配置行", CStr(unassignedList.Count), IIf(unassignedList.Count > 0, "请核对下方「未勾选配置明细」，避免漏料！", "无漏标行")), _
        Array("拆分独立配置表数", CStr(splitSheetsMade), IIf(splitSheetsMade > 0, "已按配置生成独立工作表", "未启用拆分（仅生成提取结果与提取对账）")))
    For i = LBound(sumItems) To UBound(sumItems)
        wsRecon.Cells(reconSummaryRow, 1).Value = CStr(sumItems(i)(0))
        wsRecon.Cells(reconSummaryRow, 2).Value = CStr(sumItems(i)(1))
        wsRecon.Cells(reconSummaryRow, 3).Value = CStr(sumItems(i)(2))
        wsRecon.Range(wsRecon.Cells(reconSummaryRow, 3), wsRecon.Cells(reconSummaryRow, 8)).Merge
        wsRecon.Rows(reconSummaryRow).RowHeight = 20
        If i = 5 And unassignedList.Count > 0 Then
            wsRecon.Range(wsRecon.Cells(reconSummaryRow, 1), wsRecon.Cells(reconSummaryRow, 8)).Interior.Color = warnBg
            wsRecon.Cells(reconSummaryRow, 2).Font.Color = EXT_WARN_TEXT
            wsRecon.Cells(reconSummaryRow, 2).Font.Bold = True
        ElseIf (i Mod 2) = 1 Then
            wsRecon.Range(wsRecon.Cells(reconSummaryRow, 1), wsRecon.Cells(reconSummaryRow, 8)).Interior.Color = EXT_ALT_BG
        End If
        reconSummaryRow = reconSummaryRow + 1
    Next i
    EXT_WriteTableBox wsRecon, 4, UBound(sumItems) - LBound(sumItems) + 1, 8, False
    wsRecon.Range(wsRecon.Cells(4, 1), wsRecon.Cells(reconSummaryRow - 1, 1)).Font.Bold = True
    wsRecon.Range(wsRecon.Cells(4, 2), wsRecon.Cells(reconSummaryRow - 1, 2)).HorizontalAlignment = -4108
    wsRecon.Range(wsRecon.Cells(4, 3), wsRecon.Cells(reconSummaryRow - 1, 8)).WrapText = True

    ' 逐配置行数对账表
    curRow = reconSummaryRow + 1
    wsRecon.Rows(reconSummaryRow).RowHeight = 10
    wsRecon.Cells(curRow, 1).Value = "配置零件号（表头）"
    wsRecon.Cells(curRow, 2).Value = "源列"
    wsRecon.Cells(curRow, 3).Value = "提取行数"
    wsRecon.Cells(curRow, 4).Value = "导线行数"
    wsRecon.Cells(curRow, 5).Value = "辅料行数"
    wsRecon.Cells(curRow, 6).Value = "与最多配置差"
    wsRecon.Cells(curRow, 7).Value = "独立工作表"
    wsRecon.Cells(curRow, 8).Value = "备注"
    EXT_WriteTableBox wsRecon, curRow, 1, 8, True
    curRow = curRow + 1

    perCfgMsg = ""
    For k = 1 To cfgCols.Count
        col = CLng(cfgCols(k))
        hdr = CStr(cfgNames(k))
        cfgHit = CLng(cfgCounts(k))
        cfgWire = CLng(cfgWireCounts(k))
        cfgAux = CLng(cfgAuxCounts(k))
        wsRecon.Cells(curRow, 1).Value = hdr
        wsRecon.Cells(curRow, 2).Value = EXT_ColLetter(col)
        wsRecon.Cells(curRow, 3).Value = CStr(cfgHit)
        wsRecon.Cells(curRow, 4).Value = CStr(cfgWire)
        wsRecon.Cells(curRow, 5).Value = CStr(cfgAux)
        wsRecon.Cells(curRow, 6).Value = CStr(cfgHit - maxCfgCnt)
        wsRecon.Cells(curRow, 7).Value = CStr(cfgSheetNames(k))
        If cfgHit < maxCfgCnt Then
            wsRecon.Cells(curRow, 8).Value = "较最多配置少 " & CStr(maxCfgCnt - cfgHit) & " 行"
        Else
            wsRecon.Cells(curRow, 8).Value = "基准/最多"
        End If
        wsRecon.Rows(curRow).RowHeight = 19
        If (k Mod 2) = 0 Then
            wsRecon.Range(wsRecon.Cells(curRow, 1), wsRecon.Cells(curRow, 8)).Interior.Color = EXT_ALT_BG
        End If
        If k <= 8 Then
            perCfgMsg = perCfgMsg & vbCrLf & "  · " & hdr & "：" & CStr(cfgHit) & " 行（线 " & CStr(cfgWire) & " / 辅 " & CStr(cfgAux) & "）"
        End If
        curRow = curRow + 1
    Next k
    If cfgCols.Count > 8 Then perCfgMsg = perCfgMsg & vbCrLf & "  · …等共 " & CStr(cfgCols.Count) & " 个配置（详见【提取对账】）"
    EXT_WriteTableBox wsRecon, reconSummaryRow + 2, cfgCols.Count, 8, False
    wsRecon.Range(wsRecon.Cells(reconSummaryRow + 2, 2), wsRecon.Cells(curRow - 1, 6)).HorizontalAlignment = -4108

    ' 未勾选配置明细表（如存在漏标辅料/导线）
    If unassignedList.Count > 0 Then
        wsRecon.Rows(curRow).RowHeight = 12
        curRow = curRow + 1
        wsRecon.Range(wsRecon.Cells(curRow, 1), wsRecon.Cells(curRow, 8)).Merge
        wsRecon.Cells(curRow, 1).Value = "未勾选任何配置的行明细（共 " & CStr(unassignedList.Count) & " 行，未写入【提取结果】，请核对是否漏标 X/x/1）"
        With wsRecon.Range(wsRecon.Cells(curRow, 1), wsRecon.Cells(curRow, 8))
            .Font.Name = "微软雅黑"
            .Font.Size = 10
            .Font.Bold = True
            .Font.Color = EXT_WARN_TEXT
            .Interior.Color = warnBg
            .HorizontalAlignment = -4131
            .VerticalAlignment = -4108
            .IndentLevel = 1
        End With
        wsRecon.Rows(curRow).RowHeight = 24
        curRow = curRow + 1

        wsRecon.Cells(curRow, 1).Value = "源行号"
        wsRecon.Cells(curRow, 2).Value = "材料名称"
        wsRecon.Cells(curRow, 3).Value = "图纸号"
        wsRecon.Cells(curRow, 4).Value = "客户号"
        wsRecon.Cells(curRow, 5).Value = "看板号3"
        wsRecon.Cells(curRow, 6).Value = "看板号2"
        wsRecon.Cells(curRow, 7).Value = "看板号1"
        wsRecon.Cells(curRow, 8).Value = "提示"
        EXT_WriteTableBox wsRecon, curRow, 1, 8, True
        curRow = curRow + 1

        For i = 1 To unassignedList.Count
            uItem = unassignedList(i)
            For c = 0 To 7
                wsRecon.Cells(curRow, c + 1).Value = CStr(uItem(c))
            Next c
            wsRecon.Rows(curRow).RowHeight = 19
            wsRecon.Range(wsRecon.Cells(curRow, 1), wsRecon.Cells(curRow, 8)).Interior.Color = warnBg
            curRow = curRow + 1
        Next i
        EXT_WriteTableBox wsRecon, curRow - unassignedList.Count, unassignedList.Count, 8, False
    End If

    wsRecon.Columns(1).ColumnWidth = 22
    wsRecon.Columns(2).ColumnWidth = 10
    wsRecon.Columns(3).ColumnWidth = 14
    wsRecon.Columns(4).ColumnWidth = 16
    wsRecon.Columns(5).ColumnWidth = 16
    wsRecon.Columns(6).ColumnWidth = 16
    wsRecon.Columns(7).ColumnWidth = 18
    wsRecon.Range(wsRecon.Cells(1, 1), wsRecon.Cells(curRow, 8)).NumberFormat = "@"
    wsRecon.Columns(8).ColumnWidth = 30
    On Error Resume Next
    With wsRecon.PageSetup
        .Orientation = 2
        .PaperSize = 8
        .Zoom = 85
        .PrintArea = wsRecon.Range(wsRecon.Cells(1, 1), wsRecon.Cells(curRow - 1, 8)).Address
    End With
    wsRecon.Activate
    Application.ActiveWindow.DisplayGridlines = False
    ' 保留版本日志置末
    Set wsLog = Nothing
    Set wsLog = ThisWorkbook.Worksheets("版本日志")
    If Not wsLog Is Nothing Then wsLog.Move After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)
    wsDest.Activate
    Application.Goto wsDest.Range("A2"), 1
    On Error GoTo FailH

    If saved Then
        Application.EnableEvents = prevEvents
        Application.DisplayAlerts = prevAlerts
        Application.ScreenUpdating = prevScreen
        saved = False
    End If

    warnFlag = (unassignedList.Count > 0)
    msg = "矩阵MBOM转横版MBOM 完成！" & vbCrLf & _
          "来源工作表：" & srcName & vbCrLf & _
          "有效配置数：" & CStr(cfgCols.Count) & "（已排除非配置列 " & CStr(excludedCols.Count) & " 列）" & vbCrLf & _
          "共提取 " & CStr(totalOut) & " 行到【" & EXT_OUT_SHEET & "】（F 列补全 " & CStr(combinedJettyCount) & " 行）" & vbCrLf & _
          "跳过分隔行 " & CStr(sepCount) & " / 无效空行 " & CStr(invalidCount) & _
          IIf(splitSheetsMade > 0, vbCrLf & "已另行拆分 " & CStr(splitSheetsMade) & " 个独立配置工作表", "") & _
          perCfgMsg
    If warnFlag Then
        msg = msg & vbCrLf & vbCrLf & "发现 " & CStr(unassignedList.Count) & " 行未勾选任何配置（未提取），详情已列在【" & EXT_RECON_SHEET & "】中！"
    End If
    If Not silent Then MsgBox msg, IIf(warnFlag, vbExclamation, vbInformation), "矩阵MBOM转横版MBOM"

    EXT_Extract = "OK: " & srcName & _
        " | rows=" & CStr(totalOut) & _
        " | configs=" & CStr(cfgCols.Count) & _
        " | excluded=" & CStr(excludedCols.Count) & _
        " | unassigned=" & CStr(unassignedList.Count) & _
        " | sep=" & CStr(sepCount) & _
        " | invalid=" & CStr(invalidCount) & _
        " | jettyCombined=" & CStr(combinedJettyCount) & _
        " | split=" & CStr(splitSheetsMade)
    Exit Function

FailH:
    errNum = Err.Number
    errMsg = Err.Description
    If saved Then
        On Error Resume Next
        Application.EnableEvents = prevEvents
        Application.DisplayAlerts = prevAlerts
        Application.ScreenUpdating = prevScreen
        On Error GoTo 0
    End If
    errMsg = "步骤[" & failAt & "] 错误(" & CStr(errNum) & "): " & errMsg & _
             " | src=" & srcName & " rows=" & CStr(lastRow) & " cols=" & CStr(endCol) & _
             " cfgs=" & CStr(cfgCntDiag) & " out=" & CStr(totalOut)
    If Not silent Then MsgBox "矩阵MBOM转横版MBOM 失败：" & vbCrLf & errMsg, vbCritical, "矩阵MBOM转横版MBOM"
    EXT_Extract = "ERROR: " & errMsg
End Function

' 操作台按钮入口（手动点击后执行，交互询问是否另行按配置拆分工作表）
Public Sub W2M_ExtractByConfig()
    EXT_Extract "", False, False
End Sub

' 直接拆分模式入口（可在 Alt+F8 中直接运行）
Public Sub W2M_ExtractSplitByConfig()
    EXT_Extract "", False, True
End Sub

' 兼容原宏名 ExtractHeadersToEColumn（可在 Alt+F8 中直接运行）
Public Sub ExtractHeadersToEColumn()
    EXT_Extract "", False, False
End Sub

' 新按钮主入口：矩阵MBOM转横版MBOM（手动点击触发，与 W2M_ExtractByConfig / ExtractHeadersToEColumn 等价）
Public Sub W2M_MatrixMbomToPlmMbom()
    EXT_Extract "", False, False
End Sub

' 新按钮主入口：矩阵MBOM转横版MBOM（手动点击触发，保留旧名兼容入口）
Public Sub W2M_MatrixMbomToHorizMbom()
    EXT_Extract "", False, False
End Sub
