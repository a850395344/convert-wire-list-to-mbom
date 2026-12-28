Option Explicit

' wire2mbom · 表格宏输出呈现（mExport）
' 把 pipeline 的 result 写入工作表 2（结果页）及六个核对辅助页。
' 视觉：Calm Precision / 冷静精密工作台 —— 冷灰底、白色表面、深黛青主色、克制提示。
' 只写常量文本，不写业务公式；批量写入二维数组，整块设置格式。
' 注意：不触碰 Workbook.Worksheets(1)（控制台），只管理索引 >= 2 的生成页。

' ---- 商务深藏青语义色（VBA 颜色为 BGR 长整数，值为 RGB(r,g,b)）----
Private Const EX_C_PRIMARY As Long = &H5F3A1E&        ' #1E3A5F 商务深藏青（结果页表头）
Private Const EX_C_PRIMARY_DEEP As Long = &H472B16&   ' #162B47 表头底边深藏青
Private Const EX_C_PRIMARY_SOFT As Long = &HF6F1EB&   ' #EBF1F6 浅商务蓝灰（辅助页表头 / siehe 提示底）
Private Const EX_C_WHITE As Long = &HFFFFFF&          ' #FFFFFF 表面
Private Const EX_C_BAND As Long = &HFCFAF8&           ' #F8FAFC 极浅冷灰行带
Private Const EX_C_SEP As Long = &HF6F2EE&            ' #EEF2F6 分隔行柔和冷灰
Private Const EX_C_TEXT As Long = &H3B291E&           ' #1E293B 深石板主文字
Private Const EX_C_TEXT2 As Long = &H695547&          ' #475569 商务次文字
Private Const EX_C_BORDER As Long = &HEAE3DD&         ' #DDE3EA 细边
Private Const EX_C_BORDER_STRONG As Long = &HE1D5CB&  ' #CBD5E1 强边

Private Const EX_FONT As String = "微软雅黑"
Private Const EX_HEADER_ROW As Long = 1&
Private Const EX_DEFAULT_TARGET As String = "未命名项目MBOM待核对"

' Excel 枚举值（避免部分 WPS 环境的外部常量引用）
Private Const EX_XL_CONTINUOUS As Long = 1&
Private Const EX_XL_THIN As Long = 2&
Private Const EX_XL_MEDIUM As Long = -4138&
Private Const EX_XL_CENTER As Long = -4108&
Private Const EX_XL_LEFT As Long = -4131&
Private Const EX_XL_VALIGN_CENTER As Long = -4108&

' =====================================================================
' 公开接口：EX_Render(result) -> Dictionary
'   ok, error, sheetName, lastRow, lastCol, auxSheets
' =====================================================================
Public Function EX_Render(ByVal result As Object) As Object
    Dim out As Object, auxCol As Collection
    Dim rules As Object, cfg As Object, names As Object, widths As Object, style As Object
    Dim sepCfg As Object, printCfg As Object, reasons As Object, aggCfg As Object
    Dim wb As Workbook, app As Object
    Dim ws As Worksheet, wsAux As Worksheet
    Dim controlName As String, targetName As String, desiredTarget As String
    Dim missingName As String, crimpName As String, gapsName As String
    Dim summaryName As String, traceName As String, notesName As String
    Dim prevScreen As Boolean, prevAlerts As Boolean, prevEvents As Boolean, settingsSaved As Boolean
    Dim meta As Object, stats As Object
    Dim rows As Collection, aggregation As Collection, suspects As Collection, gaps As Collection
    Dim traceSrc As Collection, tmpCol As Collection, varNames As Collection
    Dim cols As Variant, variantSrc As Variant, varArr As Variant
    Dim buf() As Variant, finalArr() As Variant
    Dim sepFlags() As Boolean, bandFlags() As Boolean
    Dim rowObj As Object
    Dim grp As Variant, prevGrp As Variant
    Dim prevCat As String, cat As String, keyName As String, valueText As String, dateText As String
    Dim matText As String
    Dim prevCatSet As Boolean, newSep As Boolean
    Dim nFixed As Long, nVar As Long, ncol As Long
    Dim i As Long, j As Long, r As Long, lastRow As Long, maxRows As Long, dateCol As Long
    Dim ordinal As Long, seqN As Long
    Dim failAt As String, errMsg As String
    Dim printOrient As String, printPaper As String, printTitle As String
    Dim printScale As Double
    Dim win As Object, ps As Object

    Set out = NewDict()
    Set auxCol = New Collection
    out.Add "ok", False
    out.Add "error", ""
    out.Add "sheetName", ""
    out.Add "lastRow", 0&
    out.Add "lastCol", 0&
    out.Add "auxSheets", auxCol
    settingsSaved = False
    failAt = "初始化"

    On Error GoTo EX_Fail

    If result Is Nothing Then Err.Raise 5, , "result 为空"
    If Not result.Exists("rows") Then Err.Raise 5, , "result 缺少 rows"

    Set app = Application
    prevScreen = CBool(app.ScreenUpdating)
    prevAlerts = CBool(app.DisplayAlerts)
    prevEvents = CBool(app.EnableEvents)
    settingsSaved = True
    app.ScreenUpdating = False
    app.DisplayAlerts = False
    app.EnableEvents = False

    failAt = "读取规则"
    Set rules = CFG_RulesObject()
    If rules Is Nothing Then Err.Raise 5, , "规则库未初始化"
    Set cfg = rules("mbom_output")
    Set names = cfg("sheet_names")
    Set widths = cfg("column_widths")
    Set style = cfg("style")
    Set reasons = cfg("missing_reasons")
    Set aggCfg = rules("aggregation")

    cols = cfg("columns")
    If Not IsArray(cols) Then Err.Raise 5, , "mbom_output.columns 不是数组"
    nFixed = UBound(cols) - LBound(cols) + 1
    If nFixed <= 0 Then Err.Raise 5, , "mbom_output.columns 为空"

    Set sepCfg = NewDict()
    If style.Exists("separator_row") Then
        If IsObject(style("separator_row")) Then
            Set sepCfg = style("separator_row")
            If sepCfg Is Nothing Then Set sepCfg = NewDict()
        End If
    End If
    dateCol = 4
    If sepCfg.Exists("date_column") Then dateCol = CLng(EX_DoubleVal(sepCfg("date_column"), 4#))

    failAt = "读取流水线结果"
    Set meta = NewDict()
    If result.Exists("meta") Then
        If IsObject(result("meta")) Then
            Set meta = result("meta")
            If meta Is Nothing Then Set meta = NewDict()
        End If
    End If

    Set stats = NewDict()
    If result.Exists("stats") Then
        If IsObject(result("stats")) Then
            Set stats = result("stats")
            If stats Is Nothing Then Set stats = NewDict()
        End If
    End If

    Set rows = EX_ToCollection(result("rows"))
    If rows Is Nothing Then Set rows = New Collection

    ' 变体名称：数组或 Collection / 缺键 -> 空
    Set varNames = New Collection
    If result.Exists("variants") Then
        variantSrc = result("variants")
        seqN = EX_SeqCount(variantSrc)
        For i = 0 To seqN - 1
            varNames.Add EX_Txt(EX_SeqAt(variantSrc, i))
        Next i
    End If
    nVar = varNames.Count
    ncol = nFixed + nVar
    If ncol <= 0 Then Err.Raise 5, , "输出列数为 0"
    If ncol > 16384 Then Err.Raise 5, , "输出列数超过工作表上限"

    Set aggregation = New Collection
    If result.Exists("aggregation") Then Set aggregation = EX_ToCollection(result("aggregation"))
    If aggregation Is Nothing Then Set aggregation = New Collection

    ' 合压待确认：stats("suspects") 优先，兼容 result("suspects")
    Set suspects = New Collection
    If stats.Exists("suspects") Then Set suspects = EX_ToCollection(stats("suspects"))
    If suspects Is Nothing Then Set suspects = New Collection
    If suspects.Count = 0 Then
        If result.Exists("suspects") Then
            Set tmpCol = EX_ToCollection(result("suspects"))
            If tmpCol.Count > 0 Then Set suspects = tmpCol
        End If
    End If

    ' 源数据缺项：stats("source_gaps") 优先，兼容 result("source_gaps")
    Set gaps = New Collection
    If stats.Exists("source_gaps") Then Set gaps = EX_ToCollection(stats("source_gaps"))
    If gaps Is Nothing Then Set gaps = New Collection
    If gaps.Count = 0 Then
        If result.Exists("source_gaps") Then
            Set tmpCol = EX_ToCollection(result("source_gaps"))
            If tmpCol.Count > 0 Then Set gaps = tmpCol
        End If
    End If

    Set traceSrc = New Collection
    If result.Exists("trace") Then Set traceSrc = EX_ToCollection(result("trace"))
    If traceSrc Is Nothing Then Set traceSrc = New Collection

    failAt = "准备工作表"
    Set wb = ThisWorkbook
    If wb.Worksheets.Count < 1 Then Err.Raise 5, , "工作簿没有控制台工作表"
    controlName = CStr(wb.Worksheets(1).Name)   ' 只读；绝不改名/删除/改内容索引 1

    desiredTarget = EX_GetText(result, "targetSheetName", EX_DEFAULT_TARGET)
    If Len(desiredTarget) = 0 Then desiredTarget = EX_DEFAULT_TARGET
    desiredTarget = EX_CleanSheetName(desiredTarget, EX_DEFAULT_TARGET)
    If StrComp(desiredTarget, controlName, vbTextCompare) = 0 Then desiredTarget = EX_DEFAULT_TARGET

    missingName = EX_CleanSheetName(EX_GetText(names, "missing", "缺项清单"), "缺项清单")
    crimpName = EX_CleanSheetName(EX_GetText(names, "crimp", "合压待确认"), "合压待确认")
    gapsName = EX_CleanSheetName(EX_GetText(names, "source_gaps", "源数据缺项"), "源数据缺项")
    summaryName = EX_CleanSheetName(EX_GetText(names, "material_summary", "物料汇总"), "物料汇总")
    traceName = EX_CleanSheetName(EX_GetText(names, "trace", "来源追溯"), "来源追溯")
    notesName = EX_CleanSheetName(EX_GetText(names, "notes", "生成说明"), "生成说明")

    ' 重新生成：删除索引 >= 2 的旧生成页，保留控制台（索引 1）原封不动
    failAt = "清理旧输出页"
    ' 保留粘贴输入工作表（粘贴线表 / 粘贴EBOM）与 版本日志，其余辅助页/结果页重建
    For i = wb.Worksheets.Count To 2 Step -1
        If StrComp(wb.Worksheets(i).Name, "粘贴线表", vbTextCompare) <> 0 _
           And StrComp(wb.Worksheets(i).Name, "粘贴EBOM", vbTextCompare) <> 0 _
           And StrComp(wb.Worksheets(i).Name, "版本日志", vbTextCompare) <> 0 Then
            wb.Worksheets(i).Delete
        End If
    Next i

    targetName = EX_UniqueSheetName(wb, desiredTarget, "结果")
    failAt = "创建结果页"
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = targetName
    On Error Resume Next
    ws.Tab.Color = EX_C_PRIMARY
    On Error GoTo EX_Fail

    ' ---------------- 拼装结果页二维数组 ----------------
    failAt = "拼装结果页数据"
    maxRows = 1 + rows.Count * 2
    If maxRows < 1 Then maxRows = 1
    ReDim buf(1 To maxRows, 1 To ncol)
    ReDim sepFlags(1 To maxRows)
    ReDim bandFlags(1 To maxRows)

    For j = 1 To nFixed
        keyName = CStr(cols(LBound(cols) + j - 1))
        buf(1, j) = keyName
    Next j
    For j = 1 To nVar
        buf(1, nFixed + j) = CStr(varNames(j))
    Next j

    dateText = "-"
    If meta.Exists("日期") Then
        valueText = EX_Txt(meta("日期"))
        If Len(valueText) > 0 And valueText <> "-" Then dateText = valueText
    End If
    If dateCol < 1 Or dateCol > ncol Then dateCol = 4

    r = EX_HEADER_ROW
    prevCatSet = False
    prevCat = ""
    prevGrp = Empty
    ordinal = 0
    Dim isAuxRow As Boolean
    For i = 1 To rows.Count
        Set rowObj = rows(i)
        isAuxRow = False
        If rowObj.Exists("_is_aux") Then isAuxRow = Truthy(rowObj("_is_aux"))
        If Not isAuxRow Then
            grp = TR_GroupKey(rowObj, rules)
            If IsArray(grp) Then
                cat = EX_Txt(grp(LBound(grp)))
            Else
                matText = ""
                If rowObj.Exists("材料名称") Then matText = EX_Txt(rowObj("材料名称"))
                cat = EX_Txt(RL_Category(matText, rules))
            End If

            newSep = False
            If prevCatSet Then
                If StrComp(cat, prevCat, vbBinaryCompare) <> 0 Then newSep = True
            End If
            If (Not newSep) And IsArray(grp) And IsArray(prevGrp) Then
                If CmpVariant(grp, prevGrp) <> 0 Then newSep = True
            End If

            If newSep Then
                r = r + 1
                For j = 1 To ncol
                    buf(r, j) = "-"
                Next j
                buf(r, dateCol) = dateText
                sepFlags(r) = True
            End If

            prevCat = cat
            prevCatSet = True
            If IsArray(grp) Then prevGrp = grp
        End If

        r = r + 1
        For j = 1 To nFixed
            keyName = CStr(cols(LBound(cols) + j - 1))
            valueText = "-"
            If rowObj.Exists(keyName) Then
                valueText = EX_Txt(rowObj(keyName))
                If Len(valueText) = 0 Then valueText = "-"
            End If
            If keyName = "材料名称" And (Not isAuxRow) Then
                valueText = RL_DisplayMaterialName(valueText, rules)
            End If
            buf(r, j) = valueText
        Next j

        varArr = Empty
        seqN = 0
        If rowObj.Exists("_variants") Then
            varArr = rowObj("_variants")
            seqN = EX_SeqCount(varArr)
        End If
        For j = 1 To nVar
            valueText = "-"
            If j <= seqN Then
                valueText = EX_Txt(EX_SeqAt(varArr, j - 1))
                If Len(valueText) = 0 Then valueText = "-"
            End If
            buf(r, nFixed + j) = valueText
        Next j

        ordinal = ordinal + 1
        If (ordinal Mod 2) = 0 Then bandFlags(r) = True
    Next i
    lastRow = r

    failAt = "写入结果页"
    ' 先整区文本格式（防科学计数法/前导零/公式误解析），再按 1000 行分块直接写入 buf（减半峰值内存，防 32 位溢出）
    EX_WriteMatrixChunked ws, buf, lastRow, ncol, 1000&

    failAt = "设置结果页样式"
    EX_StyleResult ws, lastRow, ncol, nFixed, cols, widths, varNames, buf, sepFlags, bandFlags, dateCol

    failAt = "冻结与筛选结果页"
    EX_FreezeAt ws, "A2"
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Range("A1").Resize(lastRow, ncol).AutoFilter

    ' 可选打印设置：WPS 可能忽略部分属性，失败不影响结果
    failAt = "打印设置"
    Set printCfg = Nothing
    If style.Exists("print") Then
        If IsObject(style("print")) Then Set printCfg = style("print")
    End If
    If Not printCfg Is Nothing Then
        printOrient = EX_GetText(printCfg, "orientation", "landscape")
        printPaper = EX_GetText(printCfg, "paper_size", "A3")
        printScale = EX_DoubleVal(printCfg("scale"), 65#)
        printTitle = EX_GetText(printCfg, "title_rows", "1:1")
        On Error Resume Next
        Set ps = ws.PageSetup
        If Not ps Is Nothing Then
            If StrComp(printOrient, "portrait", vbTextCompare) = 0 Then
                ps.Orientation = 1
            Else
                ps.Orientation = 2
            End If
            If StrComp(printPaper, "A4", vbTextCompare) = 0 Then
                ps.PaperSize = 9
            Else
                ps.PaperSize = 8
            End If
            If printScale > 0 Then ps.Zoom = printScale
            ps.PrintTitleRows = printTitle
            ps.PrintArea = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, nFixed)).Address
        End If
        Err.Clear
        On Error GoTo EX_Fail
    End If

    ' ---------------- 辅助页 3..8 ----------------
    failAt = "写入缺项清单"
    Set wsAux = EX_NewAuxSheet(wb, missingName, "缺项清单")
    EX_BuildMissing wsAux, cfg, cols, nFixed, rows
    auxCol.Add CStr(wsAux.Name)

    failAt = "写入合压待确认"
    Set wsAux = EX_NewAuxSheet(wb, crimpName, "合压待确认")
    EX_BuildCrimp wsAux, suspects
    auxCol.Add CStr(wsAux.Name)

    failAt = "写入源数据缺项"
    Set wsAux = EX_NewAuxSheet(wb, gapsName, "源数据缺项")
    EX_BuildSourceGaps wsAux, gaps
    auxCol.Add CStr(wsAux.Name)

    failAt = "写入物料汇总"
    Set wsAux = EX_NewAuxSheet(wb, summaryName, "物料汇总")
    EX_BuildAggregation wsAux, aggCfg, aggregation
    auxCol.Add CStr(wsAux.Name)

    failAt = "写入来源追溯"
    Set wsAux = EX_NewAuxSheet(wb, traceName, "来源追溯")
    EX_BuildTrace wsAux, rows, traceSrc
    auxCol.Add CStr(wsAux.Name)

    failAt = "写入生成说明"
    Set wsAux = EX_NewAuxSheet(wb, notesName, "生成说明")
    EX_BuildNotes wsAux, rules, result, meta, stats, rows, varNames, suspects, gaps
    auxCol.Add CStr(wsAux.Name)

    failAt = "整理工作簿视图"
    On Error Resume Next
    ' 把保留工作表固定整理到尾部：结果页紧跟粘贴表，版本日志置末
    Dim wsLog As Worksheet
    Set wsLog = Nothing
    Set wsLog = wb.Worksheets("版本日志")
    If Not wsLog Is Nothing Then wsLog.Move After:=wb.Worksheets(wb.Worksheets.Count)
    ws.Activate
    For Each win In wb.Windows
        win.DisplayGridlines = False
    Next win
    Err.Clear
    ' 生成后把活动单元格与滚动条定位到首行附近（A2），避免受上次人工浏览状态影响
    On Error Resume Next
    Application.Goto ws.Range("A2"), 1
    On Error GoTo EX_Fail

    out("ok") = True
    out("error") = ""
    out("sheetName") = targetName
    out("lastRow") = lastRow
    out("lastCol") = ncol
    Set out("auxSheets") = auxCol
    Set EX_Render = out
    GoTo EX_Exit

EX_Fail:
    errMsg = "mExport.EX_Render[" & failAt & "] (" & CStr(Err.Number) & "): " & Err.Description
    out("ok") = False
    out("error") = errMsg
    Set EX_Render = out

EX_Exit:
    On Error Resume Next
    If settingsSaved Then
        app.EnableEvents = prevEvents
        app.DisplayAlerts = prevAlerts
        app.ScreenUpdating = prevScreen
    End If
    Exit Function
End Function

' =====================================================================
' 通用工具
' =====================================================================
Private Function EX_Txt(ByVal v As Variant) As String
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If IsObject(v) Then Exit Function
    If IsArray(v) Then Exit Function
    On Error Resume Next
    EX_Txt = CStr(v)
    Err.Clear
End Function

' 取标量或文本（不把空值变成 "None"）
Private Function EX_AuxValue(ByVal d As Object, ByVal key As String) As Variant
    Dim v As Variant
    EX_AuxValue = "-"
    If d Is Nothing Then Exit Function
    If Not d.Exists(key) Then Exit Function
    v = d(key)
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If IsObject(v) Then Exit Function
    If IsArray(v) Then Exit Function
    If VarType(v) = vbString Then
        If Len(CStr(v)) = 0 Then Exit Function
        EX_AuxValue = CStr(v)
    Else
        EX_AuxValue = v
    End If
End Function

' 序列：Variant 数组或 Collection（或 Item 可整数索引的对象） -> 长度
Private Function EX_SeqCount(ByVal v As Variant) As Long
    Dim lb As Long, ub As Long
    If IsObject(v) Then
        If v Is Nothing Then Exit Function
        On Error Resume Next
        EX_SeqCount = CLng(v.Count)
        Exit Function
    End If
    If IsArray(v) Then
        On Error Resume Next
        lb = LBound(v)
        ub = UBound(v)
        If Err.Number = 0 And ub >= lb Then EX_SeqCount = ub - lb + 1
        Err.Clear
    End If
End Function

' 序列第 idx 个元素（0-based）
Private Function EX_SeqAt(ByVal v As Variant, ByVal idx As Long) As Variant
    If IsObject(v) Then
        If v Is Nothing Then Exit Function
        On Error Resume Next
        EX_SeqAt = v(idx + 1)
        Exit Function
    End If
    If IsArray(v) Then
        EX_SeqAt = v(LBound(v) + idx)
    End If
End Function

' Variant（数组 / Collection / 标量）规范化为 Collection；空值 -> 空 Collection
Private Function EX_ToCollection(ByVal v As Variant) As Collection
    Dim c As Collection, i As Long, n As Long
    Set c = New Collection
    If IsObject(v) Then
        If v Is Nothing Then
            Set EX_ToCollection = c
            Exit Function
        End If
        If TypeName(v) = "Collection" Then
            Set EX_ToCollection = v
            Exit Function
        End If
        On Error Resume Next
        n = CLng(v.Count)
        If Err.Number = 0 And n > 0 Then
            For i = 1 To n
                c.Add v(i)
            Next i
        End If
        Err.Clear
    ElseIf IsArray(v) Then
        On Error Resume Next
        If UBound(v) >= LBound(v) Then
            For i = LBound(v) To UBound(v)
                c.Add v(i)
            Next i
        End If
        Err.Clear
    End If
    Set EX_ToCollection = c
End Function

' 从字典安全取文本，缺键/空 -> fallback
Private Function EX_GetText(ByVal d As Object, ByVal key As String, ByVal fallback As String) As String
    Dim s As String
    If d Is Nothing Then
        EX_GetText = fallback
        Exit Function
    End If
    If Not d.Exists(key) Then
        EX_GetText = fallback
        Exit Function
    End If
    s = EX_Txt(d(key))
    If Len(s) = 0 Then s = fallback
    EX_GetText = s
End Function

' 从字典安全取 Long，缺键/空/非数 -> fallback
Private Function EX_DictLong(ByVal d As Object, ByVal key As String, ByVal fallback As Long) As Long
    Dim v As Variant, r As Double
    EX_DictLong = fallback
    If d Is Nothing Then Exit Function
    If Not d.Exists(key) Then Exit Function
    v = d(key)
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If IsObject(v) Or IsArray(v) Then Exit Function
    If Not IsNumeric(v) Then Exit Function
    r = CDbl(v)
    If r > 2147483647# Or r < -2147483648# Then Exit Function
    EX_DictLong = CLng(r)
End Function

Private Function EX_DoubleVal(ByVal v As Variant, ByVal fallback As Double) As Double
    EX_DoubleVal = fallback
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If IsObject(v) Or IsArray(v) Then Exit Function
    If IsNumeric(v) Then EX_DoubleVal = CDbl(v)
End Function

Private Function EX_CleanSheetName(ByVal s As String, ByVal fallback As String) As String
    Dim bad As Variant, i As Long
    s = Trim$(s)
    bad = Array(":", "\", "/", "?", "*", "[", "]")
    For i = LBound(bad) To UBound(bad)
        s = Replace(s, CStr(bad(i)), "_")
    Next i
    s = Replace(s, vbCrLf, " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, vbTab, " ")
    s = Trim$(s)
    If Len(s) > 31 Then s = Left$(s, 31)
    If Left$(s, 1) = "'" Then s = Mid$(s, 2)
    If Right$(s, 1) = "'" Then s = Left$(s, Len(s) - 1)
    s = Trim$(s)
    If Len(s) = 0 Then s = fallback
    EX_CleanSheetName = s
End Function

' 只检查当前已存在的工作表名（调用前旧生成页已删除）
Private Function EX_NameInUse(ByVal wb As Workbook, ByVal nm As String) As Boolean
    Dim s As Object
    On Error Resume Next
    For Each s In wb.Worksheets
        If StrComp(CStr(s.Name), nm, vbTextCompare) = 0 Then
            EX_NameInUse = True
            Exit Function
        End If
    Next s
End Function

' 仅与当前工作簿已有页查重；正常配置下目标/辅助页名原样返回
Private Function EX_UniqueSheetName(ByVal wb As Workbook, ByVal wanted As String, ByVal fallback As String) As String
    Dim base As String, cand As String, n As Long, suffix As String, cut As Long
    base = EX_CleanSheetName(wanted, fallback)
    cand = base
    n = 0
    Do While EX_NameInUse(wb, cand)
        n = n + 1
        suffix = "_" & CStr(n)
        cut = Len(base)
        If cut > 31 - Len(suffix) Then cut = 31 - Len(suffix)
        cand = Left$(base, cut) & suffix
        If n > 1000 Then Err.Raise 5, , "无法为工作表生成唯一名称：" & base
    Loop
    EX_UniqueSheetName = cand
End Function

Private Function EX_NewAuxSheet(ByVal wb As Workbook, ByVal wanted As String, ByVal fallback As String) As Worksheet
    Dim ws As Worksheet, nm As String
    nm = EX_UniqueSheetName(wb, wanted, fallback)
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = nm
    On Error Resume Next
    ws.Tab.Color = EX_C_BORDER_STRONG
    On Error GoTo 0
    Set EX_NewAuxSheet = ws
End Function

' 冻结到 anchor 上方：A2 -> 首行；A4 -> 前三行（标题/空行/表头）
Private Sub EX_FreezeAt(ByVal ws As Worksheet, ByVal anchor As String)
    Dim aw As Object
    ws.Activate
    ws.Range(anchor).Select
    Set aw = ws.Application.ActiveWindow
    aw.FreezePanes = False
    aw.SplitColumn = 0
    aw.SplitRow = ws.Range(anchor).Row - 1
    aw.FreezePanes = True
End Sub

Private Function EX_ColIn(ByVal lst As String, ByVal col As Long) As Boolean
    EX_ColIn = (InStr(1, "," & lst & ",", "," & CStr(col) & ",", vbTextCompare) > 0)
End Function

' 估算自动换行所需行数：CJK/全角按 2 个字符宽，ASCII 按 1 个字符宽，按列宽折行
Private Function EX_CountLines(ByVal s As String, ByVal capacity As Double) As Long
    Dim paras() As String, pi As Long, i As Long, ch As Long
    Dim t As String, d As Double, n As Long, lines As Long
    If capacity < 1# Then capacity = 1#
    t = Replace(s, vbCrLf, vbLf)
    t = Replace(t, vbCr, vbLf)
    paras = Split(t, vbLf)
    lines = 0
    For pi = LBound(paras) To UBound(paras)
        d = 0#
        For i = 1 To Len(paras(pi))
            ch = AscW(Mid$(paras(pi), i, 1))
            If ch > 255 Or ch < 0 Then
                d = d + 2#
            Else
                d = d + 1#
            End If
        Next i
        If d <= 0# Then
            n = 1
        Else
            If capacity <= 0# Then capacity = 1#
            n = CLng(Int(d / capacity))
            If CDbl(n) * capacity < d Then n = n + 1
            If n < 1 Then n = 1
        End If
        lines = lines + n
    Next pi
    If lines < 1 Then lines = 1
    EX_CountLines = lines
End Function

Private Function EX_WrappedHeight(ByVal s As String, ByVal colWidth As Double, ByVal minHeight As Double) As Double
    Dim h As Double, lines As Long
    lines = EX_CountLines(s, colWidth)
    h = CDbl(lines) * 15.5# + 6#
    If h < minHeight Then h = minHeight
    If h > 409# Then h = 409#   ' Excel 行高硬上限 409pt
    EX_WrappedHeight = h
End Function

' 分块写入二维数组（每块 1000 行），规避 32 位 Excel/WPS 大数组一次性 Value2 触发溢出/内存不足
Private Sub EX_WriteMatrixChunked(ByVal ws As Worksheet, ByRef arr As Variant, ByVal totalRows As Long, ByVal nCols As Long, Optional ByVal chunkSize As Long = 1000&)
    Dim rStart As Long, rEnd As Long, nChunk As Long, r As Long, c As Long
    Dim chunk() As Variant
    If totalRows <= 0 Or nCols <= 0 Then Exit Sub
    ws.Range(ws.Cells(1, 1), ws.Cells(totalRows, nCols)).NumberFormat = "@"
    rStart = 1
    Do While rStart <= totalRows
        rEnd = rStart + chunkSize - 1
        If rEnd > totalRows Then rEnd = totalRows
        nChunk = rEnd - rStart + 1
        ReDim chunk(1 To nChunk, 1 To nCols)
        For r = 1 To nChunk
            For c = 1 To nCols
                chunk(r, c) = arr(rStart + r - 1, c)
            Next c
        Next r
        ws.Cells(rStart, 1).Resize(nChunk, nCols).Value2 = chunk
        rStart = rEnd + 1
    Loop
End Sub

' =====================================================================
' 结果页配色与版式（Calm Precision）
' =====================================================================
Private Sub EX_StyleResult(ByVal ws As Worksheet, ByVal lastRow As Long, ByVal ncol As Long, _
        ByVal nFixed As Long, ByVal cols As Variant, ByVal widths As Object, _
        ByVal varNames As Collection, ByRef buf() As Variant, _
        ByRef sepFlags() As Boolean, ByRef bandFlags() As Boolean, ByVal dateCol As Long)
    Dim used As Range, hdr As Range, dataRng As Range, rowRng As Range, cellRng As Range, hiRng As Range
    Dim remarkCol As Long, term1 As Long, term2 As Long
    Dim j As Long, r As Long, c As Long
    Dim h As String, txt As String
    Dim widthVal As Double

    Set used = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, ncol))

    ' 全表细边框 #E2E8F0；外框强边 #CBD5E1
    With used.Borders
        .LineStyle = EX_XL_CONTINUOUS
        .Weight = EX_XL_THIN
        .Color = EX_C_BORDER
    End With
    used.BorderAround LineStyle:=EX_XL_CONTINUOUS, Weight:=EX_XL_MEDIUM, Color:=EX_C_BORDER_STRONG

    ' 表头：商务深藏青底 #1E3A5F、白字、微软雅黑 11pt 加粗、居中换行、行高 34
    Set hdr = ws.Range(ws.Cells(1, 1), ws.Cells(1, ncol))
    With hdr
        .Font.Name = EX_FONT
        .Font.Size = 11
        .Font.Bold = True
        .Font.Italic = False
        .Font.Color = EX_C_WHITE
        .Interior.Color = EX_C_PRIMARY
        .HorizontalAlignment = EX_XL_CENTER
        .VerticalAlignment = EX_XL_VALIGN_CENTER
        .WrapText = True
    End With
    ws.Rows(1).RowHeight = 34#
    With hdr.Borders(9)   ' xlEdgeBottom：底边深藏青 #162B47
        .LineStyle = EX_XL_CONTINUOUS
        .Weight = EX_XL_THIN
        .Color = EX_C_PRIMARY_DEEP
    End With

    ' 定位固定列中的 备注 / 端子1 / 端子2
    remarkCol = 0
    term1 = 0
    term2 = 0
    For j = 1 To nFixed
        h = CStr(cols(LBound(cols) + j - 1))
        If h = "备注" Then remarkCol = j
        If h = "端子1" Then term1 = j
        If h = "端子2" Then term2 = j
    Next j

    If lastRow >= 2 Then
        Set dataRng = ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, ncol))
        With dataRng
            .Font.Name = EX_FONT
            .Font.Size = 10
            .Font.Bold = False
            .Font.Italic = False
            .Font.Color = EX_C_TEXT
            .Interior.Color = EX_C_WHITE
            .HorizontalAlignment = EX_XL_CENTER
            .VerticalAlignment = EX_XL_VALIGN_CENTER
            .WrapText = False
        End With
        If remarkCol > 0 Then
            With ws.Range(ws.Cells(2, remarkCol), ws.Cells(lastRow, remarkCol))
                .HorizontalAlignment = EX_XL_LEFT
            End With
        End If

        ' 先统一设置所有数据行高 20，再分批（每 30 个区域）Union 涂色与设行高，避免逐行 COM 往返
        dataRng.RowHeight = 20#
        Dim sepRng As Range, sepDateRng As Range, bandRng As Range
        Dim sepCnt As Long, bandCnt As Long, hiCnt As Long
        Set sepRng = Nothing: Set sepDateRng = Nothing: Set bandRng = Nothing: Set hiRng = Nothing
        sepCnt = 0: bandCnt = 0: hiCnt = 0
        For r = 2 To lastRow
            If sepFlags(r) Then
                Set rowRng = ws.Range(ws.Cells(r, 1), ws.Cells(r, ncol))
                If sepRng Is Nothing Then Set sepRng = rowRng Else Set sepRng = Application.Union(sepRng, rowRng)
                If dateCol >= 1 And dateCol <= ncol Then
                    If sepDateRng Is Nothing Then Set sepDateRng = ws.Cells(r, dateCol) Else Set sepDateRng = Application.Union(sepDateRng, ws.Cells(r, dateCol))
                End If
                sepCnt = sepCnt + 1
                If sepCnt >= 30 Then
                    sepRng.Interior.Color = EX_C_SEP
                    sepRng.Font.Color = EX_C_TEXT2
                    sepRng.RowHeight = 18#
                    If Not sepDateRng Is Nothing Then
                        sepDateRng.Font.Color = EX_C_PRIMARY
                        sepDateRng.Font.Bold = True
                    End If
                    Set sepRng = Nothing: Set sepDateRng = Nothing: sepCnt = 0
                End If
            Else
                If bandFlags(r) Then
                    Set rowRng = ws.Range(ws.Cells(r, 1), ws.Cells(r, ncol))
                    If bandRng Is Nothing Then Set bandRng = rowRng Else Set bandRng = Application.Union(bandRng, rowRng)
                    bandCnt = bandCnt + 1
                    If bandCnt >= 30 Then
                        bandRng.Interior.Color = EX_C_BAND
                        Set bandRng = Nothing: bandCnt = 0
                    End If
                End If

                ' 合压引用：端子1/端子2 以 "siehe " 开头 -> 主色浅底 + 深黛青加粗斜体
                If term1 > 0 And term1 <= ncol Then
                    txt = EX_Txt(buf(r, term1))
                    If EX_IsSiehe(txt) Then
                        If hiRng Is Nothing Then Set hiRng = ws.Cells(r, term1) Else Set hiRng = Application.Union(hiRng, ws.Cells(r, term1))
                        hiCnt = hiCnt + 1
                    End If
                End If
                If term2 > 0 And term2 <= ncol Then
                    txt = EX_Txt(buf(r, term2))
                    If EX_IsSiehe(txt) Then
                        If hiRng Is Nothing Then Set hiRng = ws.Cells(r, term2) Else Set hiRng = Application.Union(hiRng, ws.Cells(r, term2))
                        hiCnt = hiCnt + 1
                    End If
                End If
                If hiCnt >= 30 Then
                    With hiRng
                        .Interior.Color = EX_C_PRIMARY_SOFT
                        .Font.Color = EX_C_PRIMARY
                        .Font.Bold = True
                        .Font.Italic = True
                    End With
                    Set hiRng = Nothing: hiCnt = 0
                End If
            End If
        Next r

        If Not sepRng Is Nothing Then
            sepRng.Interior.Color = EX_C_SEP
            sepRng.Font.Color = EX_C_TEXT2
            sepRng.RowHeight = 18#
            If Not sepDateRng Is Nothing Then
                sepDateRng.Font.Color = EX_C_PRIMARY
                sepDateRng.Font.Bold = True
            End If
        End If
        If Not bandRng Is Nothing Then bandRng.Interior.Color = EX_C_BAND
        If Not hiRng Is Nothing Then
            With hiRng
                .Interior.Color = EX_C_PRIMARY_SOFT
                .Font.Color = EX_C_PRIMARY
                .Font.Bold = True
                .Font.Italic = True
            End With
        End If
    End If

    ' 列宽：固定列取 rules mbom_output.column_widths，变体列默认 12
    For c = 1 To ncol
        widthVal = 12#
        If c <= nFixed Then
            h = CStr(cols(LBound(cols) + c - 1))
            If widths.Exists(h) Then widthVal = EX_DoubleVal(widths(h), 12#)
        End If
        If widthVal <= 0# Then widthVal = 12#
        ws.Columns(c).ColumnWidth = widthVal
    Next c
End Sub

Private Function EX_IsSiehe(ByVal s As String) As Boolean
    If Len(s) < 6 Then Exit Function
    EX_IsSiehe = (StrComp(Left$(s, 6), "siehe ", vbTextCompare) = 0)
End Function

' =====================================================================
' 辅助页通用表格呈现
'   row1 标题（合并、换行、深色）；row2 留白；row3 表头；row4+ 数据
'   自动筛选仅在有数据行时启用，冻结 A4，行高默认 18，长文本列左对齐并换行
' =====================================================================
Private Sub EX_AuxPage(ByVal ws As Worksheet, ByVal title As String, ByVal titleSize As Double, _
        ByVal headers As Variant, ByRef data() As Variant, ByVal nData As Long, _
        ByVal widths As Variant, ByVal leftCols As String, ByVal wrapCols As String, ByVal numericCols As String)
    Dim titleRng As Range, hdrRng As Range, dataRng As Range, tableRng As Range, rowRng As Range
    Dim hdrOut() As Variant
    Dim nCols As Long, c As Long, r As Long, actualRow As Long, lines As Long
    Dim totalWidth As Double, needH As Double, h As Double, cap As Double
    Dim txt As String

    nCols = UBound(headers) - LBound(headers) + 1
    totalWidth = 0#
    For c = 1 To nCols
        ws.Columns(c).ColumnWidth = CDbl(widths(c - 1))
        totalWidth = totalWidth + CDbl(widths(c - 1))
    Next c

    ' 标题：深色 #0F172A、微软雅黑加粗 11~12pt、合并到表格宽度、换行、垂直居中
    Set titleRng = ws.Range(ws.Cells(1, 1), ws.Cells(1, nCols))
    titleRng.Cells(1, 1).Value = title
    titleRng.MergeCells = True
    With titleRng
        .Font.Name = EX_FONT
        .Font.Size = titleSize
        .Font.Bold = True
        .Font.Italic = False
        .Font.Color = EX_C_TEXT
        .Interior.Color = EX_C_WHITE
        .HorizontalAlignment = EX_XL_LEFT
        .VerticalAlignment = EX_XL_VALIGN_CENTER
        .WrapText = True
    End With
    If titleSize <= 0# Then titleSize = 11#
    cap = totalWidth * 10# / titleSize
    If cap < 1# Then cap = 1#
    lines = EX_CountLines(title, cap)
    needH = CDbl(lines) * (titleSize * 1.4) + 8#
    If needH < 28# Then needH = 28#
    If needH > 409# Then needH = 409#
    ws.Rows(1).RowHeight = needH
    ws.Rows(2).RowHeight = 8#

    ' 表头：浅商务蓝灰底 #EBF1F6 + 深藏青字 #1E3A5F 加粗，居中换行
    ReDim hdrOut(1 To 1, 1 To nCols)
    For c = 1 To nCols
        hdrOut(1, c) = EX_Txt(headers(c - 1))
    Next c
    Set hdrRng = ws.Range(ws.Cells(3, 1), ws.Cells(3, nCols))
    hdrRng.Value2 = hdrOut
    With hdrRng
        .Font.Name = EX_FONT
        .Font.Size = 10
        .Font.Bold = True
        .Font.Italic = False
        .Font.Color = EX_C_PRIMARY
        .Interior.Color = EX_C_PRIMARY_SOFT
        .HorizontalAlignment = EX_XL_CENTER
        .VerticalAlignment = EX_XL_VALIGN_CENTER
        .WrapText = True
    End With
    needH = 28#
    For c = 1 To nCols
        lines = EX_CountLines(EX_Txt(headers(c - 1)), CDbl(widths(c - 1)))
        h = CDbl(lines) * 14# + 8#
        If h > needH Then needH = h
    Next c
    ws.Rows(3).RowHeight = needH

    If nData > 0 Then
        Set dataRng = ws.Range(ws.Cells(4, 1), ws.Cells(3 + nData, nCols))
        ' 文本列先设 "@"，保留前导零/编号原样；计数等数值列保持 General
        dataRng.NumberFormat = "@"
        If Len(numericCols) > 0 Then
            For c = 1 To nCols
                If EX_ColIn(numericCols, c) Then
                    ws.Range(ws.Cells(4, c), ws.Cells(3 + nData, c)).NumberFormat = "General"
                End If
            Next c
        End If
        dataRng.Value2 = data
        With dataRng
            .Font.Name = EX_FONT
            .Font.Size = 10
            .Font.Bold = False
            .Font.Italic = False
            .Font.Color = EX_C_TEXT
            .Interior.Color = EX_C_WHITE
            .HorizontalAlignment = EX_XL_CENTER
            .VerticalAlignment = EX_XL_VALIGN_CENTER
            .WrapText = False
        End With

        ' 长文本列：左对齐 / 自动换行（wrapCols 可包含需换行但居中的列）
        If Len(leftCols) > 0 Then
            For c = 1 To nCols
                If EX_ColIn(leftCols, c) Then
                    ws.Range(ws.Cells(4, c), ws.Cells(3 + nData, c)).HorizontalAlignment = EX_XL_LEFT
                End If
            Next c
        End If
        If Len(wrapCols) > 0 Then
            For c = 1 To nCols
                If EX_ColIn(wrapCols, c) Then
                    ws.Range(ws.Cells(4, c), ws.Cells(3 + nData, c)).WrapText = True
                End If
            Next c
        End If

        dataRng.RowHeight = 18#
        Dim auxBandRng As Range, auxBandCnt As Long
        Set auxBandRng = Nothing: auxBandCnt = 0
        For r = 1 To nData
            actualRow = r + 3
            ' 交替白 / #FBFCFE 极浅冷灰行带（分批 Union 加速）
            If (r Mod 2) = 0 Then
                Set rowRng = ws.Range(ws.Cells(actualRow, 1), ws.Cells(actualRow, nCols))
                If auxBandRng Is Nothing Then Set auxBandRng = rowRng Else Set auxBandRng = Application.Union(auxBandRng, rowRng)
                auxBandCnt = auxBandCnt + 1
                If auxBandCnt >= 30 Then
                    auxBandRng.Interior.Color = EX_C_BAND
                    Set auxBandRng = Nothing: auxBandCnt = 0
                End If
            End If
            If Len(wrapCols) > 0 Then
                needH = 18#
                For c = 1 To nCols
                    If EX_ColIn(wrapCols, c) Then
                        txt = EX_Txt(data(r, c))
                        h = EX_WrappedHeight(txt, CDbl(widths(c - 1)), 18#)
                        If h > needH Then needH = h
                    End If
                Next c
                If needH > 18# Then ws.Rows(actualRow).RowHeight = needH
            End If
        Next r
        If Not auxBandRng Is Nothing Then auxBandRng.Interior.Color = EX_C_BAND
    End If

    ' 表头 + 数据细边框 #E2E8F0，外框强边 #CBD5E1；表头底边用主色细线收束
    Set tableRng = ws.Range(ws.Cells(3, 1), ws.Cells(3 + nData, nCols))
    With tableRng.Borders
        .LineStyle = EX_XL_CONTINUOUS
        .Weight = EX_XL_THIN
        .Color = EX_C_BORDER
    End With
    tableRng.BorderAround LineStyle:=EX_XL_CONTINUOUS, Weight:=EX_XL_MEDIUM, Color:=EX_C_BORDER_STRONG
    With hdrRng.Borders(9)
        .LineStyle = EX_XL_CONTINUOUS
        .Weight = EX_XL_THIN
        .Color = EX_C_PRIMARY
    End With

    ' 有数据行才启用筛选（覆盖表头 + 全部数据行）；空数据保留标题/表头/说明
    If nData > 0 Then
        If ws.AutoFilterMode Then ws.AutoFilterMode = False
        tableRng.AutoFilter
    End If

    ' 冻结标题/留白/表头三行
    EX_FreezeAt ws, "A4"
End Sub

' =====================================================================
' 页 3：缺项清单（按 43 列统计 rows 的填充情况）
' =====================================================================
Private Sub EX_BuildMissing(ByVal ws As Worksheet, ByVal cfg As Object, ByVal cols As Variant, _
        ByVal nFixed As Long, ByVal rows As Collection)
    Dim headers As Variant, widths As Variant, data() As Variant
    Dim reasons As Object
    Dim i As Long, filled As Long, total As Long
    Dim colName As String, txt As String, reason As String
    Dim rowObj As Object

    Dim isAux As Boolean
    Set reasons = cfg("missing_reasons")
    total = 0
    For Each rowObj In rows
        isAux = False
        If rowObj.Exists("_is_aux") Then isAux = Truthy(rowObj("_is_aux"))
        If Not isAux Then total = total + 1
    Next rowObj
    ReDim data(1 To nFixed, 1 To 4)
    For i = 1 To nFixed
        colName = CStr(cols(LBound(cols) + i - 1))
        filled = 0
        For Each rowObj In rows
            isAux = False
            If rowObj.Exists("_is_aux") Then isAux = Truthy(rowObj("_is_aux"))
            If Not isAux Then
                If rowObj.Exists(colName) Then
                    txt = EX_Txt(rowObj(colName))
                    If Len(txt) > 0 And txt <> "-" Then filled = filled + 1
                End If
            End If
        Next rowObj
        data(i, 1) = colName
        data(i, 2) = filled
        data(i, 3) = total - filled
        reason = ""
        If reasons.Exists(colName) Then reason = EX_Txt(reasons(colName))
        If Len(reason) = 0 Then reason = "自动填充"
        data(i, 4) = reason
    Next i
    headers = Array("列", "本次填充数", "缺口数", "说明 / 需要的数据源")
    widths = Array(18#, 12#, 10#, 60#)
    EX_AuxPage ws, "缺项清单（按 43 列统计填充情况）", 12#, headers, data, nFixed, widths, "1,4", "4", "2,3"
End Sub

' =====================================================================
' 页 4：合压待确认（stats.suspects / result.suspects）
' =====================================================================
Private Sub EX_BuildCrimp(ByVal ws As Worksheet, ByVal suspects As Collection)
    Dim headers As Variant, widths As Variant, data() As Variant
    Dim title As String, key As String
    Dim nData As Long, nAlloc As Long, nCols As Long, i As Long, c As Long
    Dim d As Object

    headers = Array("侧", "护套", "孔位", "端子", "回路", "配置", "行号")
    nCols = UBound(headers) - LBound(headers) + 1
    nData = suspects.Count
    nAlloc = nData
    If nAlloc < 1 Then nAlloc = 1
    ReDim data(1 To nAlloc, 1 To nCols)
    For i = 1 To nData
        Set d = suspects(i)
        For c = 1 To nCols
            key = CStr(headers(c - 1))
            data(i, c) = EX_AuxValue(d, key)
        Next c
    Next i
    widths = Array(9#, 12#, 7#, 20#, 40#, 55#, 26#)
    title = "同一连接器孔位出现多根线（同 护套+孔位+端子），但配置不同——可能是「配置互斥的替代线」，" & _
            "也可能是真合压，需人工确认；未自动改写，见下方清单"
    EX_AuxPage ws, title, 11#, headers, data, nData, widths, "5,6", "5,6,7", ""
End Sub

' =====================================================================
' 页 5：源数据缺项（stats.source_gaps / result.source_gaps）
' =====================================================================
Private Sub EX_BuildSourceGaps(ByVal ws As Worksheet, ByVal gaps As Collection)
    Dim headers As Variant, widths As Variant, data() As Variant
    Dim key As String
    Dim nData As Long, nAlloc As Long, nCols As Long, i As Long, c As Long
    Dim d As Object

    headers = Array("回路号", "材料名称", "缺失字段", "说明", "源表行号")
    nCols = UBound(headers) - LBound(headers) + 1
    nData = gaps.Count
    nAlloc = nData
    If nAlloc < 1 Then nAlloc = 1
    ReDim data(1 To nAlloc, 1 To nCols)
    For i = 1 To nData
        Set d = gaps(i)
        For c = 1 To nCols
            key = CStr(headers(c - 1))
            data(i, c) = EX_AuxValue(d, key)
        Next c
    Next i
    widths = Array(14#, 16#, 10#, 40#, 10#)
    EX_AuxPage ws, "源数据缺项（回路表本身缺内容，不是生成规则问题，需要工艺/设计补齐）", 11#, _
               headers, data, nData, widths, "4", "4", "5"
End Sub

' =====================================================================
' 页 6：物料汇总（相同物料聚合，数量 = 根数）
' =====================================================================
Private Sub EX_BuildAggregation(ByVal ws As Worksheet, ByVal aggCfg As Object, ByVal aggregation As Collection)
    Dim headers() As Variant, widths() As Variant, data() As Variant
    Dim keys As Variant, title As String, key As String
    Dim nKeys As Long, nCols As Long, nData As Long, nAlloc As Long, i As Long, c As Long
    Dim d As Object
    Dim leftCols As String

    keys = aggCfg("keys")
    nKeys = UBound(keys) - LBound(keys) + 1
    nCols = nKeys + 4
    ReDim headers(0 To nCols - 1)
    ReDim widths(0 To nCols - 1)
    For c = 1 To nKeys
        headers(c - 1) = CStr(keys(LBound(keys) + c - 1))
    Next c
    headers(nKeys) = "数量"
    headers(nKeys + 1) = "单位"
    headers(nKeys + 2) = "回路号"
    headers(nKeys + 3) = "源表行号"
    For c = 0 To nKeys - 1
        widths(c) = 14#
    Next c
    widths(nKeys) = 14#
    widths(nKeys + 1) = 14#
    widths(nKeys + 2) = 40#
    widths(nKeys + 3) = 40#

    nData = aggregation.Count
    nAlloc = nData
    If nAlloc < 1 Then nAlloc = 1
    ReDim data(1 To nAlloc, 1 To nCols)
    For i = 1 To nData
        Set d = aggregation(i)
        For c = 1 To nCols
            key = CStr(headers(c - 1))
            data(i, c) = EX_AuxValue(d, key)
        Next c
    Next i

    title = "相同物料聚合（口径：" & ArrJoin(keys, " + ") & "；数量 = 根数）"
    leftCols = CStr(nKeys + 3) & "," & CStr(nKeys + 4)
    EX_AuxPage ws, title, 11#, headers, data, nData, widths, leftCols, leftCols, CStr(nKeys + 1)
End Sub

' =====================================================================
' 页 7：来源追溯（result.trace 优先；缺省时由 rows 自行生成）
' =====================================================================
Private Sub EX_BuildTrace(ByVal ws As Worksheet, ByVal rows As Collection, ByVal traceSrc As Collection)
    Dim headers As Variant, widths As Variant, data() As Variant
    Dim nData As Long, nAlloc As Long, i As Long, c As Long
    Dim d As Object, rowObj As Object
    Dim key As String, cfgVal As Variant
    Dim gotCfg As Boolean

    headers = Array("输出行号", "源表行号", "回路号", "材料名称", "焊点代号", "配置组", "看板号2", "看板号1")
    widths = Array(12#, 12#, 12#, 12#, 12#, 22#, 12#, 12#)
    If traceSrc.Count > 0 Then
        nData = traceSrc.Count
    Else
        nData = rows.Count
    End If
    nAlloc = nData
    If nAlloc < 1 Then nAlloc = 1
    ReDim data(1 To nAlloc, 1 To 8)

    If traceSrc.Count > 0 Then
        For i = 1 To traceSrc.Count
            Set d = traceSrc(i)
            For c = 1 To 8
                key = CStr(headers(c - 1))
                data(i, c) = EX_TraceValue(d, key)
            Next c
        Next i
    Else
        For i = 1 To rows.Count
            Set rowObj = rows(i)
            data(i, 1) = i
            data(i, 2) = EX_TraceValue(rowObj, "_src")
            data(i, 3) = EX_TraceValue(rowObj, "图纸号")
            data(i, 4) = EX_TraceValue(rowObj, "材料名称")
            data(i, 5) = EX_TraceValue(rowObj, "焊点代号")
            cfgVal = ""
            gotCfg = False
            If rowObj.Exists("_grp_pat") Then
                If Len(EX_Txt(rowObj("_grp_pat"))) > 0 Then
                    cfgVal = rowObj("_grp_pat")
                    gotCfg = True
                End If
            End If
            If Not gotCfg Then
                If rowObj.Exists("_pat") Then
                    If Len(EX_Txt(rowObj("_pat"))) > 0 Then
                        cfgVal = rowObj("_pat")
                        gotCfg = True
                    End If
                End If
            End If
            data(i, 6) = cfgVal
            data(i, 7) = EX_TraceValue(rowObj, "看板号2")
            data(i, 8) = EX_TraceValue(rowObj, "看板号1")
        Next i
    End If
    EX_AuxPage ws, "输出行 → 源表行追溯（复制行、分组、看板号）", 11#, _
               headers, data, nData, widths, "", "", "1,2"
End Sub

' Python export uses t.get(h, "-"): an existing key with an empty string stays empty (e.g. zero-variant trace 配置组).
Private Function EX_TraceValue(ByVal d As Object, ByVal key As String) As Variant
    Dim v As Variant
    EX_TraceValue = "-"
    If d Is Nothing Then Exit Function
    If Not d.Exists(key) Then Exit Function
    v = d(key)
    If IsEmpty(v) Or IsNull(v) Then
        EX_TraceValue = ""
        Exit Function
    End If
    If IsObject(v) Or IsArray(v) Then Exit Function
    If VarType(v) = vbString Then EX_TraceValue = CStr(v) Else EX_TraceValue = v
End Function

' =====================================================================
' 页 8：生成说明（A 标签 + B:F 合并值；文本复刻 core/export.py）
' =====================================================================
Private Sub EX_KV(ByVal lines As Collection, ByVal label As String, ByVal value As String)
    lines.Add Array(label, value)
End Sub

Private Sub EX_BuildNotes(ByVal ws As Worksheet, ByVal rules As Object, ByVal result As Object, _
        ByVal meta As Object, ByVal stats As Object, ByVal rows As Collection, _
        ByVal varNames As Collection, ByVal suspects As Collection, ByVal gaps As Collection)
    Dim lines As Collection, kv As Variant
    Dim crimpStats As Object, groupCounts As Object, ebomStats As Object, kanbanCfg As Object
    Dim srcName As String, tmplId As String, srcPath As String, vNames As String
    Dim s As String, label As String, value As String
    Dim c1 As Long, c2 As Long
    Dim nVar As Long, i As Long, c As Long, nCols As Long
    Dim hasEbom As Boolean, hasAddr As Boolean
    Dim noteRng As Range, valRng As Range, rowRng As Range
    Dim widths() As Variant
    Dim nLines As Long, r As Long, rr As Long, linesNeed As Long
    Dim needH As Double, h As Double, totalWidth As Double, cap As Double
    Dim titleSize As Double

    Set lines = New Collection

    Set crimpStats = Nothing
    If stats.Exists("crimp") Then
        If IsObject(stats("crimp")) Then Set crimpStats = stats("crimp")
    End If
    Set groupCounts = Nothing
    If stats.Exists("组数") Then
        If IsObject(stats("组数")) Then Set groupCounts = stats("组数")
    End If
    Set ebomStats = Nothing
    If stats.Exists("ebom") Then
        If IsObject(stats("ebom")) Then Set ebomStats = stats("ebom")
    End If
    hasEbom = False
    If Not ebomStats Is Nothing Then
        If ebomStats.Count > 0 Then hasEbom = True
    End If

    Set kanbanCfg = NewDict()
    If rules.Exists("kanban") Then
        If IsObject(rules("kanban")) Then
            Set kanbanCfg = rules("kanban")
            If kanbanCfg Is Nothing Then Set kanbanCfg = NewDict()
        End If
    End If
    hasAddr = False
    If kanbanCfg.Exists("address_data_present") Then hasAddr = Truthy(kanbanCfg("address_data_present"))

    srcName = EX_GetText(result, "sourceName", "")
    If Len(srcName) = 0 Then
        If result.Exists("srcPath") Then srcPath = EX_Txt(result("srcPath"))
        srcName = FileNameOnly(srcPath)
    End If
    If Len(srcName) = 0 Then srcName = "-"
    tmplId = EX_GetText(result, "templateId", "-")

    c1 = EX_DictLong(crimpStats, "端子1", 0)
    c2 = EX_DictLong(crimpStats, "端子2", 0)

    vNames = ""
    For i = 1 To varNames.Count
        If Len(vNames) > 0 Then vNames = vNames & "、"
        vNames = vNames & CStr(varNames(i))
    Next i
    nVar = varNames.Count
    EX_KV lines, "数据源", srcName
    EX_KV lines, "模板", tmplId
    EX_KV lines, "导线行数（输出）", CStr(rows.Count)
    EX_KV lines, "车型 / 版本 / 图号 / 日期", EX_GetText(meta, "车型", "-") & " / " & _
            EX_GetText(meta, "版本", "-") & " / " & EX_GetText(meta, "图纸号", "-") & " / " & _
            EX_GetText(meta, "日期", "-")
    EX_KV lines, "", ""
    EX_KV lines, "已按规范自动处理的规则", ""
    EX_KV lines, "空值", "所有空单元格写 '-'（禁止空白/空格）"
    EX_KV lines, "压接点识别", "该端孔位 ∈ {R,L} → 标号即焊点代号；两端都 R/L = 过桥线，代号与方向用 & 连接"
    EX_KV lines, "合压端子", "连接器端同 (护套+孔位+端子) 多根：保留真实端子型号与 Jetty 码（不写 siehe），" & _
            "合压单线同组共用看板2（本次识别 端子1侧 " & CStr(c1) & " 处、端子2侧 " & CStr(c2) & " 处）"
    EX_KV lines, "下料长度", "绞合后 = 回路表净长度；普通非绞合线绞前填 '-'；双绞线（非总成不开线）与气囊总成绞前填「需要ME验证后填写」"
    EX_KV lines, "材料名称", "导出显示：单线/压接线/搭铁线统一写「电线」，双绞线直写编号（如 TW138），屏蔽/铝线/天线/气囊保留原名；EBOM 辅料独立成行（端子/收缩管/胶带）"
    If nVar > 0 Then
        EX_KV lines, "配置列", CStr(nVar) & " 个配置：" & vNames
    Else
        EX_KV lines, "配置列", "0 个配置（按单配置全量导出 43 列 MBOM）"
    End If
    EX_KV lines, "", ""
    EX_KV lines, "本次自动处理的实例数", ""
    EX_KV lines, "过桥线（两端都是压接点）", CStr(EX_DictLong(stats, "过桥行数", 0)) & " 行：双绞过桥不拆端、不单独成组；屏蔽层过桥强制并入同 MC 屏蔽线组"
    EX_KV lines, "压接点行", CStr(EX_DictLong(stats, "焊点行数", 0)) & " 行含焊点代号"
    EX_KV lines, "合压待确认组", CStr(suspects.Count) & " 组（同孔位、配置不同，需人工判断是否真合压）"
    EX_KV lines, "源数据缺项", CStr(gaps.Count) & " 处，见「源数据缺项」页"
    EX_KV lines, "", ""

    EX_KV lines, "组拆分规则", "双绞压接线：先按「压接点（孔位 R/L 的标号）+ 绞合线（TW）」连通成大组；" & _
            "大组内按 12 个配置列逐列筛出实际有 X 的回路号集合；" & _
            "回路号集合完全相同的配置合并为一个组，集合不同才是不同组；" & _
            "同一回路号可在多个配置组重复，每段只保留该组配置的 X；" & _
            "物料汇总/下料按回路号去重。屏蔽线按 MC；天线按备注总成；气囊优先按绞合线 TW（无 TW 按客户号/备注）；铝线按客户号"
    EX_KV lines, "看板分级规则", "全导线给看板1（同回路共用）；纯单线仅看板1；合压单线/纯双绞线/搭铁单线与纯并头搭铁/" & _
            "单焊点压接线/单焊点压接搭铁线/屏蔽线/铝线/天线/气囊给看板2；过桥多焊点压接线、双绞压接线、多焊点/过桥压接搭铁线给看板3" & _
            "（2焊点过桥取线多侧SP连同过桥线给看板2、少侧留 '-'；≥3焊点外端SP连各自过桥给看板2、中间枢纽SP留 '-'；TW按对给看板2，同组合跨配置复用，与线径无关）"
    EX_KV lines, "过桥线处理", "两端都是压接点的过桥线：不拆端、不单独成组，作为大组里的普通一行；" & _
            "焊点代号/方向保留 A&B 写法，随大组配置集合一起复制"
    EX_KV lines, "备注焊点", "已停用：不从备注识别焊点/压接线（仅认孔位 R/L 与点位表）；铝线/天线/气囊/屏蔽线仍参考备注"
    EX_KV lines, "搭铁", "搭铁规则 = 只认上传的点位表；从搭铁点出发补齐相连压接点及其线，直到没有新的；" & _
            "再按 搭铁点 × 配置组 拆分；不做 GB 前缀兜底"
    EX_KV lines, "组数统计", "压接线 " & CStr(EX_DictLong(groupCounts, "压接线", 0)) & _
            " 组、双绞压接线 " & CStr(EX_DictLong(groupCounts, "双绞压接线", 0)) & _
            " 组、屏蔽线 " & CStr(EX_DictLong(groupCounts, "屏蔽线", 0)) & _
            " 组、屏蔽层引线 " & CStr(EX_DictLong(groupCounts, "屏蔽层引线", 0)) & _
            " 组、天线 " & CStr(EX_DictLong(groupCounts, "天线", 0)) & _
            " 组、气囊总成 " & CStr(EX_DictLong(groupCounts, "气囊总成", 0)) & _
            " 组、铝线 " & CStr(EX_DictLong(groupCounts, "铝线", 0)) & _
            " 组、搭铁 " & CStr(EX_DictLong(groupCounts, "搭铁", 0)) & _
            " 组（共 " & CStr(EX_DictLong(stats, "总组数", 0)) & " 组）"
    Dim kbStarts As Object
    Set kbStarts = Nothing
    If stats.Exists("kanban_starts") Then
        If IsObject(stats("kanban_starts")) Then Set kbStarts = stats("kanban_starts")
    End If
    If Not kbStarts Is Nothing Then
        EX_KV lines, "看板号", "1~3 列按首页初始看板递增（W1 起：" & EX_GetText(kbStarts, "1", "-") & _
                "；W2 起：" & EX_GetText(kbStarts, "2", "-") & "；W3 起：" & EX_GetText(kbStarts, "3", "-") & "）；看板号4 固定 '-'"
    ElseIf hasAddr Then
        EX_KV lines, "看板号", "1~4 列：按地址系统数据填"
    Else
        EX_KV lines, "看板号", "1~4 列：占位码（缺导线地址系统数据，不可直接投产）"
    End If
    If hasEbom Then
        EX_KV lines, "Jetty 码", "已用 EBOM 补导线客户号Jetty/连接器端子/雨塞 Jetty"
        EX_KV lines, "焊点工艺", "已用 EBOM 补处理方式/绝缘方式"
        EX_KV lines, "EBOM 补全", "客户号 " & CStr(EX_DictLong(ebomStats, "客户号已填", 0)) & _
                "；客户号Jetty " & CStr(EX_DictLong(ebomStats, "客户号Jetty已填", 0)) & _
                "；压接端端子 " & CStr(EX_DictLong(ebomStats, "压接端端子已填", 0)) & _
                " 处；连接器 Jetty " & CStr(EX_DictLong(ebomStats, "连接器端子Jetty已填", 0)) & _
                "；雨塞 Jetty " & CStr(EX_DictLong(ebomStats, "雨塞Jetty已填", 0)) & _
                "；处理方式 " & CStr(EX_DictLong(ebomStats, "处理方式已填", 0)) & _
                "；绝缘方式 " & CStr(EX_DictLong(ebomStats, "绝缘方式已填", 0))
    Else
        EX_KV lines, "Jetty 码", "6 列均 '-'（缺物料主数据）"
        EX_KV lines, "焊点工艺", "处理方式/绝缘方式 '-'（缺焊点工艺：中压端子型号、超声波焊接、胶带/热缩管）"
        EX_KV lines, "EBOM 补全", "-"
    End If
    EX_KV lines, "压接类型 / 送料工序 / lose率", "'-'（缺工艺与工位信息）"
    EX_KV lines, "线束型号/线束型号Jetty码", "'-'（缺产品清单）"
    EX_KV lines, "", ""
    EX_KV lines, "需要确认的归类", ""
    EX_KV lines, "屏蔽层引线", "绞合线 MC231 的行暂归「屏蔽层引线」，如应为「屏蔽线MC231」改 material_rules 即可"
    EX_KV lines, "气囊总成 / 天线", "外购半总成：型号写在备注总成号里，教程要求「仅第一行写型号」，正式版按备注总成号分组处理"

    ' ---- 版式：Row 1 标题，Row 2 留白，Row 3+ 说明表（A 宽 24，B:F 各 22）----
    ws.Columns(1).ColumnWidth = 24#
    For c = 2 To 6
        ws.Columns(c).ColumnWidth = 22#
    Next c
    Set noteRng = ws.Range(ws.Cells(1, 1), ws.Cells(1, 6))
    noteRng.Cells(1, 1).Value = "生成说明（工艺口径、分组规则与统计摘要）"
    noteRng.MergeCells = True
    With noteRng
        .Font.Name = EX_FONT
        .Font.Size = 12
        .Font.Bold = True
        .Font.Italic = False
        .Font.Color = EX_C_TEXT
        .Interior.Color = EX_C_WHITE
        .HorizontalAlignment = EX_XL_LEFT
        .VerticalAlignment = EX_XL_VALIGN_CENTER
    End With
    ws.Rows(1).RowHeight = 28#
    ws.Rows(2).RowHeight = 8#
    nLines = lines.Count
    With ws.Range(ws.Cells(3, 1), ws.Cells(2 + nLines, 6))
        ' 生成说明整页按文本写入：标签/计数（如“导线行数（输出）”）保持字符串，不被 WPS 自动转成数值。
        .NumberFormat = "@"
        .Font.Name = EX_FONT
        .Font.Size = 10
        .Font.Color = EX_C_TEXT
        .VerticalAlignment = EX_XL_VALIGN_CENTER
        .Interior.Color = EX_C_WHITE
    End With
    totalWidth = 110#   ' B:F = 5 × 22

    For i = 1 To nLines
        kv = lines(i)
        label = CStr(kv(0))
        value = CStr(kv(1))
        r = i + 2
        If Len(label) = 0 And Len(value) = 0 Then
            ' 空行：留作分组呼吸空间
            ws.Rows(r).RowHeight = 8#
        ElseIf Len(value) = 0 Then
            ' 小节标题：浅黛青整行底 + 深黛青加粗，作为信息层级锚点
            ws.Cells(r, 1).Value = label
            Set rowRng = ws.Range(ws.Cells(r, 1), ws.Cells(r, 6))
            rowRng.Interior.Color = EX_C_PRIMARY_SOFT
            With rowRng.Borders(8)   ' xlEdgeTop
                .LineStyle = EX_XL_CONTINUOUS
                .Weight = EX_XL_THIN
                .Color = EX_C_BORDER_STRONG
            End With
            With rowRng.Borders(9)   ' xlEdgeBottom
                .LineStyle = EX_XL_CONTINUOUS
                .Weight = EX_XL_THIN
                .Color = EX_C_PRIMARY
            End With
            With ws.Cells(r, 1)
                .Font.Name = EX_FONT
                .Font.Size = 10
                .Font.Bold = True
                .Font.Italic = False
                .Font.Color = EX_C_PRIMARY
                .HorizontalAlignment = EX_XL_LEFT
                .VerticalAlignment = EX_XL_VALIGN_CENTER
                .WrapText = True
            End With
            h = EX_WrappedHeight(label, 24#, 24#)
            ws.Rows(r).RowHeight = h
        Else
            ' 普通条目：A 列冷灰标签底 + 深色加粗；B:F 合并成白色值区、自动换行
            ws.Cells(r, 1).Value = label
            If Left$(value, 1) = "'" Then
                ' Excel/WPS treat a leading apostrophe as the text-prefix marker; double it to preserve the literal.
                ws.Cells(r, 2).NumberFormat = "@"
                ws.Cells(r, 2).Value = "'" & value
            Else
                ws.Cells(r, 2).Value = value
            End If
            Set valRng = ws.Range(ws.Cells(r, 2), ws.Cells(r, 6))
            valRng.MergeCells = True
            Set rowRng = ws.Range(ws.Cells(r, 1), ws.Cells(r, 6))
            With rowRng.Borders
                .LineStyle = EX_XL_CONTINUOUS
                .Weight = EX_XL_THIN
                .Color = EX_C_BORDER
            End With
            With ws.Cells(r, 1)
                .Interior.Color = EX_C_SEP
                .Font.Name = EX_FONT
                .Font.Size = 10
                .Font.Bold = True
                .Font.Italic = False
                .Font.Color = EX_C_TEXT
                .HorizontalAlignment = EX_XL_LEFT
                .VerticalAlignment = EX_XL_VALIGN_CENTER
                .WrapText = True
            End With
            With valRng
                .Interior.Color = EX_C_WHITE
                .Font.Name = EX_FONT
                .Font.Size = 10
                .Font.Bold = False
                .Font.Italic = False
                .Font.Color = EX_C_TEXT
                .HorizontalAlignment = EX_XL_LEFT
                .VerticalAlignment = EX_XL_VALIGN_CENTER
                .WrapText = True
            End With
            needH = EX_WrappedHeight(value, totalWidth, 21#)
            h = EX_WrappedHeight(label, 24#, 21#)
            If h > needH Then needH = h
            ws.Rows(r).RowHeight = needH
        End If
    Next i
    If nLines > 0 Then
        ws.Range(ws.Cells(3, 1), ws.Cells(2 + nLines, 6)).BorderAround LineStyle:=EX_XL_CONTINUOUS, Weight:=EX_XL_MEDIUM, Color:=EX_C_BORDER_STRONG
    End If
    EX_FreezeAt ws, "A3"
End Sub
