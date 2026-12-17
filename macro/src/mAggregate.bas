Option Explicit

' wire2mbom · 相同物料聚合（对应 Python core/aggregate.py）
' 按配置键聚合，数量=根数，回路号/源表行号保序去重后用「、」连接；不改动 43 列主表行。

Private mAG_Order As Object

Public Function AG_Aggregate(ByVal rows As Collection, Optional ByVal rulesObj As Object = Nothing) As Collection
    Dim out As Collection
    Dim keys As Variant, acfg As Object, orderArr As Variant
    Dim buckets As Object, row As Object, b As Object
    Dim k As String, keyName As String
    Dim i As Long, skip As Boolean
    Dim circuits As Collection, srcs As Collection
    Dim codeTxt As String, srcVal As Variant
    Dim bucketKey As Variant
    Dim fresh As Object, kk As Variant, keyText As String, circuitText As String, srcText As String

    Set out = New Collection
    If rulesObj Is Nothing Then Set rulesObj = CFG_RulesObject()
    If rows Is Nothing Then Set AG_Aggregate = out: Exit Function

    Set acfg = AG_DictOrEmpty(rulesObj, "aggregation")
    keys = Empty
    If acfg.Exists("keys") Then keys = acfg("keys")
    If Not IsArray(keys) Then keys = Empty
    If IsArray(keys) Then
        If ArrIsEmpty(keys) Then keys = Empty
    End If
    If Not IsArray(keys) Then keys = Array("材料名称", "规格", "颜色", "下料长度_绞合后", "端子1", "端子2")

    ' 材料顺序表（排序回调 AG_SortKey 读取）
    Set mAG_Order = NewDict()
    If rulesObj.Exists("material_order") Then
        orderArr = rulesObj("material_order")
        If IsArray(orderArr) Then
            For i = LBound(orderArr) To UBound(orderArr)
                mAG_Order(CStr(orderArr(i))) = CLng(i - LBound(orderArr))
            Next i
        End If
    End If

    Set buckets = NewDict()
    For Each row In rows
        skip = False
        If row.Exists("_dup") Then
            If Truthy(row("_dup")) Then skip = True
        End If
        If Not skip Then
            k = AG_TupleKey(row, keys)
            If Not buckets.Exists(k) Then
                Set b = NewDict()
                For i = LBound(keys) To UBound(keys)
                    keyName = CStr(keys(i))
                    b(keyName) = AG_RowStr(row, keyName, "-")
                Next i
                b("数量") = CLng(0)
                b("单位") = AG_RowStr(row, "单位", "mm")
                Set circuits = New Collection
                Set b("回路号") = circuits
                Set srcs = New Collection
                Set b("源表行号") = srcs
                b("看板号2") = AG_RowStr(row, "看板号2", "-")
                b("看板号1") = AG_RowStr(row, "看板号1", "-")
                buckets.Add k, b
            Else
                Set b = buckets(k)
            End If
            b("数量") = CLng(b("数量")) + 1
            codeTxt = AG_RowStr(row, "图纸号", "-")
            Set circuits = b("回路号")
            If Not AG_ColHas(circuits, codeTxt) Then circuits.Add codeTxt
            srcVal = Empty
            If row.Exists("_src") Then srcVal = row("_src")
            Set srcs = b("源表行号")
            If Not AG_ColHas(srcs, srcVal) Then srcs.Add srcVal
        End If
    Next row

    ' 收尾：连接集合成文本（buckets 保持首次出现顺序）
    For Each bucketKey In buckets.Keys
        Set b = buckets(CStr(bucketKey))
        Set circuits = b("回路号")
        Set srcs = b("源表行号")
        circuitText = AG_JoinText(circuits)
        srcText = AG_JoinText(srcs)
        ' 新建结果字典：避免 Scripting.Dictionary 把已存对象项改写成字符串时的不兼容。
        Set fresh = NewDict()
        For Each kk In b.Keys
            keyText = CStr(kk)
            If keyText = "回路号" Then
                fresh(keyText) = circuitText
            ElseIf keyText = "源表行号" Then
                fresh(keyText) = srcText
            Else
                fresh(keyText) = b(keyText)
            End If
        Next kk
        out.Add fresh
    Next bucketKey

    ' 稳定排序：材料顺序(默认99) -> 规格 -> 颜色（VBA 二进制串比较）
    Set out = AG_StableSort(out)
    Set AG_Aggregate = out
End Function

' 聚合行排序键 (材料顺序, 规格, 颜色)；模块内稳定排序直接调用，也保留为 Public 便于复用。
Public Function AG_SortKey(ByVal row As Object) As Variant
    Dim idx As Long, mat As String, spec As String, color As String
    If mAG_Order Is Nothing Then AG_InitDefaultOrder
    idx = 99
    mat = AG_RowStr(row, "材料名称", "")
    If mAG_Order.Exists(mat) Then idx = CLng(mAG_Order(mat))
    spec = AG_RowStr(row, "规格", "")
    color = AG_RowStr(row, "颜色", "")
    AG_SortKey = Array(idx, spec, color)
End Function

' 模块内稳定归并排序（不依赖 Application.Run，WPS/Excel 均可用）。
' 键为 AG_SortKey 返回的 (材料顺序, 规格, 颜色)，用 CmpVariant 做 Python 元组式比较。
Private Function AG_StableSort(ByVal col As Collection) As Collection
    Dim arr() As Variant, keys() As Variant
    Dim tmpArr() As Variant, tmpKeys() As Variant
    Dim n As Long, i As Long, width As Long, left As Long, mid As Long, right As Long
    Dim a As Long, b As Long, kk As Long
    n = col.Count
    If n <= 1 Then Set AG_StableSort = col: Exit Function
    ReDim arr(0 To n - 1): ReDim keys(0 To n - 1)
    For i = 0 To n - 1
        Set arr(i) = col(i + 1)
        keys(i) = AG_SortKey(arr(i))
    Next i
    ReDim tmpArr(0 To n - 1): ReDim tmpKeys(0 To n - 1)
    width = 1
    Do While width < n
        left = 0
        Do While left < n
            mid = left + width
            If mid > n Then mid = n
            right = left + 2 * width
            If right > n Then right = n
            a = left: b = mid: kk = left
            Do While a < mid And b < right
                If CmpVariant(keys(a), keys(b)) <= 0 Then
                    Set tmpArr(kk) = arr(a): tmpKeys(kk) = keys(a): a = a + 1
                Else
                    Set tmpArr(kk) = arr(b): tmpKeys(kk) = keys(b): b = b + 1
                End If
                kk = kk + 1
            Loop
            Do While a < mid
                Set tmpArr(kk) = arr(a): tmpKeys(kk) = keys(a): a = a + 1: kk = kk + 1
            Loop
            Do While b < right
                Set tmpArr(kk) = arr(b): tmpKeys(kk) = keys(b): b = b + 1: kk = kk + 1
            Loop
            left = left + 2 * width
        Loop
        For i = 0 To n - 1
            Set arr(i) = tmpArr(i): keys(i) = tmpKeys(i)
        Next i
        width = width * 2
    Loop
    Set AG_StableSort = New Collection
    For i = 0 To n - 1
        AG_StableSort.Add arr(i)
    Next i
End Function

Private Sub AG_InitDefaultOrder()
    Dim rules As Object, orderArr As Variant, i As Long
    Set rules = CFG_RulesObject()
    Set mAG_Order = NewDict()
    If rules.Exists("material_order") Then
        orderArr = rules("material_order")
        If IsArray(orderArr) Then
            For i = LBound(orderArr) To UBound(orderArr)
                mAG_Order(CStr(orderArr(i))) = CLng(i - LBound(orderArr))
            Next i
        End If
    End If
End Sub

' 聚合键：由字符串元组生成的唯一规范串（长度前缀，值里含分隔符也不会撞）。
Private Function AG_TupleKey(ByVal row As Object, ByRef keys As Variant) As String
    Dim s As String, i As Long, kn As String, kv As String
    s = ""
    For i = LBound(keys) To UBound(keys)
        kn = CStr(keys(i))
        kv = AG_RowStr(row, kn, "-")
        s = s & "S" & CStr(Len(kv)) & ":" & kv
    Next i
    AG_TupleKey = s
End Function

Private Function AG_ColHas(ByVal col As Collection, ByVal value As Variant) As Boolean
    Dim x As Variant
    For Each x In col
        If CmpVariant(x, value) = 0 Then AG_ColHas = True: Exit Function
    Next x
End Function

Private Function AG_JoinText(ByVal col As Collection) As String
    Dim x As Variant, s As String
    s = ""
    For Each x In col
        If Len(s) > 0 Then s = s & "、"
        s = s & CStr(x)
    Next x
    AG_JoinText = s
End Function

Private Function AG_DictOrEmpty(ByVal parent As Object, ByVal key As String) As Object
    If parent Is Nothing Then Set AG_DictOrEmpty = NewDict(): Exit Function
    If Not parent.Exists(key) Then Set AG_DictOrEmpty = NewDict(): Exit Function
    If IsObject(parent(key)) Then
        If TypeName(parent(key)) = "Dictionary" Then Set AG_DictOrEmpty = parent(key): Exit Function
    End If
    Set AG_DictOrEmpty = NewDict()
End Function

Private Function AG_RowStr(ByVal row As Object, ByVal key As String, ByVal def As String) As String
    If row Is Nothing Then AG_RowStr = def: Exit Function
    If Not row.Exists(key) Then AG_RowStr = def: Exit Function
    If IsObject(row(key)) Then AG_RowStr = def: Exit Function
    If IsEmpty(row(key)) Or IsNull(row(key)) Then AG_RowStr = "" Else AG_RowStr = CStr(row(key))
End Function
