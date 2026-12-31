Attribute VB_Name = "modPERM"
Function PERM(ParamArray array1_array2_r() As Variant) As Variant
    Dim numArr As Long
    Dim rVal As Variant, rr As Long
    Dim lists() As Variant
    Dim curList() As Variant
    Dim cnt As Long, i As Long
    Dim v As Variant
    Dim c() As Long
    Dim totalComb As Double, factR As Double, totalPerm As Double
    Dim outPos As Long
    Dim res() As Variant
    Dim minC As Long, maxC As Long
    Dim totalItems As Long
    Dim picked() As String
    Dim used() As Boolean
    Dim buf() As String

    numArr = UBound(array1_array2_r)
    If numArr < 1 Then
        PERM = CVErr(xlErrValue)
        Exit Function
    End If

    rVal = array1_array2_r(numArr)
    If IsObject(rVal) Then
        If rVal.Cells.Count <> 1 Then
            PERM = CVErr(xlErrValue)
            Exit Function
        End If
        rVal = rVal.Cells(1, 1).Value
    ElseIf IsArray(rVal) Then
        If UBound(rVal, 1) - LBound(rVal, 1) + 1 <> 1 Or UBound(rVal, 2) - LBound(rVal, 2) + 1 <> 1 Then
            PERM = CVErr(xlErrValue)
            Exit Function
        End If
        rVal = rVal(LBound(rVal, 1), LBound(rVal, 2))
    End If

    If IsError(rVal) Then PERM = rVal: Exit Function
    If IsEmpty(rVal) Or VarType(rVal) = vbString Or VarType(rVal) = vbBoolean Then
        PERM = CVErr(xlErrValue)
        Exit Function
    End If
    If Not IsNumeric(rVal) Then
        PERM = CVErr(xlErrValue)
        Exit Function
    End If
    If rVal <> Int(rVal) Or rVal < 1 Then
        PERM = CVErr(xlErrNum)
        Exit Function
    End If
    rr = CLng(rVal)

    ReDim lists(1 To numArr)
    totalItems = 0
    For i = 0 To numArr - 1
        ReDim curList(1 To 100)
        cnt = 0
        If IsObject(array1_array2_r(i)) Or IsArray(array1_array2_r(i)) Then
            For Each v In array1_array2_r(i)
                If IsError(v) Then PERM = v: Exit Function
                If Not IsEmpty(v) Then
                    If CStr(v) <> "" Then
                        cnt = cnt + 1
                        If cnt > UBound(curList) Then ReDim Preserve curList(1 To cnt + 100)
                        curList(cnt) = CStr(v)
                    End If
                End If
            Next v
        Else
            If IsError(array1_array2_r(i)) Then PERM = array1_array2_r(i): Exit Function
            If Not IsEmpty(array1_array2_r(i)) Then
                If CStr(array1_array2_r(i)) <> "" Then
                    cnt = 1
                    curList(1) = CStr(array1_array2_r(i))
                End If
            End If
        End If
        If cnt = 0 Then
            PERM = CVErr(xlErrNum)
            Exit Function
        End If
        ReDim Preserve curList(1 To cnt)
        lists(i + 1) = curList
        totalItems = totalItems + cnt
    Next i

    If rr > totalItems Then
        PERM = CVErr(xlErrNum)
        Exit Function
    End If

    If numArr = 1 Then
        minC = rr
        maxC = rr
    ElseIf rr <= numArr Then
        minC = 0
        maxC = 1
    Else
        minC = 1
        maxC = rr
    End If

    ' Check r! does not exceed Excel row limit
    factR = 1
    For i = 2 To rr
        factR = factR * i
        If factR > 1048576 Then
            PERM = CVErr(xlErrNum)
            Exit Function
        End If
    Next i

    ReDim c(1 To numArr)
    totalComb = 0
    PermCountAlloc lists, numArr, 1, rr, minC, maxC, c, totalComb, factR
    totalPerm = totalComb * factR
    If totalPerm <= 0 Or totalPerm > 1048576 Then
        PERM = CVErr(xlErrNum)
        Exit Function
    End If

    ReDim res(1 To CLng(totalPerm), 1 To 1)
    ReDim picked(1 To rr)
    ReDim used(1 To rr)
    ReDim buf(1 To rr)
    outPos = 0
    PermFillAlloc lists, numArr, 1, rr, minC, maxC, c, picked, 0, rr, used, buf, res, outPos

    PERM = res
End Function

Private Function PermNCR(ByVal n As Long, ByVal r As Long) As Double
    Dim i As Long
    Dim res As Double
    If r < 0 Or r > n Then
        PermNCR = 0
        Exit Function
    End If
    If r = 0 Or r = n Then
        PermNCR = 1
        Exit Function
    End If
    If r > n - r Then r = n - r
    res = 1
    For i = 1 To r
        res = res * (n - r + i) / i
    Next i
    PermNCR = res
End Function

Private Sub PermCountAlloc(ByRef lists() As Variant, ByVal numArr As Long, ByVal idx As Long, _
                           ByVal remR As Long, ByVal minC As Long, ByVal maxC As Long, _
                           ByRef c() As Long, ByRef totalComb As Double, ByVal factR As Double)
    Dim hi As Long, lo As Long, take As Long, i As Long
    Dim prod As Double

    If totalComb * factR > 1048576 Then Exit Sub

    If idx > numArr Then
        If remR = 0 Then
            prod = 1
            For i = 1 To numArr
                prod = prod * PermNCR(UBound(lists(i)), c(i))
            Next i
            totalComb = totalComb + prod
        End If
        Exit Sub
    End If

    lo = minC
    hi = UBound(lists(idx))
    If hi > maxC Then hi = maxC
    If hi > remR Then hi = remR

    For take = lo To hi
        c(idx) = take
        PermCountAlloc lists, numArr, idx + 1, remR - take, minC, maxC, c, totalComb, factR
        If totalComb * factR > 1048576 Then Exit Sub
    Next take
End Sub

Private Sub PermFillAlloc(ByRef lists() As Variant, ByVal numArr As Long, ByVal idx As Long, _
                          ByVal remR As Long, ByVal minC As Long, ByVal maxC As Long, _
                          ByRef c() As Long, ByRef picked() As String, ByVal depth As Long, _
                          ByVal rr As Long, ByRef used() As Boolean, ByRef buf() As String, _
                          ByRef res() As Variant, ByRef outPos As Long)
    Dim hi As Long, lo As Long, take As Long

    If idx > numArr Then
        If remR = 0 Then
            PermAcrossArrays lists, numArr, c, 1, picked, 0, rr, used, buf, res, outPos
        End If
        Exit Sub
    End If

    lo = minC
    hi = UBound(lists(idx))
    If hi > maxC Then hi = maxC
    If hi > remR Then hi = remR

    For take = lo To hi
        c(idx) = take
        PermFillAlloc lists, numArr, idx + 1, remR - take, minC, maxC, c, picked, depth, rr, used, buf, res, outPos
    Next take
End Sub

Private Sub PermAcrossArrays(ByRef lists() As Variant, ByVal numArr As Long, ByRef c() As Long, _
                             ByVal arrIdx As Long, ByRef picked() As String, ByVal depth As Long, _
                             ByVal rr As Long, ByRef used() As Boolean, ByRef buf() As String, _
                             ByRef res() As Variant, ByRef outPos As Long)
    If arrIdx > numArr Then
        PermEmit picked, rr, 1, used, buf, res, outPos
        Exit Sub
    End If

    If c(arrIdx) = 0 Then
        PermAcrossArrays lists, numArr, c, arrIdx + 1, picked, depth, rr, used, buf, res, outPos
    Else
        PermPickSingle lists, numArr, c, arrIdx, 1, c(arrIdx), picked, depth, rr, used, buf, res, outPos
    End If
End Sub

Private Sub PermPickSingle(ByRef lists() As Variant, ByVal numArr As Long, ByRef c() As Long, _
                           ByVal arrIdx As Long, ByVal startPos As Long, ByVal need As Long, _
                           ByRef picked() As String, ByVal depth As Long, ByVal rr As Long, _
                           ByRef used() As Boolean, ByRef buf() As String, _
                           ByRef res() As Variant, ByRef outPos As Long)
    Dim i As Long, n As Long

    If need = 0 Then
        PermAcrossArrays lists, numArr, c, arrIdx + 1, picked, depth, rr, used, buf, res, outPos
        Exit Sub
    End If

    n = UBound(lists(arrIdx))
    For i = startPos To n - need + 1
        picked(depth + 1) = lists(arrIdx)(i)
        PermPickSingle lists, numArr, c, arrIdx, i + 1, need - 1, picked, depth + 1, rr, used, buf, res, outPos
    Next i
End Sub

Private Sub PermEmit(ByRef picked() As String, ByVal rr As Long, ByVal pos As Long, _
                     ByRef used() As Boolean, ByRef buf() As String, _
                     ByRef res() As Variant, ByRef outPos As Long)
    Dim i As Long
    Dim s As String

    If pos > rr Then
        s = buf(1)
        For i = 2 To rr
            s = s & "-" & buf(i)
        Next i
        outPos = outPos + 1
        res(outPos, 1) = s
        Exit Sub
    End If

    For i = 1 To rr
        If Not used(i) Then
            used(i) = True
            buf(pos) = picked(i)
            PermEmit picked, rr, pos + 1, used, buf, res, outPos
            used(i) = False
        End If
    Next i
End Sub

Sub RegisterPERM()
    Dim desc As String
    Dim argDesc(1 To 1) As String

    desc = "Returns permutations of r items (nPr style, order matters), joined by '-', one per row. Single array permutes within itself; multiple arrays permute across arrays."
    argDesc(1) = "array1, array2, ... then r (number of items per permutation)."

    Application.MacroOptions _
        Macro:="PERM", _
        Description:=desc, _
        Category:=14, _
        ArgumentDescriptions:=argDesc
End Sub
