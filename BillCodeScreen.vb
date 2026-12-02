' Decides, before anything is written, which incoming bill rows to skip.
'
' Two different tests, because TenantA monitoring bills put one bill code on several store
' rows and repair/installation bills never do:
'   already-processed  the code is already in the tracker (the rows BEFORE this import)
'   repeat-in-file     the code appears on more than one incoming row, and the caller said
'                      repeats are not allowed for this bill type
' The old check ran after the rows were written and counted the whole column, new rows
' included, so every monitoring row after the first looked like a duplicate of its siblings.
'
' Knows nothing about bill types: the caller decides allowRepeatsInFile. Pure over arrays,
' so the core harness can test it without a tracker.
'
' Every row of a repeated code is flagged, not just the later ones: the tool cannot tell
' which copy is right, so a person decides.
Public Function ClassifyBillCodes(ByVal existingCodes As Variant, ByVal incomingCodes As Variant, _
                                  ByVal allowRepeatsInFile As Boolean) As Variant
    Dim existing As Object
    Dim counts As Object
    Dim result() As Variant
    Dim i As Long
    Dim k As String

    If Not IsArray(incomingCodes) Then ClassifyBillCodes = Array(): Exit Function
    If UBound(incomingCodes) < LBound(incomingCodes) Then ClassifyBillCodes = Array(): Exit Function

    Set existing = CreateObject("Scripting.Dictionary")
    existing.CompareMode = vbTextCompare
    If IsArray(existingCodes) Then
        For i = LBound(existingCodes) To UBound(existingCodes)
            k = BcsKey(existingCodes(i))
            If Len(k) > 0 Then existing(k) = True
        Next i
    End If

    Set counts = CreateObject("Scripting.Dictionary")
    counts.CompareMode = vbTextCompare
    For i = LBound(incomingCodes) To UBound(incomingCodes)
        k = BcsKey(incomingCodes(i))
        If Len(k) > 0 Then counts(k) = counts(k) + 1
    Next i

    ReDim result(LBound(incomingCodes) To UBound(incomingCodes))
    For i = LBound(incomingCodes) To UBound(incomingCodes)
        k = BcsKey(incomingCodes(i))
        If Len(k) = 0 Then
            result(i) = ""
        ElseIf existing.Exists(k) Then
            result(i) = "already-processed"
        ElseIf Not allowRepeatsInFile And counts(k) > 1 Then
            result(i) = "repeat-in-file"
        Else
            result(i) = ""
        End If
    Next i

    ClassifyBillCodes = result
End Function

' One column of a sheet as a 0-based 1-D array. Range.Value returns a bare value, not an array,
' for a single cell, which is the case this exists to absorb.
Public Function BillCodeColumnValues(ByVal ws As Worksheet, ByVal col As Long, _
                                     ByVal firstRow As Long, ByVal lastRow As Long) As Variant
    Dim raw As Variant
    Dim result() As Variant
    Dim i As Long

    If lastRow < firstRow Then BillCodeColumnValues = Array(): Exit Function

    raw = ws.Range(ws.Cells(firstRow, col), ws.Cells(lastRow, col)).Value
    ReDim result(0 To lastRow - firstRow)
    If IsArray(raw) Then
        For i = 0 To lastRow - firstRow
            result(i) = raw(i + 1, 1)
        Next i
    Else
        result(0) = raw
    End If
    BillCodeColumnValues = result
End Function

Private Function BcsKey(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    BcsKey = Trim$(CStr(v))
End Function

' Makes every row of one bill code spell it the same way, so a leading zero lost on a few rows of a
' monitoring bill does not split it into two codes. Codes made only of digits are grouped by their
' value (zeros dropped); within a group the spelling on the most rows wins. A tie, a code that is
' not all digits, and a blank leave the rows as they are: with no majority the tool cannot tell
' which spelling is right, and ClassifyBillCodes keeps them as separate codes for a person to see.
' Monitoring bills only. Repair and installation bills never share a code across rows.
' Returns an array with the same bounds as codes, holding the text each row should carry.
Public Function MajorityBillCodes(ByVal codes As Variant) As Variant
    Dim result() As Variant
    Dim spellings As Object
    Dim i As Long
    Dim k As String, g As String
    Dim best As Long, bestCount As Long, ties As Long
    Dim winner As String
    Dim sp As Variant

    If Not IsArray(codes) Then MajorityBillCodes = Array(): Exit Function
    If UBound(codes) < LBound(codes) Then MajorityBillCodes = Array(): Exit Function

    Set spellings = CreateObject("Scripting.Dictionary")
    For i = LBound(codes) To UBound(codes)
        k = BcsKey(codes(i))
        g = BcsGroup(k)
        If Len(g) > 0 Then
            If Not spellings.Exists(g) Then Set spellings(g) = CreateObject("Scripting.Dictionary")
            spellings(g)(k) = spellings(g)(k) + 1
        End If
    Next i

    ReDim result(LBound(codes) To UBound(codes))
    For i = LBound(codes) To UBound(codes)
        k = BcsKey(codes(i))
        result(i) = k
        g = BcsGroup(k)
        If Len(g) > 0 Then
            If spellings(g).Count > 1 Then
                bestCount = 0: ties = 0: winner = k
                For Each sp In spellings(g).Keys
                    If spellings(g)(sp) > bestCount Then
                        bestCount = spellings(g)(sp): ties = 1: winner = CStr(sp)
                    ElseIf spellings(g)(sp) = bestCount Then
                        ties = ties + 1
                    End If
                Next sp
                If ties = 1 Then result(i) = winner
            End If
        End If
    Next i

    MajorityBillCodes = result
End Function

' Writes MajorityBillCodes back to one column of a sheet, as text, only into the cells whose spelling
' changes, and returns how many that was. Cell by cell, so it is safe under an AutoFilter. The caller
' passes a sheet it may change (the monitoring source file, which is closed without saving).
Public Function ApplyMajorityBillCodes(ByVal ws As Worksheet, ByVal col As Long, _
                                       ByVal firstRow As Long, ByVal lastRow As Long) As Long
    Dim before As Variant, after As Variant
    Dim i As Long

    If lastRow < firstRow Then Exit Function
    before = BillCodeColumnValues(ws, col, firstRow, lastRow)
    after = MajorityBillCodes(before)
    For i = LBound(after) To UBound(after)
        If after(i) <> BcsKey(before(i)) Then
            ws.Cells(firstRow + i, col).NumberFormat = "@"
            ws.Cells(firstRow + i, col).Value = after(i)
            ApplyMajorityBillCodes = ApplyMajorityBillCodes + 1
        End If
    Next i
End Function

' The value of an all-digit code with its leading zeros dropped, or "" when the code is not all digits,
' is blank, or is nothing but zeros.
Private Function BcsGroup(ByVal k As String) As String
    If Len(k) = 0 Then Exit Function
    If k Like "*[!0-9]*" Then Exit Function
    Do While Left$(k, 1) = "0"
        k = Mid$(k, 2)
    Loop
    BcsGroup = k
End Function
