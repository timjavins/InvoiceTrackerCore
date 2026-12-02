' Backfills the tracker's requisition number for rows that do not have one yet.
'
' This is the inbound half of the REQ# round-trip (see ADR-0001): MakeFlatFile stamps the
' submitted invoice # into Coupa's "Supplier Part Number" when raising a requisition, Coupa
' assigns the REQ #, and this reads it back on the next export. It therefore only resolves
' requisitions that originated from a flat file this system generated.
'
' Rows whose requisition column already holds a number are left alone; so are markers like
' "WARRANTY" or "DUPLICATE", which are not requisition numbers but must not be overwritten
' either -- only genuinely empty cells are filled.
'
' The join column on the Coupa Reqs sheet is resolved BY HEADER NAME. TenantA hardcoded
' column H, which only worked by luck: ProcessRequisitionDataFile pins Req #, Status,
' PO Number, Current Approver, Time with Current Approver and Copied From to fixed columns
' and appends everything else in export order, so "Supplier Part Number" has no guaranteed
' position.

' Which tracker column holds the value that joins a row to its Coupa requisition.
'
' TenantA and TenantB join on the submitted invoice # -- a number the supplier gave them. A tracker
' that raises requisitions BEFORE any supplier document exists has no such number and mints its own
' key instead, which is not an invoice number of either kind (see ADR-0001 on why conflating the
' two identities is a bug waiting to happen).
'
' So: prefer an explicit req-join-key, fall back to submitted-invoice-number. The fallback keeps
' every existing tenant working without touching its TenantConfig.
Public Function ReqJoinKeyColumn() As String
    Dim col As String

    ' On Error Resume Next below is there to absorb one specific case: a tenant that has not
    ' declared "req-join-key" in its TenantConfig, which is the expected, common state for a
    ' tenant that hasn't opted in yet. But it necessarily absorbs more than that -- it will just
    ' as silently swallow a genuine bug inside that tenant's TenantColLetter. There is no
    ' discriminator available to narrow on: every tenant's TenantColLetter raises the same
    ' Err.Raise 5 for an unknown concept (see TenantConfig.vb in each variant repo), and error 5
    ' from a real defect is not distinguishable from error 5 for "concept not declared". Adding
    ' one (e.g. matching on Err.Source or Err.Description text) would be guessing at an implicit
    ' contract those functions never promised to keep, for no proven gain, and it would risk the
    ' two live workbooks (TenantA, TenantB) this fallback exists to protect. So this breadth is
    ' accepted deliberately, not missed: a broken req-join-key case in a tenant's config degrades
    ' quietly to the submitted-invoice-number fallback below instead of failing loudly.
    On Error Resume Next
    col = TenantColLetter("req-join-key")
    On Error GoTo 0
    Err.Clear   ' GoTo 0 disables the handler but leaves Err.Number populated from the attempt
                ' above; clear it explicitly so a future insertion between here and the return
                ' cannot mistake that stale error for one of its own.

    If Len(col) = 0 Then col = TenantColLetter("submitted-invoice-number")

    ReqJoinKeyColumn = col
End Function

' manageProtection defaults to True so the sub works from a caller that left the sheet
' protected (UpdateCoupaData does). The two sibling Refresh paths differ, for real reasons:
' TenantB's Refresh brackets its whole sequence in its own UnprotectSheet/ProtectSheet window
' (Refresh.vb:21,56) and passes False so this sub does not redundantly re-toggle inside it.
' TenantA's Refresh does not unprotect around the sequence at all -- its sheets are
' genuinely protected, and it defines a TenantSheetPassword -- so it passes True and relies
' on this sub to manage protection itself.
Public Sub LookupReqs(Optional ByVal announce As Boolean = True, _
                      Optional ByVal manageProtection As Boolean = True)
    Dim wsTracker As Worksheet
    Dim wsCoupaReqs As Worksheet

    On Error Resume Next
    Set wsTracker = ThisWorkbook.Sheets(TenantSheetName("tracker"))
    Set wsCoupaReqs = ThisWorkbook.Sheets(TenantSheetName("coupa-reqs"))
    On Error GoTo 0

    If wsTracker Is Nothing Or wsCoupaReqs Is Nothing Then
        MsgBox "Required sheets are missing: '" & TenantSheetName("tracker") & "' and '" & _
               TenantSheetName("coupa-reqs") & "'.", vbCritical
        Exit Sub
    End If

    ' Where the submitted invoice # lives on each sheet.
    Dim colTrackerInvoice As String, colTrackerReq As String
    colTrackerInvoice = ReqJoinKeyColumn()
    colTrackerReq = TenantColLetter("requisition-number")

    Dim reqsHeaders As Object
    Set reqsHeaders = GetHeaderColumnIndexes(wsCoupaReqs, 1, _
                          Array("Req #", "Supplier Part Number", "Supplier"))

    If reqsHeaders Is Nothing Then GoTo MissingHeaders
    If Not reqsHeaders.Exists("Req #") Then GoTo MissingHeaders
    If Not reqsHeaders.Exists("Supplier Part Number") Then GoTo MissingHeaders

    Dim colReqNum As Long, colPartNum As Long
    colReqNum = reqsHeaders("Req #")
    colPartNum = reqsHeaders("Supplier Part Number")

    ' A tenant with a credit BU raises TWO requisitions for one key: the credit BU's lines go on their
    ' own requisition against the credit supplier site, everything else on the main one, and Coupa
    ' stamps both with the same Supplier Part Number. Keeping "the first req seen" then picks one
    ' arbitrarily, and it was usually the credit req (measured 2026-12-01: 4 bills, about 1,100 rows
    ' on the wrong req). So when the tenant declares a credit BU and the export has a Supplier column,
    ' each req is classed credit or normal by its supplier site, and a row only joins a req of its own
    ' class. A row with no req of its class stays blank rather than borrowing the other one: a blank
    ' is visible, a wrong req is not.
    Dim creditAware As Boolean, colSupplier As Long, colTrackerBU As String
    If Len(Trim$(TenantCreditBusinessUnit())) > 0 And reqsHeaders.Exists("Supplier") Then
        creditAware = True
        colSupplier = reqsHeaders("Supplier")
        colTrackerBU = TenantColLetter("business-unit")
    End If

    ' UsedRange's extent comes from content, not visibility. End(xlUp) walks visible cells only, so
    ' with the operator's AutoFilter on it would stop above a filtered-out trailing row and never
    ' fill it. Same trap, same remedy as NormalizeIdentifierColumns.vb.
    Dim lastRow As Long, lastRowReqs As Long
    lastRow = wsTracker.UsedRange.Row + wsTracker.UsedRange.Rows.Count - 1
    lastRowReqs = wsCoupaReqs.UsedRange.Row + wsCoupaReqs.UsedRange.Rows.Count - 1

    If lastRow < 2 Or lastRowReqs < 2 Then Exit Sub

    If manageProtection Then
        wsTracker.Activate
        UnprotectSheet
    End If

    ' Read both sides into memory; write back only the cells that get filled (see below).
    Dim coupaReqNums As Variant, coupaPartNums As Variant
    coupaReqNums = wsCoupaReqs.Range(wsCoupaReqs.Cells(2, colReqNum), _
                                     wsCoupaReqs.Cells(lastRowReqs, colReqNum)).Value
    coupaPartNums = wsCoupaReqs.Range(wsCoupaReqs.Cells(2, colPartNum), _
                                      wsCoupaReqs.Cells(lastRowReqs, colPartNum)).Value

    Dim trackerReqNums As Variant, trackerInvoices As Variant
    trackerReqNums = wsTracker.Range(colTrackerReq & "2:" & colTrackerReq & lastRow).Value
    trackerInvoices = wsTracker.Range(colTrackerInvoice & "2:" & colTrackerInvoice & lastRow).Value

    Dim coupaSuppliers As Variant, trackerBUs As Variant
    If creditAware Then
        coupaSuppliers = wsCoupaReqs.Range(wsCoupaReqs.Cells(2, colSupplier), _
                                           wsCoupaReqs.Cells(lastRowReqs, colSupplier)).Value
        trackerBUs = wsTracker.Range(colTrackerBU & "2:" & colTrackerBU & lastRow).Value
    End If

    ' Map submitted invoice # + class -> REQ #, keeping the first requisition seen for each. Without a
    ' credit BU every key has the same class, so this is one req per invoice # as before.
    Dim reqLookup As Object
    Set reqLookup = CreateObject("Scripting.Dictionary")
    reqLookup.CompareMode = 1   ' vbTextCompare

    Dim i As Long
    Dim partNum As String, isCredit As Boolean
    For i = 1 To UBound(coupaPartNums, 1)
        partNum = Trim$(CStr(coupaPartNums(i, 1)))
        If Len(partNum) > 0 Then
            isCredit = False
            If creditAware Then isCredit = ReqSiteIsCredit(coupaSuppliers(i, 1))
            If Not reqLookup.Exists(ReqLookupKey(partNum, isCredit)) Then
                reqLookup.Add ReqLookupKey(partNum, isCredit), coupaReqNums(i, 1)
            End If
        End If
    Next i

    Dim foundCount As Long
    Dim invoiceNum As String, lookupKey As String, stripped As String
    Dim filled() As Boolean
    ReDim filled(1 To UBound(trackerReqNums, 1))
    For i = 1 To UBound(trackerReqNums, 1)
        If IsBlankRequisition(trackerReqNums(i, 1)) Then
            invoiceNum = Trim$(CStr(trackerInvoices(i, 1)))
            If Len(invoiceNum) > 0 Then
                isCredit = False
                If creditAware Then isCredit = IsCreditBusinessUnit(trackerBUs(i, 1))
                lookupKey = ReqLookupKey(invoiceNum, isCredit)
                ' Exact match first. Only a miss on a value with a leading zero retries without the
                ' zeros: a Supplier Part Number written as a number loses them in Coupa, so the Coupa
                ' side holds "906964326" where the tracker holds "0906964326". The tracker side is
                ' stripped, never the Coupa side. A value with no leading zero never retries.
                If Not reqLookup.Exists(lookupKey) And Left$(invoiceNum, 1) = "0" Then
                    stripped = invoiceNum
                    Do While Left$(stripped, 1) = "0"
                        stripped = Mid$(stripped, 2)
                    Loop
                    If Len(stripped) > 0 Then lookupKey = ReqLookupKey(stripped, isCredit)
                End If
                If reqLookup.Exists(lookupKey) Then
                    trackerReqNums(i, 1) = reqLookup(lookupKey)
                    filled(i) = True
                    foundCount = foundCount + 1
                End If
            End If
        End If
    Next i

    ' Write only the cells that were filled, one at a time. Reading the whole column above is
    ' filter-safe (a bulk read returns hidden rows too); a bulk Range.Value = array write is NOT:
    ' while an AutoFilter is active, Excel does not map array rows to sheet rows. Measured on the
    ' guards tracker 2026-10-07 -- every visible cell received the array's FIRST element, which
    ' overwrote existing REQ #s and filled unmatched blanks with another row's number. Writing a
    ' single cell reaches hidden rows as well, and leaves every cell it did not fill untouched
    ' (no value, no format), so the co-authors' view of the column does not churn. Same rule and
    ' same remedy as NormalizeIdentifierColumns.vb.
    '
    ' Every REQ # is written as TEXT, whatever type Coupa Reqs handed back: WriteIdentifier sets the
    ' cell to text format and converts the value the way =TEXT(value,"0") would (a number becomes its
    ' digits, never scientific notation). Identifiers are strings; only amounts and dates are numbers.
    ' On a General cell a numeric-looking value would be re-numericized exactly as if a person had
    ' typed it, silently breaking every XLOOKUP keyed on this column against the Coupa sheets, whose
    ' keys are text.
    '
    ' Speed: a per-cell write is one cross-process call each, and on a cloud workbook with events and
    ' calculation live each one costs about 2 s (measured 2026-12-01, about 840 fills). So the loop runs
    ' inside PauseThinking, and when no filter is active each contiguous run of filled rows is written
    ' as one array. Under a filter the run write is unsafe (see above), so it stays per cell.
    Dim rowCount As Long, runStart As Long, runEnd As Long, k As Long
    Dim runValues() As Variant, runRange As Range
    rowCount = UBound(trackerReqNums, 1)

    PauseThinking
    If wsTracker.FilterMode Then
        For i = 1 To rowCount
            If filled(i) Then WriteIdentifier wsTracker.Cells(i + 1, colTrackerReq), trackerReqNums(i, 1)
        Next i
    Else
        i = 1
        Do While i <= rowCount
            If filled(i) Then
                runStart = i
                Do While i < rowCount
                    If Not filled(i + 1) Then Exit Do
                    i = i + 1
                Loop
                runEnd = i
                ReDim runValues(1 To runEnd - runStart + 1, 1 To 1)
                For k = runStart To runEnd
                    runValues(k - runStart + 1, 1) = CoerceIdentifier(trackerReqNums(k, 1))
                Next k
                Set runRange = wsTracker.Range(wsTracker.Cells(runStart + 1, colTrackerReq), _
                                               wsTracker.Cells(runEnd + 1, colTrackerReq))
                runRange.NumberFormat = "@"
                runRange.Value = runValues
            End If
            i = i + 1
        Loop
    End If
    RestoreThinking

    If manageProtection Then ProtectSheet

    If announce And foundCount > 0 Then
        MsgBox foundCount & " requisition number(s) found for invoices that had none listed.", _
               vbInformation
    End If

    Exit Sub

MissingHeaders:
    MsgBox "Could not find 'Req #' and 'Supplier Part Number' on '" & _
           TenantSheetName("coupa-reqs") & "'. Re-import the requisition export.", vbCritical
End Sub

Private Function ReqLookupKey(ByVal invoiceNum As String, ByVal isCredit As Boolean) As String
    ReqLookupKey = invoiceNum & IIf(isCredit, "|credit", "|main")
End Function

' Whether a Coupa Reqs supplier site belongs to the credit chart of accounts. A site name ends in the
' chart it belongs to, then Coupa's status: "<NAME>_<ADDRESS>_<CITY>_Nordstrom Credit (Active)".
' False for a tenant whose two chart names are equal or blank, so it can never split one req class
' in two by accident.
Private Function ReqSiteIsCredit(ByVal supplierSite As Variant) As Boolean
    If IsError(supplierSite) Or IsNull(supplierSite) Then Exit Function

    Dim creditChart As String, normalChart As String
    creditChart = LCase$(Trim$(TenantChartOfAccountName(True)))
    normalChart = LCase$(Trim$(TenantChartOfAccountName(False)))
    If Len(creditChart) = 0 Or creditChart = normalChart Then Exit Function

    ReqSiteIsCredit = (InStr(1, CStr(supplierSite), "_" & creditChart, vbTextCompare) > 0)
End Function

' Whether a requisition cell is genuinely empty and so safe to fill.
'
' Deliberately conservative: markers such as WARRANTY or DUPLICATE live in this column and
' are not requisition numbers, but overwriting them would destroy information. TenantA's
' version filled any non-numeric value, which would have clobbered them.
Private Function IsBlankRequisition(ByVal value As Variant) As Boolean
    If IsError(value) Then Exit Function
    If IsNull(value) Then
        IsBlankRequisition = True
        Exit Function
    End If
    IsBlankRequisition = (Len(Trim$(CStr(value))) = 0)
End Function
