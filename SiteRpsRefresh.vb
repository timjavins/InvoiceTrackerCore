' Keeps the 'Site RPs' sheet from going stale, and checks stores and contacts against it.
'
' 'Site RPs' is a Power Query result (docs/power-query/site-rps.m). It changes only when that
' query is refreshed, and nothing tells anyone when that happens. The staff directory behind it
' changes daily, so a store added in the evening falls back to the prompted default requester
' until somebody refreshes. This module lets a tracker see that the sheet is old, refresh just
' that one query safely, and report the outcome as a value the caller can show.
'
' HOW STALENESS IS DECIDED
'
' The object model has no usable "last refreshed" for a Power Query. OLEDBConnection.RefreshDate
' exists but reads empty for a Mashup connection (checked on a connection built by the tests'
' own setup). RefreshOnFileOpen and RefreshPeriod only say what the workbook is configured to
' do, never what happened. And the one honest "has the directory changed" signal, the
' directory's own modified time or row count, sits behind the same SharePoint sign-in the query
' uses, so reading it costs a round trip of the same kind as the refresh it would avoid.
'
' So staleness is a max-age rule over a stamp this module keeps. After every refresh it
' completes, it writes the time into the hidden workbook name SiteRpsRefreshedAt (it travels
' with the file). The sheet is stale when there is no stamp, or the stamp is older than
' TenantSiteRpsMaxAgeHours(). What that guarantees: through this module the sheet is never more
' than that many hours old at the moment a caller checks. What it does not: it cannot see a
' directory change inside the window, and it cannot see a refresh done some other way (a manual
' Refresh All). That one only costs a redundant refresh. Call NoteSiteRpsRefreshed after your
' own refresh path if you have one. DescribeSiteRpsRefreshSettings reports whether the workbook
' itself is set to refresh on open or on a timer, which no code in this repo can know from here.
'
' HOW IT REFRESHES
'
' Only the one query's table is refreshed, never Refresh All. The refresh runs in the
' foreground (BackgroundQuery = False), so a failure raises and is caught here, and the old rows
' stay. The old rows are also snapshotted, so a refresh that succeeds but returns no rows has
' them restored. The sheet is unprotected only for the refresh. Calculation, screen updating,
' events and alerts are paused with PauseThinking and restored with RestoreThinking, the
' connection's own BackgroundQuery setting is put back, and no path raises.
'
' WHAT THIS CANNOT DO: TIME A REFRESH OUT. A background refresh with a deadline was built and
' measured first, and it does not work from VBA. While VBA waits (Application.Wait, a DoEvents
' loop, an Application.Calculate loop; hidden or visible Excel) a background refresh never
' finishes, even for a two row local file, and Application.OnTime does not fire during
' Application.CalculateUntilAsyncQueriesDone, the one call that lets it finish. So there is no
' way to cancel a stuck refresh from here. A refresh ends when Excel's own network and
' Power Query timeouts end it, or when the operator presses Esc. That is why an unattended
' refresh needs the tenant's explicit opt-in, and why Workbook_Open is the wrong place to call
' this unless saved credentials make a hang unlikely.
'
' SiteRpsAsyncRefresh.vb offers a refresh that starts, returns, and has a real deadline
' (StartSiteRpsRefresh). It has its own hazard: a failed background refresh can open a blocking
' Power Query dialog. Read its header before choosing between the two.
'
' A refresh can show a sign-in or privacy dialog that no code can suppress or detect in
' advance. So a refresh only starts unattended when the tenant has declared
' TenantSiteRpsUnattendedRefreshOk() = True, meaning it has checked that the query's
' credentials are saved. Otherwise it starts only when the caller passes allowPrompt:=True,
' which a caller does after a person has asked for it. With neither, the outcome is
' "skipped-needs-user" and nothing runs.
'
' TENANT INPUTS (ADR-0003; every tenant that stacks core declares all four)
'
'     TenantSheetName("site-rps")             the sheet holding the query's table
'     TenantSiteRpsQueryName()                the query's name, e.g. "Site RPs"
'     TenantSiteRpsTableName()                the table's name, or "" for the first query table
'                                             on that sheet
'     TenantSiteRpsMaxAgeHours()              age after which the sheet is stale; zero or less
'                                             means always stale
'     TenantSiteRpsUnattendedRefreshOk()      True only when a refresh cannot prompt
'
' OUTCOMES (a closed set; branch on the code, show SiteRpsOutcomeText)
'
'     fresh                  not stale, nothing was done
'     refreshed              refreshed, and the stamp was updated
'     skipped-needs-user     stale, but an unattended refresh is not allowed
'     failed-not-configured  the sheet, the query or its table was not found
'     failed-busy            a refresh of that table was already running
'     failed-refresh-error   the refresh raised (no network, sign-in refused, source renamed,
'                            file locked); the old data is untouched
'     failed-empty-result    the refresh returned no rows; the old rows were put back
'     failed-error           something unexpected inside this module; Application state restored
'
' Every failed-* code means the sheet is still the old one. SiteRpsAsyncRefresh.vb adds
' "running" (state only) and "failed-timeout".
'
' HOW A TRACKER CALLS IT (the exact lines for SecuritasAutomation)
'
' In TenantConfig.vb:
'
'     Public Function TenantSiteRpsQueryName() As String
'         TenantSiteRpsQueryName = "Site RPs"
'     End Function
'     Public Function TenantSiteRpsTableName() As String
'         TenantSiteRpsTableName = ""
'     End Function
'     Public Function TenantSiteRpsMaxAgeHours() As Double
'         TenantSiteRpsMaxAgeHours = 12
'     End Function
'     Public Function TenantSiteRpsUnattendedRefreshOk() As Boolean
'         TenantSiteRpsUnattendedRefreshOk = False
'     End Function
'
' In Workbook_Open (silent; refreshes only if TenantSiteRpsUnattendedRefreshOk() is True):
'
'     Dim siteRpsOutcome As String
'     siteRpsOutcome = EnsureSiteRpsFresh(ThisWorkbook)
'     If Not SiteRpsOutcomeIsOk(siteRpsOutcome) Then _
'         MsgBox SiteRpsOutcomeText(siteRpsOutcome), vbExclamation, "Site RPs"
'
' Before processing a batch (the operator is present, so a prompt is acceptable):
'
'     siteRpsOutcome = EnsureSiteRpsFresh(ThisWorkbook, True)
'     If Not SiteRpsOutcomeIsOk(siteRpsOutcome) Then
'         If MsgBox(SiteRpsOutcomeText(siteRpsOutcome) & vbCrLf & vbCrLf & _
'                   "Continue with the old Site RPs?", vbYesNo + vbExclamation, "Site RPs") = vbNo Then Exit Sub
'     End If
'     missing = StoresMissingFromSiteRps(ThisWorkbook, storeNumbers)
'     If Len(missing) > 0 Then MsgBox "No Site RPs contact for: " & missing
'
' Identifiers are text. Store keys are compared as trimmed, case-insensitive text exactly as
' given, so pass the same key form that TryResolveSiteRequester gets (for example "0136").

Private Const SRR_STAMP_NAME As String = "SiteRpsRefreshedAt"

' ---- staleness ----------------------------------------------------------------------

' Hours since this module last completed a refresh of the sheet, or -1 when that is unknown
' (never stamped, or the stamp is in the future).
Public Function SiteRpsAgeHours(ByVal wb As Workbook) As Double
    Dim stamp As Double
    stamp = SrrReadStamp(wb)
    SiteRpsAgeHours = -1
    If stamp <= 0 Then Exit Function
    If stamp > Now Then Exit Function
    SiteRpsAgeHours = (Now - stamp) * 24
End Function

' True when the sheet should be refreshed: the age is unknown or beyond the tenant's limit.
Public Function SiteRpsIsStale(ByVal wb As Workbook) As Boolean
    Dim age As Double
    Dim limit As Double
    age = SiteRpsAgeHours(wb)
    limit = TenantSiteRpsMaxAgeHours()
    If age < 0 Then
        SiteRpsIsStale = True
    ElseIf limit <= 0 Then
        SiteRpsIsStale = True
    Else
        SiteRpsIsStale = (age > limit)
    End If
End Function

' Records that the sheet was just refreshed. RefreshSiteRps does this itself; call it only
' from a refresh path of your own.
Public Sub NoteSiteRpsRefreshed(ByVal wb As Workbook)
    Dim nm As Name
    Dim refersTo As String
    On Error Resume Next
    ' Str$ always uses a point for the decimal, whatever the user's locale; the name's formula
    ' needs that.
    refersTo = "=" & Trim$(Str$(CDbl(Now)))
    Set nm = wb.Names(SRR_STAMP_NAME)
    If nm Is Nothing Then
        wb.Names.Add Name:=SRR_STAMP_NAME, RefersTo:=refersTo, Visible:=False
    Else
        nm.RefersTo = refersTo
    End If
End Sub

' What the workbook is configured to do on its own. Informational: it cannot say whether a
' refresh has happened.
Public Function DescribeSiteRpsRefreshSettings(ByVal wb As Workbook) As String
    Dim lo As ListObject
    Dim qt As QueryTable
    DescribeSiteRpsRefreshSettings = "The Site RPs query table was not found."
    On Error GoTo Failed
    If Not SrrFindTable(wb, lo) Then Exit Function
    Set qt = lo.QueryTable
    DescribeSiteRpsRefreshSettings = "Table '" & lo.Name & "': refresh on open = " & _
        SrrYesNo(qt.RefreshOnFileOpen) & ", timed refresh = " & _
        IIf(qt.RefreshPeriod > 0, "every " & qt.RefreshPeriod & " minutes", "off") & _
        ", background refresh = " & SrrYesNo(qt.BackgroundQuery) & "."
    Exit Function
Failed:
    DescribeSiteRpsRefreshSettings = "The Site RPs refresh settings could not be read."
End Function

' ---- refresh ------------------------------------------------------------------------

' Refreshes the sheet only when it is stale. Returns an outcome code (see the header).
Public Function EnsureSiteRpsFresh(ByVal wb As Workbook, _
                                   Optional ByVal allowPrompt As Boolean = False) As String
    If Not SiteRpsIsStale(wb) Then
        EnsureSiteRpsFresh = "fresh"
        Exit Function
    End If
    EnsureSiteRpsFresh = RefreshSiteRps(wb, allowPrompt)
End Function

' Refreshes the sheet now, stale or not. Returns an outcome code (see the header). Never
' raises, never leaves Application settings changed, and never replaces good rows with nothing.
Public Function RefreshSiteRps(ByVal wb As Workbook, _
                               Optional ByVal allowPrompt As Boolean = False) As String
    Dim outcome As String
    Dim lo As ListObject
    Dim ws As Worksheet
    Dim qt As QueryTable
    Dim paused As Boolean
    Dim opened As Boolean
    Dim bgSaved As Boolean
    Dim origBackground As Boolean
    Dim snap As Variant
    Dim snapRows As Long
    Dim rowsNow As Long
    Dim raised As Boolean

    outcome = "failed-error"
    On Error GoTo Failed

    If Not allowPrompt Then
        If Not TenantSiteRpsUnattendedRefreshOk() Then
            outcome = "skipped-needs-user"
            GoTo Done
        End If
    End If

    If Not SrrFindTable(wb, lo) Then
        outcome = "failed-not-configured"
        GoTo Done
    End If
    Set ws = lo.Parent
    Set qt = lo.QueryTable

    If qt.Refreshing Then
        outcome = "failed-busy"
        GoTo Done
    End If

    PauseThinking
    paused = True
    UnprotectSheetOn ws
    opened = True

    origBackground = qt.BackgroundQuery
    bgSaved = True

    ' Snapshot the rows, so a refresh that returns nothing can be undone.
    If Not lo.DataBodyRange Is Nothing Then
        snap = SrrSnapshot(lo.DataBodyRange)
        snapRows = UBound(snap, 1)
    End If

    ' Foreground: Refresh returns when the query is done and raises when it fails, which a
    ' background refresh does not (see the header for why it is not used).
    qt.BackgroundQuery = False
    On Error Resume Next
    qt.Refresh False
    raised = (Err.Number <> 0)
    Err.Clear
    On Error GoTo Failed

    If raised Then
        outcome = "failed-refresh-error"
        GoTo Done
    End If

    If Not lo.DataBodyRange Is Nothing Then rowsNow = lo.DataBodyRange.Rows.Count

    If rowsNow = 0 Then
        If snapRows > 0 Then SrrRestoreBody lo, snap
        outcome = "failed-empty-result"
    Else
        outcome = "refreshed"
        NoteSiteRpsRefreshed wb
    End If
    GoTo Done

Failed:
    ' outcome still holds "failed-error", or the more specific code set before the jump.
    Resume Done

Done:
    On Error Resume Next
    If bgSaved Then qt.BackgroundQuery = origBackground
    If opened Then ProtectSheetOn ws
    If paused Then RestoreThinking
    RefreshSiteRps = outcome
End Function

' True for the two outcomes that mean the sheet is current.
Public Function SiteRpsOutcomeIsOk(ByVal outcome As String) As Boolean
    SiteRpsOutcomeIsOk = (outcome = "fresh" Or outcome = "refreshed")
End Function

' A sentence for an outcome code, fit to show an operator.
Public Function SiteRpsOutcomeText(ByVal outcome As String) As String
    Select Case outcome
        Case "fresh"
            SiteRpsOutcomeText = "Site RPs is up to date."
        Case "refreshed"
            SiteRpsOutcomeText = "Site RPs was refreshed from the staff directory."
        Case "skipped-needs-user"
            SiteRpsOutcomeText = "Site RPs is out of date. Refreshing it can ask you to sign in, " & _
                "so it was not refreshed automatically."
        Case "failed-not-configured"
            SiteRpsOutcomeText = "Site RPs is out of date and cannot be refreshed here: the " & _
                "sheet, the query or its table was not found."
        Case "failed-busy"
            SiteRpsOutcomeText = "Site RPs is out of date. A refresh of it is already running."
        Case "running"
            SiteRpsOutcomeText = "Site RPs is being refreshed now."
        Case "failed-timeout"
            SiteRpsOutcomeText = "Site RPs is out of date. The refresh took too long and was " & _
                "cancelled. The old contacts are still in place."
        Case "failed-refresh-error"
            SiteRpsOutcomeText = "Site RPs is out of date and the refresh failed. Check the " & _
                "network and your sign-in. The old contacts are still in place."
        Case "failed-empty-result"
            SiteRpsOutcomeText = "Site RPs is out of date. The refresh returned no rows, so the " & _
                "old contacts were kept."
        Case Else
            SiteRpsOutcomeText = "Site RPs is out of date and the refresh could not run. The " & _
                "old contacts are still in place."
    End Select
End Function

' ---- reading the sheet --------------------------------------------------------------

' The stores in the list that have no usable contact on 'Site RPs': not listed at all, or
' listed with no email in any of the four email columns. A blank, "N/A" or "OPEN" is no
' contact, as in the query. Returned as a ", " separated list in the caller's order, "" when
' every store has one. When the sheet cannot be read at all, no store has a contact, so every
' store is returned.
Public Function StoresMissingFromSiteRps(ByVal wb As Workbook, ByVal stores As Variant) As String
    Dim contacts As Object
    Dim seen As Object
    Dim i As Long
    Dim key As String
    Dim loaded As Boolean
    Dim hasContact As Boolean
    Dim missingList As String

    If Not IsArray(stores) Then Exit Function
    loaded = SrrLoadContacts(wb, contacts)
    Set seen = CreateObject("Scripting.Dictionary")

    For i = LBound(stores) To UBound(stores)
        key = SrrText(stores(i))
        If Len(key) > 0 Then
            If Not seen.Exists(UCase$(key)) Then
                seen.Add UCase$(key), True
                hasContact = False
                If loaded Then
                    If contacts.Exists(UCase$(key)) Then hasContact = (Len(contacts(UCase$(key))) > 0)
                End If
                If Not hasContact Then
                    If Len(missingList) > 0 Then missingList = missingList & ", "
                    missingList = missingList & key
                End If
            End If
        End If
    Next i

    StoresMissingFromSiteRps = missingList
End Function

' Whether an invoice's "Relevant email" is one of the store's current contacts on 'Site RPs',
' meaning any of its Email, Tier 1, Tier 2 or Tier 3 email, compared case-insensitively. Pass
' one address. Returns a code the caller can branch on:
'
'     ok                the address is a current contact for that store
'     not-a-contact     the store is listed, but this address is not one of its contacts
'     store-not-listed  the store is not on the sheet, so nothing can be said about the address
'     no-email          the address passed in was blank
'     sheet-unreadable  the sheet is missing or lacks its Store and Email headers
'
' Only "not-a-contact" says the address needs a second look; the others are reported so the
' caller can tell "wrong person" apart from "cannot check".
Public Function SiteRpsRelevantEmailCheck(ByVal wb As Workbook, ByVal storeKey As String, _
                                          ByVal relevantEmail As String) As String
    Dim contacts As Object
    Dim key As String
    Dim wanted As String

    wanted = LCase$(Trim$(relevantEmail))
    If Len(wanted) = 0 Then
        SiteRpsRelevantEmailCheck = "no-email"
        Exit Function
    End If
    If Not SrrLoadContacts(wb, contacts) Then
        SiteRpsRelevantEmailCheck = "sheet-unreadable"
        Exit Function
    End If

    key = UCase$(Trim$(storeKey))
    If Not contacts.Exists(key) Then
        SiteRpsRelevantEmailCheck = "store-not-listed"
    ElseIf InStr(contacts(key), "|" & wanted & "|") > 0 Then
        SiteRpsRelevantEmailCheck = "ok"
    Else
        SiteRpsRelevantEmailCheck = "not-a-contact"
    End If
End Function

' ---- private helpers ----------------------------------------------------------------

' Store key -> "|email|email|" of its usable contacts ("" when listed with none). Returns
' False when the sheet cannot be read. Headers are resolved by name, as RequesterEmail does.
Private Function SrrLoadContacts(ByVal wb As Workbook, ByRef contacts As Object) As Boolean
    Dim ws As Worksheet
    Dim cols As Object
    Dim data As Variant
    Dim headers As Variant
    Dim headerRow As Long
    Dim lastRow As Long
    Dim lastCol As Long
    Dim r As Long
    Dim i As Long
    Dim key As String
    Dim email As String

    Set contacts = CreateObject("Scripting.Dictionary")
    On Error GoTo Failed

    Set ws = SrrSheet(wb)
    If ws Is Nothing Then Exit Function

    headerRow = FindHeaderRow(ws, Array("Store", "Email"))
    If headerRow = 0 Then Exit Function

    headers = Array("Store", "Email", "Tier 1 email", "Tier 2 email", "Tier 3 email")
    Set cols = GetHeaderColumnIndexes(ws, headerRow, headers)
    If Not cols.Exists("Store") Then Exit Function

    For i = 0 To 4
        If cols.Exists(headers(i)) Then
            If cols(headers(i)) > lastCol Then lastCol = cols(headers(i))
        End If
    Next i

    ' UsedRange, not End(xlUp): the sheet may carry a filter or hidden rows.
    lastRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    If lastRow > headerRow And lastCol > 1 Then
        data = ws.Range(ws.Cells(headerRow + 1, 1), ws.Cells(lastRow, lastCol)).Value2
        For r = 1 To UBound(data, 1)
            key = UCase$(SrrText(data(r, cols("Store"))))
            If Len(key) > 0 Then
                If Not contacts.Exists(key) Then contacts.Add key, ""
                For i = 1 To 4
                    If cols.Exists(headers(i)) Then
                        email = SrrText(data(r, cols(headers(i))))
                        If SrrUsable(email) Then
                            If InStr(contacts(key), "|" & LCase$(email) & "|") = 0 Then
                                If Len(contacts(key)) = 0 Then contacts(key) = "|"
                                contacts(key) = contacts(key) & LCase$(email) & "|"
                            End If
                        End If
                    End If
                Next i
            End If
        Next r
    End If

    SrrLoadContacts = True
    Exit Function
Failed:
    contacts.RemoveAll
    SrrLoadContacts = False
End Function

' A cell value as trimmed text. Errors, Null and Empty are "".
Private Function SrrText(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsNull(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    SrrText = Trim$(CStr(v))
End Function

' The query treats blank, "N/A" and "OPEN" as no contact, so this does too.
Private Function SrrUsable(ByVal t As String) As Boolean
    If Len(t) = 0 Then Exit Function
    If StrComp(t, "N/A", vbTextCompare) = 0 Then Exit Function
    If StrComp(t, "OPEN", vbTextCompare) = 0 Then Exit Function
    SrrUsable = True
End Function

Private Function SrrYesNo(ByVal b As Boolean) As String
    SrrYesNo = IIf(b, "yes", "no")
End Function

Private Function SrrReadStamp(ByVal wb As Workbook) As Double
    Dim nm As Name
    On Error Resume Next
    Set nm = wb.Names(SRR_STAMP_NAME)
    If nm Is Nothing Then Exit Function
    ' RefersTo is "=46345.5". Val reads a point as the decimal whatever the locale.
    SrrReadStamp = Val(Mid$(nm.RefersTo, 2))
End Function

Private Function SrrSheet(ByVal wb As Workbook) As Worksheet
    Dim ws As Worksheet
    Dim wanted As String
    wanted = TenantSheetName("site-rps")
    For Each ws In wb.Worksheets
        If StrComp(ws.Name, wanted, vbTextCompare) = 0 Then
            Set SrrSheet = ws
            Exit Function
        End If
    Next ws
End Function

Private Function SrrQueryExists(ByVal wb As Workbook) As Boolean
    Dim q As Object
    Dim wanted As String
    wanted = TenantSiteRpsQueryName()
    On Error Resume Next
    For Each q In wb.Queries
        If StrComp(q.Name, wanted, vbTextCompare) = 0 Then
            SrrQueryExists = True
            Exit Function
        End If
    Next q
End Function

Private Function SrrHasQueryTable(ByVal lo As ListObject) As Boolean
    Dim qt As QueryTable
    On Error Resume Next
    Set qt = lo.QueryTable
    SrrHasQueryTable = (Not qt Is Nothing)
End Function

' The query table on the configured sheet that the configured query feeds.
Private Function SrrFindTable(ByVal wb As Workbook, ByRef lo As ListObject) As Boolean
    Dim ws As Worksheet
    Dim cand As ListObject
    Dim wanted As String

    Set lo = Nothing
    Set ws = SrrSheet(wb)
    If ws Is Nothing Then Exit Function
    If Not SrrQueryExists(wb) Then Exit Function

    wanted = Trim$(TenantSiteRpsTableName())
    For Each cand In ws.ListObjects
        If Len(wanted) > 0 Then
            If StrComp(cand.Name, wanted, vbTextCompare) = 0 Then Set lo = cand
        ElseIf SrrHasQueryTable(cand) Then
            Set lo = cand
        End If
        If Not lo Is Nothing Then Exit For
    Next cand

    If lo Is Nothing Then Exit Function
    If Not SrrHasQueryTable(lo) Then
        Set lo = Nothing
        Exit Function
    End If
    SrrFindTable = True
End Function

' A range's values as a 2D array, including the one-cell case where Value2 is a scalar.
Private Function SrrSnapshot(ByVal rng As Range) As Variant
    Dim v As Variant
    Dim one(1 To 1, 1 To 1) As Variant
    v = rng.Value2
    If IsArray(v) Then
        SrrSnapshot = v
    Else
        one(1, 1) = v
        SrrSnapshot = one
    End If
End Function

' Re-creates the body of a table a refresh emptied, from a snapshot, keeping text as text.
Private Sub SrrRestoreBody(ByVal lo As ListObject, ByVal snap As Variant)
    Dim body As Range
    Dim fmt As Variant
    lo.Resize lo.Range.Resize(UBound(snap, 1) + 1, UBound(snap, 2))
    Set body = lo.DataBodyRange
    fmt = body.NumberFormat
    body.NumberFormat = "@"
    body.Value2 = snap
    If IsNull(fmt) Then body.NumberFormat = "General" Else body.NumberFormat = fmt
End Sub
