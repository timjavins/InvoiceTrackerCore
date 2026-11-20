' A refresh of the 'Site RPs' query that starts, returns at once, and has a real deadline.
' Companion to SiteRpsRefresh.vb, which holds the foreground refresh (EnsureSiteRpsFresh,
' RefreshSiteRps) and the helpers this file shares. Read that header first for staleness, the
' unattended opt-in, the tenant inputs and the outcome codes.
'
' WHY THIS EXISTS
'
' The foreground refresh cannot be timed out: VBA is blocked until Excel's own timeouts end it.
' A background refresh only makes progress while Excel is idle, so a refresh started and then
' waited on from VBA never finishes (measured: Application.Wait, DoEvents loops and Calculate
' loops all left Refreshing True after 8 to 15 seconds, hidden or visible). The way that works
' is to start the background refresh and RETURN. Excel is then idle, the refresh runs, and
' Excel tells us the result through the QueryTable's AfterRefresh event. A timer
' (Application.OnTime) is scheduled at the start. If it fires while the refresh is still
' running, it calls CancelRefresh and the outcome is "failed-timeout". Measured on a hidden
' Excel with a local file: an idle refresh finished in about one second with Success True; a
' missing file gave Success False; OnTime fired on time; CancelRefresh on a refresh set to
' take 20 seconds returned in 16 ms.
'
' HOW TO USE IT
'
'     outcome = StartSiteRpsRefresh(ThisWorkbook, True, 60, "ThisWorkbook.OnSiteRpsDone")
'     If outcome <> "running" Then ... the outcome code is final already (skipped, busy, ...)
'     ' ... and RETURN to Excel. Do not wait in a loop.
'
'     Public Sub OnSiteRpsDone(ByVal outcome As String)    ' optional continuation
'         If Not SiteRpsOutcomeIsOk(outcome) Then MsgBox SiteRpsOutcomeText(outcome)
'         ' carry on with the work that needed fresh data
'     End Sub
'
' SiteRpsRefreshState() reports "" (never started), "running", or the final outcome code.
' The outcome codes are those of SiteRpsRefresh.vb plus "failed-timeout" (the deadline passed
' and the refresh was cancelled; the old rows are still in place). Every failed-* code means
' the sheet is still the old one.
'
' WHAT THIS CANNOT DO
'
' It cannot wait. A caller that needs fresh data before its next line, in the same procedure,
' must use the foreground EnsureSiteRpsFresh (no deadline) or pass a done macro and continue
' there. A wait helper was measured and does not work, for the reason above.
'
' Events must stay on while a refresh runs. With Application.EnableEvents False the refresh
' finishes but AfterRefresh never fires (measured), so the result is never seen. Start turns
' events on and does not call PauseThinking. If something turns them off before the refresh
' ends, the deadline timer notices a finished refresh with no result, records
' "failed-error", and the stamp is not written. With no deadline (timeout 0) nothing would
' notice, so give a deadline.
'
' Start leaves the sheet unprotected until the refresh ends, because the refresh writes to
' it. The done macro runs after the sheet is protected again. The done macro takes one String
' argument (the outcome). A name that does not exist, or a macro that raises, is ignored.
'
' This file declares a WithEvents variable, which only a class module can hold. The stack is
' pasted into ThisWorkbook, so that is fine in a tracker. It cannot be loaded into a plain
' standard module, which is why the foreground refresh lives in its own file.

Private WithEvents srrQt As QueryTable
Private srrState As String
Private srrWb As Workbook
Private srrWs As Worksheet
Private srrLo As ListObject
Private srrSnap As Variant
Private srrSnapRows As Long
Private srrOrigBackground As Boolean
Private srrTimedOut As Boolean
Private srrDoneMacro As String
Private srrDeadline As Date
Private srrHasDeadline As Boolean
Private srrOpened As Boolean
Private srrRestoreTries As Long

' "" before any start, "running" while a refresh is in flight, then the final outcome code.
Public Function SiteRpsRefreshState() As String
    SiteRpsRefreshState = srrState
End Function

' Starts a background refresh of the Site RPs table and returns. Returns "running" when it
' started, or the final outcome code when it could not (skipped-needs-user,
' failed-not-configured, failed-busy, failed-refresh-error, failed-error). timeoutSeconds
' of zero or less means no deadline. doneMacro is the full name of a Sub that takes the
' outcome, for example "ThisWorkbook.OnSiteRpsDone"; "" for none. Never raises.
Public Function StartSiteRpsRefresh(ByVal wb As Workbook, _
                                    Optional ByVal allowPrompt As Boolean = False, _
                                    Optional ByVal timeoutSeconds As Double = 0, _
                                    Optional ByVal doneMacro As String = "") As String
    Dim lo As ListObject
    Dim qt As QueryTable
    Dim raised As Boolean

    On Error GoTo Failed

    If srrState = "running" Then
        StartSiteRpsRefresh = "failed-busy"
        Exit Function
    End If

    If Not allowPrompt Then
        If Not TenantSiteRpsUnattendedRefreshOk() Then
            srrState = "skipped-needs-user"
            StartSiteRpsRefresh = srrState
            Exit Function
        End If
    End If

    If Not SrrFindTable(wb, lo) Then
        srrState = "failed-not-configured"
        StartSiteRpsRefresh = srrState
        Exit Function
    End If
    Set qt = lo.QueryTable
    If qt.Refreshing Then
        StartSiteRpsRefresh = "failed-busy"
        Exit Function
    End If

    Set srrWb = wb
    Set srrLo = lo
    Set srrWs = lo.Parent
    srrDoneMacro = doneMacro
    srrTimedOut = False
    srrHasDeadline = False
    srrOpened = False
    srrSnapRows = 0
    srrSnap = Empty
    srrState = "running"

    ' Events must be on, or AfterRefresh never fires. No PauseThinking: it turns them off.
    Application.EnableEvents = True

    UnprotectSheetOn srrWs
    srrOpened = True

    If Not lo.DataBodyRange Is Nothing Then
        srrSnap = SrrSnapshot(lo.DataBodyRange)
        srrSnapRows = UBound(srrSnap, 1)
    End If

    srrOrigBackground = qt.BackgroundQuery
    Set srrQt = qt
    qt.BackgroundQuery = True

    If timeoutSeconds > 0 Then
        srrDeadline = Now + timeoutSeconds / 86400#
        srrHasDeadline = True
        Application.OnTime srrDeadline, "ThisWorkbook.SiteRpsDeadlineFired"
    End If

    On Error Resume Next
    qt.Refresh True
    raised = (Err.Number <> 0)
    Err.Clear
    On Error GoTo Failed

    If raised Then
        SrrAsyncFinish "failed-refresh-error"
        StartSiteRpsRefresh = srrState
        Exit Function
    End If

    StartSiteRpsRefresh = "running"
    Exit Function

Failed:
    If srrState = "running" Then SrrAsyncFinish "failed-error" Else srrState = "failed-error"
    StartSiteRpsRefresh = srrState
End Function

' The refresh ended. Success is False for a failure and for a cancelled refresh alike, so the
' timeout flag decides which one it was. A result that arrives after the outcome is already
' recorded is ignored.
Private Sub srrQt_AfterRefresh(ByVal Success As Boolean)
    If srrState <> "running" Then Exit Sub
    If srrTimedOut Then
        SrrAsyncFinish "failed-timeout"
    ElseIf Success Then
        SrrAsyncFinish "refreshed"
    Else
        SrrAsyncFinish "failed-refresh-error"
    End If
End Sub

' The deadline timer. Public because Application.OnTime must be able to name it. Does nothing
' unless a refresh is still running.
Public Sub SiteRpsDeadlineFired()
    On Error Resume Next
    If srrState <> "running" Then Exit Sub
    srrHasDeadline = False
    If srrQt.Refreshing Then
        srrTimedOut = True
        srrQt.CancelRefresh
        ' The cancel normally ends in AfterRefresh. If it already did, the state is final.
        If srrState = "running" Then
            If Not srrQt.Refreshing Then SrrAsyncFinish "failed-timeout"
        End If
    Else
        ' The refresh ended and no result arrived (events were switched off).
        SrrAsyncFinish "failed-error"
    End If
End Sub

' Retries putting the connection's BackgroundQuery setting back, for up to five seconds.
Public Sub SiteRpsRestoreBackground()
    On Error Resume Next
    If srrState = "running" Then Exit Sub
    If srrQt Is Nothing Then Exit Sub
    If srrQt.BackgroundQuery = srrOrigBackground Then Exit Sub
    If Not srrQt.Refreshing Then srrQt.BackgroundQuery = srrOrigBackground
    If srrQt.BackgroundQuery <> srrOrigBackground And srrRestoreTries < 5 Then
        srrRestoreTries = srrRestoreTries + 1
        Application.OnTime Now + 1# / 86400#, "ThisWorkbook.SiteRpsRestoreBackground"
    End If
End Sub

' Puts everything back and records the outcome. Runs once per start: a second call finds the
' state final and does nothing.
Private Sub SrrAsyncFinish(ByVal outcome As String)
    Dim rowsNow As Long
    Dim macroName As String

    If srrState <> "running" Then Exit Sub
    srrState = "finishing"
    On Error Resume Next

    If srrHasDeadline Then
        Application.OnTime srrDeadline, "ThisWorkbook.SiteRpsDeadlineFired", , False
        srrHasDeadline = False
    End If

    If outcome = "refreshed" Then
        If Not srrLo.DataBodyRange Is Nothing Then rowsNow = srrLo.DataBodyRange.Rows.Count
        If rowsNow = 0 Then
            If srrSnapRows > 0 Then SrrRestoreBody srrLo, srrSnap
            outcome = "failed-empty-result"
        Else
            NoteSiteRpsRefreshed srrWb
        End If
    End If

    srrQt.BackgroundQuery = srrOrigBackground
    ' Excel ignores that change while the query is still winding down (seen after a cancel),
    ' so check it and retry shortly.
    If srrQt.BackgroundQuery <> srrOrigBackground Then
        srrRestoreTries = 0
        Application.OnTime Now + 1# / 86400#, "ThisWorkbook.SiteRpsRestoreBackground"
    End If
    If srrOpened Then ProtectSheetOn srrWs
    srrOpened = False
    srrSnap = Empty

    macroName = srrDoneMacro
    srrDoneMacro = ""
    srrState = outcome
    If Len(macroName) > 0 Then Application.Run macroName, outcome
    Err.Clear
End Sub
