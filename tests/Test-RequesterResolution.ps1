# Run:  powershell -NoProfile -ExecutionPolicy Bypass -File tests\Test-RequesterResolution.ps1
#
# The requester cascade (RequesterEmail.vb) against the active Coupa users roster (CoupaUsers.vb),
# and how RequesterWarnings.vb classifies each outcome. Covers: an inactive responsible party
# escalating to the next live tier, every tier inactive (the case the prompted default exists for),
# an NS store whose tier 1 is blank, a store absent from Site RPs, a roster sheet that is missing,
# empty or header-only (all UNAVAILABLE, so every address passes and the reason says so), and the
# GeneratedOn staleness threshold.
#
# What it does not run: GetOrPromptDefaultEmail and WriteRequesterWarningsReport. The first is an
# InputBox and the second writes to Downloads; both would need a person. The roster check the
# prompt applies is IsActiveCoupaUser, which is asserted directly here.
#
# Nothing here calls a procedure that can Err.Raise: the stub TenantSheetName answers every role.
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repo = Split-Path $PSScriptRoot -Parent
Import-Module (Join-Path $PSScriptRoot 'VbaHarness.psm1') -Force

Reset-AssertCounters

$stub = Join-Path $env:TEMP 'RequesterResolutionStub.vb'
@'
Private stubRosterSheet As String

Public Function TenantSheetName(ByVal role As String) As String
    If LCase$(Trim$(role)) = "coupa-users" Then TenantSheetName = stubRosterSheet
End Function
Public Function TenantApproverEmailDomain() As String
    TenantApproverEmailDomain = "example.com"
End Function
Public Function SuspendThinkingForDialog() As Boolean
End Function
Public Sub ResumeThinkingAfterDialog(ByVal wasPaused As Boolean)
End Sub

' Site RPs in the shape docs/power-query/site-rps.m produces. Store keys are text, as there.
Public Function SetupSiteRps() As String
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets(1)
    ws.Name = "Site RPs"
    ws.Columns(1).NumberFormat = "@"
    ws.Range("A1:G1").Value = Array("Store", "Store Name", "Email", "Vertical", _
                                    "Tier 1 email", "Tier 2 email", "Tier 3 email")
    ' 0101 primary active. 0102 primary inactive, tier 1 active. 0103 every tier inactive.
    ' 0104 NS, primary inactive, tier 1 blank (suppressed for NS), tier 2 active.
    ' 0105 NS, primary active, tier 1 blank. 0106 no email at all.
    ' 0107 primary inactive and repeated as tier 1, tier 3 active, tier 2 blank.
    ws.Range("A2:G2").Value = Array("0101", "One", "rp.one@example.com", "", "t1.one@example.com", "", "")
    ws.Range("A3:G3").Value = Array("0102", "Two", "gone.two@example.com", "", "t1.two@example.com", "t2.two@example.com", "")
    ws.Range("A4:G4").Value = Array("0103", "Three", "gone.a@example.com", "", "gone.b@example.com", "gone.c@example.com", "gone.d@example.com")
    ws.Range("A5:G5").Value = Array("0104", "Four", "gone.four@example.com", "NS", "", "t2.four@example.com", "")
    ws.Range("A6:G6").Value = Array("0105", "Five", "rp.five@example.com", "NS", "", "t2.five@example.com", "")
    ws.Range("A7:G7").Value = Array("0106", "Six", "", "", "", "", "")
    ws.Range("A8:G8").Value = Array("0107", "Seven", "gone.seven@example.com", "", "gone.seven@example.com", "", "t3.seven@example.com")
    SetupSiteRps = "ok"
End Function

' Builds the roster sheet. kind: "full" (Active column, GeneratedOn stamped daysOld days ago as
' ISO text), "undated" (no GeneratedOn column), "datetyped" (GeneratedOn as a real Date),
' "headeronly" (headers, no rows), "blank" (sheet exists, nothing on it), "none" (no sheet).
Public Function SetupRoster(ByVal kind As String, ByVal daysOld As Long) As String
    Application.DisplayAlerts = False
    Dim old As Worksheet
    On Error Resume Next
    Set old = ThisWorkbook.Sheets("Coupa Users")
    On Error GoTo 0
    If Not old Is Nothing Then old.Delete
    Application.DisplayAlerts = True

    stubRosterSheet = "Coupa Users"
    ResetCoupaUsersCache
    If kind = "none" Then
        SetupRoster = "ok"
        Exit Function
    End If

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    ws.Name = "Coupa Users"
    ws.Visible = xlSheetHidden
    If kind = "blank" Then
        SetupRoster = "ok"
        Exit Function
    End If

    ws.Range("A1:C1").Value = Array("Email", "Active", "GeneratedOn")
    If kind = "undated" Then ws.Range("C1").Value = "Login Count"
    If kind = "headeronly" Then
        SetupRoster = "ok"
        Exit Function
    End If

    Dim users As Variant, states As Variant, i As Long
    users = Array("rp.one@example.com", "t1.one@example.com", "gone.two@example.com", _
                  "t1.two@example.com", "t2.two@example.com", "gone.a@example.com", _
                  "gone.b@example.com", "gone.c@example.com", "gone.d@example.com", _
                  "gone.four@example.com", "t2.four@example.com", "RP.Five@Example.com", _
                  "gone.seven@example.com", "t3.seven@example.com", "default.ok@example.com", _
                  "default.gone@example.com")
    states = Array("active", "active", "inactive", "active", "active", "inactive", "inactive", _
                   "deleted", "inactive", "inactive", "active", "active", "inactive", "active", _
                   "active", "inactive")
    ws.Columns(3).NumberFormat = "@"
    For i = LBound(users) To UBound(users)
        ws.Cells(i + 2, 1).Value = users(i)
        ws.Cells(i + 2, 2).Value = states(i)
        Select Case kind
            Case "datetyped"
                ws.Cells(i + 2, 3).NumberFormat = "yyyy-mm-dd"
                ws.Cells(i + 2, 3).Value = Date - daysOld
            Case "undated"
                ws.Cells(i + 2, 3).Value = "7"
            Case Else
                ws.Cells(i + 2, 3).Value = Format$(Date - daysOld, "yyyy-mm-dd")
        End Select
    Next i
    SetupRoster = "ok"
End Function

Public Function UnsetRosterKey() As String
    stubRosterSheet = vbNullString
    ResetCoupaUsersCache
    UnsetRosterKey = "ok"
End Function

' found|email|tier|outcome|skipped
Public Function Resolve(ByVal store As String, ByVal altStore As String) As String
    Dim email As String, tier As String, reason As String, outcome As String, skipped As String
    Dim found As Boolean
    found = TryResolveSiteRequester(ThisWorkbook.Sheets("Site RPs"), store, altStore, _
                                    email, tier, reason, outcome, skipped)
    Resolve = CStr(found) & "|" & email & "|" & tier & "|" & outcome & "|" & skipped
End Function

Public Function ResolveReason(ByVal store As String) As String
    Dim email As String, tier As String, reason As String, outcome As String, skipped As String
    Call TryResolveSiteRequester(ThisWorkbook.Sheets("Site RPs"), store, "", _
                                 email, tier, reason, outcome, skipped)
    ResolveReason = reason
End Function

' available|count|reason
Public Function RosterState() As String
    RosterState = CStr(CoupaUsersAvailable()) & "|" & CoupaUsersCount() & "|" & _
                  CoupaUsersUnavailableReason()
End Function

Public Function Stale() As String
    Stale = CoupaUsersStalenessWarning()
End Function

' Runs each store through the cascade and RecordRequesterOutcome, the way the generators do,
' and returns how many warnings that produced.
Public Function WarningsFor(ByVal storesCsv As String) As Long
    ResetRequesterWarnings
    Dim s As Variant
    Dim email As String, tier As String, reason As String, outcome As String, skipped As String
    For Each s In Split(storesCsv, ",")
        Call TryResolveSiteRequester(ThisWorkbook.Sheets("Site RPs"), CStr(s), "", _
                                     email, tier, reason, outcome, skipped)
        RecordRequesterOutcome 2, CStr(s), "", outcome, email, tier, skipped, reason
    Next s
    WarningsFor = RequesterWarningCount()
End Function
'@ | Set-Content -LiteralPath $stub -Encoding UTF8

$sources = @('FindHeaderRow.vb', 'GetHeaderColumnIndexes.vb', 'CoupaUsers.vb',
             'RequesterEmail.vb', 'RequesterWarnings.vb') | ForEach-Object { Join-Path $repo $_ }
$vba = New-VbaHost -SourceFiles (@($sources) + $stub)
try {
    function Call-Vba($name, $arguments = @()) {
        Invoke-VbaFunction -VbaHost $vba -Name $name -Arguments $arguments -TimeoutSeconds 60
    }

    Assert-Equal -Expected 'ok' -Actual (Call-Vba 'SetupSiteRps') -Because 'Site RPs fixture builds'

    # A fresh roster: the cascade.
    Assert-Equal -Expected 'ok' -Actual (Call-Vba 'SetupRoster' @('full', 0)) -Because 'fresh roster builds'
    $state = Call-Vba 'RosterState'
    Assert-Equal -Expected 'True|8|' -Actual $state -Because 'a fresh roster is available with its 8 active users'

    Assert-Equal -Expected 'True|rp.one@example.com|the responsible party|resolved-primary|' `
        -Actual (Call-Vba 'Resolve' @('0101', '')) -Because 'an active responsible party answers'
    Assert-Equal -Expected 'True|t1.two@example.com|tier 1|resolved-escalated|gone.two@example.com' `
        -Actual (Call-Vba 'Resolve' @('0102', '')) -Because 'an inactive primary escalates to the next live tier'
    Assert-Equal -Expected 'True|||all-inactive|gone.a@example.com, gone.b@example.com, gone.c@example.com, gone.d@example.com' `
        -Actual (Call-Vba 'Resolve' @('0103', '')) `
        -Because 'every tier inactive (deleted counts too) is all-inactive with no requester, which sends the caller to the prompted default'
    Assert-Equal -Expected 'True|t2.four@example.com|tier 2|resolved-escalated|gone.four@example.com' `
        -Actual (Call-Vba 'Resolve' @('0104', '')) -Because 'an NS store with a blank tier 1 skips straight to tier 2'
    Assert-Equal -Expected 'True|rp.five@example.com|the responsible party|resolved-primary|' `
        -Actual (Call-Vba 'Resolve' @('0105', '')) -Because 'an NS store with a blank tier 1 and a live primary is clean; roster match ignores case'
    Assert-Equal -Expected 'True|||no-contacts|' `
        -Actual (Call-Vba 'Resolve' @('0106', '')) -Because 'a listed store with no address at all is no-contacts'
    Assert-Equal -Expected 'True|t3.seven@example.com|tier 3|resolved-escalated|gone.seven@example.com' `
        -Actual (Call-Vba 'Resolve' @('0107', '')) -Because 'a person repeated across tiers is skipped once, blanks pass, tier 3 answers'
    Assert-Equal -Expected 'False|||store-missing|' `
        -Actual (Call-Vba 'Resolve' @('0999', '')) -Because 'a store absent from Site RPs is store-missing and returns False'
    Assert-Equal -Expected 'True|rp.one@example.com|the responsible party|resolved-primary|' `
        -Actual (Call-Vba 'Resolve' @('0999', '0101')) -Because 'the alternate (GL) store key is tried second'
    $reason = Call-Vba 'ResolveReason' @('0102')
    Assert-Equal -Expected $true -Actual ($reason -like '*escalated to tier 1*gone.two@example.com*') `
        -Because "an escalation explains itself (got: $reason)"

    # The prompt's own roster check: the default requester must be a live user too.
    Assert-Equal -Expected 'True'  -Actual (Call-Vba 'IsActiveCoupaUser' @('default.ok@example.com'))   -Because 'an active default passes'
    Assert-Equal -Expected 'False' -Actual (Call-Vba 'IsActiveCoupaUser' @('default.gone@example.com')) -Because 'an inactive default is refused'
    Assert-Equal -Expected 'False' -Actual (Call-Vba 'IsActiveCoupaUser' @('nobody@example.com'))       -Because 'an address not on the roster is refused'
    Assert-Equal -Expected 'False' -Actual (Call-Vba 'IsActiveCoupaUser' @(''))                         -Because 'a blank address is never a user'

    # Classification: clean resolutions are not warnings, everything else is one each.
    Assert-Equal -Expected 0 -Actual (Call-Vba 'WarningsFor' @('0101,0105'))      -Because 'clean resolutions record nothing'
    Assert-Equal -Expected 4 -Actual (Call-Vba 'WarningsFor' @('0102,0103,0104,0107')) -Because 'escalations and all-inactive are each reported'
    Assert-Equal -Expected 2 -Actual (Call-Vba 'WarningsFor' @('0106,0999'))      -Because 'no-contacts and store-missing are each reported'

    # Staleness: GeneratedOn older than 3 days warns, never blocks.
    Assert-Equal -Expected '' -Actual (Call-Vba 'Stale') -Because 'a roster generated today is fresh'
    foreach ($days in 3, 4, 10) {
        [void](Call-Vba 'SetupRoster' @('full', $days))
        $warn = Call-Vba 'Stale'
        if ($days -le 3) {
            Assert-Equal -Expected '' -Actual $warn -Because "a roster $days days old is within the threshold"
        } else {
            Assert-Equal -Expected $true -Actual ($warn -like "*$days days ago*") -Because "a roster $days days old warns (got: $warn)"
        }
        Assert-Equal -Expected 'True' -Actual (Call-Vba 'IsActiveCoupaUser' @('t1.two@example.com')) `
            -Because "a $days-day-old roster is still used"
        Assert-Equal -Expected 'False' -Actual (Call-Vba 'IsActiveCoupaUser' @('gone.two@example.com')) `
            -Because "a $days-day-old roster still excludes inactive users"
    }
    [void](Call-Vba 'SetupRoster' @('datetyped', 5))
    $warn = Call-Vba 'Stale'
    Assert-Equal -Expected $true -Actual ($warn -like '*5 days ago*') -Because "a date-typed stamp is read too (got: $warn)"
    [void](Call-Vba 'SetupRoster' @('undated', 0))
    Assert-Equal -Expected '' -Actual (Call-Vba 'Stale') -Because 'an undated roster is unknown, not stale'
    Assert-Equal -Expected 'True|8|' -Actual (Call-Vba 'RosterState') -Because 'an undated roster is still available'

    # Unavailable: missing, blank, header-only, undeclared.
    $cases = @(
        @{ Kind = 'none';       Text = "*Sheet 'Coupa Users' was not found*" },
        @{ Kind = 'blank';      Text = '*No email column was found*' },
        @{ Kind = 'headeronly'; Text = '*holds no active users*' }
    )
    foreach ($c in $cases) {
        [void](Call-Vba 'SetupRoster' @($c.Kind, 0))
        $parts = (Call-Vba 'RosterState').Split('|')
        Assert-Equal -Expected 'False' -Actual $parts[0] -Because "a '$($c.Kind)' roster is unavailable"
        Assert-Equal -Expected '0' -Actual $parts[1] -Because "a '$($c.Kind)' roster counts no users"
        Assert-Equal -Expected $true -Actual ($parts[2] -like $c.Text) -Because "the '$($c.Kind)' reason names the cause (got: $($parts[2]))"
        Assert-Equal -Expected $true -Actual ($parts[2] -like '*Every requester was accepted as active*') `
            -Because "the '$($c.Kind)' reason says outright that every address passed"
        Assert-Equal -Expected 'True' -Actual (Call-Vba 'IsActiveCoupaUser' @('nobody@example.com')) `
            -Because "a '$($c.Kind)' roster fails open"
        Assert-Equal -Expected 'True|gone.two@example.com|the responsible party|resolved-primary|' `
            -Actual (Call-Vba 'Resolve' @('0102', '')) -Because "with a '$($c.Kind)' roster the primary passes unchecked"
        Assert-Equal -Expected '' -Actual (Call-Vba 'Stale') -Because "an unavailable '$($c.Kind)' roster is not also reported stale"
    }
    [void](Call-Vba 'UnsetRosterKey')
    $parts = (Call-Vba 'RosterState').Split('|')
    Assert-Equal -Expected 'False' -Actual $parts[0] -Because 'a tenant with no coupa-users sheet key is unavailable'
    Assert-Equal -Expected $true -Actual ($parts[2] -like "*declares no 'coupa-users' sheet*Every requester was accepted as active*") `
        -Because "the undeclared reason says so (got: $($parts[2]))"
} finally {
    Remove-VbaHost -VbaHost $vba | Out-Null
    Remove-Item $stub -Force -ErrorAction SilentlyContinue
}
Write-AssertSummary
