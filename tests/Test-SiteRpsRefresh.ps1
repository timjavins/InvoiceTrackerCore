# Run: powershell -NoProfile -ExecutionPolicy Bypass -File tests\Test-SiteRpsRefresh.ps1
#
# SiteRpsRefresh.vb against a throwaway workbook in the harness's own hidden Excel. The "directory"
# is a local CSV that a real Power Query reads, so the refresh path is the real one (a Mashup
# connection loaded to a table), but nothing here touches SharePoint, a sign-in, or a user workbook.
#
# Not covered, because it needs a live SharePoint or a credential prompt: a refresh that raises a
# sign-in or privacy dialog (the module cannot see one coming; the unattended opt-in gate is tested
# instead), a refresh already running ("failed-busy"), and whether the real workbook refreshes on
# open. Every fixture name and address below is invented.
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repo = Split-Path $PSScriptRoot -Parent
Import-Module (Join-Path $PSScriptRoot 'VbaHarness.psm1') -Force
Reset-AssertCounters

$work = Join-Path $env:TEMP ('SiteRpsTest-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $work | Out-Null

$stub = Join-Path $work 'StubSiteRpsTenant.vb'
@'
Private cfgSheet As String
Private cfgQuery As String
Private cfgTable As String
Private cfgMaxAge As Double
Private cfgUnattended As Boolean

' spec = sheet|query|table|maxAgeHours|unused|unattended
Public Function T_Config(ByVal spec As String) As String
    Dim p As Variant
    p = Split(spec, "|")
    cfgSheet = p(0)
    cfgQuery = p(1)
    cfgTable = p(2)
    cfgMaxAge = Val(p(3))
    cfgUnattended = (p(5) = "1")
    T_Config = "ok"
End Function

Public Function TenantSheetName(ByVal role As String) As String
    TenantSheetName = cfgSheet
End Function
Public Function TenantSheetPassword() As String
    TenantSheetPassword = "pw"
End Function
Public Function TenantSiteRpsQueryName() As String
    TenantSiteRpsQueryName = cfgQuery
End Function
Public Function TenantSiteRpsTableName() As String
    TenantSiteRpsTableName = cfgTable
End Function
Public Function TenantSiteRpsMaxAgeHours() As Double
    TenantSiteRpsMaxAgeHours = cfgMaxAge
End Function
Public Function TenantSiteRpsUnattendedRefreshOk() As Boolean
    TenantSiteRpsUnattendedRefreshOk = cfgUnattended
End Function

Public Function T_Refresh(ByVal allowPrompt As Boolean) As String
    T_Refresh = RefreshSiteRps(ThisWorkbook, allowPrompt)
End Function
Public Function T_Ensure(ByVal allowPrompt As Boolean) As String
    T_Ensure = EnsureSiteRpsFresh(ThisWorkbook, allowPrompt)
End Function
Public Function T_IsStale() As Boolean
    T_IsStale = SiteRpsIsStale(ThisWorkbook)
End Function
Public Function T_AgeHours() As Double
    T_AgeHours = SiteRpsAgeHours(ThisWorkbook)
End Function
Public Function T_SetStampHoursAgo(ByVal hours As Double) As String
    ThisWorkbook.Names.Add Name:="SiteRpsRefreshedAt", _
        RefersTo:="=" & Trim$(Str$(CDbl(Now) - hours / 24#)), Visible:=False
    T_SetStampHoursAgo = "ok"
End Function
Public Function T_Describe() As String
    T_Describe = DescribeSiteRpsRefreshSettings(ThisWorkbook)
End Function
Public Function T_Missing(ByVal storesJoined As String) As String
    T_Missing = StoresMissingFromSiteRps(ThisWorkbook, Split(storesJoined, "|"))
End Function
Public Function T_Email(ByVal store As String, ByVal email As String) As String
    T_Email = SiteRpsRelevantEmailCheck(ThisWorkbook, store, email)
End Function
Public Function T_OutcomeText(ByVal outcome As String) As String
    T_OutcomeText = SiteRpsOutcomeText(outcome)
End Function
Public Function T_OutcomeOk(ByVal outcome As String) As Boolean
    T_OutcomeOk = SiteRpsOutcomeIsOk(outcome)
End Function
Public Function T_State() As String
    T_State = Application.Calculation & "|" & Application.ScreenUpdating & "|" & _
              Application.EnableEvents & "|" & Application.DisplayAlerts & "|" & ThinkingIsPaused()
End Function
'@ | Set-Content -LiteralPath $stub -Encoding UTF8

$sources = @(
    $stub,
    (Join-Path $repo 'SiteRpsRefresh.vb'),
    (Join-Path $repo 'PauseThinking.vb'),
    (Join-Path $repo 'RestoreThinking.vb'),
    (Join-Path $repo 'ProtectSheet.vb'),
    (Join-Path $repo 'UnprotectSheet.vb'),
    (Join-Path $repo 'FindHeaderRow.vb'),
    (Join-Path $repo 'GetHeaderColumnIndexes.vb')
)

# Invented directory snapshots. A query holds a lock on the file it read, so each snapshot is its own
# file and the query is repointed between them.
$header = 'Store,Email,Tier 1 email,Tier 2 email,Tier 3 email'
$rowsV1 = @(
    '0136,pat.lee@example.com,,pat.lee@example.com,jo.kim@example.com',
    '0297,sam.ortiz@example.com,sam.ortiz@example.com,dana.cho@example.com,',
    '0500,,,,',
    '0600,N/A,,OPEN,'
)
$v1 = Join-Path $work 'dir-v1.csv'
$v2 = Join-Path $work 'dir-v2.csv'
$v3 = Join-Path $work 'dir-v3.csv'
$missing = Join-Path $work 'dir-missing.csv'
(@($header) + $rowsV1) | Set-Content -LiteralPath $v1 -Encoding UTF8
(@($header) + $rowsV1 + '0777,lee.park@example.com,,lee.park@example.com,kim.reyes@example.com') | Set-Content -LiteralPath $v2 -Encoding UTF8
(@($header) + $rowsV1 + '0777,lee.park@example.com,,lee.park@example.com,kim.reyes@example.com' + '0888,max.tran@example.com,,max.tran@example.com,ana.diaz@example.com') | Set-Content -LiteralPath $v3 -Encoding UTF8

function Get-Formula([string] $path, [string] $tail = 'T') {
    'let Source = Csv.Document(File.Contents("' + $path + '"),[Delimiter=",", Encoding=65001]), ' +
    'P = Table.PromoteHeaders(Source,[PromoteAllScalars=true]), ' +
    'T = Table.TransformColumnTypes(P,{{"Store",type text},{"Email",type text},{"Tier 1 email",type text},{"Tier 2 email",type text},{"Tier 3 email",type text}}) ' +
    'in ' + $tail
}

# One signature for the whole table body: each cell's type letter and value, so a text "0136" that
# turned into a number shows up as a difference.
function Get-BodySignature($lo) {
    $body = $lo.DataBodyRange
    if ($null -eq $body) { return '(no body)' }
    $cells = foreach ($v in $body.Value2) { if ($null -eq $v) { '~' } else { $v.GetType().Name.Substring(0, 1) + ':' + $v } }
    $cells -join '|'
}

$vba = New-VbaHost -SourceFiles $sources
try {
    $run = { param($n, $a) Invoke-VbaFunction -VbaHost $vba -Name $n -Arguments $a -TimeoutSeconds 90 }
    $wb = $vba.Workbook
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = 'Site RPs'

    [void] $wb.Queries.Add('Site RPs', (Get-Formula $v1))
    $conn = 'OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location="Site RPs";Extended Properties=""'
    $lo = $ws.ListObjects.Add(0, $conn, $true, 1, $ws.Range('A1'))
    $lo.Name = 'SiteRpsTable'
    $lo.QueryTable.CommandType = 2
    $lo.QueryTable.CommandText = 'SELECT * FROM [Site RPs]'
    $lo.QueryTable.BackgroundQuery = $false
    [void] $lo.QueryTable.Refresh($false)
    Assert-Equal -Expected 4 -Actual $lo.ListRows.Count -Because 'fixture loads four stores'

    $spec = { param($unattended, $maxAge = 12, $timeout = 30, $query = 'Site RPs', $table = '', $sheet = 'Site RPs')
              & $run 'T_Config' @("$sheet|$query|$table|$maxAge|$timeout|$unattended") | Out-Null }
    & $spec '0'

    # ---- staleness ----
    Assert-Equal -Expected $true -Actual (& $run 'T_IsStale' @()) -Because 'a workbook never stamped is stale'
    Assert-Equal -Expected -1 -Actual (& $run 'T_AgeHours' @()) -Because 'unknown age is -1'
    $settings = [string](& $run 'T_Describe' @())
    Assert-Equal -Expected $true -Actual ($settings -like "*refresh on open = no*") -Because "settings report refresh on open ($settings)"
    Assert-Equal -Expected $true -Actual ($settings -like "*timed refresh = off*") -Because "settings report no timer ($settings)"
    Assert-Equal -Expected $true -Actual ($settings -like "*SiteRpsTable*") -Because 'settings name the table'

    # ---- the unattended gate ----
    # Point the query at v2 (a new store 0777). A refresh that is not allowed must not pick it up.
    $wb.Queries.Item('Site RPs').Formula = (Get-Formula $v2)
    $before = Get-BodySignature $lo
    Assert-Equal -Expected 'skipped-needs-user' -Actual (& $run 'T_Ensure' @($false)) -Because 'stale, unattended not allowed, no prompt opt-in: skipped'
    Assert-Equal -Expected $before -Actual (Get-BodySignature $lo) -Because 'a skipped refresh leaves the data alone'
    Assert-Equal -Expected $true -Actual (& $run 'T_IsStale' @()) -Because 'still stale after a skip'
    Assert-Equal -Expected $false -Actual (& $run 'T_OutcomeOk' @('skipped-needs-user')) -Because 'skipped is not ok'
    Assert-Equal -Expected $true -Actual ([string](& $run 'T_OutcomeText' @('skipped-needs-user')) -like '*sign in*') -Because 'skipped text explains the sign-in'

    # ---- refresh success, and Application state ----
    $vba.Excel.DisplayAlerts = $true
    Assert-Equal -Expected 'refreshed' -Actual (& $run 'T_Ensure' @($true)) -Because 'allowPrompt refreshes a stale sheet'
    Assert-Equal -Expected 5 -Actual $lo.ListRows.Count -Because 'the new store arrived'
    Assert-Equal -Expected '0777' -Actual $ws.Range('A6').Value2 -Because 'the new store is on the sheet'
    Assert-Equal -Expected 'String' -Actual $ws.Range('A3').Value2.GetType().Name -Because 'store 0297 stays text'
    Assert-Equal -Expected '0297' -Actual $ws.Range('A3').Value2 -Because 'store 0297 keeps its leading zero'
    Assert-Equal -Expected $false -Actual (& $run 'T_IsStale' @()) -Because 'stamped after a refresh'
    $age = [double](& $run 'T_AgeHours' @())
    Assert-Equal -Expected $true -Actual ($age -ge 0 -and $age -lt 0.1) -Because "age is a few seconds ($age h)"
    Assert-Equal -Expected '-4105|True|True|True|False' -Actual (& $run 'T_State' @()) -Because 'calculation, screen, events, alerts restored; no pause left'
    Assert-Equal -Expected $false -Actual $lo.QueryTable.BackgroundQuery -Because 'BackgroundQuery put back'
    Assert-Equal -Expected $true -Actual ([string](& $run 'T_OutcomeText' @('refreshed')) -like '*refreshed*') -Because 'refreshed text'
    Assert-Equal -Expected $true -Actual (& $run 'T_OutcomeOk' @('refreshed')) -Because 'refreshed is ok'

    # ---- fresh: no refresh happens ----
    $wb.Queries.Item('Site RPs').Formula = (Get-Formula $v3)
    Assert-Equal -Expected 'fresh' -Actual (& $run 'T_Ensure' @($true)) -Because 'a fresh sheet is not refreshed'
    Assert-Equal -Expected 5 -Actual $lo.ListRows.Count -Because 'a fresh sheet does not pick up the newer source'

    # ---- max age, and an unattended-ok tenant refreshing without a prompt opt-in ----
    [void] (& $run 'T_SetStampHoursAgo' @(13))
    Assert-Equal -Expected $true -Actual (& $run 'T_IsStale' @()) -Because '13 hours old is past the 12 hour limit'
    [void] (& $run 'T_SetStampHoursAgo' @(11))
    Assert-Equal -Expected $false -Actual (& $run 'T_IsStale' @()) -Because '11 hours old is inside the limit'
    [void] (& $run 'T_SetStampHoursAgo' @(13))
    & $spec '1'
    Assert-Equal -Expected 'refreshed' -Actual (& $run 'T_Ensure' @($false)) -Because 'an unattended-ok tenant refreshes without the prompt opt-in'
    Assert-Equal -Expected 6 -Actual $lo.ListRows.Count -Because 'the second new store arrived'
    & $spec '0' 0
    Assert-Equal -Expected $true -Actual (& $run 'T_IsStale' @()) -Because 'a max age of zero is always stale'
    & $spec '0'

    # ---- failure keeps old data, old stamp, and Application state ----
    $good = Get-BodySignature $lo
    $goodFormula = $wb.Queries.Item('Site RPs').Formula
    $wb.Queries.Item('Site RPs').Formula = (Get-Formula $missing)
    [void] (& $run 'T_SetStampHoursAgo' @(20))
    $vba.Excel.DisplayAlerts = $true
    Assert-Equal -Expected 'failed-refresh-error' -Actual (& $run 'T_Refresh' @($true)) -Because 'a missing source file fails the refresh'
    Assert-Equal -Expected $good -Actual (Get-BodySignature $lo) -Because 'a failed refresh leaves every old cell, types included'
    Assert-Equal -Expected $true -Actual (& $run 'T_IsStale' @()) -Because 'the stamp did not move on a failure'
    Assert-Equal -Expected $true -Actual ([double](& $run 'T_AgeHours' @()) -gt 19) -Because 'the old stamp is kept'
    Assert-Equal -Expected '-4105|True|True|True|False' -Actual (& $run 'T_State' @()) -Because 'state intact after a failure'
    Assert-Equal -Expected $false -Actual $lo.QueryTable.BackgroundQuery -Because 'BackgroundQuery put back after a failure'
    Assert-Equal -Expected $false -Actual $lo.QueryTable.Refreshing -Because 'nothing left refreshing'
    Assert-Equal -Expected $false -Actual (& $run 'T_OutcomeOk' @('failed-refresh-error')) -Because 'a failure is not ok'
    Assert-Equal -Expected $true -Actual ([string](& $run 'T_OutcomeText' @('failed-refresh-error')) -like '*old contacts are still in place*') -Because 'failure text says the old data stays'

    # ---- failure on a protected sheet leaves it protected ----
    [void] $ws.Protect('pw')
    Assert-Equal -Expected 'failed-refresh-error' -Actual (& $run 'T_Refresh' @($true)) -Because 'failure on a protected sheet'
    Assert-Equal -Expected $true -Actual $ws.ProtectContents -Because 'the sheet is protected again after a failure'
    Assert-Equal -Expected $good -Actual (Get-BodySignature $lo) -Because 'data intact on a protected sheet after a failure'
    # ---- and success on a protected sheet works, and re-protects ----
    $wb.Queries.Item('Site RPs').Formula = $goodFormula
    Assert-Equal -Expected 'refreshed' -Actual (& $run 'T_Refresh' @($true)) -Because 'a protected sheet is unprotected for the refresh'
    Assert-Equal -Expected $true -Actual $ws.ProtectContents -Because 'the sheet is protected again after success'
    [void] $ws.Unprotect('pw')

    # ---- a slow source: the foreground refresh waits for it (it cannot be timed out) ----
    $wb.Queries.Item('Site RPs').Formula = (Get-Formula $v3 'Function.InvokeAfter(() => T, #duration(0,0,0,4))')
    Assert-Equal -Expected 'refreshed' -Actual (& $run 'T_Refresh' @($true)) -Because 'a slow source is waited for'
    Assert-Equal -Expected $good -Actual (Get-BodySignature $lo) -Because 'slow refresh result matches'
    $wb.Queries.Item('Site RPs').Formula = $goodFormula


    # ---- an empty result puts the old rows back, text intact ----
    $wb.Queries.Item('Site RPs').Formula = (Get-Formula $v3 'Table.FirstN(T,0)')
    Assert-Equal -Expected 'failed-empty-result' -Actual (& $run 'T_Refresh' @($true)) -Because 'a source returning no rows is refused'
    Assert-Equal -Expected 6 -Actual $lo.ListRows.Count -Because 'the old rows were restored'
    Assert-Equal -Expected $good -Actual (Get-BodySignature $lo) -Because 'restored rows match, 0136 still text'
    Assert-Equal -Expected 'String' -Actual $ws.Range('A2').Value2.GetType().Name -Because 'restored store 0136 is text'
    Assert-Equal -Expected '-4105|True|True|True|False' -Actual (& $run 'T_State' @()) -Because 'state intact after an empty result'
    $wb.Queries.Item('Site RPs').Formula = $goodFormula

    # ---- not configured ----
    & $spec '0' 12 30 'No Such Query'
    Assert-Equal -Expected 'failed-not-configured' -Actual (& $run 'T_Refresh' @($true)) -Because 'an unknown query is not configured'
    & $spec '0' 12 30 'Site RPs' 'NoSuchTable'
    Assert-Equal -Expected 'failed-not-configured' -Actual (& $run 'T_Refresh' @($true)) -Because 'an unknown table is not configured'
    & $spec '0' 12 30 'Site RPs' 'SiteRpsTable'
    Assert-Equal -Expected 'refreshed' -Actual (& $run 'T_Refresh' @($true)) -Because 'a named table is found'
    & $spec '0' 12 30 'Site RPs' '' 'No Such Sheet'
    Assert-Equal -Expected 'failed-not-configured' -Actual (& $run 'T_Refresh' @($true)) -Because 'an unknown sheet is not configured'
    Assert-Equal -Expected '-4105|True|True|True|False' -Actual (& $run 'T_State' @()) -Because 'state intact after a configuration failure'
    & $spec '0'

    # ---- missing stores ----
    Assert-Equal -Expected '0500, 0600, 0999' -Actual (& $run 'T_Missing' @('0136|0297|0500|0600|0777|0999|0136| ')) -Because 'unlisted and contactless stores, once each, blanks skipped'
    Assert-Equal -Expected '' -Actual (& $run 'T_Missing' @('0136|0297|0777|0888')) -Because 'nothing missing when every store has a contact'
    Assert-Equal -Expected '136' -Actual (& $run 'T_Missing' @('136|0297')) -Because 'keys are compared as text, so 136 is not 0136'
    & $spec '0' 12 30 'Site RPs' '' 'No Such Sheet'
    Assert-Equal -Expected '0136, 0297' -Actual (& $run 'T_Missing' @('0136|0297')) -Because 'an unreadable sheet means no store has a contact'
    & $spec '0'

    # ---- relevant email ----
    Assert-Equal -Expected 'ok' -Actual (& $run 'T_Email' @('0136', 'pat.lee@example.com')) -Because 'the responsible party is a contact'
    Assert-Equal -Expected 'ok' -Actual (& $run 'T_Email' @(' 0136 ', ' PAT.Lee@Example.com ')) -Because 'case and spaces are ignored'
    Assert-Equal -Expected 'ok' -Actual (& $run 'T_Email' @('0136', 'jo.kim@example.com')) -Because 'a tier 3 contact counts'
    Assert-Equal -Expected 'not-a-contact' -Actual (& $run 'T_Email' @('0136', 'former.owner@example.com')) -Because 'an address that is not a current contact'
    Assert-Equal -Expected 'not-a-contact' -Actual (& $run 'T_Email' @('0500', 'x.y@example.com')) -Because 'a listed store with no contacts has no match'
    Assert-Equal -Expected 'not-a-contact' -Actual (& $run 'T_Email' @('0600', 'N/A')) -Because 'N/A is not a contact'
    Assert-Equal -Expected 'store-not-listed' -Actual (& $run 'T_Email' @('9999', 'pat.lee@example.com')) -Because 'unlisted store'
    Assert-Equal -Expected 'no-email' -Actual (& $run 'T_Email' @('0136', ' ')) -Because 'blank address'
    & $spec '0' 12 30 'Site RPs' '' 'No Such Sheet'
    Assert-Equal -Expected 'sheet-unreadable' -Actual (& $run 'T_Email' @('0136', 'pat.lee@example.com')) -Because 'missing sheet'
    & $spec '0'
} finally { Remove-VbaHost -VbaHost $vba | Out-Null }

# The module is pasted into ThisWorkbook in production, a class module, so it must compile there too.
$vba = New-VbaHost -SourceFiles $sources -DocumentModule
try {
    [void] $vba.Workbook.T_Config('Site RPs|Site RPs||12|30|0')
    Assert-Equal -Expected $true -Actual ($vba.Workbook.T_IsStale()) -Because 'SiteRpsRefresh compiles and runs inside ThisWorkbook'
    Assert-Equal -Expected 'sheet-unreadable' -Actual ($vba.Workbook.T_Email('0136', 'a@example.com')) -Because 'the sheet readers compile in ThisWorkbook'
    Assert-Equal -Expected 'failed-not-configured' -Actual ($vba.Workbook.T_Refresh($true)) -Because 'the refresh path compiles in ThisWorkbook and reports a missing sheet'
} finally { Remove-VbaHost -VbaHost $vba | Out-Null }

try { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction Stop } catch { Write-Host "note: could not remove $work" }
Write-AssertSummary
