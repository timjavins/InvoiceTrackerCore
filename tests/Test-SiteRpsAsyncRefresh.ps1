# Run: powershell -NoProfile -ExecutionPolicy Bypass -File tests\Test-SiteRpsAsyncRefresh.ps1
#
# SiteRpsAsyncRefresh.vb (start, return, AfterRefresh event, OnTime deadline) in the harness's own
# hidden Excel. The directory is a local CSV read by a real Power Query; a slow source uses
# Function.InvokeAfter. The module holds a WithEvents variable, so it only loads into a class
# module: the host is a -DocumentModule host and every call is a COM method on the workbook.
# The test never waits inside VBA. It returns to Excel (here, PowerShell sleeping) and polls.
#
# Not covered: a real SharePoint hang or sign-in dialog (whether CancelRefresh frees it cannot be
# tested here), and Excel running with a visible window. Every name and address is invented.
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repo = Split-Path $PSScriptRoot -Parent
Import-Module (Join-Path $PSScriptRoot 'VbaHarness.psm1') -Force
Reset-AssertCounters

$work = Join-Path $env:TEMP ('SiteRpsAsyncTest-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $work | Out-Null

$stub = Join-Path $work 'StubAsyncTenant.vb'
@'
Private cfgUnattended As Boolean
Public doneCount As Long
Public doneOutcome As String

Public Function T_Config(ByVal unattended As Boolean) As String
    cfgUnattended = unattended
    doneCount = 0
    doneOutcome = ""
    T_Config = "ok"
End Function
Public Function TenantSheetName(ByVal role As String) As String
    TenantSheetName = "Site RPs"
End Function
Public Function TenantSheetPassword() As String
    TenantSheetPassword = "pw"
End Function
Public Function TenantSiteRpsQueryName() As String
    TenantSiteRpsQueryName = "Site RPs"
End Function
Public Function TenantSiteRpsTableName() As String
    TenantSiteRpsTableName = ""
End Function
Public Function TenantSiteRpsMaxAgeHours() As Double
    TenantSiteRpsMaxAgeHours = 12
End Function
Public Function TenantSiteRpsUnattendedRefreshOk() As Boolean
    TenantSiteRpsUnattendedRefreshOk = cfgUnattended
End Function

Public Function T_Start(ByVal allowPrompt As Boolean, ByVal timeoutSeconds As Double, ByVal doneMacro As String) As String
    T_Start = StartSiteRpsRefresh(ThisWorkbook, allowPrompt, timeoutSeconds, doneMacro)
End Function
Public Function T_State() As String
    T_State = SiteRpsRefreshState()
End Function
Public Sub T_Done(ByVal outcome As String)
    doneCount = doneCount + 1
    doneOutcome = outcome
End Sub
Public Function T_DoneReport() As String
    T_DoneReport = doneCount & "|" & doneOutcome
End Function
Public Function T_FireDeadline() As String
    SiteRpsDeadlineFired
    T_FireDeadline = SiteRpsRefreshState()
End Function
Public Function T_AppState() As String
    T_AppState = Application.Calculation & "|" & Application.ScreenUpdating & "|" & _
                 Application.EnableEvents & "|" & Application.DisplayAlerts & "|" & ThinkingIsPaused()
End Function
Public Function T_FakeAfterRefresh(ByVal ok As Boolean) As String
    srrQt_AfterRefresh ok
    T_FakeAfterRefresh = SiteRpsRefreshState()
End Function
Public Function T_Events(ByVal on1 As Boolean) As String
    Application.EnableEvents = on1
    T_Events = "ok"
End Function
Public Function T_Age() As Double
    T_Age = SiteRpsAgeHours(ThisWorkbook)
End Function
Public Function T_SetStampHoursAgo(ByVal hours As Double) As String
    ThisWorkbook.Names.Add Name:="SiteRpsRefreshedAt", _
        RefersTo:="=" & Trim$(Str$(CDbl(Now) - hours / 24#)), Visible:=False
    T_SetStampHoursAgo = "ok"
End Function
'@ | Set-Content -LiteralPath $stub -Encoding UTF8

$sources = @(
    $stub,
    (Join-Path $repo 'SiteRpsRefresh.vb'),
    (Join-Path $repo 'SiteRpsAsyncRefresh.vb'),
    (Join-Path $repo 'PauseThinking.vb'),
    (Join-Path $repo 'RestoreThinking.vb'),
    (Join-Path $repo 'ProtectSheet.vb'),
    (Join-Path $repo 'UnprotectSheet.vb'),
    (Join-Path $repo 'FindHeaderRow.vb'),
    (Join-Path $repo 'GetHeaderColumnIndexes.vb')
)

$header = 'Store,Email,Tier 1 email,Tier 2 email,Tier 3 email'
$rowsV1 = @(
    '0136,pat.lee@example.com,,pat.lee@example.com,jo.kim@example.com',
    '0297,sam.ortiz@example.com,sam.ortiz@example.com,dana.cho@example.com,',
    '0500,,,,',
    '0600,N/A,,OPEN,'
)
$v1 = Join-Path $work 'dir-v1.csv'
$v2 = Join-Path $work 'dir-v2.csv'
$missing = Join-Path $work 'dir-missing.csv'
(@($header) + $rowsV1) | Set-Content -LiteralPath $v1 -Encoding UTF8
(@($header) + $rowsV1 + '0777,lee.park@example.com,,lee.park@example.com,kim.reyes@example.com') | Set-Content -LiteralPath $v2 -Encoding UTF8

function Get-Formula([string] $path, [string] $tail = 'T') {
    'let Source = Csv.Document(File.Contents("' + $path + '"),[Delimiter=",", Encoding=65001]), ' +
    'P = Table.PromoteHeaders(Source,[PromoteAllScalars=true]), ' +
    'T = Table.TransformColumnTypes(P,{{"Store",type text},{"Email",type text},{"Tier 1 email",type text},{"Tier 2 email",type text},{"Tier 3 email",type text}}) ' +
    'in ' + $tail
}
function Get-BodySignature($lo) {
    $body = $lo.DataBodyRange
    if ($null -eq $body) { return '(no body)' }
    $cells = foreach ($v in $body.Value2) { if ($null -eq $v) { '~' } else { $v.GetType().Name.Substring(0, 1) + ':' + $v } }
    $cells -join '|'
}

# Excel rejects COM calls for a few seconds while it handles a failed refresh, so every poll retries.
function Get-VbaValue([scriptblock] $call) {
    for ($i = 0; $i -lt 360; $i++) {
        try { return (& $call) } catch {
            if ($_.Exception.Message -notlike '*0x80010001*' -and $_.Exception.Message -notlike '*0x8001010A*') { throw }
            Start-Sleep -Milliseconds 250
        }
    }
    throw 'Excel stayed busy for 90 s'
}
# Polls from outside VBA, so Excel is idle and the refresh can run.
function Wait-Final($wbk, [double] $maxSeconds) {
    $sw = [Diagnostics.Stopwatch]::StartNew()
    do {
        $s = [string](Get-VbaValue { $wbk.T_State() })
        if ($s -ne 'running') { break }
        Start-Sleep -Milliseconds 200
    } while ($sw.Elapsed.TotalSeconds -lt $maxSeconds)
    @{ State = $s; Seconds = $sw.Elapsed.TotalSeconds }
}

$vba = New-VbaHost -SourceFiles $sources -DocumentModule
try {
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
    $vba.Excel.DisplayAlerts = $false
    $appOk = '-4105|True|True|True|False'
    [void] $wb.T_Config($false)
    $v1Sig = Get-BodySignature $lo

    # ---- the gate needs no refresh ----
    Assert-Equal -Expected '' -Actual $wb.T_State() -Because 'no state before any start'
    Assert-Equal -Expected 'skipped-needs-user' -Actual $wb.T_Start($false, 30, '') -Because 'unattended not allowed, no prompt opt-in'
    Assert-Equal -Expected 'skipped-needs-user' -Actual $wb.T_State() -Because 'the skip is the recorded state'
    Assert-Equal -Expected $v1Sig -Actual (Get-BodySignature $lo) -Because 'a skip leaves the data alone'

    # ---- success: start returns at once, Excel finishes it while idle ----
    $wb.Queries.Item('Site RPs').Formula = (Get-Formula $v2)
    [void] $ws.Protect('pw')
    [void] $wb.T_SetStampHoursAgo(20)
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $r = $wb.T_Start($true, 30, 'ThisWorkbook.T_Done')
    $startMs = $sw.ElapsedMilliseconds
    Assert-Equal -Expected 'running' -Actual $r -Because 'start returns running'
    Assert-Equal -Expected $true -Actual ($startMs -lt 3000) -Because "start returned at once ($startMs ms)"
    Assert-Equal -Expected 'running' -Actual $wb.T_State() -Because 'state is running right after start'
    Assert-Equal -Expected $appOk -Actual $wb.T_AppState() -Because 'events on, nothing paused while running'
    Assert-Equal -Expected $false -Actual $ws.ProtectContents -Because 'the sheet is open for the refresh'
    Assert-Equal -Expected 'failed-busy' -Actual $wb.T_Start($true, 30, '') -Because 'a second start while running is refused'
    Assert-Equal -Expected 'running' -Actual $wb.T_State() -Because 'the refused start does not touch the running state'
    $f = Wait-Final $wb 30
    Assert-Equal -Expected 'refreshed' -Actual $f.State -Because "the refresh finished while Excel was idle ($([math]::Round($f.Seconds,1)) s)"
    Assert-Equal -Expected 5 -Actual $lo.ListRows.Count -Because 'the new store arrived'
    Assert-Equal -Expected '0136' -Actual $ws.Range('A2').Value2 -Because 'store 0136 keeps its leading zero'
    $age = [double]$wb.T_Age()
    Assert-Equal -Expected $true -Actual ($age -ge 0 -and $age -lt 0.1) -Because 'the stamp was written'
    Assert-Equal -Expected $true -Actual $ws.ProtectContents -Because 'the sheet is protected again'
    Assert-Equal -Expected $false -Actual $lo.QueryTable.BackgroundQuery -Because 'BackgroundQuery put back'
    Assert-Equal -Expected $false -Actual $lo.QueryTable.Refreshing -Because 'nothing left refreshing'
    Assert-Equal -Expected $appOk -Actual $wb.T_AppState() -Because 'application state intact after finish'
    Assert-Equal -Expected '1|refreshed' -Actual $wb.T_DoneReport() -Because 'the done macro ran once with the outcome'
    $afterOk = Get-BodySignature $lo

    # ---- a late timer after a finished refresh does nothing ----
    Assert-Equal -Expected 'refreshed' -Actual $wb.T_FireDeadline() -Because 'a late deadline after success is a no-op'
    Assert-Equal -Expected $afterOk -Actual (Get-BodySignature $lo) -Because 'and the data is untouched'
    Assert-Equal -Expected '1|refreshed' -Actual $wb.T_DoneReport() -Because 'and the done macro did not run again'
    [void] $ws.Unprotect('pw')

    # ---- a failed refresh keeps old rows and stamp ----
    # A real failing source (a missing file) is NOT used here: a failed background refresh makes Power
    # Query show a modal dialog ("[DataSource.NotFound] ...") that DisplayAlerts = False does not
    # suppress and that blocks Excel until someone clicks OK. So the failure is injected: a slow
    # refresh is started, the AfterRefresh handler is called with Success False, and the real refresh
    # is then cancelled from outside. That tests everything the module does with a failure.
    $wb.Queries.Item('Site RPs').Formula = (Get-Formula $v2 'Function.InvokeAfter(() => T, #duration(0,0,0,20))')
    [void] $wb.T_SetStampHoursAgo(20)
    [void] $wb.T_Config($true)
    Assert-Equal -Expected 'running' -Actual $wb.T_Start($false, 0, 'ThisWorkbook.T_Done') -Because 'an unattended-ok tenant starts without the prompt opt-in, no deadline'
    Assert-Equal -Expected 'failed-refresh-error' -Actual $wb.T_FakeAfterRefresh($false) -Because 'AfterRefresh with Success False is failed-refresh-error'
    Assert-Equal -Expected $afterOk -Actual (Get-BodySignature $lo) -Because 'old rows kept after a failure'
    Assert-Equal -Expected $true -Actual ([double]$wb.T_Age() -gt 19) -Because 'the stamp did not move on a failure'
    Assert-Equal -Expected $appOk -Actual $wb.T_AppState() -Because 'application state intact after a failure'
    Assert-Equal -Expected '1|failed-refresh-error' -Actual $wb.T_DoneReport() -Because 'done macro told the failure'
    Assert-Equal -Expected 'failed-refresh-error' -Actual $wb.T_FakeAfterRefresh($true) -Because 'a late result after the outcome is recorded is ignored'
    $lo.QueryTable.CancelRefresh()
    for ($i = 0; $i -lt 40 -and $lo.QueryTable.Refreshing; $i++) { Start-Sleep -Milliseconds 250 }
    Assert-Equal -Expected $false -Actual $lo.QueryTable.Refreshing -Because 'the stray refresh was cancelled'
    Start-Sleep -Seconds 1
    Assert-Equal -Expected 'failed-refresh-error' -Actual $wb.T_State() -Because 'the real late AfterRefresh did not overwrite it'
    for ($i = 0; $i -lt 12 -and $lo.QueryTable.BackgroundQuery; $i++) { Start-Sleep -Milliseconds 500 }
    Assert-Equal -Expected $false -Actual $lo.QueryTable.BackgroundQuery -Because 'BackgroundQuery put back after a failure once the stray refresh ended'

    # ---- an empty result puts the old rows back ----
    $wb.Queries.Item('Site RPs').Formula = (Get-Formula $v2 'Table.FirstN(T,0)')
    [void] $wb.T_Config($false)
    Assert-Equal -Expected 'running' -Actual $wb.T_Start($true, 30, '') -Because 'start on an empty-result query'
    $f = Wait-Final $wb 30
    Assert-Equal -Expected 'failed-empty-result' -Actual $f.State -Because 'no rows is refused'
    Assert-Equal -Expected $afterOk -Actual (Get-BodySignature $lo) -Because 'old rows restored, text intact'

    # ---- a missing done macro never raises ----
    $wb.Queries.Item('Site RPs').Formula = (Get-Formula $v2)
    Assert-Equal -Expected 'running' -Actual $wb.T_Start($true, 30, 'ThisWorkbook.NoSuchMacro') -Because 'start with a done macro that does not exist'
    $f = Wait-Final $wb 30
    Assert-Equal -Expected 'refreshed' -Actual $f.State -Because 'a missing done macro does not disturb the outcome'

    # ---- a slow source is cancelled at the deadline ----
    $wb.Queries.Item('Site RPs').Formula = (Get-Formula $v2 'Function.InvokeAfter(() => T, #duration(0,0,0,20))')
    [void] $ws.Protect('pw')
    [void] $wb.T_SetStampHoursAgo(20)
    [void] $wb.T_Config($false)
    $before = Get-BodySignature $lo
    Assert-Equal -Expected 'running' -Actual $wb.T_Start($true, 3, 'ThisWorkbook.T_Done') -Because 'start the slow refresh with a 3 s deadline'
    $f = Wait-Final $wb 15
    Assert-Equal -Expected 'failed-timeout' -Actual $f.State -Because 'the deadline cancelled it'
    Assert-Equal -Expected $true -Actual ($f.Seconds -lt 9) -Because "cancelled promptly, not after the 20 s source ($([math]::Round($f.Seconds,1)) s)"
    Assert-Equal -Expected $before -Actual (Get-BodySignature $lo) -Because 'old rows kept after a timeout'
    Assert-Equal -Expected $true -Actual ([double]$wb.T_Age() -gt 19) -Because 'the stamp did not move on a timeout'
    Assert-Equal -Expected $false -Actual $lo.QueryTable.Refreshing -Because 'nothing left refreshing after the cancel'
    Assert-Equal -Expected $true -Actual $ws.ProtectContents -Because 'protected again after a timeout'
    for ($i = 0; $i -lt 12 -and $lo.QueryTable.BackgroundQuery; $i++) { Start-Sleep -Milliseconds 500 }
    Assert-Equal -Expected $false -Actual $lo.QueryTable.BackgroundQuery -Because 'BackgroundQuery put back after a timeout (within the retry window)'
    Assert-Equal -Expected $appOk -Actual $wb.T_AppState() -Because 'application state intact after a timeout'
    Assert-Equal -Expected 'failed-timeout' -Actual ([string]$wb.T_DoneReport()).Split('|')[1] -Because 'done macro told the timeout'
    Start-Sleep -Seconds 2
    Assert-Equal -Expected 'failed-timeout' -Actual $wb.T_State() -Because 'a late AfterRefresh does not overwrite the timeout'
    Assert-Equal -Expected 'failed-timeout' -Actual $wb.T_FireDeadline() -Because 'a late deadline after the timeout is a no-op'
    [void] $ws.Unprotect('pw')

    # ---- the state is reusable: a new start after a final outcome works ----
    $wb.Queries.Item('Site RPs').Formula = (Get-Formula $v2)
    Assert-Equal -Expected 'running' -Actual $wb.T_Start($true, 30, '') -Because 'start again after a timeout'
    $f = Wait-Final $wb 30
    Assert-Equal -Expected 'refreshed' -Actual $f.State -Because 'and it completes'

    # ---- events switched off mid-refresh: the deadline records the loss ----
    [void] $wb.T_SetStampHoursAgo(20)
    Assert-Equal -Expected 'running' -Actual $wb.T_Start($true, 4, '') -Because 'start, then something turns events off'
    [void] $wb.T_Events($false)
    $f = Wait-Final $wb 20
    [void] $wb.T_Events($true)
    Assert-Equal -Expected 'failed-error' -Actual $f.State -Because 'a result lost to disabled events becomes failed-error at the deadline'
    Assert-Equal -Expected $true -Actual ([double]$wb.T_Age() -gt 19) -Because 'and no stamp is written'

    # ---- not configured ----
    $wb.Queries.Item('Site RPs').Delete()
    Assert-Equal -Expected 'failed-not-configured' -Actual $wb.T_Start($true, 30, '') -Because 'a missing query is not configured'
    Assert-Equal -Expected 'failed-not-configured' -Actual $wb.T_State() -Because 'and that is the state'

    # ---- outcome texts for the new codes ----
    Assert-Equal -Expected $true -Actual ([string]$wb.SiteRpsOutcomeText('failed-timeout') -like '*too long*') -Because 'timeout text'
    Assert-Equal -Expected $true -Actual ([string]$wb.SiteRpsOutcomeText('running') -like '*being refreshed*') -Because 'running text'
    Assert-Equal -Expected $false -Actual $wb.SiteRpsOutcomeIsOk('failed-timeout') -Because 'timeout is not ok'
    # ---- no dialog is left on screen by this run ----
    Add-Type -AssemblyName UIAutomationClient
    $cond = New-Object Windows.Automation.PropertyCondition([Windows.Automation.AutomationElement]::ProcessIdProperty, [int]$vba.ExcelProcessId)
    $dialogs = @([Windows.Automation.AutomationElement]::RootElement.FindAll([Windows.Automation.TreeScope]::Children, $cond) |
        Where-Object { $_.Current.ClassName -eq 'NUIDialog' -and -not $_.Current.IsOffscreen })
    Assert-Equal -Expected 0 -Actual $dialogs.Count -Because 'no modal dialog is showing in the test host'
} finally { Remove-VbaHost -VbaHost $vba | Out-Null }

try { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction Stop } catch { Write-Host "note: could not remove $work" }
Write-AssertSummary
