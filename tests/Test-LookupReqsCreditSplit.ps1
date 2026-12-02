# Run: powershell -NoProfile -ExecutionPolicy Bypass -File tests\Test-LookupReqsCreditSplit.ps1
#
# A tenant with a credit BU has TWO requisitions per invoice key: a small one for the credit BU's
# lines (supplier site ends in the credit chart) and a main one for everything else. Both carry the
# same Supplier Part Number. LookupReqs used to keep the first one seen for the key, which put
# about 1,100 Securitas rows on the wrong req (2026-12-01). A row must join the req of its own class.
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$repo = Split-Path $PSScriptRoot -Parent
Import-Module (Join-Path $PSScriptRoot 'VbaHarness.psm1') -Force
Reset-AssertCounters

$stub = Join-Path $env:TEMP 'StubLookupCredit.vb'
@'
Public Function TenantSheetName(ByVal role As String) As String
    Select Case LCase$(Trim$(role))
        Case "tracker":    TenantSheetName = "Invoices"
        Case "coupa-reqs": TenantSheetName = "Coupa Reqs"
        Case Else: Err.Raise 5, "TenantSheetName", "Unknown role '" & role & "'."
    End Select
End Function
Public Function TenantColLetter(ByVal concept As String) As String
    Select Case LCase$(Trim$(concept))
        Case "req-join-key":       TenantColLetter = "M"
        Case "requisition-number": TenantColLetter = "R"
        Case "business-unit":      TenantColLetter = "B"
        Case Else: Err.Raise 5, "TenantColLetter", "Unknown '" & concept & "'."
    End Select
End Function
Public Function TenantSheetPassword() As String
    TenantSheetPassword = vbNullString
End Function
Public Function TenantCreditBusinessUnit() As String
    TenantCreditBusinessUnit = "302"
End Function
Public Function TenantChartOfAccountName(Optional ByVal isCredit As Boolean = False) As String
    If isCredit Then TenantChartOfAccountName = "Nordstrom Credit" Else TenantChartOfAccountName = "Nordstrom Inc"
End Function
Public Function Setup(ByVal withSupplierColumn As Boolean) As String
    Dim wsT As Worksheet, wsR As Worksheet
    Set wsT = ThisWorkbook.Sheets(1)
    wsT.Name = "Invoices"
    Set wsR = ThisWorkbook.Sheets.Add
    wsR.Name = "Coupa Reqs"

    ' Credit req listed FIRST for B1 and B2, which is what "first seen" used to pick.
    wsR.Range("A1").Value = "Req #": wsR.Range("C1").Value = "Supplier Part Number"
    If withSupplierColumn Then wsR.Range("D1").Value = "Supplier"
    wsR.Range("A2").Value = "100": wsR.Range("C2").Value = "B1"
    wsR.Range("A3").Value = "101": wsR.Range("C3").Value = "B1"
    wsR.Range("A4").Value = "200": wsR.Range("C4").Value = "B2"
    wsR.Range("A5").Value = "300": wsR.Range("C5").Value = "B3"
    wsR.Range("A6").Value = "301": wsR.Range("C6").Value = "B3"
    wsR.Range("A7").Value = "400": wsR.Range("C7").Value = "B4"
    If withSupplierColumn Then
        wsR.Range("D2").Value = "ACME_PO BOX 1_CITY_Nordstrom Credit (Active)"
        wsR.Range("D3").Value = "ACME_PO BOX 2_CITY_Nordstrom Inc (Active)"
        wsR.Range("D4").Value = "ACME_PO BOX 2_CITY_Nordstrom Inc (Active)"
        wsR.Range("D5").Value = "ACME_PO BOX 2_CITY_Nordstrom Inc (Active)"
        wsR.Range("D6").Value = "ACME_PO BOX 2_CITY_Nordstrom Inc (Active)"
        wsR.Range("D7").Value = "ACME_PO BOX 1_CITY_Nordstrom Credit (Active)"
    End If

    wsT.Range("B1").Value = "BU": wsT.Range("M1").Value = "KEY": wsT.Range("R1").Value = "REQ #"
    wsT.Range("B2").Value = "250": wsT.Range("M2").Value = "B1"   ' main row on a split key
    wsT.Range("B3").Value = "302": wsT.Range("M3").Value = "B1"   ' credit row on a split key
    wsT.Range("B4").Value = "302": wsT.Range("M4").Value = "B2"   ' credit row, key has no credit req
    wsT.Range("B5").Value = "250": wsT.Range("M5").Value = "B2"   ' main row, single main req
    wsT.Range("B6").Value = "250": wsT.Range("M6").Value = "B3"   ' two main reqs: first seen, as before
    wsT.Range("B7").Value = "250": wsT.Range("M7").Value = "B4"   ' main row, key has only a credit req

    ' Leading-zero fallback. Keys are written as text so the zeros survive in the cells.
    Dim r As Long, coupaRows As Variant
    coupaRows = Array(Array("500", "906964326", "Inc"), Array("610", "0600", "Inc"), _
                      Array("611", "600", "Inc"), Array("710", "0700", "Inc"), _
                      Array("720", "906964521", "Credit"), Array("721", "906964521", "Inc"), _
                      Array("730", "55", "Inc"))
    wsR.Range("A8:C14").NumberFormat = "@"
    For r = 0 To UBound(coupaRows)
        wsR.Cells(8 + r, 1).Value = coupaRows(r)(0)
        wsR.Cells(8 + r, 3).Value = coupaRows(r)(1)
        If withSupplierColumn Then
            wsR.Cells(8 + r, 4).Value = "ACME_PO BOX 2_CITY_Nordstrom " & _
                IIf(coupaRows(r)(2) = "Credit", "Credit", "Inc") & " (Active)"
        End If
    Next r
    wsT.Range("M8:M14").NumberFormat = "@"
    wsT.Range("B8").Value = "250": wsT.Range("M8").Value = "0906964326"   ' zero form, Coupa holds zero-less
    wsT.Range("B9").Value = "250": wsT.Range("M9").Value = "0600"         ' exact "0600" exists beside "600"
    wsT.Range("B10").Value = "250": wsT.Range("M10").Value = "700"        ' no leading zero: never adds one
    wsT.Range("B11").Value = "302": wsT.Range("M11").Value = "0906964521" ' fallback keeps the credit class
    wsT.Range("B12").Value = "250": wsT.Range("M12").Value = "0906964521" ' fallback keeps the main class
    wsT.Range("B13").Value = "302": wsT.Range("M13").Value = "055"        ' fallback, but no credit req
    wsT.Range("B14").Value = "250": wsT.Range("M14").Value = "000"        ' all zeros: nothing left to look up
    Setup = "ok"
End Function
Public Function ReadCell(ByVal ref As String) As String
    ReadCell = CStr(ThisWorkbook.Sheets("Invoices").Range(ref).Value)
End Function
Public Sub RunLookup()
    LookupReqs False, False
End Sub
'@ | Set-Content -LiteralPath $stub -Encoding UTF8

$sources = @(
    $stub,
    (Join-Path $repo 'LookupReqs.vb'),
    (Join-Path $repo 'FlatFileHelpers.vb'),
    (Join-Path $repo 'CoerceValues.vb'),
    (Join-Path $repo 'GetHeaderColumnIndexes.vb'),
    (Join-Path $repo 'UnprotectSheet.vb'),
    (Join-Path $repo 'ProtectSheet.vb'),
    (Join-Path $repo 'PauseThinking.vb'),
    (Join-Path $repo 'RestoreThinking.vb')
)

function Invoke-Case($withSupplier, $expected) {
    $vba = $null
    try {
        $vba = New-VbaHost -SourceFiles $sources
        Invoke-VbaFunction -VbaHost $vba -Name 'Setup' -Arguments @($withSupplier) -TimeoutSeconds 60 | Out-Null
        Invoke-VbaFunction -VbaHost $vba -Name 'RunLookup' -TimeoutSeconds 60 | Out-Null
        foreach ($ref in $expected.Keys) {
            $actual = Invoke-VbaFunction -VbaHost $vba -Name 'ReadCell' -Arguments @($ref) -TimeoutSeconds 60
            Assert-Equal -Expected $expected[$ref][0] -Actual $actual -Because $expected[$ref][1]
        }
    } finally { if ($vba) { Remove-VbaHost -VbaHost $vba | Out-Null } }
}

try {
    Invoke-Case $true ([ordered]@{
        'R2' = @('101', 'a main row takes the main req even though the credit req is listed first')
        'R3' = @('100', 'a credit-BU row takes the credit req')
        'R4' = @('',    'a credit-BU row with no credit req stays blank rather than borrow the main one')
        'R5' = @('200', 'a main row takes the only main req')
        'R6' = @('300', 'two main reqs on one key still resolve to the first seen')
        'R7' = @('',    'a main row with only a credit req stays blank')
        'R8' = @('500', 'zero-form tracker key falls back to the zero-less Coupa key')
        'R9' = @('610', 'exact match wins over the stripped match')
        'R10' = @('',   'a key with no leading zero never gains one')
        'R11' = @('720', 'fallback still joins the credit req for a credit row')
        'R12' = @('721', 'fallback still joins the main req for a main row')
        'R13' = @('',   'fallback does not borrow the other class')
        'R14' = @('',   'an all-zero key stays blank')
    })
    # Export without a Supplier column: nothing to class by, so the old first-seen rule applies.
    Invoke-Case $false ([ordered]@{
        'R2' = @('100', 'no Supplier column: first req seen for the key')
        'R3' = @('100', 'no Supplier column: credit rows get the same first req')
        'R4' = @('200', 'no Supplier column: single req')
    })
} finally { Remove-Item $stub -Force -ErrorAction SilentlyContinue }
Write-AssertSummary
