# InvoiceTrackerCore

Shared modules for the invoice tracker family. Consumed by variant repos
(`TenantA-tracker`, `TenantB-tracker`) at assembly time.

This repo holds no per-supplier facts. Everything that varies between suppliers is
declared by each variant in its own `TenantConfig.vb`.

## How consumption works

VBA has no linker or package manager. `Stack-VBFiles.ps1` is the module system: it
concatenates core `.vb` files and the variant's own `.vb` files into a single stacked
module the workbook imports.

Each variant keeps a copy of `Stack-VBFiles.ps1` in its root and runs it from there.
The canonical copy lives here — when it changes, copy it out to the variants.

Expected layout:

```
<parent>/
├── InvoiceTrackerCore/       ← this repo
├── TenantA-tracker/
└── TenantB-tracker/
```

Override the default with `-CorePath` if your layout differs.

## The shadow rule

When a variant file and a core file share a filename, **the variant wins** and the core
file is dropped from the stack. That is how a variant overrides a core module.

VBA has no namespaces, so stacking two files that both define `Sub Foo()` fails to
compile. Shadowing is the only safe override mechanism.

A shadow forks the module — it stops receiving core improvements. Prefer parameterizing
through `TenantConfig.vb`. Keep shadows rare and document them in the variant.

**Shadow paired modules together.** Some core modules share module-level state with a
sibling (`PauseThinking.vb` holds the saved state `RestoreThinking.vb` restores).
Shadowing only one half leaves the pair inconsistent — the override won't maintain the
state its sibling still depends on. Shadow both, or neither.

## Conventions for core modules

- **No `Option Explicit` outside `Header.vb`.** Every module is concatenated into one
  file, and VBA requires module-level options to precede all procedures. `Header.vb` is
  pinned first and owns them; an `Option Explicit` anywhere else lands mid-file and
  fails to compile.
- **Module-level declarations are hoisted for you.** VBA requires *every* module-level
  declaration before the first procedure, not just `Option Explicit` -- otherwise the build
  fails with "Only comments may appear after End Sub, End Function, or End Property". A
  module in the middle of the stack cannot satisfy that alone, so `Stack-VBFiles.ps1` lifts
  declarations into a header block at the top of the assembled file and reports which
  modules it moved. Declaring state in a core module is fine.
- **The stack is pasted into `ThisWorkbook`, a class module.** Avoid what VBA forbids as
  public members of an object module: `Public Const`, public fixed-size arrays,
  fixed-length strings, and `Declare`. `Private Const` and procedure-local `Const` are fine.
- **One module's filename must match what variants use**, since the shadow rule keys on
  filename. Splitting a core module into differently-named files defeats a variant's
  ability to override it.
- **Don't depend on the active sheet.** Take a worksheet parameter, or resolve one
  through `TenantSheetName()`.

## The Coupa Users roster

`CoupaUsers.vb` verifies every requester email against the active-Coupa-user report before it
reaches a flat file, because Coupa rejects an upload row whose requester is not a live user.

The roster is a **shared resource**, so it reaches each workbook the same way `BU List` does —
a Power Query against a SharePoint list on the team site, landing on a sheet
named by `TenantSheetName("coupa-users")` (currently `Coupa Users` in both variants).

Wiring up a variant workbook:

1. Publish the active-users report as a list on the team SharePoint site, so
   both trackers read one copy.
2. In the workbook: **Data → Get Data → From Online Services → From SharePoint Online List**,
   point it at `https://example.sharepoint.com/sites/TeamSite`, pick the list, and
   load it to a new sheet named to match `TenantSheetName("coupa-users")`. `BU List`'s existing
   query is the template — same site, same `SharePoint.Tables` source, `ApiVersion = 15`.
3. Nothing else. Core finds the columns itself.

Core resolves columns **by header name**, not position, because a refresh reorders and renames
freely. It accepts several spellings for each of the two columns that matter — see
`EmailHeaderNames` and `StatusHeaderNames` in `CoupaUsers.vb`. A roster with no recognizable
status column is treated as already filtered to active users, which is what an "active users
report" normally is.

If the sheet is absent, empty, or unreadable, verification is **unavailable** and every address
passes, with the reason reported once in the run's summary. A workbook not yet wired up must
still be able to export. See ADR-0005. Every unavailable reason (`CoupaUsersUnavailableReason`)
ends by saying that every requester was accepted as active and that Coupa may reject rows on
upload, so the summary line cannot be mistaken for a footnote.

A roster whose `GeneratedOn` stamp is more than 3 days old (`CoupaUsersStalenessDays`) is still
used, and `CoupaUsersStalenessWarning` returns a line for the summary. An undated roster is
unknown, not stale. Neither case blocks an export.

Each generator (TenantA, TenantB and TenantC) calls `ResetCoupaUsersCache` at the start of a
run and adds the unavailable reason or the staleness warning to its summary as a `Note:` line.
Tested by `tests\Test-RequesterResolution.ps1`, which also covers the `Site RPs` cascade below.

## The Site RPs sheet

`RequesterEmail.vb` resolves a requisition's requester from the sheet named by
`TenantSheetName("site-rps")`, walking `Email` → `Tier 1 email` → `Tier 2 email` →
`Tier 3 email` and taking the first that is an active Coupa user.

That sheet is built by `docs/power-query/site-rps.m` — paste it into each tracker's Power
Query Advanced Editor and name the query `Site RPs`. It joins two shared sources:

- **`BU List`** (the SharePoint list, already queried in both trackers) — the store list,
  store name, and BU
- **`Staff Directory.xlsx` / `Contacts`** on the same SharePoint site — tier 1/2/3
  contacts

`Vertical` is derived as BU `200` → `NS`, BU `250` → `NR`, else blank. Tier 1 is suppressed
for `NS` stores: for a full-line store the directory's tier 1 is the store-level AP person,
who is not the right requisition requester — tier 2 is. **That suppression is load-bearing.**
Remove it and every NS store starts raising requisitions for a different person.

### Why it is a query

It used to be a hand-typed store list plus XLOOKUP formulas into the directory. The links
drifted: TenantB's resolved to the SharePoint copy while TenantA's was hardcoded to
`C:\Users\<user>\Downloads\`, so the two trackers disagreed about the responsible party for
**100 stores** — invisibly, since nothing compared them. Shared facts fed by per-workbook
formulas will drift; shared facts fed by a query against a shared source cannot.

Adding a store now needs no worksheet editing in either tracker.

### Keeping it fresh

A query only changes the sheet when it is refreshed, and the directory behind it changes daily:
stores are inserted and contacts change. A store inserted in the evening has no row until someone
refreshes, and until then its bills fall back to the prompted default requester. Nothing in this
repo refreshes the query or records that it was refreshed, and from here it is not knowable whether
a given tracker's workbook refreshes on open, on a timer, or only by hand.
`DescribeSiteRpsRefreshSettings(wb)` reports what the workbook is configured to do.

`SiteRpsRefresh.vb` lets a tracker see that the sheet is old and refresh just that one query:

| Procedure | Purpose |
|---|---|
| `SiteRpsIsStale(wb)`, `SiteRpsAgeHours(wb)` | stale when never stamped or older than `TenantSiteRpsMaxAgeHours()`; age is -1 when unknown |
| `EnsureSiteRpsFresh(wb[, allowPrompt])` | refresh only if stale |
| `RefreshSiteRps(wb[, allowPrompt])` | refresh now |
| `StartSiteRpsRefresh`, `SiteRpsRefreshState` | refresh with a deadline, without blocking (below) |
| `SiteRpsOutcomeIsOk(code)`, `SiteRpsOutcomeText(code)` | the outcome as a fact and as a sentence to show |
| `NoteSiteRpsRefreshed(wb)` | stamp the sheet from a refresh path of your own |
| `StoresMissingFromSiteRps(wb, stores)` | the stores (a text array) with no usable contact, as a `, ` list |
| `SiteRpsRelevantEmailCheck(wb, store, email)` | `ok`, `not-a-contact`, `store-not-listed`, `no-email` or `sheet-unreadable` |

The outcome is one of `fresh`, `refreshed`, `failed-timeout` (asynchronous start only), `skipped-needs-user`, `failed-not-configured`,
`failed-busy`, `failed-refresh-error`, `failed-empty-result` or `failed-error`.
Every `failed-*` and `skipped-*` code means the sheet is still the old one. The procedures never
raise.

**Staleness is a max-age rule, and that is a deliberate fallback.** The object model gives no
usable signal without a refresh. `OLEDBConnection.RefreshDate` reads empty for a Power Query
connection. `RefreshOnFileOpen` and `RefreshPeriod` say what is configured, not what happened. The
directory's own modified time or row count sits behind the same SharePoint sign-in the query uses,
so reading it costs a round trip like the refresh it would avoid. So the module stamps the time
into the hidden workbook name `SiteRpsRefreshedAt` after each refresh it completes, and the sheet is
stale when that stamp is missing or older than the limit. That guarantees the sheet is no older
than the limit whenever a caller checks and the call is made. It does not see a directory change
inside the window, and it does not see a refresh done another way, which only costs a redundant
one.

**What a refresh does.** Only the one query's table is refreshed, never Refresh All. It runs in the
foreground, so a failure raises, is caught, and leaves the old rows. The old rows are also
snapshotted, so a refresh that succeeds with no rows has them restored (as text, so `0136` stays
`0136`). The sheet is unprotected only for the refresh, via `UnprotectSheetOn` and
`ProtectSheetOn`. Calculation, screen updating, events and alerts are paused and restored with
`PauseThinking` and `RestoreThinking`, and the connection's `BackgroundQuery` setting is put back.

**The foreground refresh cannot be timed out, so it can wait as long as Excel does.** A background
refresh started and then waited on from VBA never finishes: with `Application.Wait`, a `DoEvents`
loop (8 s, still refreshing, `AfterRefresh` never fired) or an `Application.Calculate` loop it stays
`Refreshing = True`, hidden or visible Excel, even for a two row local file.
`Application.CalculateUntilAsyncQueriesDone` lets it finish, but it blocks with no deadline, and
`Application.OnTime` does not fire during it. So `EnsureSiteRpsFresh` and `RefreshSiteRps` end when
Excel's own network and Power Query timeouts end them, or when the operator presses Esc.

**`SiteRpsAsyncRefresh.vb` gives a real deadline, by starting the refresh and returning.** Excel
only makes progress on a background refresh while it is idle, so the procedure starts it, returns,
and lets Excel finish it. The result arrives through the query table's `AfterRefresh` event and a
timer (`Application.OnTime`) cancels the refresh at the deadline.

| Procedure | Purpose |
|---|---|
| `StartSiteRpsRefresh(wb[, allowPrompt[, timeoutSeconds[, doneMacro]]])` | start; returns `running` or a final outcome code |
| `SiteRpsRefreshState()` | `""` never started, `running`, or the final outcome code |

Extra outcome code: `failed-timeout` (deadline passed, refresh cancelled, old rows kept). Measured on
a hidden Excel against a local file: an idle refresh finished in about 1 s with `Success = True`;
`OnTime` fired within 0.05 s of its time; `CancelRefresh` on a refresh set to take 20 s returned in
16 ms, `AfterRefresh` fired with `Success = False` right after, and the old rows were intact. A
cancel reports `Success = False` like a failure, so the module keeps its own timeout flag. A result
that arrives after an outcome is recorded is ignored, and a late timer after a finished refresh does
nothing. A second start while one runs returns `failed-busy`.

Rules this imposes on callers:

- **Return to Excel after starting. Do not wait in a loop.** A `DoEvents` wait does not work (above).
  A caller that must have fresh data before its next line uses the foreground `EnsureSiteRpsFresh`
  (no deadline), or passes `doneMacro`, the full name of a `Sub` taking the outcome as a `String`
  (for example `"ThisWorkbook.OnSiteRpsDone"`), and continues there. A missing macro is ignored.
- **Events must stay on.** With `Application.EnableEvents = False` the refresh finishes but
  `AfterRefresh` never fires (measured), so start turns events on and does not use `PauseThinking`.
  If something turns them off mid-refresh, the deadline records `failed-error` and writes no stamp.
- **The sheet stays unprotected until the refresh ends.** The done macro runs after it is protected.
- **A failed refresh can open a blocking Power Query dialog.** A missing source in a background
  refresh makes Power Query show a modal Excel dialog, `[DataSource.NotFound] File or Folder: Could
  not find file ...`. `Application.DisplayAlerts = False` does not suppress it (dialog still showing
  after 40 s with alerts off, in 3 of 3 runs), and Excel puts `DisplayAlerts` back to `True` when
  a macro ends anyway. While it shows, Excel rejects COM calls and neither `AfterRefresh` nor the
  deadline timer can finish the job until someone clicks OK. A cancel at the deadline does not
  remove it either. The foreground refresh raises instead of showing it. So the asynchronous start
  is safe for slow sources (cancelled at the deadline, no dialog) and for an operator who is
  present to click OK, and it is not a way to run a refresh unattended against a source that may
  fail outright.
- **An M-level timeout does not help this query.** `Web.Contents` accepts `[Timeout=...]` and it
  works, but Power Query retries, so `Timeout=3` raised after 17.8 s (three attempts), measured
  against a local server that answers after 20 s. `SharePoint.Files` documents only `ApiVersion`,
  and `Excel.Workbook` reads a binary already downloaded, so `docs\power-query\site-rps.m` has
  nothing to set. The `SharePoint.Files` behaviour itself was not measured (needs a live sign-in).
- Those dialogs are why the test suite never starts a real failing background refresh. It injects
  the `Success = False` result instead and guards that no dialog is left on screen.

**A refresh can open a sign-in or privacy dialog that code cannot see coming or suppress.** So a
refresh starts unattended only when the tenant declares `TenantSiteRpsUnattendedRefreshOk()` as
`True`, which it should do only after checking the query's credentials are saved. Otherwise it
starts only when the caller passes `allowPrompt:=True`, after a person has asked. With neither, the
outcome is `skipped-needs-user`.

Tenant inputs (ADR-0003). Every tenant that stacks core declares all of these, beside
`TenantSheetName("site-rps")`:

| Declaration | Purpose |
|---|---|
| `TenantSiteRpsQueryName()` | the query's name, for example `Site RPs` |
| `TenantSiteRpsTableName()` | the table's name, or `""` for the first query table on the sheet |
| `TenantSiteRpsMaxAgeHours()` | age at which the sheet is stale; zero or less means always |
| `TenantSiteRpsUnattendedRefreshOk()` | `True` only when a refresh cannot prompt |

A tracker calls it at open and before a batch. In `Workbook_Open`, silently:

```vba
Dim siteRpsOutcome As String
siteRpsOutcome = EnsureSiteRpsFresh(ThisWorkbook)
If Not SiteRpsOutcomeIsOk(siteRpsOutcome) Then _
    MsgBox SiteRpsOutcomeText(siteRpsOutcome), vbExclamation, "Site RPs"
```

Before processing a batch, with the operator present, and warning instead of silently falling back
to the default requester:

```vba
siteRpsOutcome = EnsureSiteRpsFresh(ThisWorkbook, True)
If Not SiteRpsOutcomeIsOk(siteRpsOutcome) Then
    If MsgBox(SiteRpsOutcomeText(siteRpsOutcome) & vbCrLf & vbCrLf & _
              "Continue with the old Site RPs?", vbYesNo + vbExclamation, "Site RPs") = vbNo Then Exit Sub
End If
missing = StoresMissingFromSiteRps(ThisWorkbook, storeNumbers)
If Len(missing) > 0 Then MsgBox "No Site RPs contact for: " & missing
```

Starting the refresh with a deadline instead (the caller returns to Excel; the continuation runs
from the done macro). In `ThisWorkbook`:

```vba
Dim siteRpsOutcome As String
siteRpsOutcome = StartSiteRpsRefresh(ThisWorkbook, True, 60, "ThisWorkbook.OnSiteRpsDone")
If siteRpsOutcome <> "running" Then OnSiteRpsDone siteRpsOutcome   ' could not start: final already
' ... and end the procedure here.

Public Sub OnSiteRpsDone(ByVal outcome As String)
    If Not SiteRpsOutcomeIsOk(outcome) Then _
        MsgBox SiteRpsOutcomeText(outcome), vbExclamation, "Site RPs"
    ' carry on with the work that needed fresh Site RPs
End Sub
```

`SiteRpsRelevantEmailCheck` answers `not-a-contact` when an invoice's `Relevant email` is not any
current contact for its store, so a tracker can flag a bill that is still addressed to someone who
has left the site. Store keys are compared as trimmed text exactly as given, so pass the same form
that `TryResolveSiteRequester` gets (`0136`, not `136`). Tested by `tests\Test-SiteRpsRefresh.ps1`,
which runs the real refresh path against a local CSV; what it cannot cover (a live sign-in prompt,
a refresh already in progress) is listed in its header.

## The requester warnings report

`RequesterWarnings.vb` collects the data-quality problems a run meets while working out who each
requisition belongs to, and writes them to:

```
%USERPROFILE%\Downloads\Coupa requester warnings YYYYMMDD.xlsx
```

Same folder and same date shape as `Coupa uploads YYYYMMDD.csv`, so both artifacts of one export sit
together. One sheet, eight columns:

```
Tracker Row | Store | Bill Ref | Issue | Requester Used | Tier | Inactive Skipped | Detail
```

with a frozen header row and AutoFilter across the used range. `Issue` is a closed set so it is
worth filtering on:

| Issue | Meaning |
| --- | --- |
| `NoSiteRPsRow` | the store is not on `Site RPs`, so the bill was skipped |
| `NoContactAtAnyTier` | listed, but no email in any of the four columns |
| `AllTiersInactive` | addresses exist, but none is an active Coupa user |
| `EscalatedPastInactive` | exported fine, but not under the site's own responsible party |
| `StoreNotInBUList` | the store has no GL code, so the bill was skipped |

**A clean run writes no file at all**, and `WriteRequesterWarningsReport` returns `""`. That is
deliberate: an empty report, or a file left from last week, would be read as this run's verdict.
No file means nothing to fix.

These warnings used to be concatenated into the generators' "Error Summary" `MsgBox`. That dialog
now carries a single line naming the count and the path. Tenant-specific warnings — TenantA's
blank bill codes, `INVOICE TYPE` problems, and the capitalize-or-expense and project-detail answers
— stay in the dialog, because they are decisions the operator was just asked about rather than rows
missing from a shared list.

`RecordRequesterOutcome` decides whether an outcome is a warning at all and what to label it, so
both tenants classify identically. It classifies from `TryResolveSiteRequester`'s `outcome` code,
never from its `reason` prose — otherwise rewording a warning would silently change the
classification.

## The credit chart of accounts

The Coupa instance keeps a separate chart of accounts for the credit entity, and a requisition line posts
to the one its business unit belongs to. A supplier site belongs to one chart too (its name ends in the
chart's name), and Coupa rejects a line whose supplier site and chart disagree. Core decides this in
`FlatFileHelpers.vb`, from configuration -- it contains no business unit or chart name of its own
(ADR-0006):

- `IsCreditBusinessUnit(bu)` reads `TenantCreditBusinessUnit()`; `ChartOfAccountNameForBU(bu)` returns
  `TenantChartOfAccountName(IsCreditBusinessUnit(bu))`.
- `SupplierSiteMatchesChart(supplierName, chartName)`: false only when the site's name ends in the *other*
  configured chart's name.
- `LineIdentityProblem(bu, supplierName, supplierNumber)`: `""` when a line can be uploaded, else why not
  -- the supplier has no credit supplier number (not every supplier does), or its site is for the other
  chart. Call it once a row's BU and supplier are known, and skip the row with the reason.

Every tenant declares `TenantCreditBusinessUnit` and both `TenantChartOfAccountName` values, even before
it has billed a credit row: an empty BU never matches, so a tenant that leaves it empty posts everything
to its normal chart. Supplier identity stays with the tenant (`TenantSupplierNumber(isCredit)` /
`TenantSupplierName(isCredit)`), returning `0` and `""` for `isCredit = True` when the supplier has no
credit identity. Tested by `tests\Test-FlatFileHelpers.ps1`.

## The requisition join key

`LookupReqs.vb` backfills the tracker's requisition number once Coupa has assigned one, joining
tracker rows to the "Coupa Reqs" import sheet. `ReqJoinKeyColumn()` resolves which tracker column
carries the value to join on: it prefers `TenantColLetter("req-join-key")` and falls back to
`TenantColLetter("submitted-invoice-number")` when a tenant declares no `req-join-key`.

`req-join-key` is for a tenant that raises a purchase order before any supplier document exists,
and so has no submitted invoice # to join on — it mints its own key instead. Reusing
`submitted-invoice-number` for that key would recreate the identity ambiguity ADR-0001 exists to
prevent.

The fallback is the compatibility guarantee: `TenantA-tracker` and `TenantB-tracker` need
no change to keep joining on the column they always used. Both now declare `req-join-key`
explicitly anyway, each naming its own existing submitted-invoice-number column — `O` for
TenantA, `J` for TenantB — so the declared value and the fallback agree for both today.

A tenant whose `req-join-key` entry is missing or broken degrades quietly to the
`submitted-invoice-number` fallback rather than failing loudly: every tenant's `TenantColLetter`
raises the same error for an unknown concept, and core has no way to tell that apart from a real
defect in the tenant's config.

A tenant with a credit BU (`TenantCreditBusinessUnit()` not empty) has two requisitions per key,
one for the credit BU's lines and one for the rest, both stamped with the same Supplier Part Number.
When the Coupa Reqs sheet has a `Supplier` column, `LookupReqs` classes each requisition by its
supplier site (a site ending in the credit chart, `TenantChartOfAccountName(True)`, is the credit
req) and joins a row only to a requisition of its own class, using `TenantColLetter("business-unit")`
and `IsCreditBusinessUnit`. A row whose class has no requisition stays blank, never borrowing the
other one. Several requisitions of the same class on one key still resolve to the first seen. A
tenant with no credit BU, or an export without a `Supplier` column, joins one requisition per key as
before. A tenant with a credit BU must declare `business-unit` in `TenantColLetter`.
`tests/Test-LookupReqsCreditSplit.ps1` locks this in.

A flat file that writes the Supplier Part Number as a number loses its leading zero in Coupa, so the
Coupa Reqs sheet can hold `906964326` where the tracker holds `0906964326`. `LookupReqs` therefore
tries the exact key first (with the class above). Only on a miss, and only when the tracker value
starts with `0`, it retries with the leading zeros dropped from the tracker value, in the same class.
The Coupa side is never stripped. A value with no leading zero, or one made only of zeros, never
retries. The same suite covers it. Keep the tracker's join column consistent, with every code keeping
its zero, so the fallback stays a safety net rather than the normal path.

`LookupReqs` is safe to run while the operator has an AutoFilter on the tracker. It reads whole
columns (a bulk read returns hidden rows too), finds the last row from `UsedRange` rather than
`End(xlUp)`, and writes back **only the cells it fills**. Under an active filter it writes one cell
at a time, because a bulk `Range.Value = array` there hands every visible cell the array's first
element. With no filter it writes each contiguous run of filled rows as one array. Both paths run
inside `PauseThinking`/`RestoreThinking`, since a per-cell write on a cloud workbook costs about 2 s
(about 840 fills took tens of minutes). Hidden rows are filled like any other, and the filter is left
on. `tests/Test-LookupReqsFiltered.ps1` locks this in.

Every REQ # it writes goes through `WriteIdentifier`, so it lands as **text** whatever type Coupa
Reqs held (a number becomes its digits, as `=TEXT(value,"0")` would). Identifiers are strings; only
amounts and dates are numbers.

## Normalizing identifier columns

`NormalizeIdentifierColumns.vb` keeps REQ #, invoice numbers, and payment # as text on the
tracker sheet, the same way `ConvertStoreNumbers.vb` zero-pads STORE #. Every Coupa-side sheet
(`Coupa Reqs`, `Coupa Invs`, `Coupa POs`) stores its key column as text; XLOOKUP/VLOOKUP/Match
never coerce a numeric key to match a text value, so a tracker identifier cell that lands as a
Number silently breaks every formula keyed on it.

`NormalizeIdentifierColumnsOn(ws, cols)` sweeps a sheet/column list with a bulk read/compute/
write per column, the same shape `ConvertStoreNumbers.vb` uses: one read of `.Value` and one
read of `.Formula` over the whole column, everything decided in memory (a cell is a formula
cell when its `.Formula` text starts with `"="`), then written back with one `NumberFormat =
"@"` plus `Value = array` write per maximal contiguous run of rows that actually need a change.
Formula cells are never marked as needing a change, so they're never inside a written range;
an already-normalized text cell, a WARRANTY-style marker, and a blank/Null/Error cell are the
same — none of them gets a format or value write, not just an unchanged one. On a first sweep
of an unnormalized column every row needs writing, so the whole column is one run and this
still collapses to a single bulk write; later sweeps naturally shrink to writing only what
changed. There is deliberately no separate "whole range in one shot, no formula cells" branch,
because that would write `NumberFormat`/`Value` to every cell in the range including ones that
never needed it — an earlier draft of this rewrite did exactly that, and it was caught in
review because a co-author-visible format write is exactly what guarantee #4 exists to prevent.
It finds each column's last row by reading the whole `UsedRange` extent and scanning for the
last non-blank cell in memory,
because both `End(xlUp)` and `Find` walk visible cells only and would miss a row an AutoFilter
is hiding — the same trap `MirrorInvoiceBlock.vb` documents. That same AutoFilter hiding also
makes a multi-row bulk *write* unreliable (confirmed directly: a written array can land on the
wrong visible row while a hidden row keeps its stale value), so whenever the sheet has an
active filter the sweep falls back to one write per changed cell instead of a bulk range write.
It never raises and never shows a dialog: on error it returns whatever it already normalized.

`NormalizeIdentifierColumns(announce, manageProtection)` is the entry point Refresh calls: it
resolves the tracker sheet via `TenantSheetName("tracker")` and the columns via
`TenantIdentifierColumns()`, mapping each through `TenantColLetter`. **Every tenant that stacks
core must declare `TenantIdentifierColumns()`** (ADR-0003) — an empty array is a valid,
explicit no-op for a tenant that has none configured yet. `manageProtection` follows
`ConvertStoreNumbers`'s convention exactly, and each `Refresh` passes it the same way.

## The fiscal calendar

`FiscalCalendar.vb` computes Acme's 4-5-4 retail fiscal calendar -- fiscal year
boundaries, week counts, month starts, and the reverse lookups from a date to its fiscal
year/week/month. It is pure computation: no worksheet, no workbook, no file, no network. That
matters because the calendar used to be looked up in a Finance-owned SharePoint workbook, which
meant every consumer inherited that file's availability and layout. This module instead derives
the whole calendar from one anchor rule -- fiscal year N ends on the Saturday closest to 31
January of year N+1 -- plus a repeating 4,5,4 week cycle per quarter, so nothing at run time
needs to read anything.

The rule is verified, not assumed: it reproduces all 46 published years, FY2005-FY2050, exactly,
checked against `fiscal-calendar-fixture.csv`. That fixture is a **test oracle, never a runtime
input** -- the module never reads it outside the test suite, so a missing or corrupted fixture
file cannot break a workbook in production, only weaken the tests that guard this module's next
change.

Run the two test suites from the repo root:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tests\Test-FiscalCalendar.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File tests\Test-DocumentModule.ps1
```

The first asserts the calendar logic itself against the fixture, injected into a throwaway
standard module. The second re-injects the same module into `ThisWorkbook`, a document (class)
module -- the kind every tenant stack actually pastes it into -- because a document module
forbids things a standard module allows, and this module could otherwise pass every logic
assertion and still fail to compile in production. See `tests/README.md` for why there are two
scripts and what each one does and does not prove.

## The accruals report

`GenerateAccrualsReport.vb` builds the finance accruals workbook (a 13-week `T - 3 mos.` sheet and a
`YTD` sheet, saved to Downloads) from the tracker sheet. It was TenantA's own module until it moved
here; the selection rules and column letters are now tenant config, so another tracker can adopt it
without forking the module.

**It is dormant unless the tenant opts in.** `TenantAccrualsEnabled()` must return `True`; otherwise
running it shows a notice and does nothing. A tracker that has not agreed accrual criteria with
finance should not get a report built on someone else's.

**Every tenant that stacks core must declare** (ADR-0003), because core calls them by name at compile
time:

| Declaration | Purpose |
|---|---|
| `TenantAccrualsEnabled()` | `True` to switch the report on |
| `TenantAccrualBusinessUnits()` | business units that accrue (an array of text) |
| `TenantAccrualExcludedInvoiceTypes()` | `INVOICE TYPE` values that never accrue, matched case-insensitively |
| `PickCutoffMonth(...)` | variant-owned shim for the clickable month picker; a stub returning `False` is valid |

A tenant that opts in must also declare these `TenantColLetter` concepts: `store-number`,
`business-unit`, `invoice-type`, `submitted-invoice-number`, `total`, `requisition-number`,
`requisition-status`, `purchase-order-number`, `order-date`, `purchase-order-status`,
`invoice-status`, `invoice-approval-date`, `notes`, and `request-date`, which is filtered on but not
reported: a row requested after the cut-off date's day is left off both sheets. A missing one is
reported by the report's own error handler, which also restores calculation and screen updating.

**The cut-off is a fiscal month, not a typed date.** The user picks from the fiscal months that have
already closed; the cut-off is that month's last day (a Saturday), shown for confirmation before the
run. The month list comes from `FiscalCalendar.vb`: it covers the fiscal year of the last closed
month, so in the first weeks of a fiscal year it is the previous year. The picker is two layers.
`PickCutoffMonth` is the variant-owned hook that shows a clickable `UserForm` (a button per month,
plus a box to type a month number or name); when it returns `False`, core asks with an `InputBox`
that takes the same number or name. Either way the answer goes through the same validation
(`AccrualMonthFromAnswer`), so the two routes cannot disagree.

The month arithmetic lives apart in `AccrualCutoff.vb`, pure computation over `FiscalCalendar.vb`, so
it is tested without a worksheet or tenant: `tests\Test-AccrualCutoff.ps1`. See `UserForm/README.md`
for the form and its naming rule.

## Batch tracking

`HashFile.vb`, `ProcessedBatchLog.vb` and `MoveProcessedFile.vb` let a tenant's `AddNewBills`
refuse a bill file it has already processed. The file is identified by SHA-256 of its bytes
(`certutil`), so a renamed or re-sent copy is still recognised.

`HashFile` returns `""` on any failure and never raises. Callers treat `""` as "stop before
opening the file".

`ProcessedBatchLog.vb` keeps the log on a hidden sheet inside the working tracker, named by
`TenantProcessedBatchSheet()`, one row per processed file: hash, file name, tenant, time, rows
added, rows skipped. The sheet is created on first write. Every tenant that stacks core must
declare `TenantProcessedBatchSheet()` and `TenantProcessedFolder()` (ADR-0003).

`MoveProcessedFile.vb` moves a finished file into the subfolder `TenantProcessedFolder()` names,
beside the file. A name collision gets a timestamp suffix. The move is cosmetic: an empty folder
name disables it, and a failed move is reported but changes nothing, since the hash log is the
record.

## Screening bill codes before import

`BillCodeScreen.vb`'s `ClassifyBillCodes` marks each incoming row `already-processed` (its code
is in the tracker's existing rows), `repeat-in-file` (its code is on more than one incoming row,
and the caller disallows that), or `""` (write it). It runs **before** any row is written, so
skipped rows never land and nothing has to be marked red or deleted. It knows nothing about bill
types: TenantA passes `allowRepeatsInFile = True` for monitoring bills, which legitimately put
one bill code on several store rows.

`MajorityBillCodes` / `ApplyMajorityBillCodes` run first, for monitoring bills only. Rows of one
all-digit code that arrive spelled differently (`0906963351` on most rows, `906963351` on a few,
because a number-typed source cell lost its zero) are rewritten to the spelling most rows use, as
text, so the screen and the tracker see one code. A tie, a non-digit code and a blank are left
alone. Repair and installation bills never repeat a code, so the caller skips them.
`tests/Test-BillCodeScreen.ps1` covers it.

## Mirroring a tracker into an archive

`MirrorInvoiceBlock.vb` replaces the rows of an archive sheet that belong to the current year,
those whose trailing `Source File` tag is in `ownedTags`, with a values-only copy of a tracker
sheet, and never touches any other row. It refuses, writing nothing and returning `-1`, when:
- the headers differ, or the archive has a column after `Source File`;
- the source has no `BILL CODE` header;
- the source is empty;
- either sheet has an active filter (`FilterMode = True`) -- see "Filters" below.

A `-1` from one of those refusals means the archive is untouched, but `-1` can also come from an
error raised mid-way through the delete-then-append (an error during the row deletes or the
append itself). That case can leave the archive with owned rows already deleted and their
replacements not yet appended -- a partial write, not a no-op. Callers cannot tell the two apart
from the return value alone and must not assume `-1` means nothing changed; the next successful
run repairs any partial write, because it always replaces the whole owned block again.

Owned rows are deleted and re-appended rather than the sheet being rewritten, because writing
a legacy text value such as `0175` back into a General cell converts it to a number. The
TenantA `SyncAllYears` wrapper supplies the SharePoint side.

**Filters.** A sheet with an active filter (`FilterMode = True`, meaning rows are currently
hidden by filter criteria) is refused outright, before any delete -- neither sheet is read,
deleted, or written. A filter is never cleared or changed to work around this: the archive is
shared, so its view must stay exactly as the caller left it.

In practice this refusal is a backstop, not the normal path: the TenantA `SyncAllYears`
wrapper clears AutoFilter criteria on both sheets before calling this routine, the same way
`Refresh` does, so `FilterMode` is normally already false by the time `MirrorInvoiceBlock` runs.

That refusal exists because the more surgical fix was tried first and measured, not assumed.
`End(xlUp)` walks like Ctrl+Up and returns the last *visible* row on a filtered sheet, which
would truncate a filtered source or leave filtered-out legacy rows in the archive unreplaced
(with their replacements appended on top of them). Swapping in
`Columns(col).Find(What:="*", ..., SearchDirection:=xlPrevious)` looked like the fix, on the
assumption that `Find` walks actual cell order and ignores hidden rows. Testing against a real
AutoFilter (`tests/Test-MirrorInvoiceBlock.ps1`) showed that assumption is wrong: `Find` skips
rows an AutoFilter is hiding just like `End(xlUp)` does, so it reproduced the same corruption
instead of fixing it. (`Find` *does* find a row hidden manually, via Format > Hide, unlike
`End(xlUp)` -- which is why `MibLastRow` still uses `Find` rather than reverting, even though it
cannot be trusted alone under an AutoFilter.) Refusing on `FilterMode` is the safe alternative
to a fix that only looks correct.

## Excluding a vendor's summary row from an import

`LastRealDataRow.vb` finds the real last data row of an imported bill export, excluding a
trailing "Grand Total"/"Subtotal" row a vendor's export tool appended — without assuming that
row is blank in any particular column. Two confirmed shapes already broke a single fixed-column
anchor: one export left `STORE #` blank and put `Grand Total` in `BILL CODE`; a later one puts
`Grand Total` directly in `STORE #` and leaves `BILL CODE` blank instead. There is no column
that is reliably blank on every vendor's summary row, so this judges the row's *shape* instead.

`RowValuesLookLikeSummary(rowValues, maxAmountInBlock[, moneyCols])` is the pure, testable core: three
independently weak signals — a cell whose whole trimmed text is a label like `Total` or
`Grand Total` (an exact match, not a substring, so a `TRANSACTION DETAILS` note that happens to
contain "totaled" doesn't trip it); the row is mostly blank; the row holds a dollar amount at
least as large as the largest amount anywhere else in the scanned block (true by construction
for a genuine grand total, and essentially never true of a single real line item). Any two
signals together call it a summary row; one alone does not, so a real row is never misclassified
just for being sparse, or for happening to hold this batch's single largest amount, or for a
free-text field containing "total" somewhere.

**Pass `moneyCols`.** The optional array of dollar-column numbers (`SUBTOTAL`, `SALES TAX`,
`TOTAL`) restricts the amount signal to those columns. Without it every column feeds the signal,
and a text invoice # like `"0906964326"` or a date serial like `46240` coerces to a "money" value
far larger than any footer total — so a footer with no label and nothing but its three amounts
(blank everywhere else) is never "the largest amount", ends up with only the sparse signal, and is
kept as a data row (the 2026-10-08 `STORE #` blank-cell rejection). Omitting it keeps the old
all-column scan; new callers should always pass it.

`LastRealDataRow(ws, rawLastRow, headerRow, firstCol, lastCol[, moneyCols])` (worksheet) and
`LastRealDataRowInArray(sourceData, rawLastRow, headerRow, firstCol, lastCol[, moneyCols])` (an already-loaded
2D array, e.g. from `LoadCoupaSourceData`) both walk upward from a caller's own coarse starting
guess, skipping a trailing blank row or one that looks like a summary row, and return the first
row that is neither. Both variants' `AddNewBills` use these instead of anchoring on a specific
column (`STORE #`, `BILL CODE`, `Ship To Site`, `Invoice`, all tried and each broken by some
vendor's export at one point or another).

## Design docs

Architecture decisions and the domain glossary live in `TenantA-tracker`:

- `CONTEXT.md` — domain glossary
- `docs/adr/0001` — the two invoice-number identities
- `docs/adr/0002` — why core is an independent sibling folder
- `docs/adr/0003` — TenantConfig as the single narrow interface
- `docs/adr/0004` — the shadow rule
- `docs/adr/0005` — the requester is the site's responsible party

Notes kept in this repo:

- `docs/selenium-late-binding.md` — why the `Selenium` reference should go away, and the
  "Selenium is not installed" guard that cannot currently fire
