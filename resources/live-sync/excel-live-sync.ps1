<#
.SYNOPSIS
    Read and write Power Query M in a workbook Excel already has open.

.DESCRIPTION
    Excel holds an open workbook with an exclusive WRITE lock, so rewriting the DataMashup part
    inside the .xlsx zip fails while the user is looking at the file. (Reading is fine - only
    writing is blocked, which is why extraction never needed the file closed.)

    This helper does not fight the lock. It asks the running Excel to make the change through
    Workbook.Queries(name).Formula, so the file on disk is never touched and the workbook is left
    DIRTY for the user to save.

    HOW IT FINDS THE WORKBOOK, and why not the obvious ways:

      Marshal.GetActiveObject("Excel.Application") returns ONE instance, whichever registered
      first. With two Excel instances the workbook can be in the other one, and we would report
      "not open" while the user is looking at it.

      Marshal.BindToMoniker(path) binds across instances, which sounds ideal. Measured: on a file
      that EXISTS BUT IS CLOSED it OPENS THE FILE. Silently opening somebody's workbook because we
      were checking whether it was open is unacceptable.

    So it enumerates the Running Object Table and binds only to a path ALREADY registered there.
    Excel registers every open workbook under its full path, so presence in the table IS the
    question "is this open, in any instance?", and binding an existing entry cannot start anything.

    MUST run under Windows PowerShell (powershell.exe). Marshal.GetActiveObject and the COM interop
    types used here do not exist in PowerShell 7 / .NET Core.

    Every response is one line of JSON on stdout, including failures. The caller never parses an
    error message or interprets an exit code.

.PARAMETER Action
    status - is this workbook open, and what queries does it hold
    write  - set the formulas supplied on stdin

.PARAMETER Path
    Full path of the workbook as it exists on disk.

.NOTES
    For 'write', the payload arrives on STDIN as JSON: [{ name, formula }, ...].
    Not a command-line argument and not a temp file - M contains quotes, newlines and backslashes,
    and it is the user's source code, which has no business being written to disk by us.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateSet('status', 'write')][string] $Action,
    [Parameter(Mandatory)][string] $Path
)

$ErrorActionPreference = 'Stop'

# UTF-8 ON THE WAY OUT, BECAUSE THE DEFAULT IS THE OEM CODEPAGE.
#
# This helper is spawned with windowsHide, so there is no console attached and [Console]::Output-
# Encoding falls back to the system OEM codepage - 437 on a US machine. Node reads our stdout as
# UTF-8. Any non-ASCII in a query name or an error message would be mangled on the way back.
#
# An interactive shell usually has 65001 already, which is exactly why this never showed up in
# manual testing: the bug only exists under the spawn conditions the extension actually uses.
try { [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding $false } catch { }

function Respond($object) {
    Write-Output ($object | ConvertTo-Json -Depth 6 -Compress)
    exit 0
}

function Fail([string] $code, [string] $message) {
    Respond @{ ok = $false; open = $false; error = $code; message = $message }
}

# --- Excel says "busy" far more often than anyone expects ------------------------------------
# A modal dialog, a recalculation, a cell in edit mode: any of these make COM calls fail with
# RPC_E_CALL_REJECTED (0x80010001) or RPC_E_SERVERCALL_RETRYLATER (0x8001010A). They are transient
# by definition, and retrying is the documented answer. Without this, live sync would appear to
# fail at random - which is exactly how flaky automation gets a reputation it cannot shake.
$script:BusyHResults = @(0x80010001, 0x8001010A, 0x80010005)

function Invoke-WithRetry {
    param([Parameter(Mandatory)][scriptblock] $Action, [int] $Attempts = 5)

    # $__retryAttempt, not $i. PowerShell resolves variables in a scriptblock through the SCOPE
    # CHAIN AT INVOCATION, so a loop variable in here SHADOWS the caller's variable of the same
    # name. With a plain $i, every `Invoke-WithRetry { $book.Queries.Item($i).Name }` read
    # Item(1) - a 29-query workbook reported the same query 29 times, which would then have been
    # diffed as 28 missing queries and fed to Queries.Add on names that already existed.
    for ($__retryAttempt = 1; $__retryAttempt -le $Attempts; $__retryAttempt++) {
        try {
            return & $Action
        } catch {
            $hr = $null
            $ex = $_.Exception
            while ($ex -and $null -eq $hr) {
                if ($ex -is [System.Runtime.InteropServices.COMException]) { $hr = $ex.HResult }
                $ex = $ex.InnerException
            }
            # Both sides are Int32. Casting to uint32 threw on every negative HRESULT, which is all of
            # them, so until 0.7.4 this retry never once ran.
            $busy = $hr -ne $null -and ($script:BusyHResults -contains $hr)
            if (-not $busy -or $__retryAttempt -eq $Attempts) { throw }
            Start-Sleep -Milliseconds (150 * $__retryAttempt)   # 150, 300, 450, 600 - Excel dialogs are brief
        }
    }
}

# POWERSHELL HIDES "BUSY". `$book.Queries` on an Excel that rejects the call is $null, not an error, so
# nothing retried and an open workbook looked like one with no queries and unsaved changes. Measured
# with a cell in edit mode. InvokeMember is the same read with the error left in.
function Assert-Answering($book) {
    try {
        $null = Invoke-WithRetry {
            [System.__ComObject].InvokeMember('Name', [Reflection.BindingFlags]::GetProperty, $null, $book, $null)
        }
    } catch {
        Fail 'excel-busy' $_.Exception.Message
    }
}

# --- find the workbook, without side effects --------------------------------------------------
try {
    $csPath = Join-Path $PSScriptRoot 'RunningObjects.cs.txt'
    if (-not (Test-Path $csPath)) { Fail 'helper-incomplete' "Missing $csPath" }
    Add-Type -TypeDefinition (Get-Content -Raw $csPath) -ErrorAction Stop
} catch {
    Fail 'interop-unavailable' $_.Exception.Message
}

try {
    $wanted = [System.IO.Path]::GetFullPath($Path)
} catch {
    Fail 'bad-path' $_.Exception.Message
}

# A workbook synced from OneDrive or SharePoint is NOT registered under the local path the user
# sees. Measured on a real machine:
#
#   the user's file : D:\OneDrive - medarms.com\Scripts\PowerQuery\PowerQueryFunctions.xlsx
#   the ROT entry   : https://<tenant>-my.sharepoint.com/personal/<user>/Documents/Scripts/
#                     PowerQuery/PowerQueryFunctions.xlsx
#
# Excel knows the file by its cloud identity; Explorer and VS Code know it by the synced path.
# An exact string match can never join those, so live sync silently declined for every file in a
# synced folder - which for a lot of people is every file they own.
#
# There is no API that maps one to the other, so match on what the two forms genuinely share: the
# trailing path segments. Score each candidate by how many segments agree from the right, require
# the filename itself to agree, and refuse a tie rather than guess at somebody's workbook.
function Get-SyncRootUrl {
    # PQ-38, reported by @RalfH100 in issue #11. A personal OneDrive records its UrlNamespace as just
    # https://d.docs.live.net, while Excel registers the workbook under https://d.docs.live.net/<CID>/...
    # so no workbook in a personal OneDrive could ever match.
    #
    # DECIDE BY HOST, NOT BY LibraryType. OneDrive for Business ALSO records LibraryType 'personal' and
    # a CID (a GUID) on its Business1 entry, and its UrlNamespace is already complete. Appending there
    # breaks every business OneDrive. Measured 2026-12-23 on a machine with both.
    param([Parameter(Mandatory)][string] $UrlNamespace, [string] $Cid)

    $url = $UrlNamespace.TrimEnd('/')
    if ($Cid -and $url -match '^https?://d\.docs\.live\.net$') { return "$url/$Cid" }
    return $url
}

function Get-OneDriveSyncRoots {
    # OneDrive records every sync root as MountPoint (local) + UrlNamespace (cloud). That IS the
    # mapping, maintained by the sync client itself, so there is no need to guess at one.
    $roots = @()
    $key = 'HKCU:\Software\SyncEngines\Providers\OneDrive'
    if (-not (Test-Path $key)) { return $roots }

    foreach ($sub in Get-ChildItem $key -ErrorAction SilentlyContinue) {
        $p = Get-ItemProperty $sub.PSPath -ErrorAction SilentlyContinue
        if ($p.MountPoint -and $p.UrlNamespace) {
            $roots += [pscustomobject]@{
                Mount = $p.MountPoint.TrimEnd('\')
                Url   = Get-SyncRootUrl -UrlNamespace $p.UrlNamespace -Cid $p.CID
            }
        }
    }
    # Longest mount point first, so a nested sync root wins over the parent it sits inside.
    @($roots | Sort-Object { $_.Mount.Length } -Descending)
}

function ConvertTo-CloudUrl {
    # The local path of a synced workbook, expressed as the URL Excel registers it under.
    param([Parameter(Mandatory)][string] $LocalPath, $Roots = (Get-OneDriveSyncRoots))

    foreach ($r in $Roots) {
        # The separator is part of the test: "D:\OneDrive" is a prefix of "D:\OneDrive - Contoso" and is
        # not its parent folder.
        if ($LocalPath.StartsWith($r.Mount + '\', [StringComparison]::OrdinalIgnoreCase)) {
            $rest = $LocalPath.Substring($r.Mount.Length).TrimStart('\')
            return ($r.Url + '/' + ($rest -replace '\\', '/'))
        }
    }
    return $null
}

# Find the workbook by IDENTITY. Never by resemblance.
#
# A synced workbook is registered under its cloud URL rather than the local path the user sees, so
# both forms have to be tried - but both are EXACT comparisons.
#
# THE PREVIOUS VERSION SCORED TRAILING PATH SEGMENTS, AND IT COULD NOT BE MADE SAFE. Measured on a
# real machine: C:\Users\...\Documents\PowerQuery\PowerQueryFunctions.xlsx matched an unrelated
# workbook open from OneDrive at .../Scripts/PowerQuery/PowerQueryFunctions.xlsx with a score of 2,
# because both end "PowerQuery\<same name>". The legitimate match scored 3. No threshold separates
# those two, and being wrong means writing somebody's queries into a different workbook.
#
# A false negative is an inconvenience. A false positive is data corruption. There is no scoring
# here on purpose.
function Get-ComparableName {
    # Canonical form for comparing two names that refer to the same document.
    #
    # This is still an EXACT comparison - it just removes differences that are not differences.
    # SharePoint team sites live under ".../Shared Documents/", and whether that space arrives as a
    # space or as %20 depends on who produced the string. Comparing the raw forms would silently
    # fail to find every team-site workbook.
    param([Parameter(Mandatory)][string] $Name)

    $n = $Name
    try { $n = [Uri]::UnescapeDataString($n) } catch { }
    $n = $n -replace '\\', '/'
    $n = $n.TrimEnd('/')
    return $n.ToLowerInvariant()
}

function Resolve-Workbook {
    param([Parameter(Mandatory)][string] $FullPath)

    $exact = [RunningObjects]::Get($FullPath)
    if ($null -ne $exact) { return @{ book = $exact; how = 'exact-path' } }

    # A workbook on a mapped network drive is registered under its UNC path, even when it was
    # opened through the drive letter. See NetworkPaths in RunningObjects.cs.txt for the receipt.
    $unc = [NetworkPaths]::ToUnc($FullPath)
    if ($null -ne $unc) {
        $byUnc = [RunningObjects]::Get($unc)
        if ($null -ne $byUnc) { return @{ book = $byUnc; how = 'exact-unc'; registeredAs = $unc } }
    }

    $url = ConvertTo-CloudUrl -LocalPath $FullPath
    if ($null -eq $url) { return $null }

    $byUrl = [RunningObjects]::Get($url)
    if ($null -ne $byUrl) { return @{ book = $byUrl; how = 'exact-cloud-url'; registeredAs = $url } }

    # Same identity, differently encoded. Compare canonical forms rather than raw strings.
    $wanted = Get-ComparableName -Name $url
    foreach ($name in [RunningObjects]::Names()) {
        if ($name -notmatch '\.xls[xmb]?$') { continue }
        if ((Get-ComparableName -Name $name) -ne $wanted) { continue }

        $obj = [RunningObjects]::Get($name)
        if ($null -ne $obj) {
            return @{ book = $obj; how = 'exact-cloud-url-normalized'; registeredAs = $name }
        }
    }

    return $null
}

$book = $null
$matchedHow = 'exact'
$registeredAs = $null
try {
    $resolved = Invoke-WithRetry { Resolve-Workbook -FullPath $wanted }
    if ($null -ne $resolved) {
        $book = $resolved.book
        $matchedHow = $resolved.how
        $registeredAs = $resolved.registeredAs
    }
} catch {
    Fail 'lookup-failed' $_.Exception.Message
}

if ($null -eq $book) {
    # Usually the ordinary answer: nobody has this file open, so use the on-disk writer.
    #
    # But there is a failure that LOOKS identical and is not. COM's Running Object Table is
    # partitioned by integrity level as well as by session, so an ELEVATED process cannot see the
    # registrations of a normal one. Run VS Code as administrator with Excel started normally (or
    # the reverse) and every workbook is invisible: live sync reports "not open" while the user is
    # staring at the file, and nothing in the message hints why.
    #
    # Measured here: an elevated shell saw zero ROT entries while Excel was plainly running.
    #
    # So when nothing matched, check whether Excel is running at all. If it is, say so - the caller
    # can tell the user something useful instead of "not open".
    $processes = @(Get-Process EXCEL -ErrorAction SilentlyContinue).Count
    $elevated = ([Security.Principal.WindowsPrincipal] `
        [Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
            [Security.Principal.WindowsBuiltInRole]::Administrator)

    # SAY WHAT WE COULD SEE, NOT ONLY WHAT WE COULD NOT. The network-drive case took three round
    # trips of hand-pasted diagnostics to find, because this response stated a conclusion ("not
    # open") and withheld the evidence: the workbook WAS registered, under a name we did not try.
    # One list of registered workbook names would have shown it at once.
    #
    # ABSENT, NOT EMPTY, WHEN THE TABLE COULD NOT BE READ. The extension reads an empty list as "Excel
    # runs and none of its workbooks are visible" and blames an integrity-level wall. A failed read is
    # not that evidence - it is no evidence - so it must fall through to the neutral message instead.
    # The first version turned a failure into @() and misdiagnosed it. (Copilot review, PR #8.)
    #
    # KEEP THIS A PLAIN ASSIGNMENT FROM THE METHOD CALL. PowerShell unrolls arrays that pass through the
    # pipeline, and an EMPTY array unrolls to $null - so wrapping this call in Invoke-WithRetry, an if-
    # expression or a pipeline turns "zero workbooks visible" back into "could not read the table",
    # silently. Measured on Windows PowerShell 5.1: plain assignment keeps string[0], and an if-
    # expression around the same call yields $null. A test runs this exact block from this file.
    $registered = $null
    try {
        $names = [RunningObjects]::Names()
        if ($null -ne $names) { $registered = @($names | Where-Object { $_ -match '\.xls[xmb]?$' }) }
    } catch {
        $registered = $null
    }

    Respond @{
        ok             = $true
        open           = $false
        excelProcesses = $processes
        elevated       = [bool]$elevated
        registered     = $registered
    }
}

Assert-Answering $book

# A ROT entry under a workbook path should be a Workbook, but a hostile or unexpected registration
# should not turn into a confusing COM error three lines later.
try {
    $null = Invoke-WithRetry { $book.Queries }
} catch {
    Fail 'not-a-workbook' "The object registered for this path does not expose Queries: $($_.Exception.Message)"
}

# --- status -----------------------------------------------------------------------------------
if ($Action -eq 'status') {
    try {
        $names = @()
        $count = Invoke-WithRetry { $book.Queries.Count }
        if ($null -eq $count) { Fail 'excel-busy' 'Excel stopped answering.' }
        for ($i = 1; $i -le $count; $i++) {
            $names += (Invoke-WithRetry { $book.Queries.Item($i).Name })
        }
        Respond @{
            ok           = $true
            open         = $true
            workbook     = (Invoke-WithRetry { $book.Name })
            fullName     = (Invoke-WithRetry { $book.FullName })
            saved        = [bool](Invoke-WithRetry { $book.Saved })
            # AutoSave changes what a live write MEANS: with it on, Excel commits the change within
            # seconds and closing without saving no longer undoes it. Measured, not assumed.
            # Unreadable on older builds, so absent rather than false when we cannot tell.
            autoSaveOn   = $(try { [bool](Invoke-WithRetry { $book.AutoSaveOn }) } catch { $null })
            queries      = $names
            matchedHow   = $matchedHow
            registeredAs = $registeredAs
        }
    } catch {
        Fail 'status-failed' $_.Exception.Message
    }
}

# --- write ------------------------------------------------------------------------------------
try {
    # READ THE PIPE AS UTF-8 EXPLICITLY. [Console]::In decodes with [Console]::InputEncoding, which
    # is the OEM codepage when no console is attached - and Node sends this payload as UTF-8.
    #
    # Measured: an em-dash is E2 80 94 in UTF-8, and those three bytes decoded as CP437 are the
    # literal string a user reported seeing in their round-tripped M. Any non-ASCII character has
    # the same problem - accented names, smart quotes, anything an AI agent wrote into a comment.
    #
    # A StreamReader with an explicit encoding does not consult the console at all, which is why it
    # is used here rather than assigning [Console]::InputEncoding - that assignment can itself throw
    # when stdin is redirected.
    $stdin  = [Console]::OpenStandardInput()
    $reader = New-Object System.IO.StreamReader($stdin, (New-Object System.Text.UTF8Encoding $false))
    $raw    = $reader.ReadToEnd()
} catch {
    Fail 'payload-unreadable' $_.Exception.Message
}

if ([string]::IsNullOrWhiteSpace($raw)) { Fail 'payload-missing' 'No payload on stdin.' }

try {
    # NOT @(... | ConvertFrom-Json). ConvertFrom-Json emits a JSON array as ONE pipeline object, so
    # @() wraps it into a single-element array holding the array; the loop then runs once with the
    # whole array bound, and $item.name becomes a COLLECTION of every name. That produced a query
    # literally called "StudentResults BrandNewQuery". Convert first, normalize shape second.
    $payload = ConvertFrom-Json $raw
    if ($null -eq $payload) { $payload = @() }
    elseif ($payload -isnot [object[]]) { $payload = @($payload) }
} catch {
    Fail 'payload-unparseable' $_.Exception.Message
}

$existing = @{}
try {
    $count = Invoke-WithRetry { $book.Queries.Count }
    if ($null -eq $count) { Fail 'excel-busy' 'Excel stopped answering.' }
    for ($i = 1; $i -le $count; $i++) {
        $q = Invoke-WithRetry { $book.Queries.Item($i) }
        $existing[$q.Name] = $q
    }
} catch {
    Fail 'queries-unavailable' $_.Exception.Message
}

$updated = @(); $added = @(); $skipped = @(); $failures = @(); $removed = @()

foreach ($item in $payload) {
    if (-not $item.name) { continue }
    if ($item.name -isnot [string]) {
        $failures += @{ name = "$($item.name)"; message = 'Query name was not a string; payload shape is wrong.' }
        continue
    }
    if ($null -eq $item.formula -or $item.formula -isnot [string]) {
        $failures += @{ name = $item.name; message = 'Formula was missing or not a string.' }
        continue
    }

    try {
        if ($existing.ContainsKey($item.name)) {
            $current = Invoke-WithRetry { $existing[$item.name].Formula }
            if ($current -cne $item.formula) {
                Invoke-WithRetry { $existing[$item.name].Formula = $item.formula }
                $updated += $item.name
            } else {
                # Any set marks the workbook dirty. Doing that for an identical value would put an
                # unsaved-changes dot on somebody's file for no reason.
                $skipped += $item.name
            }
        } else {
            Invoke-WithRetry { [void]$book.Queries.Add($item.name, $item.formula) }
            $added += $item.name
        }
    } catch {
        $failures += @{ name = $item.name; message = $_.Exception.Message }
    }
}

# PQ-37: full replace. The .m file IS the queries in the workbook, so a query here that the file
# does not contain is deleted - the same outcome the closed-file path has produced since 0.5.1 by
# rewriting the whole DataMashup part. Before PQ-37 this path reported extras and left them, which
# made the result depend on whether Excel happened to have the workbook open. Nobody chose that.
#
# Deleting LAST is deliberate: an edit that succeeded stays applied even if a delete then fails.
$wanted = @{}
foreach ($item in $payload) {
    if ($item.name -is [string] -and $item.name) { $wanted[$item.name] = $true }
}

# A payload with nothing in it would otherwise empty the workbook. That is never what a user means:
# it is an .m file that failed to parse, got truncated, or was never a section document. Refuse, and
# say so, rather than deleting every query because a file came back blank.
# psbase, because a hashtable's own ENTRIES win over its properties: with a query named `Keys` in the
# workbook, $existing.Keys is that query.
if ($wanted.psbase.Count -eq 0) {
    if ($existing.psbase.Count -gt 0) {
        $failures += @{
            name    = '(all queries)'
            message = "Refusing to delete all $($existing.psbase.Count) queries: the payload contained no queries at all. " +
                      'This is an empty or unparseable .m file, not a request to empty the workbook.'
        }
    }
} elseif ($failures.Count -gt 0) {
    # A RENAME IS A DELETE PLUS AN ADD. If the add just failed, deleting the old name would lose the
    # query altogether. Leave everything in place; the next clean sync removes what should go.
    $keep = @($existing.psbase.Keys | Where-Object { -not $wanted.ContainsKey($_) })
    if ($keep.Count -gt 0) {
        $failures += @{
            name    = '(removals)'
            message = "Nothing was removed because another query failed first. Still in the workbook: $($keep -join ', ')"
        }
    }
} else {
    foreach ($name in @($existing.psbase.Keys)) {
        if ($wanted.ContainsKey($name)) { continue }
        try {
            Invoke-WithRetry { $existing[$name].Delete() }
            $removed += $name
        } catch {
            # A query loaded to a table or the data model may refuse. That leaves the workbook
            # disagreeing with the file, which is the contract this slice exists to hold, so it is a
            # failure and not a note.
            $failures += @{ name = $name; message = "Could not delete: $($_.Exception.Message)" }
        }
    }
}

Respond @{
    ok         = ($failures.Count -eq 0)
    open       = $true
    matchedHow = $matchedHow
    workbook   = (Invoke-WithRetry { $book.Name })
    updated   = $updated
    added     = $added
    unchanged = $skipped
    removed   = $removed
    failures  = $failures
    dirty     = (-not [bool](Invoke-WithRetry { $book.Saved }))
    autoSaveOn = $(try { [bool](Invoke-WithRetry { $book.AutoSaveOn }) } catch { $null })
}
