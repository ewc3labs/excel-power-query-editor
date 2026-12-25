<#
.SYNOPSIS
    Swap a finished temporary file into a workbook's place, keeping everything about the workbook
    except its contents.

.DESCRIPTION
    Node can only rename. Measured 2026-12-24: a rename over an existing workbook drops its explicit
    permissions and its "downloaded from the internet" mark, and that mark is what makes Excel block
    macros. [IO.File]::Replace calls the Win32 ReplaceFile, which keeps both.

    The caller reads the file afterwards to see what happened, so this reports nothing on success.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string] $Source,
    [Parameter(Mandatory)][string] $Target,
    # What the workbook must still be. Starting PowerShell takes long enough for somebody to save it.
    [Parameter(Mandatory)][string] $OriginalSha256
)

$ErrorActionPreference = 'Stop'

# A virus scanner or OneDrive may briefly hold a file that was written a moment ago.
foreach ($wait in 200, 500, 0) {
    try {
        $hash = [System.Security.Cryptography.SHA256]::Create().ComputeHash([System.IO.File]::ReadAllBytes($Target))
        if ([System.BitConverter]::ToString($hash).Replace('-', '') -ne $OriginalSha256) {
            [Console]::Error.WriteLine('the workbook was changed by something else')
            exit 1
        }
        # [NullString], because PowerShell turns $null into '' and '' is not a valid backup name.
        [System.IO.File]::Replace($Source, $Target, [NullString]::Value)
        exit 0
    } catch {
        if ($wait -eq 0 -or -not (Test-Path -LiteralPath $Target)) {
            [Console]::Error.WriteLine($_.Exception.Message)
            exit 1
        }
        Start-Sleep -Milliseconds $wait
    }
}
