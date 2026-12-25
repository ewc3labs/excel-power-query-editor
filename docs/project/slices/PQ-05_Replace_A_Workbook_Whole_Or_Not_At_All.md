# PQ-05 — A workbook is replaced whole or not at all

**State:** 🟦 tested — dev PC, 2026-12-24 · **Est:** M · 🟩 needs the work PC's mapped drive

## The audit

Every place the extension writes a workbook:

| path | before | now |
| --- | --- | --- |
| closed-file sync | written over the workbook in place | `replaceWorkbook` |
| "Restore from backup?" | copied over it in place | `restoreWorkbook` |
| live sync | Excel writes, not us | unchanged |

Backups are written by us too, and a half-finished one was the worst case here: it was then offered
under "Restore from backup?", over a workbook that was fine.

## How it works

`src/safeWrite.ts` is the only code that writes a workbook. It finishes and checks the new file
beside the old one, confirms the workbook is still the one the sync read, then swaps.

**Why not a plain rename?** Measured on Windows: a rename drops the workbook's explicit permissions
**and its "downloaded from the internet" mark**, which is what makes Excel block macros. Win32
`ReplaceFile` keeps both. Node cannot call it, so `resources/safe-write/replace-file.ps1` does, for
about 0.4 seconds a sync.

On Mac and Linux it is a rename, after `cp -p` has copied the workbook's mode and access list onto
the new file. A bare rename dropped the access list, which could let more people read the workbook.

**It reads the file to learn what happened** instead of trusting an exit code. A swap can report
failure after working, and `ReplaceFile` has one failure that leaves no workbook at all.

**The one exception to temp-then-swap** is a folder that does not allow it: no new files, another
owner, PowerShell blocked. The workbook is then written in place, and put back if that fails.

## Also fixed here

- The zip was written uncompressed. 18 real workbooks went from 2.8 MB to 8.2 MB, a median of 3.3x.
- Write failures were reported as "the DataMashup format may have changed".

## Evidence

- `test/safeWrite.test.ts` makes each step fail: full disk, no swap, lost drive, failed cleanup. The
  safeguards were removed to check that the tests notice.
- Real personal and business OneDrive: uploaded after the swap, no conflict copies.
- A network path (`\\localhost\c$`), swapped. **Not a real server**, which is what the work PC is
  for.
