# Live Sync

Writing Power Query into a workbook Excel already has open.

**Windows and Excel only. Off by default** — and **edit a query in one place at a time**, see [One
editor at a time](#one-editor-at-a-time).

## The problem it removes

Excel holds an open workbook with an exclusive write lock. Editing a `.m` file and syncing while the
workbook is open used to produce *"the file is locked, close Excel and try again"* — so you closed
the workbook, synced, reopened it, found your place again, and lost your thread.

Live sync does not fight the lock. It asks Excel to make the change through Excel's own object
model, so the file on disk is never touched.

## Turning it on

```jsonc
"excel-power-query-editor.sync.liveWhenOpen": true
```

Then sync as normal. The extension decides per file, every time:

| | |
| --- | --- |
| Workbook **closed** | the file is rewritten directly, exactly as before |
| Workbook **open in Excel** | the change goes through Excel |
| Excel not running, or not this workbook | the file is rewritten directly |

There is nothing else to configure and no mode to remember being in.

## What happens when it works

The queries in the open workbook are updated in place, and **Excel shows unsaved changes** — the
same state as if you had typed the edit yourself. You save when you are ready, in Excel.

That is the part worth internalizing: **your file on disk has not changed.** If you close the
workbook without saving, the edit is gone from Excel and still present in your `.m` file.

**This holds only while AutoSave is off**, which for a local workbook it is. Cloud workbooks usually
have AutoSave on, and Excel then commits the change within seconds - see [AutoSave changes what
happens next](#autosave-changes-what-happens-next).

Three behaviors worth knowing:

- **Queries you did not touch are left alone.** A query whose M is already identical is not
  rewritten, so the workbook is not marked as modified for no reason.
- **A query in the workbook that is not in your `.m` file is deleted.** The `.m` file is the queries
  in the workbook — that is the whole contract. The log and the completion message both name every
  query removed, because a deletion is the one outcome you might not have intended. See [The file is
  authoritative](#the-file-is-authoritative).
- **New queries are added.** A `shared` binding with no matching query creates one.

## What it handles

Measured rather than assumed:

- **Several Excel instances at once.** Workbooks are located through the Running Object Table, so it
  does not matter which instance holds yours. This is the case that defeats most Excel automation,
  and the same split that stops you copying between two open workbooks.
- **OneDrive and SharePoint.** A synced workbook is registered by Excel under its cloud URL rather
  than the local path you see, and matching accounts for that.
- **Excel being busy.** While you are typing in a cell, or a dialog is open, Excel refuses every
  request. We retry for about a second and a half, then say so and change nothing. Press Enter or
  Esc, or close the dialog, and sync again.
- **A workbook that is not open.** Checking never opens anything.

## The file is authoritative

**The `.m` file is the queries in the workbook.** Sync makes the workbook match the file: queries
are updated, queries the file adds are created, and **a query in the workbook that the file does not
contain is deleted.**

This is the same on both write paths, open workbook or closed, and that is the point. **Before 0.7.4
it was not.** Syncing to a closed workbook replaced the whole document and removed such queries - as
it has since 0.5.1 - while live sync left them alone and wrote a log line. One command, one file,
opposite outcomes, decided by whether Excel happened to have the workbook open at that moment.
Nobody chose that; it fell out of two write paths built a year apart.

**Before 0.7.4, removing a query from a closed workbook also left Excel unable to read the rest** -
every query showed a blank name and formula. The M code was intact. Syncing that workbook again with
0.7.4 or later repairs it.

### What it means in practice

**Add a query by hand in Excel, and re-extract before you sync.** Otherwise the next sync removes
it, because your `.m` file does not know it exists. This is the same bargain any extract-and-sync
tool makes, and it is worth knowing once rather than discovering.

What protects you:

- **Every removal is named** - in the log, and in the completion message, for example
  `1 updated, 1 REMOVED: OldQuery`. The message lists the first five; the log lists all of them.
- **A backup is taken before every sync**, and on the live path too. `sync.requireSavedWorkbook` is
  on by default precisely so that backup is a true snapshot: it refuses to sync a workbook with
  unsaved changes in Excel, which is what makes the file on disk equal to what Excel is holding at
  the moment the backup is taken. [Backups](Backups.md) has the detail, and [Save the workbook
  first](#save-the-workbook-first) explains the refusal.
- **A file with no queries, or an unclosed quote or comment, is refused.** One missing `"` hides
  every query below it, and a missing query is a deleted one. The message names the line, and
  neither an open nor a closed workbook is touched.
- **So is anything else Excel could not read** - stray text between queries, say, or the same name
  twice. One of those in a closed workbook leaves every query in it blank.
- **Live sync also refuses a member without `shared`.** `Helper = 2;` is valid, and works when the
  workbook is closed, but Excel gives us no way to write one while it is open. It may also be a
  query that lost its `shared`.
- **If any query fails to write, nothing is deleted.** Otherwise a rename that went wrong would lose
  the query altogether.
- **A query that cannot be deleted is an error.** If Excel refuses to remove one, the workbook
  disagrees with your file, so it is reported as a failure rather than passed over.

### If the query was loaded to a table

**The table stays behind, holding the data it last loaded.** Deleting a query does not remove the
worksheet table or the workbook connection that fed it - those are separate things in the file, and
Excel leaves them. Measured on a real workbook: the workbook opens normally with no repair prompt
and nothing is corrupted, the cells still hold their last values as static data, and **refreshing
that table fails** with `The query '<name>' was not found.`

This is not new and not specific to live sync - syncing to a **closed** workbook has left the same
leftovers since `0.5.1`, because the queries and the tables live in different parts of the file.

**So if you remove a query from your `.m` file and it was loaded to a sheet, delete the table in
Excel too.**

**Renaming a query counts as removing it.** The new name arrives as a new query, and a table loaded
from the old one is left behind in the same way.

## One editor at a time

**Edit a given query in VS Code or in Excel's Power Query editor — never both at once.** This is the
one rule the feature asks you to hold in your head, and it is worth stating plainly because the
failure is quiet.

When you open a query in Excel's **Power Query editor** (or the Advanced Editor), Excel takes its
own copy of that M into the editor session. A live sync writes to the workbook's query, but the open
editor is not looking at the workbook any more — it is looking at its copy. So:

- your synced change **does not appear** in the open editor;
- **nothing says so.** There is no error, because from the workbook's point of view the write
  succeeded;
- whatever the editor holds **wins if you then click Done or Close & Load**, because Excel writes
  its copy back over yours.

That last point is the one to care about: not a corrupted file, but an edit silently discarded.

**So: close Excel's Power Query editor before you sync.** With it closed, the workbook is the only
copy and live sync behaves exactly as described above. This is the same rule that already applies to
a single query in any two editors at once; it is not peculiar to this extension, it is just easy to
forget when one of the editors is VS Code.

Worth noting what is *not* affected: the Power Query **ribbon tab**, the queries pane, a refresh in
progress, or having the workbook merely open. Only an open **editor on the query you are syncing**
holds a competing copy.

## What has not been tried

Untested, not known-broken:

Protected View · workbooks opened from a web link · co-authored files with AutoSave · `excel.exe /x`
· environments where group policy restricts automation · Office update channels other than Current.

The worst plausible failure is that live sync declines and the normal file path takes over — which
is what would have happened anyway. It cannot corrupt a workbook, because it never writes one.

## Save the workbook first

If the workbook has unsaved changes in Excel, live sync **declines** and asks you to save it.

That looks like an inconvenience and is the one place where a backup cannot help you. The backup
taken before a sync is a copy of the file **on disk** - the last saved state. Edits sitting unsaved
in Excel are in no file anywhere. Writing over them would destroy the only copy, while the backup
sat there looking like protection.

Saving on your behalf would be worse: it commits changes you may still have been deciding about. So
the extension says what is in the way and leaves the decision where it belongs.

Save in Excel, then sync. Once the workbook is clean, the backup genuinely covers the state you are
about to change.

### Turning it off

```jsonc
"excel-power-query-editor.sync.requireSavedWorkbook": false
```

There is a real workflow this gets in the way of: hammering on prototype queries in a scratch
workbook, where saving between every sync is friction for no benefit. If that is what you are doing,
turn it off.

Be clear about the trade. With it off, a sync you did not want cannot be undone from a backup - the
backup holds the last state **you** saved, not the state you were working in. The extension writes a
warning to the log each time it proceeds over unsaved changes, so a surprising result later has an
explanation.

Closed workbooks are unaffected either way: they are written to disk with a backup, as always.

### AutoSave changes what happens next

Workbooks in OneDrive and SharePoint usually have **AutoSave on**, and that changes the outcome
above. Measured on a real cloud workbook:

| | after the write | ~2s later | ~5s later | closed **without** saving |
| --- | --- | --- | --- | --- |
| **AutoSave on** | unsaved | **saved by Excel** | **written to disk** | **the change is still there** |
| **AutoSave off** | unsaved | unsaved | not written | the change is discarded |

So with AutoSave on there is **no review step**. Excel commits the change within a couple of
seconds, and closing without saving does not undo it. The extension says so in the message it shows
when the sync completes, rather than promising a review that will not happen.

**Your undo path is version history**, in OneDrive or SharePoint - which recovers the whole
workbook, not just the queries, and is the better tool anyway.

If you want the review step, turn AutoSave off for that workbook before syncing. On a local workbook
it is off already and the behavior above applies unchanged.

## Excel and VS Code must run at the same level

**This is a Windows limitation, not a missing feature.** COM partitions its running object table by
integrity level: a workbook open in an elevated Excel is invisible to a normal VS Code, and a
workbook open in a normal Excel is invisible to an elevated VS Code. Neither side can see across,
and no amount of code on our part changes that.

What the extension does about it is refuse to guess. It can prove the file is locked - the write
fails - but if it cannot reach whatever holds the lock, it says so and stops. It will **not** fall
back to a similarly named workbook it can see. That fallback used to exist, and on a real machine it
matched a workbook two directories away with the same name and would have written the wrong queries
into it.

Two ways forward, both yours to pick:

- **Run VS Code and Excel the same way**, normally for preference. Then live sync works.
- **Close the workbook.** With it closed the file is written directly, and none of this applies.

## Cloud workbooks are matched exactly

A workbook synced by OneDrive or SharePoint is registered by Excel under its **cloud URL**, not the
local path you see. The extension translates your local path to that URL using OneDrive's own
sync-root registration, then matches the two **exactly**.

There is deliberately no fuzzy matching. Comparing trailing path segments seems reasonable and is
not safe: `...\Documents\PowerQuery\Book.xlsx` and `.../Scripts/PowerQuery/Book.xlsx` agree on two
segments while being entirely different files. A false negative here means live sync declines and
you close the workbook. A false positive means your queries land in somebody else's workbook.

## When it does not work

Set the log level and look at one line:

```jsonc
"excel-power-query-editor.log.level": "debug"
```

**View → Output → Excel Power Query Editor**, then find:

```
Excel file is locked; live sync CAN/cannot handle it (available=…, excelProcesses=…)
```

That single line says which branch was taken and why. Common answers:

| What you see | What it means |
| --- | --- |
| `live sync CAN handle it` | it worked, or the failure is later — read on in the log |
| `available=false, not-windows` | live sync needs Windows |
| `Excel is running but this workbook is not visible` | usually VS Code and Excel at different elevation levels — COM hides running objects across integrity levels. Run both normally |
| `Workbook is not open in Excel` | the workbook really is not open. Check you are syncing the `.m` that matches the workbook you have open |

If it is none of those, [open an issue][open-an-issue] with that line.

## How it works

Excel exposes Power Query through its object model: `Workbook.Queries` is a collection, and each
query's `Formula` property — the M — is readable and writable. A helper script attaches to the
running Excel, finds the workbook, and sets the formulas.

The design, including the approaches that were rejected and why, is in
[design/live-sync-to-open-excel.md][design-live-sync-to].

[design-live-sync-to]: design/live-sync-to-open-excel.md
[open-an-issue]: https://github.com/ewc3labs/excel-power-query-editor/issues
