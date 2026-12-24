# PQ-37 — One write contract: the `.m` file is the queries in the workbook

**State:** 🟦 tested — real Excel, dev PC, through the Sync command, 2026-12-24 · **Est:** M ·
Minted 2026-11-17 · **Supersedes** `PQ-22`–`PQ-27` and
`design/selective-extract-and-sync-authority.md`

## The decision

**Both write paths do full replace.** A query in the workbook that is not in the `.m` file is
**deleted**, whether the workbook is open or closed.

The contract is one sentence: **the `.m` file is the queries in the workbook.** Extract to get the
current state, sync to make the file the state. Hand-rolled a query in Excel? Re-extract or lose it
on the next sync — the same bargain every extract/sync tool makes, and the backup is there.

## Why this, and not the manifest

`PQ-22`–`PQ-27` proposed a `// Queries:` manifest in the `.m` header so a document could declare
itself partial, with a second menu command to write one, a confirmation setting, and an error path
for manifest/document disagreement. Six slices. It was the right answer to the question *"how do we
let both behaviors coexist?"* — and that question was never asked by a user.

**Three things decided against it:**

**1. The deleting behavior is the proven one.** File sync has replaced the whole DataMashup since
`0.5.1`, across 5,527 installs, for over a year. No report of a lost hand-rolled query exists.
"Reported, never deleted" is the novelty, it exists only on the live path, and it is the sole reason
the two paths disagree. The design doc framed live sync's behavior as the cautious one to preserve;
the field evidence points the other way.

**2. 6,000 users have asked for one feature, and it is live sync.** Nobody asked to select queries à
la carte. Turning *"extract all the queries"* and *"make these the queries"* into a selection UI
with a manifest format is scope we invented, talked ourselves partway out of, and would then have
had to support in the file format forever.

**3. The window is now.** Live sync is on the pre-release channel; stable is still `0.5.1`. Ship
`0.8.0` with "reported, never deleted" and it becomes the shipped contract for every one of those
users — changing it afterwards is a breaking change needing a migration note. Today it costs a
changelog line.

## Why the backup genuinely covers it

This was checked rather than assumed, because it is the load-bearing claim.

[`src/extension.ts`][sync-command] takes the backup **before** the live-sync branch, deliberately —
the comment there reads *"A live write leaves the workbook dirty rather than changing the file, but
the user may well save it - and then the on-disk state has changed with no backup, which is not a
trade this project makes."* And `sync.requireSavedWorkbook` (**on by default**) refuses to sync a
workbook with unsaved changes in Excel. So at the moment the backup is taken, the file on disk
**is** what Excel holds, and the backup is a true pre-deletion snapshot on the live path as well as
the closed one.

Two documented exceptions, both pre-existing and both already in [Live Sync][live-sync]:

| | what the backup holds |
| --- | --- |
| `requireSavedWorkbook: false` | the last state **you** saved, not what you were working in |
| AutoSave on (cloud workbooks) | Excel commits in ~2s; the undo path is version history, not the backup |

**Keep `requireSavedWorkbook` on by default.** It is not a convenience setting — it is what makes
full replace safe on the live path.

## What this does NOT fix

**Editing one query in two places.** With Excel's Power Query editor open on a query, Excel holds
its own copy of that M; a sync writes the workbook, the editor never shows it, and *Close & Load*
writes Excel's copy back. Full replace changes nothing here — the edit is still quietly discarded.

That is a **documentation** fix, it is already written (*"One editor at a time"* in [Live
Sync][live-sync], the README, the User Guide and the setting description), and it stays separate
from this slice. The two problems were adjacent enough to merge by accident; they have different
resolutions.

## What to build

| | |
| --- | --- |
| **Live path deletes** | `WorkbookQuery.Delete` for every query in the workbook absent from the payload |
| **Say what was removed** | names in the log **and** in the completion message — the loud half of `PQ-25`, with no setting and no modal |
| **Closed path** | unchanged; it already does this |

**No setting.** `sync.confirmQueryRemoval` was `PQ-25`; a modal is intolerable under watch mode,
which syncs on every save. Loud reporting gives the same protection without a prompt — and deletions
are rare enough that a named list in the completion message is read rather than dismissed.

## The bench result — 2026-11-17, real Excel on the dev PC

**`WorkbookQuery.Delete` succeeds on a query with a loaded table behind it. It does not fail — it
orphans.** Measured on a workbook built for the purpose: one connection-only query, one loaded to a
worksheet table through `Microsoft.Mashup.OleDb.1`, one survivor.

| | |
| --- | --- |
| `Delete()` on the connection-only query | **OK** |
| `Delete()` on the loaded-to-table query | **OK** — no error, no prompt |
| the survivor | untouched |
| `xl/connections.xml` entry | **left behind** |
| the `ListObject` and its data in the sheet | **left behind**, as static cells |
| reopening the workbook | **no repair prompt, no corruption** |
| refreshing the orphaned table | fails: `The query 'LoadedToTable' was not found.` |

So the hazard is not corruption and not a silent wrong answer. It is a **leftover table holding the
last data it loaded**, whose refresh says exactly what is wrong.

### And it is not new

The closed-file path has done precisely the same thing since `0.5.1`. The DataMashup lives in
`customXml/item1.xml`; the connection, the query table and the table are **separate parts**
(`xl/connections.xml`, `xl/queryTables/queryTable1.xml`, `xl/tables/table1.xml`). Rewriting the
DataMashup cannot touch them, so removing a query that way leaves the same orphan it leaves here.

**This settles the only question that gated the slice.** Live delete is not introducing a hazard; it
is reaching the same end state as the path 5,527 installs have been using for a year. Cleaning up
orphaned connections and tables is a separate improvement that would apply to **both** paths, and it
is not this slice.

## Reopened 2026-12-23: the parser had become a way to delete queries

Full replace turned *"the parser did not see this query"* into *"delete it"*, and nobody had asked
what the parser misses. Probed before release, the 2026-11-17 version deleted good queries for:

| the `.m` file | what live sync deleted |
| --- | --- |
| one unclosed `"` or `/*` | every query below it |
| `shared Umsätze = ...` (valid, unquoted) | that query |
| two queries on one line, or `=` on the next line | the second one |

It also claimed that an empty file was refused. **It was not:** the guard sat in the helper, which
the extension never reached with an empty payload, and a header-only file would still have emptied a
closed workbook.

**The rule now: anything the scanner cannot account for stops the sync.**

- **Text Excel cannot read, and a file with no queries**, are refused by both writers. Measured on a
  closed workbook: stray text, a duplicate name, or a comment between `shared` and the name each
  leave *every* query blank.
- **A member without `shared`** (`B = 2;`) is refused by live sync only. Excel evaluates one, so the
  on-disk writer stores it, unless the workbook lists it as a query, when it has lost its `shared`.
- **The backup is taken just before the write**, so refusals repeated under watch cannot push real
  backups out of retention.
- An unclosed quote can pair with a later one and look balanced by the end of the file. A query
  found *inside* a string is only a hint, because a string may legitimately contain that text. It is
  refused when what follows the closing quote cannot be valid M, or when the sync would delete that
  query.
- **Names are decoded the way Excel does it.** `#"A#(0020)B"` is the query `A B`. Read literally, it
  would delete `A B` and add a misnamed copy. (Both points: Codex review of PR #12.)
- **Nothing is deleted if any write failed.** A rename is a delete plus an add.
- **The unsaved-changes check runs whenever the live path is used.** It used to run only when the
  file looked locked, which `watch.checkExcelWriteable: false` turns off.

The earlier "all green" runs had skipped the real-Excel suite, because Excel was open on the
machine. **A green run with pending tests has not tested live sync.**

## Done means

- [x] live sync deletes workbook queries absent from the `.m` file, and names them
- [x] both writers leave the same queries from the same `.m` file — only true since [`PQ-40`][pq-40]
- [x] deletion tested for connection-only, loaded-to-table and loaded-to-data-model queries
- [x] each bad file above deletes nothing, through the Sync command, in real Excel
- [x] docs and changelog say what the code does
- [ ] 🟩 used on Wilson's work PC from the 0.7.4 pre-release

[live-sync]: ../../Live_Sync.md
[pq-40]: PQ-40_Closed_File_Sync_Keeps_The_Query_List.md
[sync-command]: ../../../src/extension.ts
