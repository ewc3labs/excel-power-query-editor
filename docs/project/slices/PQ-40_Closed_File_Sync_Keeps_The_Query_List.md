# PQ-40 — Closed-file sync keeps the workbook's query list

**State:** 🟦 tested — real Excel, dev PC, 2026-12-24 · **Est:** S · Minted 2026-12-24 · Found while
proving `PQ-37`'s claim that both write paths leave the same queries. They did not.

## The problem

A workbook stores its M code and, separately, a list with one entry per query. `excel-datamashup`
rewrites the code and leaves the list alone, so the two drift apart. Measured in Excel, on a
workbook that was **closed** when it was synced:

| the sync | what Excel then showed |
| --- | --- |
| edited a query, or renamed one | correct |
| **removed** a query | the old number of queries, **every name and formula blank** |
| **added** a query | the new query missing |

The code in the file was right each time, so nothing was lost, and the backup was good. But the
workbook looked wrecked. The closed-file writer has never updated the list, and stable 0.5.1 uses
the same library, so this is not a 0.7.x regression. **No user has reported it.**

## The fix

`src/mashupMetadata.ts` updates the list to match the code, just before the file is written. An edit
that adds and removes nothing returns the original bytes, so the common sync is unchanged.

- **A workbook that is already broken is repaired by syncing it again.**
- **It refuses rather than guesses** when queries were added or removed and the list cannot be read,
  or when a query looks removed in a file we could not fully account for.
- **Removals are now named on this path too.** The docs said they were; only live sync did it.

Checked against 27 real workbooks (267 queries) saved by Excel: list and code agreed in all of them,
so the comparison raises no false alarms.

## Not covered

A table loaded from a removed or renamed query stays behind, as it does with live sync. See [Live
Sync][live-sync].

## The test that nearly lied

The first real-Excel test removed one query and added another in one sync, and **passed with the fix
switched off**: Excel copes with a stale list that has the right number of entries. Removal and
addition are tested separately for that reason.

## Done means

- [x] Excel reads every query after a removal, and after an addition
- [x] names with spaces, `&`, `%`, `/`, `'` and `ä` work
- [x] both tests fail with the fix switched off
- [ ] 🟩 used on Wilson's work PC from the 0.7.4 pre-release

[live-sync]: ../../Live_Sync.md
