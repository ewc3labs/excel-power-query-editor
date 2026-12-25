<div align="center">
<table>
<tr>
<td style="padding: 0 40px; vertical-align: middle;">
<img src="../../assets/EWC3LabsLogo-blue-128x128.png" alt="EWC3 Labs" width="72" height="72">
</td>
<td style="vertical-align: middle;">
<h1 style="margin: 0;">Excel Power Query Editor</h1>
<h3 style="margin: 5px 0;"><strong>Development Roadmap — where we are, and what is next</strong></h3>
</td>
</tr>
</table>
</div>

---

AsOf: 2026-12-24

## Current Focus

1. `PQ-37`, `PQ-38`, `PQ-39`, `PQ-40`, `FIX-2` — in 0.7.4, a pre-release, for a last round of real
   use
2. `PQ-05`, `PQ-06` — in 0.7.5, the pre-release after it
3. `PQ-10` — needs Wilson to read the README
4. `PQ-02` — 0.8.0 stable, once those hold up; closes issues #10 and #11

### Not blocking, but known

**`PQ-37` closes the last thing standing between live sync and a stable release.** The two write
paths disagree about deletion; `PQ-37` settles it by full replace on both, and `PQ-22`-`PQ-27` are
retired rather than built. One contract, no new file format, no new menu command.

**The beta label came off for 0.8.0** (2026-11-12), and the distinction is worth keeping straight:
beta said *we do not know how this behaves*, and the prod soak answered that. What remains are
**documented limits** - one editor at a time, and now a stated full-replace contract - and a
documented limit is not a beta.

**Off-by-default is now a separate question with no blocker behind it.** It was coupled to the
deletion disagreement; once `PQ-37` lands, that reason is gone and the default is a judgement call
about a Windows-only feature, not a hedge against unknown behavior.

## ID Prefixes

**Read this before minting an ID.** It sits above the tables because it is an input to writing one,
not a summary of them.

| Prefix | Scope | Owner | Last Used | Series |
| --- | --- | --- | --- | --- |
| PQ | global | excel-power-query-editor | <!--ewc3:lastPQ-->PQ-40<!--/ewc3:lastPQ--> | product slices, fixes and infrastructure |
| FIX | repo-local | excel-power-query-editor | <!--ewc3:lastFIX-->FIX-5<!--/ewc3:lastFIX--> | small corrections not worth a slice |

**Last Used is derived** from the ID tables below by `ewc3-docs values`, and CI fails if it is
stale. That matters more than it sounds: this cell is the INPUT to minting an ID, not a summary of
one, so when it drifts the next person takes a number that is already taken and nothing complains.
EPQE's read `PQ-31` while `PQ-32` through `PQ-34` existed below it, which is what prompted
automating it. **Max, not a count** — counting rows agrees with the highest ID only while a series
is contiguous.

**A global prefix belongs to exactly one roadmap** across all of EWC3 Labs, so a reference points
somewhere unambiguous. See the [prefix registry][prefix-registry] in HQ.

**`FIX` is repo-local, and that is canon.** Every roadmap owns its own `FIX` series, so `FIX-3` here
is a different thing from `FIX-3` elsewhere — safe, because a fix is never referenced from outside
the repository it fixes.

`ewc3-docs series` enforces both rules: it fails if this roadmap uses a prefix it has not declared,
or if another roadmap claims the same global one.

## Delivery Index

**Rows are one line.** `Doc` pins a filename; anything wanting a paragraph wants a slice doc.

States follow the [HQ legend ruling][legend-ruling] (2026-09-14). Software climbs a ladder, and **🟩
must say where** it was proven:

| kind | states |
| --- | --- |
| software | `⬜ planned` → `🟨 coded` — built, untested · `🟦 tested` — unit or smoke · `🟩 proven — <where>` — met a real environment |
| not software | `⬜ planned` → `✅ done — <what done means>` |
| off the ladder | `⛔ blocked` · `⏸ deferred` — may return · `🟥 cancelled — <reverted, refuted or retired: why>` |

### Shipping — the pipeline is the blocker

| ID | State | Slice | Est | Doc | Status |
| --- | --- | --- | --- | --- | --- |
| PQ-01 | 🟩 proven | Rebuild release.yml as tag-triggered | M | — | proven 2026-08-15 — GitHub Actions, real tag v0.6.0-rc.1: built a draft, marketplace skipped |
| PQ-02 | ⬜ planned | Ship the settings refactor: 0.7.0 pre-release ✅, 0.8.0 stable ⬜ | S | — | 0.8.0 stable not started · the 0.7.0 half is done: pre-release published 2026-08-18, stable still 0.5.1 by design. NOT a patch — 13 settings renamed |
| PQ-03 | 🟩 proven | Verify marketplace publish end to end | S | [PQ-34][pq-34] | proven 2026-08-18 — GitHub Actions to the Marketplace pre-release channel, see PQ-34; stable goes out with PQ-02 |
| PQ-04 | 🟩 proven | Prune the release workflow | S | — | proven 2026-08-15 — GitHub Actions, ran with PQ-01 on v0.6.0-rc.1: 318 lines to 190 |
| PQ-39 | 🟩 proven | README links pinned to the release (#10) | S | [PQ-39][pq-39] | proven 2026-12-24 — VS Code Marketplace, 0.7.4: all 14 GitHub links in the published README load |

### v0.7.0 — live sync to an open workbook

The headline feature, requested by a real user in October 2025 and left for ten months because the
object model looked like a dead end. It is not: `WorkbookQuery.Formula` is read/write, and a running
Excel serves external automation. See `design/live-sync-to-open-excel.md`.

| ID | State | Slice | Est | Doc | Status |
| --- | --- | --- | --- | --- | --- |
| PQ-12 | 🟩 proven | Spike: rewrite a query in a workbook the user has OPEN | S | live-sync-to-open-excel.md | proven 2026-08-14 — real Excel, dev PC: attached via ROT, wrote, went dirty |
| PQ-13 | 🟩 proven | Helper process, status/write, error paths | L | live-sync-to-open-excel.md | proven 2026-08-14 — real Excel, dev PC, local and OneDrive paths: ROT lookup, retry on busy, stdin payload. Network drives never covered, see PQ-35 |
| PQ-14 | 🟩 proven | Split a section document and match queries by name | M | live-sync-to-open-excel.md | proven 2026-08-14 — real Excel, dev PC, by way of PQ-15 round trip; its own evidence is 3 fixtures byte for byte |
| PQ-15 | 🟩 proven | Round-trip test: section -> N formulas -> Excel -> section | M | live-sync-to-open-excel.md | proven 2026-12-24 — real Excel, dev PC: byte for byte with an LF file; the failure since 2026-08-16 was the test forcing CRLF |
| PQ-16 | ✅ done | Reply to namgaw, and reach out to Ken Puls | S | [discussion #3][discussion-3] | replied with the built feature and a prerelease he can install; his Monkey Tools pointer is what unstuck it. Ken Puls NOT contacted, deliberately - he is credited in the README, which is better than cold-emailing the author of the commercial tool we just built a free alternative to |
| PQ-17 | 🟩 proven | Wire live sync into the sync command and settings | M | live-sync-to-open-excel.md | proven 2026-08-14 — real Excel, dev PC: a real 29-query workbook in a OneDrive folder. Failed on a network drive at work, see PQ-35 |
| PQ-38 | 🟦 tested | Live sync on personal OneDrive (#11) | S | [PQ-38][pq-38] | tested 2026-12-24 — real personal and business OneDrive, dev PC · 🟩 needs the reporter |
| PQ-35 | 🟩 proven | Live sync on mapped network drives: the ROT registers the UNC path | S | [PQ-35][pq-35] | proven 2026-09-20 — Wilson's work PC, mapped network drive (P:) with the PR #8 build: a week of real use, live sync reaching workbooks Excel registered under their UNC path |
| PQ-36 | 🟩 proven | File watcher is deaf on network drives: fall back to polling | S | [PQ-36][pq-36] | proven 2026-09-20 — Wilson's work PC, mapped network drive (P:) with the PR #8 build: a week of real use, saves triggering sync on a share fs.watch cannot watch |

### Write authority — one contract on both paths

**Settled 2026-11-17: both paths do full replace.** The `.m` file is the queries in the workbook.
`PQ-22`-`PQ-27` proposed a `// Queries:` manifest so the two behaviors could coexist; that is
retired in favor of making live sync match the path that has shipped since `0.5.1`. See
[`PQ-37`][pq-37].

| ID | State | Slice | Est | Doc | Status |
| --- | --- | --- | --- | --- | --- |
| PQ-37 | 🟦 tested | Full replace on both paths; refuse a file we cannot fully read | M | [PQ-37][pq-37] | tested 2026-12-24 — real Excel, dev PC, through the Sync command · 🟩 needs the work PC |
| PQ-40 | 🟦 tested | Closed-file sync keeps the workbook's query list | S | [PQ-40][pq-40] | tested 2026-12-24 — real Excel, dev PC, through the Sync command · 🟩 needs the work PC |
| PQ-22 | 🟥 cancelled | `Queries:` manifest in the .m header, ALL or a block list | M | [PQ-37][pq-37] | cancelled 2026-11-17 — retired: superseded by [`PQ-37`][pq-37], one contract on both paths · the manifest was the whole mechanism; without it the other five have nothing to honor |
| PQ-23 | 🟥 cancelled | Honor the manifest on both paths; `ALL` untouched | L | [PQ-37][pq-37] | cancelled 2026-11-17 — retired: superseded by [`PQ-37`][pq-37], one contract on both paths · the goal survives, by fiat instead of by manifest: live sync is changed to match file sync |
| PQ-24 | 🟥 cancelled | "Extract Selected" command, writing the manifest | M | [PQ-37][pq-37] | cancelled 2026-11-17 — retired: superseded by [`PQ-37`][pq-37], one contract on both paths · no user asked for à la carte selection; of 6,000 installs the only feature request is live sync |
| PQ-26 | 🟥 cancelled | Never write `Queries: ALL` after a partial extraction | S | [PQ-37][pq-37] | cancelled 2026-11-17 — retired: superseded by [`PQ-37`][pq-37], one contract on both paths · no manifest means no document that can lie about being complete |
| PQ-25 | 🟥 cancelled | `sync.confirmQueryRemoval`, defaulted ON | S | [PQ-37][pq-37] | cancelled 2026-11-17 — retired: superseded by [`PQ-37`][pq-37], one contract on both paths · the LOUD half is kept in PQ-37 as log + completion message; a modal is intolerable under watch mode, which syncs on every save |
| PQ-27 | 🟥 cancelled | Manifest vs document mismatch is an error, not a guess | S | [PQ-37][pq-37] | cancelled 2026-11-17 — retired: superseded by [`PQ-37`][pq-37], one contract on both paths · nothing left to disagree |

### Docs

| ID | State | Slice | Est | Doc | Status |
| --- | --- | --- | --- | --- | --- |
| PQ-28 | 🟩 proven | CONFIGURATION.md still documents 13 renamed settings | S | [Config_Reference](../Config_Reference.md) | proven — CI, `docs:config:check` inside `docs:check` on every build: reference generated from package.json; renames moved to Config_Changes |
| PQ-29 | ✅ done | USER_GUIDE.md has no mention of live sync | S | [Live_Sync](../Live_Sync.md) | feature doc written; User_Guide now carries a section pointing into it |
| PQ-30 | ✅ done | Retire the RELEASE_SUMMARY pattern | S | — | removed; CHANGELOG and the release body are the two homes |
| PQ-32 | 🟩 proven | docs: link and orphan checking in CI | S | [Overview](../Overview.md) | proven — CI: `npm run docs:links` found 11 dead links and 1 unreachable doc on its first run |
| PQ-34 | 🟩 proven | Marketplace channels, and PAT-free auth before PATs die | M | [PQ-34][pq-34] | proven 2026-08-18 — GitHub Actions to the Marketplace pre-release channel, `entra` mode only: 0.7.0 via `--azure-credential`, run 32084088671. `oidc` unproven until the Marketplace ships its trust policy. Fail-closed, no fallback |
| FIX-1 | 🟦 tested | Symbol registration no longer blocks activation | S | — | tested — `powerQuerySymbols.test.ts` exercises registration; in 0.7.2, no user confirmation yet · `registerExcelSymbols` awaited `activate()` on the Power Query extension, so our activation waited on theirs for a result used only to write one debug line. Fire-and-forget; `watchForPowerQueryExtension` already covers late arrival |
| FIX-2 | 🟦 tested | Offer to remove the dead symbols setting, in every settings file | S | [Excel Symbols](../Excel_Symbols.md) | tested 2026-12-24 — real 0.5.1 → 0.7.4 upgrade in a throwaway profile with the Power Query extension installed · 🟩 needs a user's machine |
| FIX-3 | 🟦 tested | Non-ASCII survives the live-sync pipe | S | — | tested — encoding test through a real powershell.exe; found at work, not yet re-run there · the helper read stdin with `[Console]::In`, which decodes using the console codepage — and a windowHidden `powershell.exe` has no console, so it fell back to OEM. An em-dash arrived as its UTF-8 bytes read as CP437. Explicit UTF-8 on both directions; found by dogfooding at work, invisible to manual testing because an interactive shell is already at 65001 |
| FIX-4 | 🟩 proven | A failed test run no longer rewrites `test-counts.json` | S | — | proven 2026-09-01 — CI: a failing run printed the guard and left test-counts.json unchanged · there are two test hosts; when one died the other still printed a valid summary, and summing what survived wrote `{"total": 5}` over a file that said 136 — a number that looks real and is not. Exit status was preserved, so CI would have gone red, but the file was already clobbered. A non-zero exit now leaves it alone, `--check` included. Found incidentally while landing FIX-3 |
| FIX-5 | 🟦 tested | Say why live sync did not run, and offer to enable it | S | — | tested — every message branch unit-tested; the reporter has not confirmed · **reported by @dondumitru.** `liveSyncPossible` is false both when the setting is off and when Excel cannot be reached; one message blamed integrity levels for both. Since `sync.liveWhenOpen` is off by default, the common case got a paragraph about COM elevation. Their log said `owner lock file present: true` — Excel held it from disk as that user — so we had the evidence to rule elevation out and showed it anyway. Now branches on setting/platform/lock file, with an **Enable live sync** action |
| PQ-31 | ⬜ planned | bump-version: drop commit analysis, sync the README badge | S | [PUBLISHING_GUIDE](../PUBLISHING_GUIDE.md) | commit analysis still to remove; the `npm version` tag hazard is documented, not fixed · the badge-sync half is done and runs in CI via docs-tools `values` |

### Data safety — the thing that must never break

| ID | State | Slice | Est | Doc | Status |
| --- | --- | --- | --- | --- | --- |
| PQ-33 | 🟩 proven | AutoSave vs live sync: untested interaction, and backups per sync | M | [PQ-33][pq-33] | proven 2026-08-16 — real Excel, local and OneDrive, AutoSave on and off: a live write commits in ~2s and close-without-saving does NOT undo it. Docs corrected; the differentiated message has no test |
| PQ-05 | 🟦 tested | A workbook is replaced whole or not at all | M | [PQ-05][pq-05] | tested 2026-12-24 — dev PC: real personal and business OneDrive, a network path, and every step made to fail · 🟩 needs the work PC |
| PQ-06 | 🟩 proven | Prove `.xlsb` round-trips byte-for-byte | M | [PQ-06][pq-06] | proven 2026-12-24 — real Excel, dev PC: every other part identical, and Excel ran the edited query; `.xlsm` too |

### Structure

| ID | State | Slice | Est | Doc | Status |
| --- | --- | --- | --- | --- | --- |
| PQ-07 | ⬜ planned | Extract the workbook read/write seam from extension.ts | L | — | 2,152 lines in one file; extract WITH tests, never wholesale |
| PQ-08 | ⬜ planned | Settings deprecation policy | S | — | 18 public settings; renaming one breaks configs silently |
| PQ-09 | 🟩 proven | Replace the settings WIPE with a real migration | M | settings-migration.md | proven 2026-08-14 — real install, dev PC: 7 legacy values migrated |
| PQ-10 | 🟨 coded | Converge on ONE README | S | — | merged, split files and swap scripts deleted; needs a read |
| PQ-11 | ✅ done | Research: does the PQ/M extension ship Excel symbols | S | excel-symbols.md | answered 2026-08-14 — it does NOT ship Excel.CurrentWorkbook. Research; nothing to test |
| PQ-18 | 🟩 proven | Push symbols through the Power Query API | M | excel-symbols.md | proven 2026-08-15 — dev VS Code: survives the PQ extension being absent or added later |
| PQ-19 | 🟩 proven | CI: get a real signal out of the matrix | M | — | proven — GitHub Actions: fail-fast off + test timeout; windows-22 green, then all six legs green 2026-08-16 |
| PQ-20 | 🟩 proven | CI: macOS cannot launch VS Code at all | M | — | proven — GitHub Actions, macOS legs green · TWO bugs behind one excuse: test-electron 2.5.2 spawned `Contents/MacOS/Electron`, renamed to `Code` in VS Code 1.110+; then a 106-char user-data socket path against macOS's 104-byte limit. Both fixed, macOS green, continue-on-error removed |
| PQ-21 | 🟩 proven | CI: ubuntu fails, and PQ-18 was part of why | M | — | proven — GitHub Actions: workspace error gone; windows legs green, then all six legs 2026-08-16 |

## Working Rules

- A slice earns a row once the problem is understood **with receipts**, not when it feels important.
- Rows stay one line. If it needs a paragraph, it needs a doc in `slices/`.
- Reconciling the punchlist means asking *"have we already got a slice for this?"* before minting a
  new one — the whole point is not recording the same thing three times.

## Related Documentation

- `EPQE_Checkin_Punchlist.md` — things noticed, not yet understood
- `../../AGENTS.md` — how to work in this repo, and what must never break
- `../RAG_Sessions/` — how a hard problem actually got solved

[discussion-3]: https://github.com/ewc3labs/excel-power-query-editor/discussions/3
[ewc3-labs-prefix]: https://github.com/ewc3labs/ewc3labs-hq
[legend-ruling]: https://github.com/ewc3labs/ewc3labs-hq/blob/main/docs/project/EWC3_Labs_HQ_Punchlist.md
[marketplace-identity]: ../Marketplace_Identity.md
[pq-05]: slices/PQ-05_Replace_A_Workbook_Whole_Or_Not_At_All.md
[pq-06]: slices/PQ-06_Prove_XLSB_Survives_A_Sync.md
[pq-33]: slices/PQ-33_AutoSave_And_Live_Sync.md
[pq-34]: slices/PQ-34_Marketplace_Prerelease_Channel.md
[pq-35]: slices/PQ-35_Live_Sync_On_Mapped_Network_Drives.md
[pq-36]: slices/PQ-36_File_Watcher_On_Network_Drives.md
[pq-37]: slices/PQ-37_One_Write_Contract_Both_Paths.md
[pq-38]: slices/PQ-38_Live_Sync_On_Personal_OneDrive.md
[pq-39]: slices/PQ-39_README_Links_Pinned_To_The_Release.md
[pq-40]: slices/PQ-40_Closed_File_Sync_Keeps_The_Query_List.md
[prefix-registry]: https://github.com/ewc3labs/ewc3labs-hq/blob/main/docs/project/EWC3_Prefix_Registry.md
