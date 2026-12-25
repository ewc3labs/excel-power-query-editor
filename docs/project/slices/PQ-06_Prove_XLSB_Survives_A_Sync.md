# PQ-06 — Prove `.xlsb` survives a sync

**State:** 🟩 proven — real Excel, dev PC, 2026-12-24 · **Est:** M

We advertised `.xlsb` and only ever tested extracting from one. Nothing tested syncing back.

`.xlsb` differs from `.xlsx` in how its sheets are stored, and we never touch those: the queries are
in the same XML part in all three formats. So the claim to prove is that **nothing else changes**.

- **Every other part is identical, byte for byte**, and in the same order, after extract, edit and
  sync through the real commands: `.xlsx`, `.xlsm` and `.xlsb` (`test/safeWrite.test.ts`, runs in
  CI).
- **Excel agrees** for `.xlsm` and `.xlsb`: same cells, formats, names and macro project as an
  untouched copy, and refreshing the table runs the edited query
  (`test/liveSync.integration.test.ts`, needs Excel).

**Not covered:** the fixtures are small. A very large `.xlsb` has not been tried.
