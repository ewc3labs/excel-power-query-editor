# PQ-39 — README links pinned to the release

**State:** 🟩 proven — VS Code Marketplace, 0.7.4, 2026-12-24 · **Est:** S · Minted 2026-12-23 ·
Behind [issue
#10][issue-10], reported by @icaptnbob

## The problem

The Marketplace and VS Code show the README of the **published** version, but `vsce` rewrites its
relative links to the default branch **as it is today**. Rename a document and every installed
version gets a dead link: 0.5.1 links to `docs/USER_GUIDE.md`, which `main` renamed long ago.

Shipping a new stable fixes that one link. It does not stop the next rename doing the same.

## The fix

`scripts/package-vsix.js` builds the package with links pointing at the release tag, then opens it
and fails the build if any repository link is unpinned, missing (case-sensitive), or still relative.

The first run found a second dead link: **`vsce` does not rewrite reference-style links**
(`[x]: docs/...`), so *Live sync design* went nowhere on the Details page. Writing it inline did not
last: our own docs formatter turns any link of 26 characters or more back into that style. The
README now links the shorter `docs/Live_Sync.md` instead, and the build fails, saying why, if
another one appears.

## Done means

- [x] every link in a built package is pinned and exists
- [x] the build fails on the wrong-case link from issue #10
- [x] the release workflow and `npm run package-vsix` both use it
- [ ] 🟩 links work on the Details page of a published version

[issue-10]: https://github.com/ewc3labs/excel-power-query-editor/issues/10
