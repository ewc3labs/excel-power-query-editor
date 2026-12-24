# PQ-38 — Live sync on personal OneDrive

**State:** 🟦 tested — real personal and business OneDrive, dev PC, 2026-12-24 · **Est:** S · Minted
2026-12-23 · Reported by @RalfH100 in [issue #11][issue-11]

## The problem

Live sync could not find any workbook in a personal OneDrive, while listing it as the one workbook
it could see. Reproduced on a second machine:

| | |
| --- | --- |
| Excel registers | `https://d.docs.live.net/<CID>/Folder/Book.xlsx` |
| `UrlNamespace` in the registry | `https://d.docs.live.net` |
| so we looked up | `https://d.docs.live.net/Folder/Book.xlsx` |

## The fix, and why it is not the one suggested

Append the account's `CID` **when the host is `d.docs.live.net` and nothing follows it**.

The report suggested deciding by `LibraryType -eq 'personal'`. **OneDrive for Business records
`personal` too**, with a GUID as its `CID` and a `UrlNamespace` that is already complete. On a
machine with both accounts, that version appends the GUID to the business address and breaks live
sync there.

Also fixed: sync roots were matched by prefix without a separator, so `D:\OneDrive` claimed files in
`D:\OneDrive - Old Job`. That could only fail to find a workbook, never find the wrong one.

## Done means

- [x] personal, business, SharePoint and unrelated paths covered by a test that runs the shipped
      code
- [x] shipped helper reads and writes an open workbook in a real personal and a real business
      OneDrive
- [ ] 🟩 confirmed by @RalfH100 on the 0.7.4 pre-release

[issue-11]: https://github.com/ewc3labs/excel-power-query-editor/issues/11
