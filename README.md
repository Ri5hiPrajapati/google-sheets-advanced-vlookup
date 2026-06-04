# Advanced Vlookup Automation for Google Sheets

A self-installing Google Apps Script that turns any Google Sheet into a **dynamic, case-insensitive, multi-column VLOOKUP engine** — with auto-adjusting layout, duplicate-key detection, and one-command setup.

---

<img width="1920" height="1080" alt="image" src="https://github.com/user-attachments/assets/4e52bd6b-14c3-4237-894b-3376efb50085" />


## Features

- **Dynamic column count** — adjacent columns default to 5; auto-adjust when you paste wider source data
- **Case-insensitive matching** — `JOHN SMITH` matches `john smith`
- **Name cleaning** — strips titles (Dr, Mr, Mrs, Prof…) and special characters before matching
- **Duplicate-key detection** — first occurrence wins; a non-blocking toast names the repeated keys
- **Auto-restoring headers** — select-all → Delete resets cleanly; headers come back automatically
- **One-run setup** — renames the file, creates all tabs in order, stamps headers and formatting

---

## Layout

For **N** adjacent columns (default **5**, max 26):

| Column | Role | Filled by |
|--------|------|-----------|
| A | Match 1 — source key | You |
| B … N+1 | Adjacent 1 … N — source data | You |
| N+2 | Match 2 — search key | You |
| N+3 … 2N+2 | Output 1 … N — looked-up values | Script |

Total width = **2N + 2** columns.

---

## One-Time Setup

1. Create a new **Google Sheet**.  
2. **Extensions → Apps Script** — delete the boilerplate, paste `AdvancedVlookup.gs`, save.  
3. **Run → `setupSheet`** — authorize when prompted.  
4. Reload the sheet. The **Vlookup Tools** menu appears in the menu bar.

---

## Workflow (every use)

```
1. Paste source table at A2
   (column A = Match 1 key, columns B onward = adjacent data)
   └─ Layout rebuilds automatically: N = paste width − 1

2. Paste / type search keys into the Match 2 column (auto-positioned at N+2)
   └─ Output columns fill instantly via onEdit trigger

3. When done: select-all → Delete
   └─ Headers restore, sheet resets, ready to reuse
```

---

## Menu Reference

| Menu item | Action |
|-----------|--------|
| Vlookup Tools → Initialize / Set up sheet | Full bootstrap (rename file, create tabs, write headers) |
| Vlookup Tools → Set adjacent columns (N)… | Manual prompt to override N |
| Vlookup Tools → Refresh now | Re-run the pipeline manually |

---

## Configuration

Edit the `CONFIG` block at the top of `AdvancedVlookup.gs`:

```js
const CONFIG = {
  FILE_NAME:      "Advanced Vlookup Automation with multiple adjacent columns",
  MAIN_SHEET:     "Sheet3",                    // working sheet name
  SCRATCH_SHEETS: ["Sheet2", "Sheet9", "Sheet1",
                   "rough work1", "Rough with formula", "Rough work2"],
  DEFAULT_ADJ:    5,   // N on fresh setup or after full clear
  MAX_ADJ:        26   // hard cap on N
};
```

---

## Files

| File | Purpose |
|------|---------|
| `AdvancedVlookup.gs` | Main Apps Script — paste into the Apps Script editor |
| `appsscript.json` | Project manifest — runtime V8, timezone, OAuth scopes |

---

## Notes & Known Behaviours

| Behaviour | Detail |
|-----------|--------|
| **N resets on full clear** | N is encoded in the header row. Select-all-delete wipes it, so N resets to `DEFAULT_ADJ` (5). Open an issue if you need N to survive a full clear. |
| **Column A assumption** | A paste W columns wide sets N = W − 1 (column A = Match 1 key, not counted as data). To count all pasted columns as adjacent, change one line in `onEdit` as noted in the code comment. |
| **Duplicate keys** | If Match 1 contains duplicate keys, the first occurrence is used and a toast names up to 3 offenders. |
| **Scratch tabs** | Sheet2, Sheet9, Sheet1, rough work1, Rough with formula, Rough work2 are created as blank tabs — edit `SCRATCH_SHEETS` to change this. |

---

## License

MIT — see [LICENSE](LICENSE).

---

## Author

[RiShiPrajapati](https://github.com/RiShiPrajapati)
