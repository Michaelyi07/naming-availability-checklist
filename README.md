# Domain & Social Account Availability Checklist

Checklist template (Excel) + written check-steps document for screening naming
candidates across domain suffixes and social/content platforms. Fictional demo
data only — no real handles, no client name, no live registry data.

## Contents

| File | Purpose |
|---|---|
| `checklist_template.xlsx` | The checklist: `Checklist` working sheet, `Coverage` suffix/platform lists, `README` sheet |
| `STEPS.md` / `STEPS.pdf` | Check-steps document: what to check, where, what to record per row |
| `manifest.json` | Structural facts consumed by the automated gates |
| `validate.py` | Automated gates 1-6 (7 output lines: counts, columns+enum (2a/2b), demo flags, fail-closed semantics incl. per-row IF re-evaluation, de-identification across workbook + repo text files, cleared semantics) |
| `build_xlsx.py` | Regenerates `checklist_template.xlsx` deterministically |
| `verification/gates_log.txt` | Raw output of a real validation run |

## What the template enforces

- **Coverage**: 5 domain suffixes (.com / .cn / .com.cn / .io / .ai) and 6
  required platforms (WeChat Official Account, WeChat Channels, Xiaohongshu,
  Douyin, Apple Podcasts, LinkedIn) + 3 optional rows (X / YouTube / GitHub) —
  minimum required: 4 suffixes, 6 platforms.
- **Three columns per item**: `availability` (dropdown, strict enum
  `available | taken | gray`; gray = parked / expired-pending / squatted, never
  free), `similar_accounts` (near-match handles recorded verbatim, each row
  dated via `check_date` + `source`), `backup_plan` (concrete alternative).
- **Fail-closed**: `status` is a formula — any row missing availability or a
  dated check entry stays `unchecked` and never counts toward cleared counts
  (cleared = `available` only).
- **Fictional demos**: two candidates (NovaLoop, Membria) exercise every state,
  including undated rows that correctly show `unchecked`. All flagged
  `demo_row=TRUE` with a fixed disclaimer in the template header.

## Run & test

Requirements: Python 3.11+ (developed on 3.13), `openpyxl` (pure local I/O).

```
pip install openpyxl
python build_xlsx.py     # regenerate the workbook from manifest.json
python validate.py       # run gates 1-6; exit 0 = all pass
```

Example (see `verification/gates_log.txt` for a full raw run):

```
PASS gate1_suffix_platform_counts: suffixes=5 >=4; platforms=9 (required=6, optional=3) >=6
...
TOTAL: PASS (7/7 gates)
```

## De-identification

No client or project names, no platform-of-purchase references, no real
handles. Demo names, handles, observations, dates and sources are fabricated.
`validate.py` gate 5 scans the demo-row observation data and all repo text
files against CJK / ticket-code / real-handle-URL patterns on every run;
structural labels (sheet names, platform lists, headers) are out of scope so
end users may name platforms in any language.
