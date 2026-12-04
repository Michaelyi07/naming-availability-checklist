# Checklist Steps — Domain & Social Account Availability

Procedure for using `checklist_template.xlsx` to check naming candidates against
domain suffixes and social/content platforms. All demo rows in the workbook are
fictional (`demo_row=TRUE`) and illustrate the process only.

## 0. Scope & hygiene

- One workbook row per check item: one candidate name x one domain suffix, or
  one candidate name x one platform.
- Availability enum is strict: `available | taken | gray` (dropdown-enforced in
  column E). `gray` means parked, expired-pending, or squatted — gray is never
  counted as free.
- Everything recorded must be dated (`check_date`, column G) and sourced
  (`source`, column H). Undated rows stay `status=unchecked` (computed
  automatically in column L) and are excluded from cleared counts.

## 1. Domain checks (item_type = domain)

Per suffix (.com / .cn / .com.cn / .io / .ai — adjust the Coverage sheet if
your list differs):

1. Query the public registry/whois for the exact candidate handle + suffix.
2. Record the observation verbatim in `similar_accounts`: near-match domains
   that exist (e.g. `novalooplabs.com`), or `n/a` when none. For `gray` rows,
   write why (parked page / expired-pending / squatter landing).
3. Set `availability`: `available` only if the registrar shows it unregistered;
   `taken` if registered and in use; `gray` if parked, in a grace/expiry period,
   or held by a squatter.
4. Write a concrete `backup_plan` (e.g. `novaloopapp.com`), not a vague note.
5. Note handle rules in `handle_rules_note`: lowercase, charset `[a-z0-9-_]`,
   and per-TLD length/punycode constraints as recorded, not assumed.

## 2. Platform account checks (item_type = platform)

Platforms (required): WeChat Official Account, WeChat Channels, Xiaohongshu,
Douyin, Apple Podcasts, LinkedIn. Optional spare rows: X, YouTube, GitHub.

- WeChat Official Account / Channels: search the account name in the app; a
  taken name is a near match if it differs by suffix/underscore/romanization —
  record it verbatim in `similar_accounts` with the check date.
- Xiaohongshu / Douyin: in-app handle search; record near-match handles.
- Apple Podcasts: check show-name search (the "podcast platforms" category is
  represented by this named single-source row); record conflicting show names.
- LinkedIn: personal-handle conflict and company-page name conflict are
  separate rows if both matter.
- Set `availability` per the same 3-state enum; `gray` covers squatted or
  dormant handles you cannot register but that are inactive.
- `backup_plan` must be a platform-legal variant (e.g. `novaloop_official`,
  `NovaLoop Weekly` as a show-name variant).

## 3. Recording discipline (fail-closed)

- Fill `check_date` (YYYY-MM-DD) and `source` (where you looked) on every row
  you actually checked. Rows missing either stay `unchecked` automatically.
- Never edit the `status` column by hand — it is a formula:
  `=IF(OR(E="",G=""),"unchecked",E)`. The OR condition is TRUE when either
  operand is empty, so a row with a filled availability but no check date
  still shows `unchecked`. Cleared count = rows whose status is
  `available` exactly.
- Keep `similar_accounts` verbatim; paraphrasing defeats the audit trail.

## 4. Demo rows

Two fictional candidates — **NovaLoop** and **Membria** — demonstrate every
state (`available`, `taken`, `gray`) including two undated Membria rows that
correctly show `status=unchecked`. Demo rows carry `demo_row=TRUE`; delete or
replace them for real use. Demo check dates and sources are fictional
observations, not live queries.

## 5. Automated verification

```
python validate.py        # needs openpyxl; runs gates 1-6, exit 0 = all pass
```

Gates: suffix/platform counts vs manifest.json; per-row enum and required
columns; demo flags + disclaimer; fail-closed status semantics;
de-identification scan; cleared/gray/unchecked semantics.
