"""Build checklist_template.xlsx for the domain & social account availability
checklist order. Pure local generation, fictional data only.

Run:  python build_xlsx.py   (requires openpyxl)
"""
import json
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

sys.stdout.reconfigure(encoding="utf-8")

MANIFEST = json.load(open("manifest.json", encoding="utf-8"))
SUFFIXES = MANIFEST["suffixes"]
PLATFORMS = [p["name"] for p in MANIFEST["platforms"] if p["required"]]
OPTIONAL = [p["name"] for p in MANIFEST["platforms"] if not p["required"]]

HEADERS = MANIFEST["columns"]
DEMO_SOURCE = "fictional demo observation (not a live query)"
DEMO_DATE = "2026-12-01"
HANDLE_RULE = "lowercase; charset [a-z0-9-_]"

# (item_type, target, requested_handle, availability, similar_accounts,
#  check_date, backup_plan)
NOVALOOP = [
    ("domain", ".com", "novaloop.com", "taken", "novalooplabs.com; novaloop-inc.com", DEMO_DATE, "novaloopapp.com"),
    ("domain", ".cn", "novaloop.cn", "available", "n/a", DEMO_DATE, "novaloop.cn secured first"),
    ("domain", ".com.cn", "novaloop.com.cn", "gray", "parked page, no active site (parked)", DEMO_DATE, "novaloop.com.cn alt: novaloopchina.com"),
    ("domain", ".io", "novaloop.io", "taken", "novaloop.io held, idle landing page", DEMO_DATE, "novaloop.dev"),
    ("domain", ".ai", "novaloop.ai", "available", "n/a", DEMO_DATE, "novaloop.ai secured first"),
    ("platform", "WeChat Official Account", "novaloop", "taken", "novaloop2026 (near match)", DEMO_DATE, "novaloop_official"),
    ("platform", "WeChat Channels", "novaloop", "available", "n/a", DEMO_DATE, "novaloop channel handle"),
    ("platform", "Xiaohongshu", "novaloop", "taken", "novaloop_studio (near match)", DEMO_DATE, "novaloop_notes"),
    ("platform", "Douyin", "novaloop", "available", "n/a", DEMO_DATE, "novaloop_official"),
    ("platform", "Apple Podcasts", "The NovaLoop Show", "gray", "idle show name 'novaloop podcast' exists (squatted)", DEMO_DATE, "NovaLoop Weekly (show name variant)"),
    ("platform", "LinkedIn", "novaloop", "taken", "novaloop-hq company page", DEMO_DATE, "novalooplabs company page"),
]
# Membria block: last two rows intentionally omit check_date -> status=unchecked
# (demonstrates the fail-closed rule).
MEMBRIA = [
    ("domain", ".com", "membria.com", "taken", "membrain.com (near match, different word)", DEMO_DATE, "membria-app.com"),
    ("domain", ".cn", "membria.cn", "available", "n/a", DEMO_DATE, "membria.cn secured first"),
    ("domain", ".com.cn", "membria.com.cn", "available", "n/a", DEMO_DATE, "membria.com.cn secured first"),
    ("domain", ".io", "membria.io", "gray", "parked domain, inactive seller page (parked)", DEMO_DATE, "membria.app"),
    ("domain", ".ai", "membria.ai", "taken", "membria.ai held by unrelated project", DEMO_DATE, "membria-ai.com"),
    ("platform", "WeChat Official Account", "membria", "taken", "membria_cn (near match)", DEMO_DATE, "membria_official"),
    ("platform", "WeChat Channels", "membria", "available", "n/a", DEMO_DATE, "membria channel handle"),
    ("platform", "Xiaohongshu", "membria", "available", "n/a", DEMO_DATE, "membria_notes"),
    ("platform", "Douyin", "membria", "gray", "membria888 (squatter, inactive) (squatted)", DEMO_DATE, "membria_hq"),
    ("platform", "Apple Podcasts", "The Membria Podcast", "available", "n/a", "", "Membria Audio (variant)"),  # no check_date -> unchecked
    ("platform", "LinkedIn", "membria", "taken", "membria-group company page", "", "membria-official page"),  # no check_date -> unchecked
]

DISCLAIMER = ("DISCLAIMER: All names, handles, check results, dates and sources in the demo rows are "
              "FICTIONAL and illustrate the process only. No real handle, company or live registry data "
              "is used. This template ships with fabricated demo rows (demo_row=TRUE); replace them "
              "with real observations during actual checks.")
FAIL_CLOSED = ("FAIL-CLOSED RULE: status is computed automatically - a row stays 'unchecked' unless "
               "availability is filled AND check_date is dated. Only status=available rows count as "
               "cleared; 'gray' (parked / expired-pending / squatted) is never counted as free.")


def demo_rows_to_aof(rows):
    out = []
    for item_type, target, handle, avail, sim, date, backup in rows:
        if item_type == "domain":
            note = HANDLE_RULE + "; per-TLD length/punycode constraints recorded, not assumed"
        else:
            note = HANDLE_RULE + "; platform-specific length limit recorded on the Coverage sheet"
        out.append([avail, sim, date, DEMO_SOURCE, backup, note, "TRUE"])
    return out


def build():
    wb = Workbook()

    # ---- Checklist sheet -------------------------------------------------
    ws = wb.active
    ws.title = "Checklist"
    ws.merge_cells("A1:L1")
    ws["A1"] = DISCLAIMER
    ws["A1"].font = Font(bold=True, color="9C0006")
    ws["A1"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[1].height = 46

    ws.merge_cells("A2:L2")
    ws["A2"] = FAIL_CLOSED
    ws["A2"].font = Font(bold=True)
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[2].height = 34

    ws.merge_cells("A3:L3")
    ws["A3"] = ("Usage: one row per check item (domain suffix x candidate, or platform x candidate). "
                "Fill availability from the dropdown, record similar_accounts verbatim with a check_date "
                "and source, and write a concrete backup_plan. See STEPS.md for the full procedure.")
    ws["A3"].alignment = Alignment(wrap_text=True, vertical="top")

    header_row = 4
    for col, name in enumerate(HEADERS, start=1):
        c = ws.cell(row=header_row, column=col, value=name)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="D9E2F3")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    demo_data = (
        [("NovaLoop", *r) for r in demo_rows_to_aof(NOVALOOP)]
        + [("Membria", *r) for r in demo_rows_to_aof(MEMBRIA)]
    )
    first_data = header_row + 1
    n_demo = len(demo_data)
    n_blank = 30
    last_data = first_data + n_demo + n_blank - 1

    r = first_data
    for block, name in ((NOVALOOP, "NovaLoop"), (MEMBRIA, "Membria")):
        for item_type, target, handle, avail, sim, date, backup in block:
            note = (HANDLE_RULE + "; per-TLD length/punycode constraints recorded, not assumed"
                    if item_type == "domain" else
                    HANDLE_RULE + "; platform-specific length limit recorded on the Coverage sheet")
            aof = [avail, sim, date, DEMO_SOURCE, backup, note, "TRUE"]
            ws.cell(row=r, column=1, value=name)
            ws.cell(row=r, column=2, value=item_type)
            ws.cell(row=r, column=3, value=target)
            ws.cell(row=r, column=4, value=handle)
            for j, v in enumerate(aof, start=5):
                ws.cell(row=r, column=j, value=(v if v != "" else None))
            r += 1

    for rr in range(first_data, last_data + 1):
        ws.cell(row=rr, column=12, value=f'=IF(OR($E{rr}="",$G{rr}=""),"unchecked",$E{rr})')

    widths = [16, 10, 22, 24, 18, 34, 12, 26, 30, 30, 10, 14]
    for col, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col)].width = w
    for rr in range(first_data, last_data + 1):
        ws.row_dimensions[rr].height = 28
        for cc in range(1, 13):
            ws.cell(row=rr, column=cc).alignment = Alignment(wrap_text=True, vertical="top")

    dv = DataValidation(type="list", formula1='"available,taken,gray"', allow_blank=True,
                        showDropDown=False)
    dv.error = "Use the dropdown: available | taken | gray"
    dv.errorTitle = "Invalid availability"
    ws.add_data_validation(dv)
    dv.add(f"E{first_data}:E{last_data}")

    ws.freeze_panes = "A5"

    # ---- Coverage sheet --------------------------------------------------
    cov = wb.create_sheet("Coverage")
    cov.append(["kind", "name", "required", "note"])
    for s in SUFFIXES:
        cov.append(["domain_suffix", s, "required", ""])
    for p in MANIFEST["platforms"]:
        cov.append(["platform", p["name"], "required" if p["required"] else "optional",
                    p.get("note", "")])
    cov.append([])
    cov.append(["Optional platform rows (X / YouTube / GitHub) are provided as spare rows at the "
                "bottom of the Coverage list; add them to the Checklist when needed."])
    for col, w in enumerate([16, 26, 12, 60], start=1):
        cov.column_dimensions[get_column_letter(col)].width = w
    for cell in cov[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="D9E2F3")

    # ---- README sheet ----------------------------------------------------
    rd = wb.create_sheet("README")
    lines = [
        ["Domain & social account availability checklist template"],
        [""],
        ["Sheets: Checklist (working sheet) | Coverage (suffix & platform lists) | README (this page)"],
        [""],
        ["availability enum: available | taken | gray (gray = parked / expired-pending / squatted, never free)"],
        ["status (column L) is automatic: unchecked unless availability + dated check entry are both present."],
        ["cleared count = rows whose status equals 'available' (gray and unchecked never count)."],
        ["similar_accounts: record near-match handles verbatim; 'n/a' when none found."],
        ["handle_rules_note: record per-platform rules (lowercase, charset [a-z0-9-_], length limits)."],
        ["demo_row=TRUE rows (NovaLoop / Membria) are fictional examples - delete or replace them for real use."],
        [""],
        ["Full procedure: STEPS.md / STEPS.pdf. Automated checks: python validate.py (needs openpyxl)."],
        ["All demo content is fictional; no client name appears anywhere in this workbook."],
    ]
    for ln in lines:
        rd.append(ln)
    rd.column_dimensions["A"].width = 110
    rd["A1"].font = Font(bold=True, size=13)

    wb.save("checklist_template.xlsx")
    print(f"OK checklist_template.xlsx: {n_demo} demo rows, {n_blank} blank rows, "
          f"suffixes={len(SUFFIXES)}, required_platforms={len(PLATFORMS)}, optional={OPTIONAL}")


if __name__ == "__main__":
    build()
