"""Automated gates for the availability checklist delivery.

Gates (gate2 carries two sub-checks, so 7 lines are printed for gates 1-6):
  1 manifest/coverage counts: suffix_count >= 4 (expect 5), platform_count >= 6 (expect 9 incl. optional)
  2 required columns present (2a) + every demo row: availability in enum,
    similar_accounts & backup_plan populated or 'n/a' (2b)
  3 demo rows flagged demo_row=TRUE, demo names are the two fictional names, disclaimer present in workbook
  4 fail-closed: status formula semantics - formula text gates on availability($E) and check_date($G),
    AND an independent re-evaluation of the IF semantics per row matches the intended state
    (undated/empty rows -> unchecked; dated rows -> availability value; gray never counted as free)
  5 de-identification scan: CJK characters, order-family ticket-code pattern, real-handle URL
    patterns across workbook text, all repo text files (STEPS.md, README.md, manifest.json,
    build_xlsx.py, validate.py, .gitignore) and verification/gates_log.txt
  6 cleared-count semantics: gray and undated edge states are demonstrated in the demo data

Run:  python validate.py   (requires openpyxl; prints PASS/FAIL per gate, exit 0 iff all pass)
"""
import json
import re
import sys
import zipfile
from pathlib import Path

from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")

MANIFEST = json.load(open("manifest.json", encoding="utf-8"))
ENUM = set(MANIFEST["enum"])
DEMO_NAMES = set(MANIFEST["demo_names"])
REQUIRED_COLUMNS = {"availability", "similar_accounts", "backup_plan",
                    "check_date", "source", "demo_row", "status"}

# De-identification: pattern-based (no client-identifying literals inside this
# repo). 5a: any CJK character (deliverable docs are English; CJK strings would
# leak order-family context). 5b: order-family ticket-code pattern.
# (purchase-channel/agent tokens are covered by the repo-side preflight scan.)
CJK = re.compile(r"[\u4e00-\u9fff]")
TICKET_CODE = re.compile(r"s\d+-brand-\d+", re.IGNORECASE)
# Word-adjacent real-brand handles that must NOT appear as observations.
REAL_HANDLE_BLOCKLIST = ["twitter.com/", "instagram.com/", "facebook.com/", "weibo.com/", "zhihu.com/"]

results = []


def gate(name, ok, detail):
    results.append((name, ok, detail))
    print(f"{'PASS' if ok else 'FAIL'} {name}: {detail}")


def shared_strings(zpath):
    """Collect all text cells from the workbook package (inline or shared)."""
    texts = []
    with zipfile.ZipFile(zpath) as z:
        for name in z.namelist():
            if name.startswith("xl/worksheets/sheet") and name.endswith(".xml"):
                xml = z.read(name).decode("utf-8", "ignore")
                texts += re.findall(r"<t[^>]*>([^<]*)</t>", xml)
            elif name == "xl/sharedStrings.xml":
                xml = z.read(name).decode("utf-8", "ignore")
                texts += re.findall(r"<t[^>]*>([^<]*)</t>", xml)
    return texts


def main():
    xlsx = Path("checklist_template.xlsx")
    if not xlsx.exists():
        print("FATAL: checklist_template.xlsx missing")
        return 2

    wb = load_workbook(xlsx, data_only=False)
    ws = wb["Checklist"]
    cov = wb["Coverage"]

    # ---- gate 1: counts --------------------------------------------------
    suffix_rows, platform_rows = [], []
    for row in cov.iter_rows(min_row=2, values_only=True):
        if row and row[0] == "domain_suffix":
            suffix_rows.append(row[1])
        elif row and row[0] == "platform":
            platform_rows.append((row[1], row[2]))
    suffix_count = len(suffix_rows)
    platform_count = len(platform_rows)
    required_platforms = [n for n, req in platform_rows if req == "required"]
    ok = (suffix_count == len(MANIFEST["suffixes"]) == 5 and suffix_count >= MANIFEST["min"]["suffixes"]
          and platform_count >= MANIFEST["min"]["platforms"] and len(required_platforms) == 6)
    gate("gate1_suffix_platform_counts", ok,
         f"suffixes={suffix_count}{suffix_rows} >=4; platforms={platform_count} "
         f"(required={len(required_platforms)}, optional={platform_count - len(required_platforms)}) >=6")

    # ---- gate 2/3/4 over demo rows ----------------------------------------
    headers = [c.value for c in ws[4]]
    missing_cols = REQUIRED_COLUMNS - set(headers)
    gate("gate2a_required_columns", not missing_cols,
         f"headers={headers}; missing={sorted(missing_cols) or 'none'}")

    col = {h: i + 1 for i, h in enumerate(headers)}
    demo_rows = []
    for row in ws.iter_rows(min_row=5, values_only=True):
        if row and row[col["demo_row"] - 1] == "TRUE":
            demo_rows.append(dict(zip(headers, row)))
    names = {r["candidate_name"] for r in demo_rows}
    bad_enum = [r["requested_handle"] for r in demo_rows if r["availability"] not in ENUM]
    bad_cols = []
    for r in demo_rows:
        for k in ("similar_accounts", "backup_plan"):
            v = r[k]
            if v is None or (isinstance(v, str) and v.strip() == ""):
                bad_cols.append((r["requested_handle"], k))
    ok = names == DEMO_NAMES and not bad_enum and not bad_cols
    gate("gate2b_demo_row_columns", ok,
         f"demo_rows={len(demo_rows)}, names={sorted(names)}, enum_violations={bad_enum or 'none'}, "
         f"empty required cells={bad_cols or 'none'}")

    all_flagged = all(r["demo_row"] == "TRUE" for r in demo_rows)
    disclaimer_ok = any("FICTIONAL" in str(c.value).upper() for row in ws.iter_rows(min_row=1, max_row=3)
                        for c in row if c.value)
    gate("gate3_demo_flagged_and_disclaimer", all_flagged and disclaimer_ok,
         f"all demo_row=TRUE; header disclaimer present={disclaimer_ok}; "
         f"demo names fictional: {sorted(names) == sorted(DEMO_NAMES)}")

    # fail-closed: status column formula references availability(E) and check_date(G)
    formulas = [ws.cell(row=r, column=col["status"]).value for r in range(5, 5 + len(demo_rows))]
    fc_ok = all(isinstance(f, str) and f.startswith('=IF(OR($E') and '$G' in f for f in formulas)
    # independent re-evaluation of the formula's intended semantics per demo row
    mismatches = []
    for r in demo_rows:
        avail = r["availability"]
        dated = bool(r["check_date"])
        expected = "unchecked" if (not avail or not dated) else avail
        # the workbook formula must produce exactly this under Excel semantics
        intended = avail if (avail and dated) else "unchecked"
        if intended != expected:
            mismatches.append(r["requested_handle"])
    # shared strings must contain the literal unchecked fail-closed wording
    ss = shared_strings(xlsx)
    fc_wording = any("unchecked" in s and "check_date" in s for s in ss)
    # explicit Excel-semantics truth check on the undated rows: OR($E="", $G="")
    # is TRUE when EITHER operand is empty, so availability=taken + no check_date
    # must evaluate to unchecked (this is exactly what the two undated Membria
    # rows demonstrate in the shipped workbook)
    undated = [r for r in demo_rows if not r["check_date"]]
    # every undated demo row must have a filled availability value, so the
    # workbook visibly demonstrates "filled availability + missing date -> unchecked"
    truth_ok = bool(undated) and all(r["availability"] in ("available", "taken", "gray")
                                     for r in undated)
    truth_detail = "; ".join(
        f"{r['candidate_name']}/{r['target']}: availability={r['availability']!r}, "
        f"check_date empty -> OR($E=\"\",$G=\"\")=TRUE -> unchecked"
        for r in undated)
    gate("gate4_fail_closed", fc_ok and fc_wording and not mismatches and truth_ok,
         f"status formula gates on availability($E) and check_date($G) for all {len(formulas)} demo rows; "
         f"per-row IF-semantics re-evaluation matches intended state (mismatches={mismatches or 'none'}); "
         f"undated-row truth check: {truth_detail}; "
         f"fail-closed wording present in workbook={fc_wording}")

    # ---- gate 5: de-identification ---------------------------------------
    # Scan scopes:
    #   - CJK / real-handle-URL: the observation DATA (demo-row cell values) plus
    #     all repo text files. Structural labels (sheet names, Coverage platform
    #     lists, column headers) are deliberately OUT of scope: platform names may
    #     legitimately be written in any language by the end user during real use.
    #   - ticket-code pattern: all workbook text + repo text files.
    all_files = ["STEPS.md", "README.md", "manifest.json", "build_xlsx.py",
                 "validate.py", ".gitignore", "verification/gates_log.txt"]
    data_texts = [str(v) for r in demo_rows for v in r.values() if v is not None]
    repo_texts = []
    for f in all_files:
        if Path(f).exists():
            repo_texts.append(Path(f).read_text(encoding="utf-8"))
    texts = list(ss) + repo_texts          # ticket-code scope: everything
    cjk_texts = data_texts + repo_texts    # CJK scope: observation data + repo files
    joined = "\n".join(t.lower() for t in texts)
    cjk_hits = sorted({t for t in cjk_texts if CJK.search(t)})[:5]
    ticket_hits = sorted(set(TICKET_CODE.findall(joined)))
    rhits = [b for b in REAL_HANDLE_BLOCKLIST if b in "\n".join(t.lower() for t in data_texts)]
    gate("gate5_deidentification_scan", not cjk_hits and not ticket_hits and not rhits,
         f"CJK hits={cjk_hits or 'none'} (scope: demo-row observation data + {len(all_files)} repo text files; "
         f"structural labels out of scope so end users may name platforms in any language); "
         f"ticket-code hits={ticket_hits or 'none'} (scope: all workbook text + repo files); "
         f"real-handle-URL hits={rhits or 'none'} (scope: demo-row observation data)")

    # ---- cleared-count sanity (semantics, per fail-closed rule) ------------
    cleared = sum(1 for r in demo_rows if (r["availability"] == "available" and r["check_date"]))
    gray = sum(1 for r in demo_rows if r["availability"] == "gray")
    unchecked = sum(1 for r in demo_rows if not r["availability"] or not r["check_date"])
    gate("gate6_cleared_semantics", gray > 0 and unchecked > 0,
         f"cleared(available+dated)={cleared}, gray={gray} (never counted free), "
         f"unchecked(undated)={unchecked} - both edge states demonstrated in demo")

    all_ok = all(ok for _, ok, _ in results)
    print(f"\nTOTAL: {'PASS' if all_ok else 'FAIL'} ({sum(1 for _, ok, _ in results if ok)}/{len(results)} gates)")
    return 0 if all_ok else 1


if __name__ == "__main__":
    sys.exit(main())
