#!/usr/bin/env python3
"""
NPD/EPD Launch Tracker — Weekly TAT Breach Reporter
Finds items where Given Date has passed but Actual Date is still empty
(not yet delivered = currently overdue) and writes them to an 'automation'
tab in the same sheet for n8n to pick up.

Usage:
    python3 breach_reporter.py
    python3 breach_reporter.py --dry-run   # prints to console, no sheet write
"""

import os
import re
import sys
from datetime import datetime, date
from typing import Optional, List, Dict, Any

from google.oauth2 import service_account
from googleapiclient.discovery import build

# ─── CONFIGURATION ────────────────────────────────────────────────────────────

SPREADSHEET_ID       = "17Zs-ZI6sBFpxszmyiwt4oFzp1MTiqhEE1VtWyxsunv0"
AUTOMATION_TAB       = "automation"

# Service account: env var takes priority (GitHub Actions), falls back to local file
SERVICE_ACCOUNT_FILE = os.environ.get(
    "SERVICE_ACCOUNT_FILE",
    "/Users/sahil/Documents/NPD:EPD Launch Tracker/npd-epd-launch-tracker-d56a8052a380.json",
)

# ─── SHEET COLUMN MAPPING (0-based; data rows start after 4 header rows) ─────

COL_BRAND        = 0   # A
COL_NPD_OWNER    = 1   # B — NPD owner
COL_CONTENT_OWN  = 2   # C — Content team owner
COL_DESIGNER     = 3   # D — Designer
COL_NPD_EPD      = 4   # E — NPD or EPD
COL_PRODUCT_NAME = 5   # F
COL_PRODUCT_CODE = 6   # G
COL_OVERALL_PLAN = 24  # Y — plan delivery date at WH
COL_OVERALL_ACT  = 25  # Z — actual delivery date at WH
COL_CANCELLED    = 32  # AG — cancelled flag

# (team_label, plan_col, given_col, actual_col, owner_col, prereq_actual_col) — 0-based
# Sheet cols shifted +1 (a column was inserted around L).
# Sequential chain: M→N (NPD) → O→P (Content) → Q→R (Legal) → S→T (Design) → U→W (China)
TEAMS = [
    ("NPD Team",           12, 12, 13, COL_NPD_OWNER,   None),  # M=plan, N=actual — no prereq
    ("Content Team",       14, 14, 15, COL_CONTENT_OWN, 13),    # O=plan, P=actual — prereq: N
    ("Legal",              16, 16, 17, COL_NPD_OWNER,   15),    # Q=plan, R=actual — prereq: P
    ("Design Team",        18, 18, 19, COL_DESIGNER,    17),    # S=plan, T=actual — prereq: R
    ("Ready Date (China)", 20, 20, 22, COL_NPD_OWNER,   19),    # U=plan, W=actual — prereq: T
]

# ─── AUTOMATION TAB HEADERS ───────────────────────────────────────────────────

AUTO_HEADERS = [
    "Type", "Product", "Product Code", "Brand", "NPD/EPD", "Owner", "Team",
    "Plan Date", "Given Date", "Actual Date",
    "Days Overdue (Given vs Today)", "Plan vs Actual (days)",
    "Report Date",
]

# ──────────────────────────────────────────────────────────────────────────────


def parse_date(val: str) -> Optional[date]:
    if not val or not val.strip():
        return None
    val = val.strip()
    val = re.sub(r"(\d+)(st|nd|rd|th)\b", r"\1", val, flags=re.IGNORECASE)
    val = val.replace("/", "-").replace(" ", "-")
    val = re.sub(r"-+", "-", val)

    current_year = datetime.now().year
    for fmt in ("%d-%b%y", "%d-%B%y", "%d-%b", "%d-%B", "%d-%b-%Y", "%d-%B-%Y", "%d-%m-%Y", "%Y-%m-%d"):
        try:
            parsed = datetime.strptime(val, fmt)
            if parsed.year == 1900:
                parsed = parsed.replace(year=current_year)
            return parsed.date()
        except ValueError:
            continue
    return None


def get_cell(row: list, idx: int) -> str:
    return str(row[idx]).strip() if idx < len(row) else ""


def ensure_automation_tab(service, spreadsheet_id: str) -> None:
    """Create the 'automation' tab if it doesn't exist."""
    meta = service.spreadsheets().get(spreadsheetId=spreadsheet_id).execute()
    existing = [s["properties"]["title"] for s in meta.get("sheets", [])]
    if AUTOMATION_TAB not in existing:
        service.spreadsheets().batchUpdate(
            spreadsheetId=spreadsheet_id,
            body={"requests": [{"addSheet": {"properties": {"title": AUTOMATION_TAB}}}]},
        ).execute()
        print(f"Created tab: {AUTOMATION_TAB}")


def write_automation_tab(service, spreadsheet_id: str, rows: List[List[str]]) -> None:
    """Clear the automation tab and write fresh breach rows."""
    # Clear existing content
    service.spreadsheets().values().clear(
        spreadsheetId=spreadsheet_id,
        range=f"{AUTOMATION_TAB}!A:Z",
    ).execute()

    # Write header + data
    all_rows = [AUTO_HEADERS] + rows
    service.spreadsheets().values().update(
        spreadsheetId=spreadsheet_id,
        range=f"{AUTOMATION_TAB}!A1",
        valueInputOption="RAW",
        body={"values": all_rows},
    ).execute()
    print(f"Written {len(rows)} breach rows to '{AUTOMATION_TAB}' tab.")


def main(dry_run: bool = False) -> None:
    creds = service_account.Credentials.from_service_account_file(
        SERVICE_ACCOUNT_FILE,
        scopes=["https://www.googleapis.com/auth/spreadsheets"],  # read + write
    )
    service = build("sheets", "v4", credentials=creds, cache_discovery=False)

    # ── Read source data ──────────────────────────────────────────────────────
    result = (
        service.spreadsheets()
        .values()
        .get(
            spreadsheetId=SPREADSHEET_ID,
            range="Planned vs Actual!A4:AJ300",
        )
        .execute()
    )
    rows: List[list] = result.get("values", [])
    today = date.today()

    # ── Find overdue + delivered-late items ───────────────────────────────────
    breach_rows: List[List[str]] = []

    for row in rows:
        brand   = get_cell(row, COL_BRAND)
        product = get_cell(row, COL_PRODUCT_NAME)

        if not product:
            continue

        if get_cell(row, COL_CANCELLED):
            continue  # skip cancelled products

        product_code = get_cell(row, COL_PRODUCT_CODE)
        npd_epd      = get_cell(row, COL_NPD_EPD) or "NPD"
        npd_owner    = get_cell(row, COL_NPD_OWNER) or "Unknown"

        # ── Pending: sequential chain LMN → OPQ → RST → UVW → XYZ ─────
        for idx, (team_label, plan_col, given_col, actual_col, owner_col, prereq_col) in enumerate(TEAMS):
            plan_date   = parse_date(get_cell(row, plan_col))
            given_date  = parse_date(get_cell(row, given_col))
            actual_date = parse_date(get_cell(row, actual_col))
            team_owner  = get_cell(row, owner_col) or "Unknown"

            # China: always write a row if W is blank and plan date exists,
            # even when upstream teams haven't delivered yet (chain not met).
            if team_label == "Ready Date (China)":
                if actual_date or not plan_date:
                    continue  # already delivered or no plan date
                chain_met = not any(not parse_date(get_cell(row, TEAMS[j][3])) for j in range(idx))
                if chain_met:
                    if given_date and given_date < today:
                        days_overdue = str((today - given_date).days)
                    elif not given_date and plan_date and plan_date < today:
                        days_overdue = ""
                    elif plan_date >= today:
                        # Future — China Open
                        breach_rows.append([
                            "China Open",
                            product, product_code, brand, npd_epd, team_owner, team_label,
                            plan_date.strftime("%d-%b"), "", "", "", "",
                            today.strftime("%d-%b-%Y"),
                        ])
                        continue
                    else:
                        days_overdue = ""
                    breach_rows.append([
                        "Pending (Not Delivered)",
                        product, product_code, brand, npd_epd, team_owner, team_label,
                        plan_date.strftime("%d-%b"),
                        given_date.strftime("%d-%b") if given_date else "",
                        "", days_overdue, "",
                        today.strftime("%d-%b-%Y"),
                    ])
                else:
                    # Upstream chain not met — W still blank, track as blocked
                    days_overdue = str((today - plan_date).days) if plan_date < today else ""
                    breach_rows.append([
                        "China Blocked",
                        product, product_code, brand, npd_epd, team_owner, team_label,
                        plan_date.strftime("%d-%b"), "", "", days_overdue, "",
                        today.strftime("%d-%b-%Y"),
                    ])
                continue

            # Skip if any earlier stage in the chain hasn't delivered yet
            if any(not parse_date(get_cell(row, TEAMS[j][3])) for j in range(idx)):
                continue

            if actual_date:
                continue  # already delivered

            if given_date and given_date < today:
                # Given date set and passed — compute days overdue
                days_overdue = str((today - given_date).days)
            elif not given_date and plan_date and plan_date < today:
                # Given date not set but plan date passed — flag as pending, no days count
                days_overdue = ""
            else:
                continue

            breach_rows.append([
                "Pending (Not Delivered)",
                product, product_code, brand, npd_epd, team_owner, team_label,
                plan_date.strftime("%d-%b") if plan_date else "",
                given_date.strftime("%d-%b") if given_date else "",
                "",
                days_overdue,
                "",
                today.strftime("%d-%b-%Y"),
            ])

        # ── Delivered Late: overall AB (plan) vs AC (actual) ─────────────
        overall_plan = parse_date(get_cell(row, COL_OVERALL_PLAN))
        overall_act  = parse_date(get_cell(row, COL_OVERALL_ACT))
        if overall_plan and overall_act and overall_act > overall_plan:
            days_late = (overall_act - overall_plan).days
            breach_rows.append([
                "Delivered Late",
                product, product_code, brand, npd_epd, npd_owner, "Overall",
                overall_plan.strftime("%d-%b"),
                "",
                overall_act.strftime("%d-%b"),
                str(days_late),
                str(days_late),
                today.strftime("%d-%b-%Y"),
            ])

    # ── Deduplicate: one entry per (owner, product_code or product_name) — keep least overdue ──
    seen: dict = {}
    for r in breach_rows:
        code_or_name = r[2] if r[2] and r[2] != "—" else r[1]
        key = (r[5], r[6], code_or_name)  # owner, team, product — keeps different teams separate
        existing = seen.get(key)
        if existing is None:
            seen[key] = r
        else:
            curr_days = int(r[10])        if r[10].lstrip("-").isdigit()        else 0
            prev_days = int(existing[10]) if existing[10].lstrip("-").isdigit() else 0
            if curr_days < prev_days:
                seen[key] = r
    breach_rows = list(seen.values())

    # ── Output ────────────────────────────────────────────────────────────────
    if dry_run:
        pending  = [r for r in breach_rows if r[0] == "Pending (Not Delivered)"]
        late     = [r for r in breach_rows if r[0] == "Delivered Late"]
        print(f"\n{'='*110}")
        print(f"PENDING (not delivered, given date passed): {len(pending)}")
        print(f"{'='*110}")
        print(f"{'Product':<30} {'Code':<12} {'Owner':<12} {'Team':<22} {'Given':<10} {'Days Overdue (vs Today)'}")
        print("-" * 110)
        for r in pending:
            # r: Type, Product, ProductCode, Brand, NPD/EPD, Owner, Team, PlanDate, GivenDate, _, DaysOverdue, PlanVsActual, ReportDate
            print(f"{r[1]:<30} {r[2]:<12} {r[4]:<5} {r[5]:<12} {r[6]:<22} {r[8]:<10} {r[10]}")
        print(f"\n{'='*110}")
        print(f"DELIVERED LATE (actual > given commitment): {len(late)}")
        print(f"{'='*110}")
        print(f"{'Product':<30} {'Code':<12} {'Type':<5} {'Owner':<12} {'Team':<22} {'Given':<10} {'Actual':<10} {'Given→Actual':<15} {'Plan→Actual'}")
        print("-" * 110)
        for r in late:
            print(f"{r[1]:<30} {r[2]:<12} {r[4]:<5} {r[5]:<12} {r[6]:<22} {r[8]:<10} {r[9]:<10} {r[10]:<15} {r[11]}")
        return

    if not breach_rows:
        print("No overdue items found. Clearing automation tab.")
        ensure_automation_tab(service, SPREADSHEET_ID)
        write_automation_tab(service, SPREADSHEET_ID, [])
        return

    ensure_automation_tab(service, SPREADSHEET_ID)
    write_automation_tab(service, SPREADSHEET_ID, breach_rows)


if __name__ == "__main__":
    dry_run = "--dry-run" in sys.argv
    main(dry_run=dry_run)
