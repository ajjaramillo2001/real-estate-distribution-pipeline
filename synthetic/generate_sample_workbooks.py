import csv
from datetime import date
from pathlib import Path
from openpyxl import Workbook

ENTITIES = [
    {
        "filename": "OR - Account Statement 9-26.xlsx",
        "entity_name": "Oakridge MHC, LLC",
        "start_date": date(2016, 1, 1),
        "year_range": "2016-2026",
        "rate": 0.20,
        "j41_numer": 12,
        "j41_denom": 132,
        "investors": [
            ("Summit Holdings", "Summit Holdings, LLC", 200000, 0.40, 310000.00),
            ("Rivera Family Tr.", "Rivera Family Trust", 150000, 0.30, 232500.00),
            ("Patel, R.", "Rohan Patel", 100000, 0.20, 155000.00),
            ("Chen, M.", "Maya Chen", 50000, 0.10, 77500.00),
        ],
    },
    {
        "filename": "CC - Account Statement 9-26.xlsx",
        "entity_name": "Cedar Creek MHC, LLC",
        "start_date": date(2018, 5, 10),
        "year_range": "2018-2026",
        "rate": 0.12,
        "j41_numer": 36,
        "j41_denom": 311,
        "investors": [
            ("Summit Holdings", "Summit Holdings, LLC", 250000, 0.50, 195000.00),
            ("Patel, R.", "Rohan Patel", 125000, 0.25, 97500.00),
            ("Brooks, D.", "Devon Brooks", 75000, 0.15, 58500.00),
            ("Kim, S.", "Sora Kim", 50000, 0.10, 39000.00),
        ],
    },
]

SAMPLE_EMAILS = [
    ("Summit Holdings", "Summit Holdings", "summit@example.com"),
    ("Rivera Family Tr.", "Rivera Family Trust", "rivera@example.com"),
    ("Patel, R.", "Rohan Patel", "r.patel@example.com"),
    ("Chen, M.", "Maya Chen", "m.chen@example.com"),
    ("Brooks, D.", "Devon Brooks", "d.brooks@example.com"),
    ("Kim, S.", "Sora Kim", "s.kim@example.com"),
]


def populate_sheet(ws, entity: dict, partner_name: str, orig_inv, pct, cash_formula, to_date_val):
    ws["A14"] = "Account Statement - Third Quarter 2026"
    ws["F17"] = "Entity:"
    ws["G17"] = entity["entity_name"]
    ws["F18"] = "Partner:"
    ws["G18"] = partner_name
    ws["A26"] = "CASH"                 # top anchor that layout.locate_rows searches for

    ws["A28"] = "Original Investment"
    ws["C28"] = "Partner Percentage"
    ws["E28"] = "Investment Period"
    ws["H28"] = "Cash Distribution"
    ws["J28"] = "Cash-on-Cash Annual % Rate"
    ws["L28"] = "Distributions To-Date"

    ws["A31"] = orig_inv
    ws["C31"] = pct
    ws["E31"] = "7/1/26-9/30/26"
    ws["H31"] = cash_formula
    ws["J31"] = "=H31/A31*4"
    ws["L31"] = to_date_val
    ws["A35"] = "SUMMARY"              # bottom anchor that layout.locate_rows searches for

    ws["F38"] = entity["start_date"]
    ws["F39"] = entity["year_range"]
    ws["H38"] = "=+A31"
    ws["H39"] = "=-L31"
    ws["H41"] = 0
    ws["J41"] = f"=-H39/A31*{entity['j41_numer']}/{entity['j41_denom']}"
    ws["L41"] = "=-H39/A31"


def build_workbook(entity: dict, out_dir: Path):
    wb = Workbook()
    wb.remove(wb.active)

    sheet_refs = []
    for tab_name, partner_name, orig_inv, pct, to_date in entity["investors"]:
        ws = wb.create_sheet(title=tab_name)
        cash_formula = f"=+A31*{entity['rate']}*1/4"
        populate_sheet(ws, entity, partner_name, orig_inv, pct, cash_formula, to_date)
        sheet_refs.append(f"'{tab_name}'")

    total_ws = wb.create_sheet(title="TOTAL")
    populate_sheet(
        total_ws,
        entity,
        partner_name="TOTAL",
        orig_inv="=" + "+".join(f"{s}!A31" for s in sheet_refs),
        pct="=" + "+".join(f"{s}!C31" for s in sheet_refs),
        cash_formula="=" + "+".join(f"{s}!H31" for s in sheet_refs),
        to_date_val="=" + "+".join(f"{s}!L31" for s in sheet_refs),
    )

    out_path = out_dir / entity["filename"]
    wb.save(out_path)
    print(f"Generated synthetic workbook: {out_path}")


def write_sample_directory(out_dir: Path):
    csv_path = out_dir / "sample_investors.csv"
    with csv_path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["sheet_alias", "canonical_investor", "email"])
        writer.writerows(SAMPLE_EMAILS)
    print(f"Generated synthetic directory: {csv_path}")


if __name__ == "__main__":
    out_dir = Path("synthetic")
    out_dir.mkdir(parents=True, exist_ok=True)
    for entity in ENTITIES:
        build_workbook(entity, out_dir)
    write_sample_directory(out_dir)