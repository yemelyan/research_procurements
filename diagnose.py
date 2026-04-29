r"""
Run this first to check your setup:
  python diagnose.py --docs-path "C:\Users\jazep\Desktop\Magistra_darbs\Dati\downloads"
  python diagnose.py --docs-path "C:\...\downloads" --all   # check all tenders in new inventory
"""
import argparse
import pandas as pd
from pathlib import Path
from path_utils import resolve_doc_path

# Thesis batch: no lots, price-only (matches extraction_v4 --nolot-nomeat default list)
NOLOT_NOMEAT_IDS = [
    117427, 118368, 118575, 118597, 118921, 118971, 119172, 119763, 119841, 121252,
    122084, 123370, 125837, 129732, 130521, 132042, 132083, 133171, 137372, 138937,
    144180, 148763,
]

LATVIAN_TO_ENGLISH = {
    "Iepirkuma dokuments": "Procurement documents",
    "Līguma dokuments": "Contract",
    "Iepirkuma posma gala ziņojums": "Procurement stage final report",
    "Atvēršanas sanāksmes finanšu piedāvājumu kopsavilkums": "Opening meeting final financial proposal",
    "Komisijas atbilde": "Commission respond",
    "Atvēršanas sanāksmes protokols": "Opening meeting protocol",
}


def load_inventory(inv_path: Path) -> pd.DataFrame:
    """Load inventory (CSV or XLSX), derive file_type, normalize doc_row_type."""
    if inv_path.suffix.lower() == ".csv":
        inv = pd.read_csv(inv_path)
    else:
        inv = pd.read_excel(inv_path)
    if "file_type" not in inv.columns:
        inv["file_type"] = inv["saved_filename"].str.rsplit(".", n=1).str[-1].str.lower()
    inv["doc_row_type"] = inv["doc_row_type"].map(LATVIAN_TO_ENGLISH).fillna(inv["doc_row_type"])
    return inv


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--docs-path", required=True, help="Path to your local downloads folder")
    parser.add_argument("--inventory", type=str, default=None,
                        help="Path to inventory file. Default: inventory_updated.csv or inventory.xlsx")
    parser.add_argument("--all", action="store_true",
                        help="Check all tenders with usable docs (default: gold standard only)")
    parser.add_argument("--nolot-nomeat", action="store_true",
                        help="Check the 22 no-lot / price-only thesis tender IDs (overrides gold list)")
    parser.add_argument("--procurement-ids", type=str, default=None,
                        help="Comma-separated tender IDs to check (overrides other ID sources)")
    args = parser.parse_args()

    docs_base = Path(args.docs_path).resolve()
    print(f"\nLooking for documents in: {docs_base}")
    print(f"   Folder exists: {docs_base.exists()}\n")

    cwd = Path(".").resolve()
    if args.inventory:
        inv_path = Path(args.inventory).resolve()
    else:
        inv_path = cwd / "inventory_updated.csv"
        if not inv_path.exists():
            inv_path = cwd / "inventory.xlsx"
    if not inv_path.exists():
        print(f"[ERROR] Inventory not found. Copy inventory_updated.csv or inventory.xlsx, or use --inventory PATH")
        return
    inv = load_inventory(inv_path)

    USEFUL_DOC_TYPES = {
        "Procurement stage final report",
        "Opening meeting final financial proposal",
        "Opening meeting protocol",
    }
    SUPPORTED_TYPES = {"docx", "doc", "pdf"}

    if args.procurement_ids:
        tender_ids = [int(x.strip()) for x in args.procurement_ids.split(",")]
        print(f"Checking {len(tender_ids)} tenders from --procurement-ids\n")
    elif args.nolot_nomeat:
        tender_ids = list(NOLOT_NOMEAT_IDS)
        print(f"No-lot / no-MEAT thesis batch: {len(tender_ids)} tenders\n")
    elif args.all:
        tenders_with_docs = inv[inv["doc_row_type"].isin(USEFUL_DOC_TYPES) & inv["file_type"].isin(SUPPORTED_TYPES)]
        tenders_with_docs = tenders_with_docs[~tenders_with_docs["saved_filename"].str.lower().str.contains("mimetype", na=False)]
        tender_ids = sorted(tenders_with_docs["procurement_id"].dropna().astype(int).unique().tolist())
        print(f"Checking {len(tender_ids)} tenders with usable documents (from {inv_path.name})\n")
    else:
        inv3 = cwd / "inventory_v3.xlsx"
        if not inv3.exists():
            print(f"[ERROR] {inv3.name} not found. Use --nolot-nomeat, --all, or --procurement-ids ID1,ID2")
            return
        gold = pd.read_excel(inv3, sheet_name="bid_level", header=0)
        tender_ids = sorted(gold["tender_id"].dropna().astype(int).unique().tolist())
        print(f"Gold standard tenders: {tender_ids}\n")

    found = 0
    missing = 0

    for tender_id in tender_ids:
        rows = inv[inv["procurement_id"] == tender_id]
        useful = rows[rows["doc_row_type"].isin(USEFUL_DOC_TYPES)]
        supported = useful[useful["file_type"].isin(SUPPORTED_TYPES)]
        # Skip mimetype files
        supported = supported[~supported["saved_filename"].str.lower().str.contains("mimetype", na=False)]

        if supported.empty:
            print(f"  [WARN] {tender_id}: NO supported documents found")
            continue

        # Best doc = highest priority
        priority = {"Procurement stage final report": 0,
                    "Opening meeting final financial proposal": 1,
                    "Opening meeting protocol": 2}
        supported = supported.copy()
        supported["priority"] = supported["doc_row_type"].map(priority)
        best = supported.sort_values("priority").iloc[0]

        resolved = resolve_doc_path(best["local_path"], docs_base, tender_id=tender_id)
        exists = resolved.exists() if resolved else False

        if exists:
            found += 1
            print(f"  [OK] {tender_id}: {best['saved_filename']} ({best['file_type']}) - FOUND")
        else:
            missing += 1
            print(f"  [MISS] {tender_id}: {best['saved_filename']} - NOT FOUND")
            print(f"       Expected at: {resolved}")

    print(f"\n{'='*50}")
    print(f"  Found:   {found}")
    print(f"  Missing: {missing}")
    print(f"  Total tenders checked: {len(tender_ids)}")
    print(f"\nIf there are missing files, check that --docs-path points to the")
    print(f"folder that CONTAINS the numbered subfolders (e.g. 156048/, 157387/)")
    print(f"NOT to a subfolder inside it.")

if __name__ == "__main__":
    main()
