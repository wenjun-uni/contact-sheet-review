"""Review a local spreadsheet. No messaging or network access."""
import argparse
import json
from collections import Counter
from local.customer_sheet import export_rows, load_rows


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", help="Source .xlsx file")
    parser.add_argument("--sheet", default="", help="Select a sheet by name")
    parser.add_argument("--out", help="Optional new .xlsx file, never overwritten")
    args = parser.parse_args()
    rows = load_rows(args.source, args.sheet)
    print(json.dumps({"rows": len(rows), "status": Counter(r["status"] for r in rows)}, ensure_ascii=False))
    if args.out:
        export_rows(rows, args.out)


if __name__ == "__main__":
    main()
