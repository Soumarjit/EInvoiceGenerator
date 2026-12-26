"""Command-line version (same engine as the window) - handy for scripts and testing.

    python cli.py input.xlsx                     -> JSON next to the Excel file
    python cli.py input.xlsx -o D:\\out --skip-errors --no-sort
"""
import argparse
import sys

from einvoice.engine import generate
from einvoice.models import ERROR


def main() -> int:
    ap = argparse.ArgumentParser(description="Excel -> GST e-Invoice JSON")
    ap.add_argument("excel")
    ap.add_argument("-o", "--out-dir")
    ap.add_argument("--skip-errors", action="store_true", help="write valid invoices even if some have errors")
    ap.add_argument("--no-sort", action="store_true", help="keep Excel order instead of sorting by Document Number")
    ap.add_argument("--single-file", action="store_true",
                    help="put invoices and credit notes in ONE file (default: one file per document type)")
    ap.add_argument("--max-mb", type=float, default=2.0, help="split files above this size (0 = never split)")
    a = ap.parse_args()

    last = [-1]

    def prog(f, m):
        pct = int(f * 100)
        if pct != last[0]:
            last[0] = pct
            print(f"\r[{pct:3d}%] {m:<60}", end="", flush=True)

    res = generate(a.excel, a.out_dir, skip_invalid=a.skip_errors, max_mb=a.max_mb or None,
                   progress=prog, sort_by_doc_no=not a.no_sort,
                   separate_by_type=not a.single_file)
    print()
    if res.fatal_error:
        print("ERROR:", res.fatal_error)
        return 2
    for i in res.issues:
        print(f"{i.severity:<7} row {i.excel_row or '-':<5} {i.doc_no:<14} {i.field}: {i.message}")
    if not res.ok:
        print(f"\nNothing written - {res.invoices_skipped} invoice(s) have errors.")
        return 1
    print(f"\n{res.invoices_written} invoices written in {res.elapsed:.2f}s -> " + ", ".join(res.output_files))
    return 0


if __name__ == "__main__":
    sys.exit(main())
