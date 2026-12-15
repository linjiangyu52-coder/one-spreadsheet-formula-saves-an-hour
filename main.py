"""Write the competition entry text to /output/entry.txt.

The entry is one Excel 365 formula that reads an append-only
customer/status log and spills each customer's latest status.
"""

ENTRY = """Latest status per customer (Excel 365)

Paste in D2 (A = customer, B = status, oldest first):
=LET(a,FILTER(A2:A1000,A2:A1000<>""),b,FILTER(B2:B1000,A2:A1000<>""),k,UNIQUE(a),HSTACK(k,XLOOKUP(k,a,b,,,-1)))

Input (A | B)                  Result in D2:E4:
Ana | Paid                     Ana | Refunded
Ben | Shipped                  Ben | Delivered
Ana | Refunded                 Cid | Paid
Cid | Paid
Ben | Delivered

When: your order/ticket log grows by appending rows, yet weekly you sort and delete older duplicates by hand to see where each customer stands. Paste once; it rebuilds itself as rows arrive.

Checklist:
- #SPILL! Clear D:E below the formula.
- #NAME? Needs Microsoft 365; older Excel lacks UNIQUE/HSTACK/XLOOKUP.
- "Ana " (trailing space), or ID 001 as text vs 1, is another customer: TRIM names, one ID type.
- Both ranges must span the same rows, past the last row, or new rows are ignored.
- Blank status on a last row shows 0: fill it. Blank customer rows are dropped.
"""


def main() -> None:
    text = ENTRY.strip() + "\n"
    if not 1 <= len(text) <= 1000:
        raise SystemExit(f"entry is {len(text)} characters, cap is 1000")
    import os

    os.makedirs("/output", exist_ok=True)
    with open("/output/entry.txt", "w", encoding="utf-8") as fh:
        fh.write(text)
    print(f"{len(text)} characters written to /output/entry.txt")


if __name__ == "__main__":
    main()
