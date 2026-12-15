"""Entry for 'One Spreadsheet Formula That Saves an Hour'.

Writes the Price-List Diff guide to $MAKEFUN_OUTPUT_DIR/entry.txt
(falling back to /output/entry.txt). Before writing, the Excel 365
formula is audited in Python over the exact example table: XLOOKUP
with NA() for new SKUs, IFNA((new-old)/old, "NEW"), and FILTER
keeping only changed or new rows. Standard library only.
"""

import os
import sys

OLD = [("A-1", 10), ("A-2", 20), ("A-3", 5), ("A-4", 8), ("A-6", 12)]
NEW = [("A-1", 10), ("A-2", 24), ("A-3", 5), ("A-5", 7), ("A-6", 9)]
MAX_CHARS = 1000

ENTRY = """PRICE-LIST DIFF (Excel 365): every changed/new SKU, 0 VLOOKUPs dragged
Old A2:B6 (SKU, price), new list D2:E6. Paste in G2; extend ranges to last row:
=LET(o,A2:B6,n,D2:E6,m,XLOOKUP(INDEX(n,,1),INDEX(o,,1),INDEX(o,,2),NA()),VSTACK({"SKU","Old","New","Change"},FILTER(HSTACK(INDEX(n,,1),m,INDEX(n,,2),IFNA((INDEX(n,,2)-m)/m,"NEW")),IF(ISNA(m),1,m<>INDEX(n,,2)))))
Old: A-1 10, A-2 20, A-3 5, A-4 8, A-6 12. New: A-1 10, A-2 24, A-3 5, A-5 7, A-6 9. Returns (Change as %):
SKU  Old  New  Change
A-2  20   24   20%
A-5  #N/A 7    NEW
A-6  12   9    -25%
Unchanged A-1/A-3 vanish; removed A-4 is not listed.
Use it when a supplier sends a new price list: one paste replaces a VLOOKUP dragged down thousands of rows + manual filtering, before repricing.
Errors: text vs number SKU (00123 vs 123) never matches - format both alike. Duplicate old SKU: XLOOKUP takes the first price. Old price 0/text: #DIV/0!/#VALUE! in Change. Blank rows in range spill blanks - trim to data. #CALC! = nothing changed."""


def simulate():
    """Mirror the formula: m = XLOOKUP(new SKU, old SKUs, old prices, NA())."""
    old_price = {}
    for sku, price in OLD:
        old_price.setdefault(sku, price)  # XLOOKUP takes the first match
    rows = []
    for sku, new_price in NEW:
        m = old_price.get(sku)  # None stands for #N/A
        keep = True if m is None else m != new_price
        if keep:
            change = "NEW" if m is None else (new_price - m) / m
            rows.append((sku, m, new_price, change))
    return rows


def validate(text):
    rows = simulate()
    assert rows == [("A-2", 20, 24, 0.20), ("A-5", None, 7, "NEW"),
                    ("A-6", 12, 9, -0.25)], rows
    for needle in ("A-2  20   24   20%", "A-5  #N/A 7    NEW",
                   "A-6  12   9    -25%"):
        assert needle in text, needle
    for fn in ("LET(", "XLOOKUP(", "INDEX(n,,1)", "NA())", "VSTACK(",
               "FILTER(", "HSTACK(", "IFNA(", "ISNA(m)"):
        assert fn in text, fn
    assert text.count("=") >= 1 and "=LET(o,A2:B6,n,D2:E6" in text
    if not text.strip() or len(text) > MAX_CHARS:
        raise ValueError("entry must be 1-%d characters, got %d"
                         % (MAX_CHARS, len(text)))
    return text


def main():
    text = validate(ENTRY)
    out_dir = os.environ.get("MAKEFUN_OUTPUT_DIR", "/output")
    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, "entry.txt")
    with open(path, "w", encoding="utf-8") as fh:
        fh.write(text + "\n")
    print("wrote %s (%d chars)" % (path, len(text)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
