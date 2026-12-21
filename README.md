# Tally Purchase / Sales → Master Template (offline tool)

Ek hi HTML file jo bina internet chalti hai. Tally ki purchase aur sales Excel files daal kar
unhe Tally ke **Master Templates** ke exact format me jod kar export karti hai.

## Teen tabs

| Tab | Kaun si files | Kaun sa template |
|---|---|---|
| Purchase | Tally Part Purchase, Tally Vehicle Purchase | `Master_Purchase_Templet.xlsx` (itemized, 20 column) |
| Sales | Vehicle Sales Transactions, Part Sales Transactions, Service Transaction | `master_sales_template.xlsx` (itemized, 20 column) |
| Service charges | Service Transaction ki UOM = Each (labour) lines — apne aap aati hain | `vouchrit_sample_sales_excel_format_non_itemize_1.xlsx` (non-itemized, 15 column) |

Service file ek hi baar daalni hai: part lines Sales tab me jati hain, service-charge (Each)
lines Service charges tab me. Zero-value service lines (package inclusions) chhod di jati hain.

## Chalane ka tarika

1. `docs/index.html` ko double-click karein (Chrome / Edge / Firefox).
2. Tab chunein, "File chunein" se Tally ki Excel daalein — mahina dar mahina jodte rahiye.
3. Us tab ka export button dabayein — ek `.xlsx` milegi.

Kuch install karne ki zarurat nahi. Data sirf usi browser me (localStorage) rehta hai.

## Export bilkul template jaisa kyun hai

Export ke waqt naya Excel zero se nahi banta. `assets/` ki asli template kholi jati hai aur
uske andar sirf `xl/worksheets/sheet1.xml` ki data rows badalti hain:

- Row 1 (instruction note) aur Row 2 (headers) bilkul waisi hi rehti hain.
- Har column ka cell style template ki row 3 se copy hota hai — font, border, fill,
  number format, date format sab same.
- Column widths, merged cell, sheet view, protection, theme, styles.xml, docProps — sab
  template se hi aate hain.
- Naye naam `xl/sharedStrings.xml` me jode jate hain (count/uniqueCount update).

## Data rules

| Cheez | Kaise bharti hai |
|---|---|
| Stock Item Description — parts (purchase + sales) | Part Name se part number hata kar |
| Stock Item Description — bike (purchase + sales) | Model + Variant (jaise `GLAMOUR X HGLMRDRSCFI`) |
| Stock Item Description — service invoice ki part lines | SKU Name se trailing part code hata kar |
| Particulars — service charges | SKU Name jaisa hai waisa |
| Party Name | Supplier/Customer Name se code hata kar |
| Invoice Date | asli date cell, template wala date format |
| Rate | taxable ÷ quantity |
| GST Rate % | CGST% + SGST% + IGST% |
| Taxable / IGST / CGST / SGST | source columns se |
| Narration | Tally ka Narration / PO number |

Har invoice ka total uske Invoice Value / Bill Amount / Total Invoice Amount se paisa-paisa
match karaya jata hai. Ek hi invoice dobara import karne par woh skip ho jata hai.

## Project layout

```
Tally_Purchase_Tool/
├── docs/index.html                 built, single-file tool (yahi share karein)
├── src/
│   ├── index.src.html              HTML + CSS shell
│   ├── app.js                      parsing, storage, export logic
│   └── build.py                    build script
├── vendor/
│   ├── xlsx.full.min.js            SheetJS — Tally files padhne ke liye
│   └── jszip.min.js                JSZip — template xlsx patch karne ke liye
├── assets/
│   ├── Master_Purchase_Templet.xlsx
│   ├── master_sales_template.xlsx
│   └── vouchrit_sample_sales_excel_format_non_itemize_1.xlsx
└── README.md
```

## Build

```bash
python3 src/build.py     # docs/index.html banata hai
```

## Version

v3.0 · 21-12-2026 — Sales tab (vehicle/part/service) aur Service charges tab (non-itemized
template) joda gaya; SKU wala option hata diya gaya.
