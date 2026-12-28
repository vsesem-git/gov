#!/usr/bin/env python3
import openpyxl, csv, pathlib, os, math

src_xlsx = pathlib.Path("CRM_загрузка_ВОДОКАНАЛ_ТЕПЛОСЕТЬ_ACTIVE_3526.xlsx")
template_csv = pathlib.Path("dropbox/Водоканал,Теплосеть.csv")
out_dir = pathlib.Path("csv_chunks")
out_dir.mkdir(exist_ok=True, parents=True)

# Read header from template to ensure exact match
with open(template_csv, encoding="utf-8", newline="") as f:
    reader = csv.reader(f)
    template_header = next(reader)
    print(f"Template header {len(template_header)}: {template_header[:5]}")
    # also peek delimiter/quoting? csv.reader default is excel
    # We'll reuse same format for output: excel, quoting minimal, doublequote

# Load xlsx source
wb = openpyxl.load_workbook(str(src_xlsx), read_only=True, data_only=True)
ws = wb.active
headers_xlsx = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
print(f"XLSX header {len(headers_xlsx)}: {headers_xlsx[:6]} | tail {headers_xlsx[45:]}")

# Build mapping: template header name -> index in xlsx
# Template header names should exactly match first 45 of xlsx (xlsx may have 48 with Nones)
# Handle numeric header 100 vs "100"
# Normalize comparison: str both
xlsx_str_map = {}
for idx, h in enumerate(headers_xlsx):
    if h is None:
        continue
    xlsx_str_map[str(h).strip()] = idx

# Validate all template headers exist in xlsx
missing = []
for h in template_header:
    if str(h).strip() not in xlsx_str_map:
        missing.append(h)
print(f"Missing in xlsx: {missing}")

# Load all data rows from xlsx
rows = list(ws.iter_rows(min_row=2, values_only=True))
print(f"Total xlsx data rows {len(rows)}")

# Prepare output chunks
chunk_size = 900
num_chunks = math.ceil(len(rows) / chunk_size)
print(f"Chunks {num_chunks} by {chunk_size}")

for ci in range(num_chunks):
    chunk_rows = rows[ci*chunk_size : (ci+1)*chunk_size]
    out_path = out_dir / f"Водоканал_Теплосеть_ACTIVE_части_{ci+1:02d}_из_{num_chunks:02d}_{len(chunk_rows)}шт.csv"
    # also ascii fallback name for safer upload? But user wants russian names; keep russian
    # Write CSV with same formatting as template: utf-8, comma, minimal quoting, doublequote
    with open(out_path, "w", encoding="utf-8", newline="") as out:
        writer = csv.writer(out, delimiter=",", quotechar='"', quoting=csv.QUOTE_MINIMAL, doublequote=True, lineterminator="\n")
        writer.writerow(template_header)
        for r in chunk_rows:
            # Map template header order -> xlsx values
            out_row = []
            for h in template_header:
                key = str(h).strip()
                x_idx = xlsx_str_map.get(key)
                if x_idx is None:
                    # Try int vs str for 100
                    if key == "100":
                        # xlsx header 100 may be int 100
                        x_idx = xlsx_str_map.get("100")
                    if x_idx is None:
                        out_row.append("")
                        continue
                val = r[x_idx]
                if val is None:
                    val = ""
                else:
                    val = str(val).strip() if not isinstance(val, str) else val
                    # Keep as is; csv writer will handle quoting
                out_row.append(val)
            writer.writerow(out_row)
    print(f"Wrote {out_path} rows {len(chunk_rows)} size {out_path.stat().st_size/1024:.1f}KB")

# Show first file preview
with open(out_dir / f"Водоканал_Теплосеть_ACTIVE_части_01_из_{num_chunks:02d}_{chunk_size}шт.csv", encoding="utf-8") as f:
    for i in range(3):
        print(next(f).strip()[:300])

