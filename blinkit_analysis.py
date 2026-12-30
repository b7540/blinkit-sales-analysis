import argparse
import csv
import io
import os
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter, defaultdict
import numpy as np

FIELD_ALIASES = {
    "fat_content": ["item fat content", "fat content", "item_fat_content", "fat"],
    "item_id": ["item identifier", "item_identifier", "item id", "sku", "product id"],
    "item_type": ["item type", "item_type", "category", "product type"],
    "est_year": ["outlet establishment year", "outlet_establishment_year", "establishment year", "est year", "year"],
    "outlet_id": ["outlet identifier", "outlet_identifier", "outlet id", "store id"],
    "tier": ["outlet location type", "outlet_location_type", "location type", "location tier", "tier"],
    "size": ["outlet size", "outlet_size", "store size", "size"],
    "outlet_type": ["outlet type", "outlet_type", "store type"],
    "visibility": ["item visibility", "item_visibility", "visibility"],
    "weight": ["item weight", "item_weight", "weight"],
    "sales": ["sales", "total sales", "item outlet sales", "revenue"],
    "rating": ["rating", "customer rating", "ratings", "score"],
}

FAT_NORMALIZE = {
    "lf": "Low Fat",
    "low fat": "Low Fat",
    "lowfat": "Low Fat",
    "reg": "Regular",
    "regular": "Regular",
}


def _col_index(ref):
    m = re.match(r"([A-Z]+)", ref)
    idx = 0
    for ch in m.group(1):
        idx = idx * 26 + (ord(ch) - 64)
    return idx - 1


def parse_xlsx_bytes(data, sheet_name=None):
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            sroot = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in sroot.findall("m:si", ns):
                shared.append("".join(t.text or "" for t in si.findall(".//m:t", ns)))
        wb_root = ET.fromstring(z.read("xl/workbook.xml"))
        rels_root = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rid_to_target = {}
        for rel in rels_root:
            rid = rel.attrib.get("Id")
            tgt = rel.attrib.get("Target", "").lstrip("/")
            if tgt and not tgt.startswith("xl/"):
                tgt = "xl/" + tgt
            rid_to_target[rid] = tgt
        sheets = []
        for sh in wb_root.findall(".//m:sheet", ns):
            nm = sh.attrib.get("name", "Sheet")
            rid = sh.attrib.get(f"{{{rel_ns}}}id")
            tgt = rid_to_target.get(rid, "")
            if tgt in z.namelist():
                sheets.append((nm, tgt))
        if not sheets:
            raise ValueError("No worksheets found in Excel file")
        chosen_name, chosen_path = sheets[0]
        if sheet_name:
            for nm, p in sheets:
                if nm == sheet_name:
                    chosen_name, chosen_path = nm, p
                    break
        ws_root = ET.fromstring(z.read(chosen_path))
        raw_rows = []
        max_cols = 0
        for row_el in ws_root.findall(".//m:row", ns):
            vals = {}
            for c in row_el.findall("m:c", ns):
                ci = _col_index(c.attrib["r"])
                if ci + 1 > max_cols:
                    max_cols = ci + 1
                ctype = c.attrib.get("t")
                v_el = c.find("m:v", ns)
                if v_el is not None and v_el.text is not None:
                    val = shared[int(v_el.text)] if ctype == "s" else v_el.text
                else:
                    is_el = c.find("m:is", ns)
                    val = "".join(t.text or "" for t in is_el.findall(".//m:t", ns)) if is_el is not None else ""
                vals[ci] = str(val).strip()
            if vals:
                raw_rows.append(vals)
        if not raw_rows:
            return [], [], [s[0] for s in sheets], chosen_name
        matrix = []
        for rdict in raw_rows:
            row = [rdict.get(i, "") for i in range(max_cols)]
            if any(row):
                matrix.append(row)
        headers = [h if h else f"Column_{i+1}" for i, h in enumerate(matrix[0])]
        rows = matrix[1:]
        return headers, rows, [s[0] for s in sheets], chosen_name


def parse_csv_bytes(data):
    text = None
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            text = data.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        raise ValueError("Unable to decode CSV file")
    reader = csv.reader(io.StringIO(text))
    matrix = [row for row in reader if any(cell.strip() for cell in row)]
    if not matrix:
        return [], [], ["CSV"], "CSV"
    headers = [h.strip() if h.strip() else f"Column_{i+1}" for i, h in enumerate(matrix[0])]
    width = len(headers)
    rows = [([c.strip() for c in r] + [""] * width)[:width] for r in matrix[1:]]
    return headers, rows, ["CSV"], "CSV"


def auto_map_columns(headers):
    norm_to_orig = {}
    for h in headers:
        norm = re.sub(r"[^a-z0-9]+", " ", h.lower()).strip()
        norm_to_orig[norm] = h
    mapping = {}
    used = set()
    for field, aliases in FIELD_ALIASES.items():
        found = None
        for a in aliases:
            if a in norm_to_orig and norm_to_orig[a] not in used:
                found = norm_to_orig[a]
                break
        if not found:
            for norm, orig in norm_to_orig.items():
                if orig in used:
                    continue
                if any(a in norm for a in aliases):
                    found = orig
                    break
        if found:
            mapping[field] = found
            used.add(found)
    return mapping


def _to_float(val):
    if val is None:
        return None
    s = str(val).replace(",", "").strip()
    if s == "" or s.lower() in ("nan", "null", "none", "n/a", "-"):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _to_year(val):
    num = _to_float(val)
    if num is None:
        return None
    return int(round(num))


def clean_records(headers, rows, mapping):
    idx = {field: (headers.index(col) if col in headers else None) for field, col in mapping.items()}

    def get(r, field):
        i = idx.get(field)
        return r[i].strip() if (i is not None and i < len(r)) else ""

    raw_fat_counts = Counter()
    raw_missing = {h: 0 for h in headers}
    missing_wt_by_outlet = Counter()
    exact_seen = set()
    exact_dups = 0
    pair_seen = set()
    pair_dups = 0
    zero_vis_count = 0

    id_weights = defaultdict(list)
    type_weights = defaultdict(list)
    all_weights = []
    id_vis = defaultdict(list)
    type_vis = defaultdict(list)
    all_vis_pos = []

    parsed_raw = []
    for r in rows:
        for ci, h in enumerate(headers):
            if ci >= len(r) or r[ci].strip() == "":
                raw_missing[h] += 1
        rtup = tuple(r)
        if rtup in exact_seen:
            exact_dups += 1
        else:
            exact_seen.add(rtup)

        fat_raw = get(r, "fat_content")
        item_id = get(r, "item_id")
        item_type = get(r, "item_type")
        est_year = _to_year(get(r, "est_year"))
        outlet_id = get(r, "outlet_id")
        tier = get(r, "tier")
        size = get(r, "size")
        outlet_type = get(r, "outlet_type")
        vis_raw = _to_float(get(r, "visibility"))
        wt_raw = _to_float(get(r, "weight"))
        sales = _to_float(get(r, "sales"))
        rating = _to_float(get(r, "rating"))

        if item_id or outlet_id:
            pkey = (item_id, outlet_id)
            if pkey in pair_seen:
                pair_dups += 1
            else:
                pair_seen.add(pkey)

        if fat_raw != "":
            raw_fat_counts[fat_raw] += 1
        if wt_raw is None:
            missing_wt_by_outlet[outlet_id or "Unknown"] += 1
        else:
            all_weights.append(wt_raw)
            if item_id:
                id_weights[item_id].append(wt_raw)
            if item_type:
                type_weights[item_type].append(wt_raw)
        if vis_raw is not None:
            if vis_raw == 0.0:
                zero_vis_count += 1
            elif vis_raw > 0.0:
                all_vis_pos.append(vis_raw)
                if item_id:
                    id_vis[item_id].append(vis_raw)
                if item_type:
                    type_vis[item_type].append(vis_raw)

        parsed_raw.append({
            "fat_raw": fat_raw,
            "item_id": item_id,
            "item_type": item_type,
            "est_year": est_year,
            "outlet_id": outlet_id,
            "tier": tier,
            "size": size,
            "outlet_type": outlet_type,
            "vis_raw": vis_raw,
            "wt_raw": wt_raw,
            "sales": sales if sales is not None else 0.0,
            "rating": rating,
        })

    id_wt_mean = {k: float(np.mean(v)) for k, v in id_weights.items()}
    type_wt_med = {k: float(np.median(v)) for k, v in type_weights.items()}
    global_wt_med = float(np.median(all_weights)) if all_weights else 0.0

    id_vis_med = {k: float(np.median(v)) for k, v in id_vis.items()}
    type_vis_med = {k: float(np.median(v)) for k, v in type_vis.items()}
    global_vis_med = float(np.median(all_vis_pos)) if all_vis_pos else 0.0

    wt_imp_id = 0
    wt_imp_type = 0
    vis_imp = 0
    nc_items = 0
    nc_low_fat = 0
    clean_fat_counts = Counter()

    records = []
    for p in parsed_raw:
        fk = re.sub(r"\s+", " ", p["fat_raw"].lower()).strip()
        fat_clean = FAT_NORMALIZE.get(fk, p["fat_raw"] or "Unknown")
        clean_fat_counts[fat_clean] += 1
        is_nc = p["item_id"].upper().startswith("NC")
        if is_nc:
            nc_items += 1
            if fat_clean == "Low Fat":
                nc_low_fat += 1

        if p["wt_raw"] is not None:
            wt_clean = p["wt_raw"]
        elif p["item_id"] in id_wt_mean:
            wt_clean = id_wt_mean[p["item_id"]]
            wt_imp_id += 1
        elif p["item_type"] in type_wt_med:
            wt_clean = type_wt_med[p["item_type"]]
            wt_imp_type += 1
        else:
            wt_clean = global_wt_med
            wt_imp_type += 1

        if p["vis_raw"] is not None and p["vis_raw"] > 0:
            vis_clean = p["vis_raw"]
        else:
            vis_imp += 1
            if p["item_id"] in id_vis_med:
                vis_clean = id_vis_med[p["item_id"]]
            elif p["item_type"] in type_vis_med:
                vis_clean = type_vis_med[p["item_type"]]
            else:
                vis_clean = global_vis_med

        records.append({
            "fat_raw": p["fat_raw"],
            "fat": fat_clean,
            "is_nc": is_nc,
            "item_id": p["item_id"],
            "item_type": p["item_type"],
            "est_year": p["est_year"],
            "outlet_id": p["outlet_id"],
            "tier": p["tier"],
            "size": p["size"],
            "outlet_type": p["outlet_type"],
            "vis_raw": p["vis_raw"],
            "vis": round(vis_clean, 6),
            "wt_raw": p["wt_raw"],
            "wt": round(wt_clean, 4),
            "sales": p["sales"],
            "rating": p["rating"],
        })

    quality = {
        "row_count": len(records),
        "raw_missing": {k: v for k, v in raw_missing.items() if v > 0},
        "total_missing_weight": sum(1 for r in records if r["wt_raw"] is None),
        "missing_wt_by_outlet": dict(missing_wt_by_outlet),
        "wt_imputed_by_id": wt_imp_id,
        "wt_imputed_by_type": wt_imp_type,
        "exact_dups": exact_dups,
        "pair_dups": pair_dups,
        "zero_vis_count": zero_vis_count,
        "vis_imputed": vis_imp,
        "raw_fat_counts": dict(raw_fat_counts.most_common()),
        "clean_fat_counts": dict(clean_fat_counts.most_common()),
        "nc_items": nc_items,
        "nc_low_fat": nc_low_fat,
        "unstandardized_fat_count": sum(v for k, v in raw_fat_counts.items() if k not in ("Low Fat", "Regular")),
    }
    return records, quality


def _iqr_info(arr):
    if len(arr) < 4:
        return {"q1": 0, "q3": 0, "low_bound": 0, "high_bound": 0, "low_count": 0, "high_count": 0}
    q1, q3 = np.percentile(arr, [25, 75])
    iqr = q3 - q1
    lo, hi = q1 - 1.5 * iqr, q3 + 1.5 * iqr
    return {
        "q1": round(float(q1), 3),
        "q3": round(float(q3), 3),
        "low_bound": round(float(lo), 3),
        "high_bound": round(float(hi), 3),
        "low_count": int((arr < lo).sum()),
        "high_count": int((arr > hi).sum()),
    }


def _agg(records, key_fn, use_cleaned=True):
    groups = defaultdict(list)
    for r in records:
        k = key_fn(r)
        groups[str(k) if k not in (None, "") else "Unknown"].append(r)
    out = []
    for k, items in groups.items():
        sales_vals = [x["sales"] for x in items]
        rat_vals = [x["rating"] for x in items if x["rating"] is not None]
        vis_vals = [(x["vis"] if use_cleaned else x["vis_raw"]) for x in items if (x["vis"] if use_cleaned else x["vis_raw"]) is not None]
        total = sum(sales_vals)
        out.append({
            "key": k,
            "count": len(items),
            "total_sales": round(total, 2),
            "avg_sales": round(total / len(items), 2) if items else 0.0,
            "avg_rating": round(float(np.mean(rat_vals)), 2) if rat_vals else 0.0,
            "avg_vis": round(float(np.mean(vis_vals)), 4) if vis_vals else 0.0,
            "outlet_type": items[0]["outlet_type"],
            "tier": items[0]["tier"],
            "size": items[0]["size"],
            "est_year": items[0]["est_year"],
            "item_type": items[0]["item_type"],
        })
    return sorted(out, key=lambda x: x["total_sales"], reverse=True)


def run_report(path, export_cleaned=None):
    with open(path, "rb") as f:
        data = f.read()
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        headers, rows, _, _ = parse_csv_bytes(data)
    else:
        headers, rows, _, _ = parse_xlsx_bytes(data)
    mapping = auto_map_columns(headers)
    records, quality = clean_records(headers, rows, mapping)

    sales_arr = np.array([r["sales"] for r in records], dtype=float)
    rat_arr = np.array([r["rating"] for r in records if r["rating"] is not None], dtype=float)
    vis_raw_arr = np.array([r["vis_raw"] for r in records if r["vis_raw"] is not None], dtype=float)
    vis_clean_arr = np.array([r["vis"] for r in records], dtype=float)
    wt_raw_arr = np.array([r["wt_raw"] for r in records if r["wt_raw"] is not None], dtype=float)
    wt_clean_arr = np.array([r["wt"] for r in records], dtype=float)
    yr_arr = np.array([r["est_year"] if r["est_year"] is not None else 0 for r in records], dtype=float)

    print("=" * 72)
    print("BLINKIT GROCERY SALES ANALYSIS — PURE PYTHON REPORT")
    print("=" * 72)
    print(f"File: {os.path.basename(path)} | Rows: {len(records):,} | Columns: {len(headers)}")
    print(f"Auto-mapped fields: {len(mapping)} / {len(FIELD_ALIASES)}")

    print("\n--- OBJECTIVE 1: BUSINESS & SALES PERFORMANCE ---")
    print(f"Total Sales:   {sales_arr.sum():,.2f}")
    print(f"Average Sales: {sales_arr.mean():,.2f} | Median: {np.median(sales_arr):,.2f} | Min: {sales_arr.min():,.2f} | Max: {sales_arr.max():,.2f}")
    print(f"Avg Rating:    {rat_arr.mean():.2f} / 5.0 | Median: {np.median(rat_arr):.2f}")
    print(f"Unique SKUs:   {len(set(r['item_id'] for r in records)):,} | Item Types: {len(set(r['item_type'] for r in records))} | Outlets: {len(set(r['outlet_id'] for r in records))}")

    print("\nTop Categories (Item Type):")
    by_cat = _agg(records, lambda r: r["item_type"])
    tot_s = sales_arr.sum() or 1.0
    cum = 0.0
    for c in by_cat:
        share = c["total_sales"] / tot_s * 100
        cum += share
        print(f"  {c['key']:24s} n={c['count']:4d} sales={c['total_sales']:10,.2f} ({share:5.2f}%, cum {cum:5.1f}%) avg={c['avg_sales']:6.2f} rat={c['avg_rating']:.2f}")

    print("\n--- OBJECTIVE 2: DATA RELIABILITY & CLEANING ---")
    print(f"Missing Values (raw): {quality['raw_missing'] or 'None'}")
    print(f"Missing Item Weight by Outlet: {quality['missing_wt_by_outlet']}")
    print(f"Imputed Item Weight -> by Item ID: {quality['wt_imputed_by_id']}, by Item Type/Global: {quality['wt_imputed_by_type']}")
    print(f"Duplicates -> Exact: {quality['exact_dups']}, (Item ID, Outlet ID): {quality['pair_dups']}")
    print(f"Zero Item Visibility: {quality['zero_vis_count']} | Fat Content raw: {quality['raw_fat_counts']}")
    print(f"Fat Content cleaned: {quality['clean_fat_counts']} | NC* items flagged: {quality['nc_items']}")
    for name, arr in [("Sales", sales_arr), ("Visibility(raw)", vis_raw_arr), ("Weight(raw)", wt_raw_arr), ("Rating", rat_arr)]:
        info = _iqr_info(arr)
        print(f"IQR {name:16s}: Q1={info['q1']} Q3={info['q3']} low={info['low_count']} high={info['high_count']}")

    print("\n--- OBJECTIVE 3: SALES DRIVERS & PERFORMANCE ---")
    print("By Outlet Type:")
    for x in _agg(records, lambda r: r["outlet_type"]):
        print(f"  {x['key']:20s} n={x['count']:4d} sales={x['total_sales']:10,.2f} avg={x['avg_sales']:6.2f} rat={x['avg_rating']:.2f}")
    print("By Location Tier:")
    for x in _agg(records, lambda r: r["tier"]):
        print(f"  {x['key']:10s} n={x['count']:4d} sales={x['total_sales']:10,.2f} avg={x['avg_sales']:6.2f} rat={x['avg_rating']:.2f}")
    print("By Outlet Size:")
    for x in _agg(records, lambda r: r["size"]):
        print(f"  {x['key']:10s} n={x['count']:4d} sales={x['total_sales']:10,.2f} avg={x['avg_sales']:6.2f} rat={x['avg_rating']:.2f}")
    print("By Outlet ID:")
    for x in _agg(records, lambda r: r["outlet_id"]):
        print(f"  {x['key']:8s} ({x['outlet_type']:17s} | {x['tier']} | {x['size']:6s}) n={x['count']:4d} sales={x['total_sales']:10,.2f} avg={x['avg_sales']:6.2f}")

    corr_vis_raw = float(np.corrcoef(vis_raw_arr, sales_arr[: len(vis_raw_arr)])[0, 1]) if len(vis_raw_arr) == len(sales_arr) and np.std(vis_raw_arr) > 0 else 0.0
    corr_vis_cl = float(np.corrcoef(vis_clean_arr, sales_arr)[0, 1]) if np.std(vis_clean_arr) > 0 else 0.0
    corr_wt_cl = float(np.corrcoef(wt_clean_arr, sales_arr)[0, 1]) if np.std(wt_clean_arr) > 0 else 0.0
    corr_rat = float(np.corrcoef(rat_arr, sales_arr[: len(rat_arr)])[0, 1]) if len(rat_arr) == len(sales_arr) and np.std(rat_arr) > 0 else 0.0
    corr_yr = float(np.corrcoef(yr_arr, sales_arr)[0, 1]) if np.std(yr_arr) > 0 else 0.0
    print(f"Correlations with Sales -> Vis(raw): {corr_vis_raw:+.4f}, Vis(clean): {corr_vis_cl:+.4f}, Weight: {corr_wt_cl:+.4f}, Rating: {corr_rat:+.4f}, EstYear: {corr_yr:+.4f}")

    print("\n--- OBJECTIVE 4: BUSINESS DECISIONS ---")
    by_item = _agg(records, lambda r: r["item_id"])
    print("Top 5 SKUs:", [(x["key"], x["total_sales"], x["avg_sales"]) for x in by_item[:5]])
    print("Bottom 5 SKUs:", [(x["key"], x["total_sales"], x["avg_sales"]) for x in by_item[-5:]])
    if by_cat:
        top_cats = ", ".join(c["key"] for c in by_cat[:3])
        print(f"Focus inventory on top drivers: {top_cats}.")
    by_out = _agg(records, lambda r: r["outlet_id"])
    if by_out:
        print(f"Top Outlet: {by_out[0]['key']} ({by_out[0]['total_sales']:,.2f}) | Lowest Outlet: {by_out[-1]['key']} ({by_out[-1]['total_sales']:,.2f}, n={by_out[-1]['count']} SKUs)")

    if export_cleaned:
        fieldnames = [
            "Item Fat Content",
            "Item Identifier",
            "Item Type",
            "Outlet Establishment Year",
            "Outlet Identifier",
            "Outlet Location Type",
            "Outlet Size",
            "Outlet Type",
            "Item Visibility",
            "Item Weight",
            "Sales",
            "Rating",
            "Is_Non_Consumable",
        ]
        with open(export_cleaned, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(fieldnames)
            for r in records:
                writer.writerow([
                    r["fat"],
                    r["item_id"],
                    r["item_type"],
                    r["est_year"] if r["est_year"] is not None else "",
                    r["outlet_id"],
                    r["tier"],
                    r["size"],
                    r["outlet_type"],
                    f"{r['vis']:.6f}",
                    f"{r['wt']:.4f}",
                    f"{r['sales']:.4f}",
                    f"{r['rating']:.2f}" if r["rating"] is not None else "",
                    "Yes" if r["is_nc"] else "No",
                ])
        print(f"\nExported cleaned CSV: {export_cleaned} ({len(records):,} rows)")


def main():
    parser = argparse.ArgumentParser(description="BlinkIT Grocery Sales Analysis (Pure Python CLI)")
    parser.add_argument("file", help="Path to .xlsx or .csv grocery sales file")
    parser.add_argument("--export-cleaned", dest="export_cleaned", default=None, help="Output path for cleaned CSV")
    args = parser.parse_args()
    if not os.path.exists(args.file):
        print(f"File not found: {args.file}", file=sys.stderr)
        raise SystemExit(1)
    run_report(args.file, args.export_cleaned)


if __name__ == "__main__":
    main()
