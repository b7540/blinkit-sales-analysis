import csv
import io
import json
import os
import re
import sys
import threading
import urllib.parse
import webbrowser
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter, defaultdict
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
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

STATE_LOCK = threading.Lock()
STATE = {
    "filename": None,
    "file_bytes": None,
    "file_ext": None,
    "sheets": [],
    "sheet_name": None,
    "headers": [],
    "rows": [],
    "mapping": {},
    "records": [],
    "quality": {},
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
            raise ValueError("No worksheets found in Excel file.")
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
        raise ValueError("Unable to decode CSV file.")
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


def build_records_and_quality(headers, rows, mapping):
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
            "fat_raw": p["fat_raw"] or "Unknown",
            "fat": fat_clean,
            "is_nc": is_nc,
            "item_id": p["item_id"],
            "item_type": p["item_type"] or "Unknown",
            "est_year": p["est_year"],
            "outlet_id": p["outlet_id"] or "Unknown",
            "tier": p["tier"] or "Unknown",
            "size": p["size"] or "Unknown",
            "outlet_type": p["outlet_type"] or "Unknown",
            "vis_raw": p["vis_raw"],
            "vis": round(vis_clean, 6),
            "wt_raw": p["wt_raw"],
            "wt": round(wt_clean, 4),
            "sales": round(p["sales"], 4),
            "rating": p["rating"],
        })

    quality = {
        "row_count": len(records),
        "raw_missing": {k: v for k, v in raw_missing.items() if v > 0},
        "total_missing_weight": sum(1 for r in records if r["wt_raw"] is None),
        "missing_wt_by_outlet": dict(missing_wt_by_outlet.most_common()),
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


def _rating_band(r):
    if r is None:
        return "Unrated"
    if r >= 4.5:
        return "4.5 - 5.0 (Excellent)"
    if r >= 4.0:
        return "4.0 - 4.4 (Good)"
    if r >= 3.0:
        return "3.0 - 3.9 (Average)"
    return "Below 3.0 (Low)"


def _filter_records(records, params, cleaned_mode=True):
    ot = params.get("outlet_type") or ""
    tier = params.get("location_tier") or ""
    size = params.get("outlet_size") or ""
    fat = params.get("fat_content") or ""
    itype = params.get("item_type") or ""
    oid = params.get("outlet_id") or ""
    rband = params.get("rating_band") or ""
    search = (params.get("search") or "").strip().lower()

    out = []
    for r in records:
        if ot and ot != "All" and r["outlet_type"] != ot:
            continue
        if tier and tier != "All" and r["tier"] != tier:
            continue
        if size and size != "All" and r["size"] != size:
            continue
        fv = r["fat"] if cleaned_mode else r["fat_raw"]
        if fat and fat != "All" and fv != fat:
            continue
        if itype and itype != "All" and r["item_type"] != itype:
            continue
        if oid and oid != "All" and r["outlet_id"] != oid:
            continue
        if rband and rband != "All" and _rating_band(r["rating"]) != rband:
            continue
        if search:
            hay = f"{r['item_id']} {r['item_type']} {r['outlet_id']} {r['outlet_type']} {r['tier']} {fv}".lower()
            if search not in hay:
                continue
        out.append(r)
    return out


def _iqr_info(arr):
    if len(arr) < 4:
        return {"q1": 0.0, "q3": 0.0, "low_bound": 0.0, "high_bound": 0.0, "low_count": 0, "high_count": 0}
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


def _agg(records, key_fn, cleaned_mode=True):
    groups = defaultdict(list)
    for r in records:
        k = key_fn(r)
        groups[str(k) if k not in (None, "") else "Unknown"].append(r)
    out = []
    for k, items in groups.items():
        svals = [x["sales"] for x in items]
        rvals = [x["rating"] for x in items if x["rating"] is not None]
        vvals = [(x["vis"] if cleaned_mode else x["vis_raw"]) for x in items if (x["vis"] if cleaned_mode else x["vis_raw"]) is not None]
        tot = sum(svals)
        out.append({
            "key": k,
            "count": len(items),
            "total_sales": round(tot, 2),
            "avg_sales": round(tot / len(items), 2) if items else 0.0,
            "avg_rating": round(float(np.mean(rvals)), 2) if rvals else 0.0,
            "avg_vis": round(float(np.mean(vvals)), 4) if vvals else 0.0,
            "outlet_type": items[0]["outlet_type"],
            "tier": items[0]["tier"],
            "size": items[0]["size"],
            "est_year": items[0]["est_year"],
            "item_type": items[0]["item_type"],
        })
    return sorted(out, key=lambda x: x["total_sales"], reverse=True)


def _safe_corr(a, b):
    if len(a) < 3 or len(a) != len(b):
        return 0.0
    if float(np.std(a)) == 0.0 or float(np.std(b)) == 0.0:
        return 0.0
    return round(float(np.corrcoef(a, b)[0, 1]), 4)


def compute_analysis(params):
    cleaned_mode = bool(params.get("cleaned_mode", True))
    all_records = STATE["records"]
    filtered = _filter_records(all_records, params, cleaned_mode=cleaned_mode)

    filter_options = {
        "outlet_type": sorted(set(r["outlet_type"] for r in all_records)),
        "location_tier": sorted(set(r["tier"] for r in all_records)),
        "outlet_size": sorted(set(r["size"] for r in all_records)),
        "fat_content": sorted(set((r["fat"] if cleaned_mode else r["fat_raw"]) for r in all_records)),
        "item_type": sorted(set(r["item_type"] for r in all_records)),
        "outlet_id": sorted(set(r["outlet_id"] for r in all_records)),
        "rating_band": ["4.5 - 5.0 (Excellent)", "4.0 - 4.4 (Good)", "3.0 - 3.9 (Average)", "Below 3.0 (Low)"],
    }

    if not filtered:
        return {
            "meta": {
                "filename": STATE["filename"],
                "sheets": STATE["sheets"],
                "sheet_name": STATE["sheet_name"],
                "headers": STATE["headers"],
                "mapping": STATE["mapping"],
                "total_rows": len(all_records),
                "filtered_rows": 0,
                "cleaned_mode": cleaned_mode,
            },
            "filters": filter_options,
            "kpis": {"total_sales": 0, "avg_sales": 0, "median_sales": 0, "min_sales": 0, "max_sales": 0, "avg_rating": 0, "median_rating": 0, "unique_skus": 0, "unique_types": 0, "unique_outlets": 0, "avg_vis": 0, "avg_weight": 0},
            "quality": STATE["quality"],
            "iqr": {},
            "by_item_type": [],
            "by_outlet_type": [],
            "by_tier": [],
            "by_size": [],
            "by_outlet": [],
            "by_year": [],
            "by_fat": [],
            "top_10_items": [],
            "bottom_10_items": [],
            "corr_labels": [],
            "corr_matrix": [],
            "corr_summary": {},
            "sales_hist": [],
            "rating_hist": [],
            "vis_binned": [],
            "recommendations": [],
            "explorer": {"rows": [], "total": 0, "page": 1, "page_size": 50},
        }

    sales_arr = np.array([r["sales"] for r in filtered], dtype=float)
    rat_arr = np.array([r["rating"] for r in filtered if r["rating"] is not None], dtype=float)
    vis_key = "vis" if cleaned_mode else "vis_raw"
    wt_key = "wt" if cleaned_mode else "wt_raw"
    vis_vals_all = np.array([r[vis_key] if r[vis_key] is not None else 0.0 for r in filtered], dtype=float)
    wt_vals_nonnull = np.array([r[wt_key] for r in filtered if r[wt_key] is not None], dtype=float)
    wt_vals_all = np.array([r["wt"] for r in filtered], dtype=float)
    yr_vals_all = np.array([r["est_year"] if r["est_year"] is not None else 0 for r in filtered], dtype=float)
    rat_vals_all = np.array([r["rating"] if r["rating"] is not None else 0.0 for r in filtered], dtype=float)

    total_sales = float(sales_arr.sum())
    by_item_type = _agg(filtered, lambda r: r["item_type"], cleaned_mode=cleaned_mode)
    cum = 0.0
    for row in by_item_type:
        row["share_pct"] = round(row["total_sales"] / total_sales * 100, 2) if total_sales else 0.0
        cum += row["share_pct"]
        row["cum_pct"] = round(min(cum, 100.0), 2)

    by_outlet_type = _agg(filtered, lambda r: r["outlet_type"], cleaned_mode=cleaned_mode)
    by_tier = _agg(filtered, lambda r: r["tier"], cleaned_mode=cleaned_mode)
    by_size = _agg(filtered, lambda r: r["size"], cleaned_mode=cleaned_mode)
    by_outlet = _agg(filtered, lambda r: r["outlet_id"], cleaned_mode=cleaned_mode)
    by_year = sorted(_agg(filtered, lambda r: r["est_year"] or "Unknown", cleaned_mode=cleaned_mode), key=lambda x: x["key"])
    by_fat = _agg(filtered, lambda r: r["fat"] if cleaned_mode else r["fat_raw"], cleaned_mode=cleaned_mode)
    by_item = _agg(filtered, lambda r: r["item_id"], cleaned_mode=cleaned_mode)

    corr_labels = ["Sales", "Visibility", "Weight", "Rating", "Est. Year"]
    series = [
        sales_arr,
        vis_vals_all,
        np.array([r[wt_key] if r[wt_key] is not None else float(np.mean(wt_vals_nonnull) if len(wt_vals_nonnull) else 0) for r in filtered], dtype=float),
        rat_vals_all,
        yr_vals_all,
    ]
    corr_matrix = [[_safe_corr(series[i], series[j]) for j in range(5)] for i in range(5)]
    vis_raw_arr = np.array([r["vis_raw"] if r["vis_raw"] is not None else 0.0 for r in filtered], dtype=float)
    pos_mask = vis_raw_arr > 0
    corr_summary = {
        "vis_raw": _safe_corr(vis_raw_arr, sales_arr),
        "vis_pos": _safe_corr(vis_raw_arr[pos_mask], sales_arr[pos_mask]) if pos_mask.sum() > 2 else 0.0,
        "vis_clean": _safe_corr(np.array([r["vis"] for r in filtered], dtype=float), sales_arr),
        "weight": _safe_corr(wt_vals_all, sales_arr),
        "rating": _safe_corr(rat_vals_all, sales_arr),
        "est_year": _safe_corr(yr_vals_all, sales_arr),
    }

    s_min = float(sales_arr.min())
    s_max = float(sales_arr.max())
    if s_max <= s_min:
        s_max = s_min + 1.0
    s_counts, s_edges = np.histogram(sales_arr, bins=12, range=(s_min, s_max))
    sales_hist = [{"label": f"{s_edges[i]:.0f}-{s_edges[i+1]:.0f}", "count": int(s_counts[i])} for i in range(len(s_counts))]

    r_bins = [(1.0, 1.5), (1.5, 2.0), (2.0, 2.5), (2.5, 3.0), (3.0, 3.5), (3.5, 4.0), (4.0, 4.5), (4.5, 5.01)]
    rating_hist = []
    for lo, hi in r_bins:
        label = "4.5-5.0" if hi > 5 else f"{lo:.1f}-{hi:.1f}"
        cnt = int(((rat_arr >= lo) & (rat_arr < hi)).sum()) if len(rat_arr) else 0
        rating_hist.append({"label": label, "count": cnt})

    vis_bins = [
        ("0.00 (Zero)", lambda v: v == 0),
        ("0.00-0.04", lambda v: 0 < v <= 0.04),
        ("0.04-0.08", lambda v: 0.04 < v <= 0.08),
        ("0.08-0.12", lambda v: 0.08 < v <= 0.12),
        ("0.12-0.16", lambda v: 0.12 < v <= 0.16),
        ("0.16-0.20", lambda v: 0.16 < v <= 0.20),
        ("0.20+", lambda v: v > 0.20),
    ]
    vis_binned = []
    for label, fn in vis_bins:
        vals = [r["sales"] for r in filtered if r[vis_key] is not None and fn(r[vis_key])]
        vis_binned.append({"label": label, "count": len(vals), "avg_sales": round(float(np.mean(vals)), 2) if vals else 0.0})

    iqr = {
        "Sales": _iqr_info(sales_arr),
        "Item Visibility": _iqr_info(vis_raw_arr),
        "Item Weight": _iqr_info(np.array([r["wt_raw"] for r in filtered if r["wt_raw"] is not None], dtype=float)),
        "Rating": _iqr_info(rat_arr),
    }

    recs = []
    if by_outlet:
        top_o = by_outlet[0]
        low_o = by_outlet[-1]
        if low_o["count"] < top_o["count"] * 0.8:
            recs.append({
                "priority": "High",
                "title": f"Expand SKU assortment at {low_o['key']} ({low_o['outlet_type']})",
                "detail": f"{low_o['key']} averages {low_o['avg_sales']:.2f} per item (nearly matching {top_o['key']} at {top_o['avg_sales']:.2f}) but stocks only {low_o['count']} SKUs vs {top_o['count']}. Adding high-velocity SKUs is the fastest revenue lever.",
            })
    if len(by_item_type) >= 5:
        top5_share = sum(x["share_pct"] for x in by_item_type[:5])
        recs.append({
            "priority": "High",
            "title": "Protect availability in top 5 core categories",
            "detail": f"{', '.join(x['key'] for x in by_item_type[:5])} generate {top5_share:.1f}% of filtered sales. Prioritize cold-chain replenishment and safety stock on these lines.",
        })
        low_avg = sorted(by_item_type, key=lambda x: x["avg_sales"])[0]
        high_avg = sorted(by_item_type, key=lambda x: x["avg_sales"], reverse=True)[0]
        recs.append({
            "priority": "Medium",
            "title": f"Bundle & promote {low_avg['key']} to lift basket value",
            "detail": f"{low_avg['key']} has the lowest average sales ({low_avg['avg_sales']:.2f}) compared to {high_avg['key']} ({high_avg['avg_sales']:.2f}). Test cross-category bundles and combo offers.",
        })
    if by_item_type:
        low_rat = sorted(by_item_type, key=lambda x: x["avg_rating"])[0]
        recs.append({
            "priority": "Medium",
            "title": f"Audit freshness & fulfillment for {low_rat['key']}",
            "detail": f"{low_rat['key']} carries the lowest average rating ({low_rat['avg_rating']:.2f} / 5.0). Review vendor quality, packaging, and delivery SLA.",
        })
    if STATE["quality"].get("total_missing_weight", 0) > 0 or STATE["quality"].get("zero_vis_count", 0) > 0:
        recs.append({
            "priority": "Data",
            "title": "Fix upstream POS/catalog data gaps",
            "detail": f"Detected {STATE['quality'].get('total_missing_weight', 0):,} missing Item Weight records, {STATE['quality'].get('zero_vis_count', 0):,} zero-visibility entries, and {STATE['quality'].get('unstandardized_fat_count', 0):,} inconsistent Fat Content labels. Enforce dropdown validation at ingestion.",
        })
    recs.append({
        "priority": "Insight",
        "title": "Focus on assortment depth over display area alone",
        "detail": f"Linear correlations with Sales are weak (Visibility {corr_summary['vis_raw']:+.3f}, Weight {corr_summary['weight']:+.3f}, Rating {corr_summary['rating']:+.3f}, Store Age {corr_summary['est_year']:+.3f}). Category mix and outlet SKU count drive total sales.",
    })

    page = max(1, int(params.get("page") or 1))
    page_size = min(200, max(10, int(params.get("page_size") or 50)))
    start = (page - 1) * page_size
    exp_rows = []
    for r in filtered[start : start + page_size]:
        exp_rows.append({
            "fat": r["fat"] if cleaned_mode else r["fat_raw"],
            "item_id": r["item_id"],
            "item_type": r["item_type"],
            "est_year": r["est_year"],
            "outlet_id": r["outlet_id"],
            "tier": r["tier"],
            "size": r["size"],
            "outlet_type": r["outlet_type"],
            "visibility": r["vis"] if cleaned_mode else (r["vis_raw"] if r["vis_raw"] is not None else 0.0),
            "weight": r["wt"] if cleaned_mode else r["wt_raw"],
            "sales": round(r["sales"], 2),
            "rating": r["rating"],
            "is_nc": r["is_nc"],
        })

    return {
        "meta": {
            "filename": STATE["filename"],
            "sheets": STATE["sheets"],
            "sheet_name": STATE["sheet_name"],
            "headers": STATE["headers"],
            "mapping": STATE["mapping"],
            "total_rows": len(all_records),
            "filtered_rows": len(filtered),
            "cleaned_mode": cleaned_mode,
        },
        "filters": filter_options,
        "kpis": {
            "total_sales": round(total_sales, 2),
            "avg_sales": round(float(sales_arr.mean()), 2),
            "median_sales": round(float(np.median(sales_arr)), 2),
            "min_sales": round(float(sales_arr.min()), 2),
            "max_sales": round(float(sales_arr.max()), 2),
            "avg_rating": round(float(rat_arr.mean()), 2) if len(rat_arr) else 0.0,
            "median_rating": round(float(np.median(rat_arr)), 2) if len(rat_arr) else 0.0,
            "unique_skus": len(set(r["item_id"] for r in filtered)),
            "unique_types": len(by_item_type),
            "unique_outlets": len(by_outlet),
            "avg_vis": round(float(vis_vals_all.mean()), 4),
            "avg_weight": round(float(wt_vals_nonnull.mean()), 2) if len(wt_vals_nonnull) else 0.0,
        },
        "quality": STATE["quality"],
        "iqr": iqr,
        "by_item_type": by_item_type,
        "by_outlet_type": by_outlet_type,
        "by_tier": by_tier,
        "by_size": by_size,
        "by_outlet": by_outlet,
        "by_year": by_year,
        "by_fat": by_fat,
        "top_10_items": by_item[:10],
        "bottom_10_items": list(reversed(by_item[-10:])),
        "corr_labels": corr_labels,
        "corr_matrix": corr_matrix,
        "corr_summary": corr_summary,
        "sales_hist": sales_hist,
        "rating_hist": rating_hist,
        "vis_binned": vis_binned,
        "recommendations": recs,
        "explorer": {"rows": exp_rows, "total": len(filtered), "page": page, "page_size": page_size},
    }


HTML_PAGE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>BlinkIT Grocery Sales Analysis Dashboard</title>
<style>
:root{
  --bg:#f4f7f5;--surface:#ffffff;--surface2:#f8faf9;--text:#0f172a;--muted:#64748b;
  --border:#e2e8f0;--accent:#0c831f;--accent-soft:#dcfce7;--yellow:#f8cb46;
  --blue:#2563eb;--indigo:#4f46e5;--amber:#d97706;--red:#dc2626;--teal:#0d9488;
  --shadow:0 4px 18px rgba(15,23,42,.06);
}
[data-theme="dark"]{
  --bg:#0b1220;--surface:#111a2e;--surface2:#16223a;--text:#e2e8f0;--muted:#94a3b8;
  --border:#24334f;--accent:#22c55e;--accent-soft:rgba(34,197,94,.16);--yellow:#eab308;
  --shadow:0 6px 24px rgba(0,0,0,.35);
}
*{box-sizing:border-box}
body{margin:0;font-family:Inter,system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;background:var(--bg);color:var(--text)}
.topbar{background:var(--surface);border-bottom:1px solid var(--border);position:sticky;top:0;z-index:20;box-shadow:var(--shadow)}
.topbar-accent{height:4px;background:linear-gradient(90deg,var(--accent) 0 40%,var(--yellow) 40% 100%)}
.topbar-in{max-width:1380px;margin:0 auto;padding:12px 20px;display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap}
.brand{display:flex;align-items:center;gap:12px}
.logo{width:40px;height:40px;border-radius:10px;background:var(--yellow);color:#0f172a;font-weight:900;font-size:15px;display:grid;place-items:center;letter-spacing:-.5px}
.brand h1{margin:0;font-size:18px;font-weight:800}
.brand p{margin:1px 0 0;font-size:12px;color:var(--muted)}
.top-actions{display:flex;align-items:center;gap:8px;flex-wrap:wrap}
.btn{border:1px solid var(--border);background:var(--surface);color:var(--text);padding:7px 12px;border-radius:8px;font-size:12.5px;font-weight:600;cursor:pointer;display:inline-flex;align-items:center;gap:6px}
.btn:hover{border-color:var(--accent)}
.btn-primary{background:var(--accent);color:#fff;border-color:var(--accent)}
.btn-primary:hover{filter:brightness(.95)}
.badge{background:var(--accent-soft);color:var(--accent);padding:4px 10px;border-radius:999px;font-size:11.5px;font-weight:700}
.wrap{max-width:1380px;margin:0 auto;padding:20px}
.upload-screen{min-height:70vh;display:grid;place-items:center}
.upload-card{background:var(--surface);border:2px dashed var(--border);border-radius:18px;padding:48px 36px;max-width:640px;width:100%;text-align:center;box-shadow:var(--shadow);transition:.18s}
.upload-card.drag{border-color:var(--accent);background:var(--accent-soft)}
.upload-card h2{margin:12px 0 8px;font-size:24px}
.upload-card p{margin:0 0 18px;color:var(--muted);font-size:14px;line-height:1.55}
.upload-icon{width:64px;height:64px;border-radius:16px;background:var(--accent-soft);color:var(--accent);display:inline-grid;place-items:center;font-size:28px;font-weight:800}
.hint-pills{display:flex;flex-wrap:wrap;gap:6px;justify-content:center;margin-top:20px}
.pill{font-size:11px;padding:4px 8px;border-radius:6px;background:var(--surface2);border:1px solid var(--border);color:var(--muted)}
.controls{background:var(--surface);border:1px solid var(--border);border-radius:14px;padding:14px 16px;margin-bottom:16px;box-shadow:var(--shadow)}
.filter-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:10px;align-items:end}
.field label{display:block;font-size:11px;font-weight:700;color:var(--muted);margin-bottom:4px;text-transform:uppercase;letter-spacing:.3px}
.field select,.field input{width:100%;padding:7px 9px;border:1px solid var(--border);border-radius:8px;background:var(--surface2);color:var(--text);font-size:12.5px}
.tabs{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:16px}
.tab{padding:9px 14px;border-radius:10px;border:1px solid var(--border);background:var(--surface);color:var(--muted);font-size:12.5px;font-weight:700;cursor:pointer}
.tab.active{background:var(--accent);border-color:var(--accent);color:#fff}
.kpi-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(185px,1fr));gap:12px;margin-bottom:16px}
.kpi{background:var(--surface);border:1px solid var(--border);border-radius:14px;padding:16px;box-shadow:var(--shadow);position:relative;overflow:hidden}
.kpi::before{content:"";position:absolute;left:0;top:0;bottom:0;width:4px;background:var(--accent)}
.kpi.alt::before{background:var(--blue)}
.kpi.warn::before{background:var(--amber)}
.kpi.ind::before{background:var(--indigo)}
.kpi .lbl{font-size:11.5px;font-weight:700;color:var(--muted);text-transform:uppercase;letter-spacing:.3px}
.kpi .val{font-size:24px;font-weight:800;margin:6px 0 2px}
.kpi .sub{font-size:11.5px;color:var(--muted)}
.grid-2{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:14px;margin-bottom:14px}
.grid-3{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:14px;margin-bottom:14px}
@media(max-width:980px){.grid-2,.grid-3{grid-template-columns:1fr}}
.card{background:var(--surface);border:1px solid var(--border);border-radius:14px;padding:16px;box-shadow:var(--shadow);margin-bottom:14px}
.card h3{margin:0 0 4px;font-size:15px;font-weight:800}
.card .sub{margin:0 0 12px;font-size:12px;color:var(--muted)}
.bar-row{display:grid;grid-template-columns:170px 1fr 125px;gap:10px;align-items:center;margin-bottom:7px;font-size:12px}
.bar-row.compact{grid-template-columns:120px 1fr 105px}
.bar-label{white-space:nowrap;overflow:hidden;text-overflow:ellipsis;font-weight:600}
.bar-track{height:16px;background:var(--surface2);border-radius:6px;overflow:hidden}
.bar-fill{height:100%;border-radius:6px;transition:width .25s}
.bar-val{text-align:right;font-variant-numeric:tabular-nums;color:var(--muted);font-weight:600}
table{width:100%;border-collapse:collapse;font-size:12.5px}
th,td{padding:8px 10px;border-bottom:1px solid var(--border);text-align:left}
th{font-size:11px;text-transform:uppercase;color:var(--muted);background:var(--surface2);position:sticky;top:0}
.num{text-align:right;font-variant-numeric:tabular-nums}
.tbl-wrap{max-height:420px;overflow:auto;border:1px solid var(--border);border-radius:10px}
.rec-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(290px,1fr));gap:12px}
.rec{background:var(--surface2);border:1px solid var(--border);border-left:4px solid var(--accent);border-radius:10px;padding:12px 14px}
.rec.High{border-left-color:var(--red)}
.rec.Medium{border-left-color:var(--amber)}
.rec.Data{border-left-color:var(--blue)}
.rec.Insight{border-left-color:var(--indigo)}
.rec .tag{font-size:10.5px;font-weight:800;text-transform:uppercase;letter-spacing:.4px;color:var(--muted)}
.rec h4{margin:4px 0 6px;font-size:13.5px}
.rec p{margin:0;font-size:12.5px;color:var(--muted);line-height:1.45}
.corr-tbl td{text-align:center;font-weight:700;font-variant-numeric:tabular-nums;padding:14px 8px;border:2px solid var(--surface);border-radius:6px}
.hidden{display:none!important}
.modal-bg{position:fixed;inset:0;background:rgba(15,23,42,.55);display:grid;place-items:center;z-index:50;padding:16px}
.modal{background:var(--surface);border-radius:16px;padding:22px;max-width:680px;width:100%;max-height:86vh;overflow:auto;box-shadow:var(--shadow)}
.map-grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:10px;margin:14px 0}
.status-err{color:var(--red);font-size:13px;font-weight:600;margin-top:10px}
.toggle-row{display:flex;align-items:center;gap:10px;margin-top:10px;flex-wrap:wrap;justify-content:space-between}
.pager{display:flex;align-items:center;gap:8px;justify-content:flex-end;margin-top:10px;font-size:12px;color:var(--muted)}
svg{width:100%;height:auto;display:block}
</style>
</head>
<body>
<div class="topbar">
  <div class="topbar-accent"></div>
  <div class="topbar-in">
    <div class="brand">
      <div class="logo">BK</div>
      <div>
        <h1>BlinkIT Grocery Sales Analysis</h1>
        <p id="topSub">Pure Python Upload-Driven Analytics</p>
      </div>
    </div>
    <div class="top-actions">
      <span id="rowBadge" class="badge hidden"></span>
      <select id="sheetSelect" class="btn hidden" title="Worksheet"></select>
      <button id="remapBtn" class="btn hidden">Remap Columns</button>
      <button id="reuploadBtn" class="btn hidden">Upload New File</button>
      <button id="exportBtn" class="btn btn-primary hidden">Export Cleaned CSV</button>
      <button id="themeBtn" class="btn">Dark Mode</button>
    </div>
  </div>
</div>

<div class="wrap">
  <div id="uploadScreen" class="upload-screen">
    <div id="dropZone" class="upload-card">
      <div class="upload-icon">+</div>
      <h2>Upload Grocery Dataset</h2>
      <p>Drag and drop any <strong>.xlsx</strong> or <strong>.csv</strong> BlinkIT grocery sales file here, or browse from your computer. All parsing, cleaning, correlation analysis, and visualizations run live in Python on your uploaded dataset.</p>
      <input id="fileInput" type="file" accept=".xlsx,.csv" class="hidden">
      <button id="browseBtn" class="btn btn-primary" style="padding:11px 22px;font-size:14px">Choose Excel or CSV File</button>
      <div id="uploadErr" class="status-err"></div>
      <div class="hint-pills">
        <span class="pill">Item Fat Content</span>
        <span class="pill">Item Identifier</span>
        <span class="pill">Item Type</span>
        <span class="pill">Outlet Establishment Year</span>
        <span class="pill">Outlet Identifier</span>
        <span class="pill">Outlet Location Type</span>
        <span class="pill">Outlet Size</span>
        <span class="pill">Outlet Type</span>
        <span class="pill">Item Visibility</span>
        <span class="pill">Item Weight</span>
        <span class="pill">Sales</span>
        <span class="pill">Rating</span>
      </div>
    </div>
  </div>

  <div id="dashApp" class="hidden">
    <div class="controls">
      <div class="filter-grid">
        <div class="field"><label>Outlet Type</label><select id="fOutletType"></select></div>
        <div class="field"><label>Location Tier</label><select id="fTier"></select></div>
        <div class="field"><label>Outlet Size</label><select id="fSize"></select></div>
        <div class="field"><label>Fat Content</label><select id="fFat"></select></div>
        <div class="field"><label>Item Type</label><select id="fItemType"></select></div>
        <div class="field"><label>Outlet ID</label><select id="fOutletId"></select></div>
        <div class="field"><label>Rating Band</label><select id="fRating"></select></div>
      </div>
      <div class="toggle-row">
        <div style="display:flex;align-items:center;gap:14px;flex-wrap:wrap">
          <label style="font-size:12.5px;font-weight:700;display:inline-flex;align-items:center;gap:6px;cursor:pointer">
            <input id="cleanedToggle" type="checkbox" checked> Cleaned Data Mode (standardized labels + imputed weight &amp; visibility)
          </label>
        </div>
        <button id="resetBtn" class="btn">Reset Filters</button>
      </div>
    </div>

    <div class="tabs">
      <button class="tab active" data-tab="t1">Objective 1 &middot; Business &amp; Sales</button>
      <button class="tab" data-tab="t2">Objective 2 &middot; Data Reliability</button>
      <button class="tab" data-tab="t3">Objective 3 &middot; Sales Drivers</button>
      <button class="tab" data-tab="t4">Objective 4 &middot; Business Decisions</button>
      <button class="tab" data-tab="t5">Data Explorer &amp; Export</button>
    </div>

    <div id="t1" class="tab-panel"></div>
    <div id="t2" class="tab-panel hidden"></div>
    <div id="t3" class="tab-panel hidden"></div>
    <div id="t4" class="tab-panel hidden"></div>
    <div id="t5" class="tab-panel hidden"></div>
  </div>
</div>

<div id="remapModal" class="modal-bg hidden">
  <div class="modal">
    <h3 style="margin:0 0 4px">Map Dataset Columns</h3>
    <p style="margin:0;font-size:12.5px;color:var(--muted)">Confirm or adjust how your uploaded columns map to each BlinkIT analytics field.</p>
    <div id="mapGrid" class="map-grid"></div>
    <div style="display:flex;justify-content:flex-end;gap:8px">
      <button id="cancelMap" class="btn">Cancel</button>
      <button id="applyMap" class="btn btn-primary">Apply Mapping</button>
    </div>
  </div>
</div>

<script>
const FIELD_LABELS = {
  fat_content:"Item Fat Content",
  item_id:"Item Identifier",
  item_type:"Item Type",
  est_year:"Outlet Establishment Year",
  outlet_id:"Outlet Identifier",
  tier:"Outlet Location Type",
  size:"Outlet Size",
  outlet_type:"Outlet Type",
  visibility:"Item Visibility",
  weight:"Item Weight",
  sales:"Sales",
  rating:"Rating"
};
const TYPE_COLORS = {
  "Supermarket Type1":"#0c831f",
  "Supermarket Type2":"#2563eb",
  "Supermarket Type3":"#4f46e5",
  "Grocery Store":"#d97706"
};
let STATE_DATA = null;
let CURRENT_PAGE = 1;
let SEARCH_TEXT = "";

const el = id => document.getElementById(id);
const fmtNum = (n,d=0) => Number(n||0).toLocaleString("en-US",{minimumFractionDigits:d,maximumFractionDigits:d});
const esc = s => String(s ?? "").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));

function fillSelect(sel, opts, keep){
  const prev = keep ? sel.value : "All";
  sel.innerHTML = `<option value="All">All</option>` + (opts||[]).map(v=>`<option value="${esc(v)}">${esc(v)}</option>`).join("");
  if([...sel.options].some(o=>o.value===prev)) sel.value = prev;
}

function getParams(){
  return {
    outlet_type: el("fOutletType").value || "All",
    location_tier: el("fTier").value || "All",
    outlet_size: el("fSize").value || "All",
    fat_content: el("fFat").value || "All",
    item_type: el("fItemType").value || "All",
    outlet_id: el("fOutletId").value || "All",
    rating_band: el("fRating").value || "All",
    cleaned_mode: el("cleanedToggle").checked,
    search: SEARCH_TEXT,
    page: CURRENT_PAGE,
    page_size: 50
  };
}

function renderBars(rows, opts={}){
  if(!rows || !rows.length) return `<p class="sub">No matching records.</p>`;
  const maxVal = Math.max(...rows.map(r=>r.total_sales || r.count || 0), 1);
  return rows.map((r,i)=>{
    const val = opts.metric === "count" ? r.count : r.total_sales;
    const pct = Math.max(2, (val / maxVal) * 100);
    const col = opts.colorFn ? opts.colorFn(r,i) : (opts.color || "#0c831f");
    const right = opts.rightFn ? opts.rightFn(r) : `${fmtNum(val,0)}`;
    return `<div class="bar-row ${opts.compact?"compact":""}">
      <div class="bar-label" title="${esc(r.key)}">${esc(r.key)}</div>
      <div class="bar-track"><div class="bar-fill" style="width:${pct.toFixed(1)}%;background:${col}"></div></div>
      <div class="bar-val">${right}</div>
    </div>`;
  }).join("");
}

function renderSvgColumns(rows, valueKey, labelKey, subFn, colorFn, maxYOverride){
  if(!rows || !rows.length) return `<p class="sub">No data.</p>`;
  const W=600, H=240, pL=42, pR=16, pT=22, pB=46;
  const cw=W-pL-pR, ch=H-pT-pB;
  const maxV = maxYOverride || Math.max(...rows.map(r=>r[valueKey]||0), 1);
  const slot = cw / rows.length;
  let bars = "";
  rows.forEach((r,i)=>{
    const v = r[valueKey] || 0;
    const bh = Math.max(2, (v/maxV)*ch);
    const bw = Math.min(46, slot*0.64);
    const x = pL + i*slot + (slot-bw)/2;
    const y = pT + ch - bh;
    const col = colorFn ? colorFn(r,i) : "#0c831f";
    bars += `<rect x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${bw.toFixed(1)}" height="${bh.toFixed(1)}" rx="4" fill="${col}"/>`;
    bars += `<text x="${(x+bw/2).toFixed(1)}" y="${(y-5).toFixed(1)}" text-anchor="middle" font-size="10" font-weight="700" fill="currentColor">${fmtNum(v, valueKey==="avg_sales"?1:0)}</text>`;
    bars += `<text x="${(x+bw/2).toFixed(1)}" y="${H-24}" text-anchor="middle" font-size="9.5" fill="#64748b">${esc(String(r[labelKey]).slice(0,11))}</text>`;
    if(subFn){
      bars += `<text x="${(x+bw/2).toFixed(1)}" y="${H-10}" text-anchor="middle" font-size="8.5" fill="#94a3b8">${esc(subFn(r))}</text>`;
    }
  });
  return `<svg viewBox="0 0 ${W} ${H}">
    <line x1="${pL}" y1="${pT+ch}" x2="${W-pR}" y2="${pT+ch}" stroke="#cbd5e1" stroke-width="1"/>
    ${bars}
  </svg>`;
}

function renderPareto(cats){
  if(!cats || !cats.length) return `<p class="sub">No data.</p>`;
  const W=920, H=290, pL=48, pR=46, pT=26, pB=74;
  const cw=W-pL-pR, ch=H-pT-pB;
  const maxS = Math.max(...cats.map(c=>c.total_sales), 1);
  const slot = cw / cats.length;
  let bars = "", pts = [], lbls = "";
  const y80 = pT + ch * 0.2;
  cats.forEach((c,i)=>{
    const bh = (c.total_sales/maxS)*ch;
    const bw = Math.max(8, slot*0.64);
    const x = pL + i*slot + (slot-bw)/2;
    const y = pT + ch - bh;
    const col = c.cum_pct <= 81 ? "#0c831f" : "#94a3b8";
    bars += `<rect x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${bw.toFixed(1)}" height="${bh.toFixed(1)}" rx="3" fill="${col}"/>`;
    const px = pL + i*slot + slot/2;
    const py = pT + ch * (1 - c.cum_pct/100);
    pts.push(`${px.toFixed(1)},${py.toFixed(1)}`);
    const short = c.key.replace("Fruits and Vegetables","Fruits & Veg").replace("Health and Hygiene","Health/Hyg").replace("Baking Goods","Baking").replace("Frozen Foods","Frozen").replace("Snack Foods","Snacks").replace("Soft Drinks","Soft Drk").replace("Hard Drinks","Hard Drk").replace("Starchy Foods","Starchy");
    lbls += `<text transform="translate(${px.toFixed(1)},${pT+ch+12}) rotate(32)" font-size="9.5" fill="#64748b">${esc(short)}</text>`;
  });
  let dots = "";
  pts.forEach((pt,i)=>{
    const [x,y] = pt.split(",").map(Number);
    dots += `<circle cx="${x}" cy="${y}" r="3.5" fill="#fff" stroke="#d97706" stroke-width="2"/>`;
    if(i===0 || i===4 || i===7 || i===cats.length-1){
      dots += `<text x="${x}" y="${y-9}" text-anchor="middle" font-size="10" font-weight="700" fill="#d97706">${Math.round(cats[i].cum_pct)}%</text>`;
    }
  });
  return `<svg viewBox="0 0 ${W} ${H}">
    <line x1="${pL}" y1="${y80}" x2="${W-pR}" y2="${y80}" stroke="#dc2626" stroke-dasharray="5 4" stroke-width="1.3"/>
    <text x="${W-pR-4}" y="${y80-6}" text-anchor="end" font-size="10" font-weight="700" fill="#dc2626">80% Threshold</text>
    <text x="${W-pR+6}" y="${y80+4}" font-size="9.5" fill="#dc2626">80%</text>
    <text x="${W-pR+6}" y="${pT+4}" font-size="9.5" fill="#64748b">100%</text>
    <text x="${W-pR+6}" y="${pT+ch+4}" font-size="9.5" fill="#64748b">0%</text>
    <line x1="${pL}" y1="${pT+ch}" x2="${W-pR}" y2="${pT+ch}" stroke="#cbd5e1" stroke-width="1"/>
    ${bars}
    <polyline points="${pts.join(" ")}" fill="none" stroke="#d97706" stroke-width="2.4"/>
    ${dots}${lbls}
  </svg>`;
}

function renderDonut(fatRows){
  if(!fatRows || !fatRows.length) return `<p class="sub">No data.</p>`;
  const tot = fatRows.reduce((s,r)=>s+r.total_sales,0) || 1;
  const cols = ["#0c831f","#2563eb","#d97706","#7c3aed","#dc2626"];
  const R=62, C=2*Math.PI*R;
  let off=0, segs="", leg="";
  fatRows.forEach((r,i)=>{
    const frac = r.total_sales/tot;
    const len = frac*C;
    const col = cols[i%cols.length];
    segs += `<circle cx="80" cy="80" r="${R}" fill="none" stroke="${col}" stroke-width="24" stroke-dasharray="${len.toFixed(2)} ${(C-len).toFixed(2)}" stroke-dashoffset="${(-off).toFixed(2)}" transform="rotate(-90 80 80)"/>`;
    off += len;
    leg += `<div style="display:flex;justify-content:space-between;align-items:center;font-size:12.5px;margin-bottom:6px">
      <span><span style="display:inline-block;width:10px;height:10px;border-radius:3px;background:${col};margin-right:7px"></span><strong>${esc(r.key)}</strong></span>
      <span style="color:var(--muted)">${fmtNum(r.total_sales,0)} (${(frac*100).toFixed(1)}%) &middot; n=${fmtNum(r.count)}</span>
    </div>`;
  });
  return `<div style="display:flex;gap:20px;align-items:center;flex-wrap:wrap">
    <svg viewBox="0 0 160 160" style="width:160px;flex-shrink:0">${segs}<text x="80" y="77" text-anchor="middle" font-size="11" fill="#64748b">Sales</text><text x="80" y="94" text-anchor="middle" font-size="14" font-weight="800" fill="currentColor">${fmtNum(tot/1000,0)}k</text></svg>
    <div style="flex:1;min-width:190px">${leg}</div>
  </div>`;
}

function renderAll(d){
  STATE_DATA = d;
  el("uploadScreen").classList.add("hidden");
  el("dashApp").classList.remove("hidden");
  el("rowBadge").classList.remove("hidden");
  el("remapBtn").classList.remove("hidden");
  el("reuploadBtn").classList.remove("hidden");
  el("exportBtn").classList.remove("hidden");

  el("topSub").textContent = `${d.meta.filename} • ${d.meta.cleaned_mode ? "Cleaned Mode" : "Raw Mode"} • Dynamic Upload`;
  el("rowBadge").textContent = `${fmtNum(d.meta.filtered_rows)} / ${fmtNum(d.meta.total_rows)} rows`;

  if(d.meta.sheets && d.meta.sheets.length > 1){
    el("sheetSelect").classList.remove("hidden");
    el("sheetSelect").innerHTML = d.meta.sheets.map(s=>`<option value="${esc(s)}" ${s===d.meta.sheet_name?"selected":""}>${esc(s)}</option>`).join("");
  } else {
    el("sheetSelect").classList.add("hidden");
  }

  fillSelect(el("fOutletType"), d.filters.outlet_type, true);
  fillSelect(el("fTier"), d.filters.location_tier, true);
  fillSelect(el("fSize"), d.filters.outlet_size, true);
  fillSelect(el("fFat"), d.filters.fat_content, true);
  fillSelect(el("fItemType"), d.filters.item_type, true);
  fillSelect(el("fOutletId"), d.filters.outlet_id, true);
  fillSelect(el("fRating"), d.filters.rating_band, true);

  const k = d.kpis;
  el("t1").innerHTML = `
    <div class="kpi-grid">
      <div class="kpi"><div class="lbl">Total Sales</div><div class="val">${fmtNum(k.total_sales,2)}</div><div class="sub">Across ${fmtNum(d.meta.filtered_rows)} records</div></div>
      <div class="kpi alt"><div class="lbl">Avg Sales / Item</div><div class="val">${fmtNum(k.avg_sales,2)}</div><div class="sub">Median ${fmtNum(k.median_sales,2)} | Max ${fmtNum(k.max_sales,0)}</div></div>
      <div class="kpi warn"><div class="lbl">Avg Rating</div><div class="val">${fmtNum(k.avg_rating,2)} / 5</div><div class="sub">Median ${fmtNum(k.median_rating,2)}</div></div>
      <div class="kpi ind"><div class="lbl">Unique Products</div><div class="val">${fmtNum(k.unique_skus)}</div><div class="sub">${k.unique_types} categories &middot; ${k.unique_outlets} outlets</div></div>
    </div>
    <div class="grid-2">
      <div class="card">
        <h3>Task 1.1 &middot; Sales by Product Category</h3>
        <p class="sub">All ${d.by_item_type.length} item types sorted by total sales (avg per SKU shown).</p>
        ${renderBars(d.by_item_type,{colorFn:(_,i)=>i<5?"#0c831f":(i<10?"#0d9488":"#64748b"),rightFn:r=>`${fmtNum(r.total_sales,0)} (${fmtNum(r.avg_sales,0)})`})}
      </div>
      <div>
        <div class="card">
          <h3>Task 1.2 &middot; Fat Content Sales Split</h3>
          <p class="sub">${d.meta.cleaned_mode?"Standardized to canonical labels.":"Showing raw uploaded labels."}</p>
          ${renderDonut(d.by_fat)}
        </div>
        <div class="card">
          <h3>Task 1.3 &middot; Sales Distribution</h3>
          <p class="sub">Range ${fmtNum(k.min_sales,1)} to ${fmtNum(k.max_sales,1)} across 12 bins.</p>
          ${renderSvgColumns(d.sales_hist,"count","label",null,()=>"#0c831f")}
        </div>
      </div>
    </div>
    <div class="grid-3">
      <div class="card"><h3>By Outlet Type</h3><p class="sub">Revenue &amp; item count</p>${renderBars(d.by_outlet_type,{compact:true,colorFn:r=>TYPE_COLORS[r.key]||"#0c831f",rightFn:r=>`${fmtNum(r.total_sales,0)} (n=${r.count})`})}</div>
      <div class="card"><h3>By Location Tier</h3><p class="sub">Tier-wise revenue share</p>${renderBars(d.by_tier,{compact:true,color:"#2563eb",rightFn:r=>`${fmtNum(r.total_sales,0)} (n=${r.count})`})}</div>
      <div class="card"><h3>By Outlet Size</h3><p class="sub">Small / Medium / High</p>${renderBars(d.by_size,{compact:true,color:"#0d9488",rightFn:r=>`${fmtNum(r.total_sales,0)} (n=${r.count})`})}</div>
    </div>
    <div class="card">
      <h3>Task 1.4 &middot; Customer Rating Distribution</h3>
      <p class="sub">Distribution of customer ratings across all matching items (scale 1.0 - 5.0).</p>
      ${renderSvgColumns(d.rating_hist,"count","label",null,(_,i)=>i>=6?"#0c831f":(i>=5?"#0d9488":"#d97706"))}
    </div>`;

  const q = d.quality;
  const rawFatRows = Object.entries(q.raw_fat_counts||{}).map(([k,v])=>({key:k,count:v}));
  const cleanFatRows = Object.entries(q.clean_fat_counts||{}).map(([k,v])=>({key:k,count:v}));
  const missOutRows = Object.entries(q.missing_wt_by_outlet||{}).map(([k,v])=>({key:k,count:v}));
  const iqrRows = Object.entries(d.iqr||{}).map(([name,v])=>`<tr><td><strong>${esc(name)}</strong></td><td class="num">${v.q1}</td><td class="num">${v.q3}</td><td class="num">${v.low_bound}</td><td class="num">${v.high_bound}</td><td class="num">${v.low_count}</td><td class="num">${v.high_count}</td></tr>`).join("");
  el("t2").innerHTML = `
    <div class="kpi-grid">
      <div class="kpi warn"><div class="lbl">Missing Item Weight</div><div class="val">${fmtNum(q.total_missing_weight)}</div><div class="sub">Imputed: ${fmtNum(q.wt_imputed_by_id)} by ID + ${fmtNum(q.wt_imputed_by_type)} by type</div></div>
      <div class="kpi"><div class="lbl">Duplicate Records</div><div class="val">${fmtNum(q.exact_dups)}</div><div class="sub">(Item ID, Outlet ID) dups: ${fmtNum(q.pair_dups)}</div></div>
      <div class="kpi alt"><div class="lbl">Zero Item Visibility</div><div class="val">${fmtNum(q.zero_vis_count)}</div><div class="sub">Imputed in Cleaned Mode: ${fmtNum(q.vis_imputed)}</div></div>
      <div class="kpi ind"><div class="lbl">Unstandardized Labels</div><div class="val">${fmtNum(q.unstandardized_fat_count)}</div><div class="sub">NC* tagged Low Fat: ${fmtNum(q.nc_low_fat)}</div></div>
    </div>
    <div class="grid-2">
      <div class="card">
        <h3>Task 2.1 &middot; Missing Item Weight by Outlet</h3>
        <p class="sub">Full-dataset audit showing which outlets lacked Item Weight.</p>
        ${missOutRows.length ? renderBars(missOutRows,{metric:"count",compact:true,color:"#dc2626",rightFn:r=>`${fmtNum(r.count)} rows`}) : `<p class="sub">No missing weights found.</p>`}
        <div class="sub" style="margin-top:12px">Raw missing columns: ${Object.keys(q.raw_missing||{}).length ? Object.entries(q.raw_missing).map(([k,v])=>`<strong>${esc(k)}</strong>: ${fmtNum(v)}`).join(", ") : "None"}</div>
      </div>
      <div class="card">
        <h3>Task 2.4 &middot; Fat Content Standardization</h3>
        <p class="sub">Before cleaning (${rawFatRows.length} raw labels) vs After cleaning (${cleanFatRows.length} labels).</p>
        <div style="font-size:11px;font-weight:800;color:var(--red);margin-bottom:6px">BEFORE (RAW)</div>
        ${renderBars(rawFatRows,{metric:"count",compact:true,colorFn:r=>(r.key==="Low Fat"||r.key==="Regular")?"#64748b":"#d97706",rightFn:r=>fmtNum(r.count)})}
        <div style="font-size:11px;font-weight:800;color:var(--accent);margin:12px 0 6px">AFTER (STANDARDIZED)</div>
        ${renderBars(cleanFatRows,{metric:"count",compact:true,color:"#0c831f",rightFn:r=>`${fmtNum(r.count)} (${(r.count/Math.max(1,q.row_count)*100).toFixed(1)}%)`})}
      </div>
    </div>
    <div class="card">
      <h3>Task 2.3 &middot; IQR Outlier Audit (Filtered View)</h3>
      <p class="sub">Standard 1.5 &times; IQR bounds applied to numeric columns.</p>
      <div class="tbl-wrap"><table><thead><tr><th>Column</th><th class="num">Q1</th><th class="num">Q3</th><th class="num">Low Bound</th><th class="num">High Bound</th><th class="num">Low Outliers</th><th class="num">High Outliers</th></tr></thead><tbody>${iqrRows}</tbody></table></div>
    </div>`;

  const corrHead = `<tr><th>Feature</th>${d.corr_labels.map(l=>`<th>${esc(l)}</th>`).join("")}</tr>`;
  const corrBody = d.corr_matrix.map((row,i)=>`<tr><td><strong>${esc(d.corr_labels[i])}</strong></td>${row.map(v=>{
    const mag = Math.min(1, Math.abs(v));
    const bg = v>=0 ? `rgba(12,131,31,${0.08+mag*0.72})` : `rgba(220,38,38,${0.08+mag*0.72})`;
    const fg = mag>0.5 ? "#fff" : "inherit";
    return `<td style="background:${bg};color:${fg}">${v>=0?"+":""}${v.toFixed(3)}</td>`;
  }).join("")}</tr>`).join("");

  const outRows = d.by_outlet.map(o=>`<tr><td><strong>${esc(o.key)}</strong></td><td>${esc(o.outlet_type)}</td><td>${esc(o.tier)}</td><td>${esc(o.size)}</td><td class="num">${o.est_year||""}</td><td class="num">${fmtNum(o.count)}</td><td class="num">${fmtNum(o.total_sales,2)}</td><td class="num">${fmtNum(o.avg_sales,2)}</td><td class="num">${fmtNum(o.avg_rating,2)}</td></tr>`).join("");

  el("t3").innerHTML = `
    <div class="grid-2">
      <div class="card">
        <h3>Task 3.2 &middot; Outlet Performance Ranking</h3>
        <p class="sub">Colored by outlet type — note how SKU count drives total sales gap.</p>
        ${renderBars(d.by_outlet,{colorFn:r=>TYPE_COLORS[r.outlet_type]||"#0c831f",rightFn:r=>`${fmtNum(r.total_sales,0)} | n=${r.count}`})}
        <div style="display:flex;gap:12px;flex-wrap:wrap;font-size:11px;color:var(--muted);margin-top:8px">
          ${Object.entries(TYPE_COLORS).map(([k,c])=>`<span><span style="display:inline-block;width:9px;height:9px;border-radius:2px;background:${c};margin-right:4px"></span>${esc(k)}</span>`).join("")}
        </div>
      </div>
      <div class="card">
        <h3>Task 3.3 &middot; Pearson Correlation Matrix</h3>
        <p class="sub">Raw Visibility r = ${d.corr_summary.vis_raw.toFixed(3)} | Positive-only Vis r = ${d.corr_summary.vis_pos.toFixed(3)}</p>
        <table class="corr-tbl"><thead>${corrHead}</thead><tbody>${corrBody}</tbody></table>
      </div>
    </div>
    <div class="grid-2">
      <div class="card">
        <h3>Average Sales by Visibility Band</h3>
        <p class="sub">Checks whether higher shelf visibility translates into higher item sales.</p>
        ${renderSvgColumns(d.vis_binned,"avg_sales","label",r=>`n=${r.count}`,(_,i)=>i===0?"#d97706":"#0d9488",200)}
      </div>
      <div class="card">
        <h3>Sales by Outlet Establishment Year</h3>
        <p class="sub">Compares store cohorts across launch years.</p>
        ${renderSvgColumns(d.by_year,"total_sales","key",r=>`n=${r.count}`,()=>"#2563eb")}
      </div>
    </div>
    <div class="card">
      <h3>Task 3.4 &middot; Detailed Outlet Comparison</h3>
      <p class="sub">Side-by-side comparison of high- and low-performing outlets.</p>
      <div class="tbl-wrap"><table><thead><tr><th>Outlet</th><th>Type</th><th>Tier</th><th>Size</th><th class="num">Est. Year</th><th class="num">SKUs</th><th class="num">Total Sales</th><th class="num">Avg Sales</th><th class="num">Avg Rating</th></tr></thead><tbody>${outRows}</tbody></table></div>
    </div>`;

  const topItemRows = d.top_10_items.map((x,i)=>`<tr><td>${i+1}</td><td><strong>${esc(x.key)}</strong></td><td>${esc(x.item_type)}</td><td class="num">${x.count}</td><td class="num">${fmtNum(x.total_sales,2)}</td><td class="num">${fmtNum(x.avg_sales,2)}</td><td class="num">${fmtNum(x.avg_rating,2)}</td></tr>`).join("");
  const botItemRows = d.bottom_10_items.map((x,i)=>`<tr><td>${i+1}</td><td><strong>${esc(x.key)}</strong></td><td>${esc(x.item_type)}</td><td class="num">${x.count}</td><td class="num">${fmtNum(x.total_sales,2)}</td><td class="num">${fmtNum(x.avg_sales,2)}</td><td class="num">${fmtNum(x.avg_rating,2)}</td></tr>`).join("");
  const recCards = d.recommendations.map(r=>`<div class="rec ${esc(r.priority)}"><div class="tag">${esc(r.priority)} Priority</div><h4>${esc(r.title)}</h4><p>${esc(r.detail)}</p></div>`).join("");

  el("t4").innerHTML = `
    <div class="card">
      <h3>Task 4.1 &middot; Pareto 80/20 Category Contribution</h3>
      <p class="sub">Green bars drive the first ~80% of total sales; amber line shows cumulative share.</p>
      ${renderPareto(d.by_item_type)}
    </div>
    <div class="grid-2">
      <div class="card">
        <h3>Top 10 Products (by Total Sales)</h3>
        <div class="tbl-wrap"><table><thead><tr><th>#</th><th>Item ID</th><th>Category</th><th class="num">Outlets</th><th class="num">Total Sales</th><th class="num">Avg Sales</th><th class="num">Rating</th></tr></thead><tbody>${topItemRows}</tbody></table></div>
      </div>
      <div class="card">
        <h3>Task 4.3 &middot; Bottom 10 Products (Attention Needed)</h3>
        <div class="tbl-wrap"><table><thead><tr><th>#</th><th>Item ID</th><th>Category</th><th class="num">Outlets</th><th class="num">Total Sales</th><th class="num">Avg Sales</th><th class="num">Rating</th></tr></thead><tbody>${botItemRows}</tbody></table></div>
      </div>
    </div>
    <div class="card">
      <h3>Task 4.4 &middot; Practical Business Recommendations</h3>
      <p class="sub">Generated dynamically from the currently filtered dataset.</p>
      <div class="rec-grid">${recCards}</div>
    </div>`;

  const ex = d.explorer;
  const maxPage = Math.max(1, Math.ceil(ex.total / ex.page_size));
  const exBody = ex.rows.map(r=>`<tr>
    <td>${esc(r.fat)}</td><td><strong>${esc(r.item_id)}</strong></td><td>${esc(r.item_type)}</td>
    <td class="num">${r.est_year??""}</td><td>${esc(r.outlet_id)}</td><td>${esc(r.tier)}</td>
    <td>${esc(r.size)}</td><td>${esc(r.outlet_type)}</td>
    <td class="num">${r.visibility!==null?Number(r.visibility).toFixed(4):""}</td>
    <td class="num">${r.weight!==null&&r.weight!==undefined?Number(r.weight).toFixed(2):"—"}</td>
    <td class="num">${fmtNum(r.sales,2)}</td><td class="num">${r.rating!==null?fmtNum(r.rating,1):"—"}</td>
  </tr>`).join("");

  el("t5").innerHTML = `
    <div class="card">
      <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:10px">
        <div>
          <h3>Data Explorer &amp; Export</h3>
          <p class="sub" style="margin:0">Showing ${fmtNum(ex.rows.length)} of ${fmtNum(ex.total)} matching records (${d.meta.cleaned_mode?"Cleaned":"Raw"} values).</p>
        </div>
        <div style="display:flex;gap:8px;align-items:center">
          <input id="searchBox" type="search" placeholder="Search SKU, category, outlet..." value="${esc(SEARCH_TEXT)}" style="padding:7px 10px;border:1px solid var(--border);border-radius:8px;background:var(--surface2);color:var(--text);font-size:12.5px;width:240px">
          <button id="searchBtn" class="btn">Search</button>
        </div>
      </div>
      <div class="tbl-wrap">
        <table>
          <thead><tr><th>Fat Content</th><th>Item ID</th><th>Item Type</th><th class="num">Year</th><th>Outlet</th><th>Tier</th><th>Size</th><th>Outlet Type</th><th class="num">Visibility</th><th class="num">Weight</th><th class="num">Sales</th><th class="num">Rating</th></tr></thead>
          <tbody>${exBody}</tbody>
        </table>
      </div>
      <div class="pager">
        <button id="prevPg" class="btn" ${ex.page<=1?"disabled":""}>Prev</button>
        <span>Page ${ex.page} of ${maxPage}</span>
        <button id="nextPg" class="btn" ${ex.page>=maxPage?"disabled":""}>Next</button>
      </div>
    </div>`;

  el("searchBtn").onclick = ()=>{ SEARCH_TEXT = el("searchBox").value; CURRENT_PAGE = 1; refreshAnalysis(); };
  el("searchBox").onkeydown = e=>{ if(e.key==="Enter"){ SEARCH_TEXT = el("searchBox").value; CURRENT_PAGE = 1; refreshAnalysis(); } };
  el("prevPg").onclick = ()=>{ if(CURRENT_PAGE>1){ CURRENT_PAGE--; refreshAnalysis(); } };
  el("nextPg").onclick = ()=>{ if(CURRENT_PAGE<maxPage){ CURRENT_PAGE++; refreshAnalysis(); } };
}

async function refreshAnalysis(){
  const res = await fetch("/api/analyze",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify(getParams())});
  const data = await res.json();
  if(!res.ok){ alert(data.error || "Analysis failed"); return; }
  renderAll(data);
}

async function uploadFile(file){
  if(!file) return;
  el("uploadErr").textContent = "Parsing and analyzing file...";
  try{
    const buf = await file.arrayBuffer();
    const res = await fetch(`/api/upload?filename=${encodeURIComponent(file.name)}`,{method:"POST",body:buf});
    const data = await res.json();
    if(!res.ok){ el("uploadErr").textContent = data.error || "Upload failed."; return; }
    el("uploadErr").textContent = "";
    CURRENT_PAGE = 1;
    SEARCH_TEXT = "";
    renderAll(data);
  }catch(err){
    el("uploadErr").textContent = "Upload error: " + err.message;
  }
}

el("browseBtn").onclick = ()=>el("fileInput").click();
el("fileInput").onchange = e=>{ if(e.target.files[0]) uploadFile(e.target.files[0]); };
el("reuploadBtn").onclick = ()=>{ el("fileInput").value=""; el("fileInput").click(); };

const dz = el("dropZone");
["dragenter","dragover"].forEach(ev=>dz.addEventListener(ev,e=>{e.preventDefault();dz.classList.add("drag");}));
["dragleave","drop"].forEach(ev=>dz.addEventListener(ev,e=>{e.preventDefault();dz.classList.remove("drag");}));
dz.addEventListener("drop",e=>{ if(e.dataTransfer.files[0]) uploadFile(e.dataTransfer.files[0]); });

["fOutletType","fTier","fSize","fFat","fItemType","fOutletId","fRating","cleanedToggle"].forEach(id=>{
  el(id).onchange = ()=>{ CURRENT_PAGE = 1; refreshAnalysis(); };
});
el("resetBtn").onclick = ()=>{
  ["fOutletType","fTier","fSize","fFat","fItemType","fOutletId","fRating"].forEach(id=>el(id).value="All");
  SEARCH_TEXT = "";
  CURRENT_PAGE = 1;
  refreshAnalysis();
};

el("sheetSelect").onchange = async ()=>{
  const res = await fetch("/api/remap",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({sheet_name:el("sheetSelect").value})});
  const data = await res.json();
  if(res.ok){ CURRENT_PAGE=1; renderAll(data); }
};

el("exportBtn").onclick = ()=>{
  const p = getParams();
  const qs = new URLSearchParams({
    outlet_type:p.outlet_type,location_tier:p.location_tier,outlet_size:p.outlet_size,
    fat_content:p.fat_content,item_type:p.item_type,outlet_id:p.outlet_id,
    rating_band:p.rating_band,search:p.search,cleaned:p.cleaned_mode?"1":"0"
  });
  window.location.href = `/api/export.csv?${qs.toString()}`;
};

el("remapBtn").onclick = ()=>{
  if(!STATE_DATA) return;
  const hdrs = STATE_DATA.meta.headers;
  const map = STATE_DATA.meta.mapping;
  el("mapGrid").innerHTML = Object.entries(FIELD_LABELS).map(([k,lbl])=>`
    <div class="field"><label>${esc(lbl)}</label>
      <select data-map="${k}">
        <option value="">-- Not mapped --</option>
        ${hdrs.map(h=>`<option value="${esc(h)}" ${map[k]===h?"selected":""}>${esc(h)}</option>`).join("")}
      </select>
    </div>`).join("");
  el("remapModal").classList.remove("hidden");
};
el("cancelMap").onclick = ()=>el("remapModal").classList.add("hidden");
el("applyMap").onclick = async ()=>{
  const mapping = {};
  document.querySelectorAll("[data-map]").forEach(s=>{ if(s.value) mapping[s.dataset.map]=s.value; });
  const res = await fetch("/api/remap",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({mapping})});
  const data = await res.json();
  if(res.ok){ el("remapModal").classList.add("hidden"); CURRENT_PAGE=1; renderAll(data); }
};

el("themeBtn").onclick = ()=>{
  const isDark = document.documentElement.getAttribute("data-theme")==="dark";
  document.documentElement.setAttribute("data-theme", isDark ? "light" : "dark");
  el("themeBtn").textContent = isDark ? "Dark Mode" : "Light Mode";
};

document.querySelectorAll(".tab").forEach(btn=>{
  btn.onclick = ()=>{
    document.querySelectorAll(".tab").forEach(b=>b.classList.remove("active"));
    document.querySelectorAll(".tab-panel").forEach(p=>p.classList.add("hidden"));
    btn.classList.add("active");
    el(btn.dataset.tab).classList.remove("hidden");
  };
});
</script>
</body>
</html>
"""


class BlinkitRequestHandler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        sys.stdout.write(f"[BlinkIT] {self.address_string()} - {fmt % args}\n")
        sys.stdout.flush()

    def _send_json(self, code, payload):
        body = json.dumps(payload).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _send_html(self, html):
        body = html.encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path == "/":
            self._send_html(HTML_PAGE)
            return
        if parsed.path == "/api/export.csv":
            qs = urllib.parse.parse_qs(parsed.query)
            cleaned_mode = qs.get("cleaned", ["1"])[0] != "0"
            params = {
                "outlet_type": qs.get("outlet_type", ["All"])[0],
                "location_tier": qs.get("location_tier", ["All"])[0],
                "outlet_size": qs.get("outlet_size", ["All"])[0],
                "fat_content": qs.get("fat_content", ["All"])[0],
                "item_type": qs.get("item_type", ["All"])[0],
                "outlet_id": qs.get("outlet_id", ["All"])[0],
                "rating_band": qs.get("rating_band", ["All"])[0],
                "search": qs.get("search", [""])[0],
            }
            with STATE_LOCK:
                rows = _filter_records(STATE["records"], params, cleaned_mode=cleaned_mode)
            buf = io.StringIO()
            writer = csv.writer(buf)
            writer.writerow([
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
            ])
            for r in rows:
                writer.writerow([
                    r["fat"] if cleaned_mode else r["fat_raw"],
                    r["item_id"],
                    r["item_type"],
                    r["est_year"] if r["est_year"] is not None else "",
                    r["outlet_id"],
                    r["tier"],
                    r["size"],
                    r["outlet_type"],
                    f"{r['vis']:.6f}" if cleaned_mode else ("" if r["vis_raw"] is None else f"{r['vis_raw']:.6f}"),
                    f"{r['wt']:.4f}" if cleaned_mode else ("" if r["wt_raw"] is None else f"{r['wt_raw']:.4f}"),
                    f"{r['sales']:.4f}",
                    f"{r['rating']:.2f}" if r["rating"] is not None else "",
                ])
            body = buf.getvalue().encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/csv; charset=utf-8")
            self.send_header("Content-Disposition", 'attachment; filename="blinkit_cleaned_export.csv"')
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
            return
        self._send_json(404, {"error": "Not found"})

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        length = int(self.headers.get("Content-Length", "0"))
        raw = self.rfile.read(length) if length > 0 else b""

        if parsed.path == "/api/upload":
            qs = urllib.parse.parse_qs(parsed.query)
            filename = qs.get("filename", ["dataset.xlsx"])[0]
            ext = os.path.splitext(filename)[1].lower()
            try:
                if ext == ".csv":
                    headers, rows, sheets, sheet_name = parse_csv_bytes(raw)
                elif ext in (".xlsx", ".xlsm"):
                    headers, rows, sheets, sheet_name = parse_xlsx_bytes(raw)
                else:
                    self._send_json(400, {"error": "Only .xlsx and .csv files are supported."})
                    return
                if not headers or not rows:
                    self._send_json(400, {"error": "Uploaded file appears to be empty."})
                    return
                mapping = auto_map_columns(headers)
                records, quality = build_records_and_quality(headers, rows, mapping)
                with STATE_LOCK:
                    STATE.update({
                        "filename": filename,
                        "file_bytes": raw,
                        "file_ext": ext,
                        "sheets": sheets,
                        "sheet_name": sheet_name,
                        "headers": headers,
                        "rows": rows,
                        "mapping": mapping,
                        "records": records,
                        "quality": quality,
                    })
                    result = compute_analysis({"cleaned_mode": True})
                self._send_json(200, result)
            except Exception as exc:
                self._send_json(400, {"error": f"Failed to parse file: {exc}"})
            return

        if parsed.path == "/api/remap":
            try:
                payload = json.loads(raw.decode("utf-8") or "{}")
                with STATE_LOCK:
                    if not STATE["file_bytes"]:
                        self._send_json(400, {"error": "No file uploaded yet."})
                        return
                    if payload.get("sheet_name") and STATE["file_ext"] != ".csv":
                        headers, rows, sheets, sheet_name = parse_xlsx_bytes(STATE["file_bytes"], payload["sheet_name"])
                        mapping = auto_map_columns(headers)
                        STATE["headers"] = headers
                        STATE["rows"] = rows
                        STATE["sheets"] = sheets
                        STATE["sheet_name"] = sheet_name
                        STATE["mapping"] = mapping
                    if isinstance(payload.get("mapping"), dict):
                        STATE["mapping"] = {k: v for k, v in payload["mapping"].items() if v in STATE["headers"]}
                    records, quality = build_records_and_quality(STATE["headers"], STATE["rows"], STATE["mapping"])
                    STATE["records"] = records
                    STATE["quality"] = quality
                    result = compute_analysis({"cleaned_mode": True})
                self._send_json(200, result)
            except Exception as exc:
                self._send_json(400, {"error": f"Remap error: {exc}"})
            return

        if parsed.path == "/api/analyze":
            try:
                params = json.loads(raw.decode("utf-8") or "{}")
                with STATE_LOCK:
                    if not STATE["records"]:
                        self._send_json(400, {"error": "No dataset loaded yet."})
                        return
                    result = compute_analysis(params)
                self._send_json(200, result)
            except Exception as exc:
                self._send_json(400, {"error": f"Analysis error: {exc}"})
            return

        self._send_json(404, {"error": "Not found"})


def main():
    args = sys.argv[1:]
    open_browser = True
    port = 8501
    for a in args:
        if a == "--no-browser":
            open_browser = False
        elif a.isdigit():
            port = int(a)
    server = ThreadingHTTPServer(("127.0.0.1", port), BlinkitRequestHandler)
    url = f"http://127.0.0.1:{port}"
    print(f"BlinkIT Dashboard running at {url}")
    if open_browser:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
