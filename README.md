# BlinkIT Grocery Sales Analysis (Pure Python, Upload-Driven)

A complete **upload-driven** Python analytics solution for the **Sapphire IQ — BlinkIT Grocery Sales Analysis** project (Project 2 of 6). No Jupyter Notebook or extra package installations are required — it runs on standard Python 3.11 + `numpy`.

## Option A — Interactive Upload Web Dashboard (Recommended)
```powershell
python dashboard_server.py        # or double-click run_dashboard.bat
```
Opens **http://127.0.0.1:8501** in your browser. Starts completely empty — drag and drop or browse any `.xlsx` (multi-sheet supported) or `.csv` file to analyze live.

### Features
- **Dynamic file upload:** Upload any grocery sales `.xlsx` or `.csv` file at runtime.
- **Auto-column detection & manual remapping:** Detects all 12 BlinkIT columns automatically and lets you remap if headers differ.
- **Live Raw vs Cleaned Data toggle:** Standardizes `Item Fat Content` (`LF` / `low fat` → `Low Fat`, `reg` → `Regular`), imputes missing `Item Weight` (`Item Identifier` mean → `Item Type` median), imputes implausible `Item Visibility == 0` values, and flags Non-Consumable (`NC*`) items.
- **Cross-filters:** Outlet Type, Location Tier, Outlet Size, Fat Content, Item Type, Outlet ID, Rating Band, and live SKU search.
- **5 Interactive Tabs aligned with Sapphire IQ Objectives:**
  1. **Objective 1 · Business & Sales** (Tasks 1.1–1.4): KPI summary, 16-category sales bar chart, Outlet Type / Tier / Size breakdown, Sales & Rating distributions, Fat Content split.
  2. **Objective 2 · Data Reliability** (Tasks 2.1–2.4): Missing `Item Weight` by outlet, duplicate record audit, zero-visibility & IQR outlier analysis, before/after `Item Fat Content` standardization.
  3. **Objective 3 · Sales Drivers** (Tasks 3.1–3.4): All-outlet performance ranking (SKU count vs Avg Sales), 5×5 Pearson correlation heatmap, visibility-band vs avg sales chart, high vs low performers comparison.
  4. **Objective 4 · Business Decisions** (Tasks 4.1–4.4): Pareto 80/20 category contribution curve, Top 10 & Bottom 10 SKUs, underperforming area diagnostics, and dynamic data-backed recommendations.
  5. **Data Explorer & Export:** Filterable/searchable order rows and 1-click **Download Cleaned CSV**.
- **Light / Dark mode** toggle.

## Option B — Command-Line Python Report (`blinkit_analysis.py`)
```powershell
python blinkit_analysis.py path\to\BlinkIT_Grocery_Data.xlsx
python blinkit_analysis.py path\to\BlinkIT_Grocery_Data.xlsx --export-cleaned cleaned_blinkit.csv
```
Prints a complete terminal report covering **all 4 Objectives and 16 Tasks (1.1–4.4)** and optionally exports the cleaned CSV.

## Expected Columns (auto-detected)
`Item Fat Content`, `Item Identifier`, `Item Type`, `Outlet Establishment Year`, `Outlet Identifier`, `Outlet Location Type`, `Outlet Size`, `Outlet Type`, `Item Visibility`, `Item Weight`, `Sales`, `Rating`
