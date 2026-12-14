# `edtech_dashboard.py` — Run Log, Fixes, Assumptions & Undo Guide

**Date:** 2026-12-14  
**Script:** `Scripts/edtech_dashboard.py`  
**Input:** `provided files/22022023_El sector edutech a Catalunya.xlsx` (sheet `2023`, 1,484 rows × 38 columns)  
**Outputs:**
- `out/edtech_anonymized.xlsx` (1,484 rows × 31 columns, shuffled order, sensitive columns dropped)
- `out/edtech_dashboard.html` (12 KPI cards, 17 charts rendered, 0 skipped)
- `index.html` (root GitHub Pages copy of `out/edtech_dashboard.html`)

---

## 1. Environment Setup

Installed the required Python packages into `/home/codespace/.python/current/bin/python3` via `pip install pandas openpyxl plotly`:
- `pandas==3.1.2`
- `openpyxl==3.1.5`
- `plotly==7.2.0`
- `numpy==2.5.5`
- `et-xmlfile==2.0.0`, `narwhals==2.31.0`

---

## 2. Changes Made to `Scripts/edtech_dashboard.py` (with Undo Instructions)

### 2.1 Auto-detect Excel header row (`_detect_header` & `load`)
- **Why:** Sheet `2023` has a title banner in Row 1 (`MAPATGE DE LES EMPRESES DEL SECTOR EDUTECH A CATALUNYA 2023`) and column headers in Row 2 (`header=1`). Reading `header=0` matched `0 / 38` headers in `CONFIG`.
- **Change:** Added `_detect_header()` (lines 159–166) scanning the first 10 rows and selecting the row with the most normalized `CONFIG` header matches (`header=1` on the real file, `header=0` on `--demo`).
- **How to undo:** Remove `_detect_header()` and replace lines 170–172 with:
  ```python
  raw = pd.read_excel(path, sheet_name=sheet if sheet else 0)
  lookup = {norm(h): k for k, h in CONFIG.items()}
  ```

### 2.2 Preserve blank cells in sparse flag columns (per user request: do NOT replace blanks with `"No"`)
- **Observation:** Only `Present al llistat del 2019?` (`565 Sí / 919 No`) and `Seu fora de Catalunya?` (`143 Sí / 1,341 No`) populate `"No"`. The remaining 8 boolean columns (`foreign_sub`, `is_foreign_sub`, `exporter`, `reg_exporter`, `startup`, `pime`, `large`, `over10`) only populate `"Sí"` and leave non-true rows blank (`None`/`""`).
- **Behavior preserved:** `to_flag()` and `anonymize()` were left untouched, so blank cells stay `NaN`/blank in `edtech_anonymized.xlsx` and `"n/a"` in `c_donuts()`.
- **KPI share adjustment (`kpis`, lines 559–568):** Because `dropna().mean()` on a `"Sí"`-only column would evaluate to `100.0%` (only `1.0`s are non-null), `share()` checks `if not (s == 0).any():` and computes `(df[k] == 1).mean() * 100` instead.
  - **Assumption:** When a flag column has zero `0.0` entries, blank rows are treated as "not marked `Sí`" in the KPI denominator (`len(df)`), yielding `Startups: 8.9%`, `SMEs: 97.4%`, `Large companies: 2.4%`, `Exporters: 23.2%`, `Regular exporters: 10.6%`, `Foreign-owned: 8.4%`, `Founded 10+ yrs ago: 58.1%`. Note that the final 52 rows also leave `Gran empresa?` and `Es van establir fa més de 10 anys?` empty (`None`).
  - **How to undo:** Replace `share()` in `kpis()` with the original two lines:
    ```python
    s = df[k].dropna() if k in df else pd.Series(dtype=float)
    return f"{s.mean() * 100:.1f}%" if len(s) else "n/a"
    ```

### 2.3 Fix `to_year()` for pre-1954 Excel serials, leading whitespace, and mixed date formats (lines 143–156)
- **Why:**
  - `is_serial` previously used `num.between(20000, 60000)`, which missed Excel serials `< 20000` (1900–1954), causing `pd.to_datetime` to treat numbers as nanoseconds since 1970.
  - One row (`'\t27/10/1959'`) had a leading tab and mixed string format alongside `datetime.datetime` objects, causing pandas 3.x to infer `%Y-%m-%d %H:%M:%S` and coerce `27/10/1959` to `NaT` (leaving 33 nulls instead of 32).
- **Change:** Expanded `is_serial` to `num.between(1, 60000) & ~is_year`, stripped strings (`astype("string").str.strip()`), and passed `format="mixed"` to `pd.to_datetime`.
- **Result:** `Data fundació` in `edtech_anonymized.xlsx` now has `32` nulls (matching the `32` `'n.d.'` cells) and correctly parses `1959`.
- **Data note:** Row index 204 (`Dyna Tech 2012`) is stored in the source `.xlsx` as `1905-07-04` (Excel date-formatted serial `2012`); left as-is in the source rather than rewriting raw values.
- **How to undo:** Restore `num.between(20000, 60000)` and `pd.to_datetime(s[rest], errors="coerce", dayfirst=True)`.

### 2.4 Default `--basis` changed from `"total"` to `"adjusted"` (lines 711–712)
- **Why:** `(Total)` sums company-wide figures across all activities and geographies (`€9,916M` / `79,701` employees), whereas `(Ajustat)` weights by `Intensitat Catalunya (%)` and `% Edutech` (`€3,120.4M` / `38,872` employees), matching the ACCIÓ June 2024 report (`€3,120.4M`, `38,872` jobs).
- **Assumption:** Users running the script with default flags want Catalonia EdTech-adjusted figures; `--basis total` remains available via CLI.
- **How to undo:** Change `default="adjusted"` back to `default="total"` on line 711 (or pass `--basis total` at runtime).

### 2.5 Restrict `lfl()` to companies founded by 2017 (lines 291–298 & footer lines 635–636)
- **Why:** The source Excel file has **0 `NaN`s** in `2017` metrics: `496` `'n.d.'` rows are imputed with `60` k€ / `3` employees in both years, and `444` rows have `rev17_t == rev22_t` (including `255` companies founded after 2017). Checking only `df[c].gt(0)` therefore failed to exclude young firms.
- **Change:** Added `if "founded_year" in df.columns: m &= df["founded_year"].le(2017)` in `lfl()`, and updated the HTML footer note accordingly.
- **Assumption:** Companies founded after 2017 (`255`) or with `'n.d.'` founding date (`32`) are excluded from 2017→2022 comparisons, leaving `1,197` companies (or `1,196` in `adjusted`, since row 1432 has `0` adjusted revenue/jobs). Note that `'n.d.'` `Últim any disponible` rows (`311` of those `1,197` founded `<= 2017`) still carry imputed `60` k€ / `3` emp values and are retained (`+36%` rev / `+32%` emp; excluding `'n.d.'` as well would give `886` rows and `+41.9%` rev / `+35.5%` emp).
- **How to undo:** Remove lines 296–297 (`if "founded_year" in df.columns: m &= df["founded_year"].le(2017)`) in `lfl()`.

### 2.6 Support boolean strings in `--filter` for flag columns (lines 226–230)
- **Why:** `load()` converts `FLAGS` to `1.0`/`0.0` before `apply_filters()` runs, so `--filter startup=si` previously failed to match `"1.0"`.
- **Change:** When `key in FLAGS`, maps `_TRUE` tokens (`si`, `sí`, `yes`, etc.) to `"1.0"` and `_FALSE` tokens (`no`, `false`, etc.) to `"0.0"`.
- **How to undo:** Remove lines 226–230 in `apply_filters()`.

### 2.7 Minor safety & label fixes
- **`EMP_BANDS` lower label (line 241):** Changed `"1-9"` to `"0-9"` because adjusted employee counts (`Núm. treballadors ... (Ajustat)`) can be `< 1` (`0.0`, `0.4`, etc.). Undo by changing `"0-9"` back to `"1-9"`.
- **`c_treemap()` null guard (line 386):** Added `.fillna("Unknown")` before `.astype(str)` to avoid literal `"<NA>"` labels. Undo by removing `.fillna("Unknown")`.
- **`c_region()` empty group guard (lines 495–496):** Raises `ValueError` when no region meets `--min-group`, so `build_html` cleanly skips the chart instead of rendering an empty bar plot (verified with `--filter startup=si`). Undo by removing the `if vc.empty:` block.

### 2.8 Match Plotly CDN JS version to installed `plotly` (`build_html`, lines 38 & 628)
- **Why:** `plotly 7.2.0` encodes numeric arrays using binary `bdata` payloads introduced in Plotly.js v3+, whereas `edtech_dashboard.py` previously hardcoded `plotly-2.35.2.min.js`. Using `2.35.2` would fail to render `bdata` charts in the browser.
- **Change:** Imported `get_plotlyjs_version` and updated the CDN script tag to `https://cdn.plot.ly/plotly-{get_plotlyjs_version()}.min.js` (`4.1.1`).
- **How to undo:** Revert line 38 and replace line 628 with `'<script src="https://cdn.plot.ly/plotly-2.35.2.min.js"></script>'`.

### 2.9 GitHub Pages root `index.html`
- **Action:** Copied `out/edtech_dashboard.html` to `index.html` at the repository root (`392K`, standalone HTML loading Plotly JS `4.1.1` from CDN, zero company names/NIFs/websites/postal codes).
- **To publish on GitHub Pages:** Commit and push `index.html`, then enable GitHub Pages on branch `main`, folder `/ (root)`.
- **How to undo:** Delete `index.html`.

---

## 3. Verification Results

1. **Full real-data run:**
   `python3 Scripts/edtech_dashboard.py --input "provided files/22022023_El sector edutech a Catalunya.xlsx" --out-dir out`
   - Loaded `1,484` companies; exported `out/edtech_anonymized.xlsx` (`1,484 × 31`) and `out/edtech_dashboard.html` (all `17` charts rendered, `0` skipped).
   - KPIs: `Companies: 1,484` · `Revenue 2022: 3,120 M€` · `Employees 2022: 38,872` · `Revenue vs 2017*: +36%` · `Employees vs 2017*: +32%` · `Startups: 8.9%` · `SMEs: 97.4%` · `Large companies: 2.4%` · `Exporters: 23.2%` · `Regular exporters: 10.6%` · `Foreign-owned: 8.4%` · `Founded 10+ yrs ago: 58.1%`.
   - Blanks preserved in `edtech_anonymized.xlsx` (`Startup?`: `132 Sí`, `1,352 NaN`).
2. **Filter + bands smoke test:** `--filter startup=si --bands` → `132` companies, cleanly skipped `c_region` (`no region has >= 3 companies`).
3. **Synthetic demo smoke test:** `--demo` → `500` synthetic companies, all outputs generated cleanly (temporary test outputs removed).

### ACCIÓ Report Cross-Check Note
- ACCIÓ report p.11/p.13 totals (`1,484` companies, `€3,120.4M`, `38,872` jobs) match all `1,484` rows under `--basis adjusted`.
- ACCIÓ report p.14 profile-page totals (`1,432` companies, `€3,004M`, `37,915` jobs) correspond to excluding the last `52` rows (`indices 1432–1483`, which yield `1,432` companies, `€3,004.8M`, `37,918` adjusted jobs).
