# `edtech_dashboard.py` — Run Log, Architecture, Fixes & Undo Guide

**Updated:** 2026-12-14  
**Script:** `Scripts/edtech_dashboard.py`  
**Template:** `Scripts/explorer_template.html`  
**Geospatial Cache:** `Scripts/catalonia_geo.json` (42 Catalonia Comarques simplified GeoJSON + 948 municipality centroids from ICGC/geostarters open data)  
**Input:** `provided files/22022023_El sector edutech a Catalunya.xlsx` (sheet `2023`, 1,484 rows × 38 columns)  
**Outputs:**
- `out/edtech_anonymized.xlsx` (1,484 rows × 31 columns, shuffled order, sensitive columns dropped)
- `out/edtech_dashboard.html` & `index.html` (`868 KB`, standalone Leaflet + Chart.js cross-filtered explorer ready for GitHub Pages and `?embed=1` iframe embedding)

---

## 1. Environment Setup

Installed via `pip install pandas openpyxl plotly`:
- `pandas==3.1.2`, `openpyxl==3.1.5`, `numpy==2.5.5`, `et-xmlfile==2.0.0` (note: `plotly` is no longer required by the upgraded Leaflet + Chart.js explorer).

---

## 2. Interactive Explorer Architecture (`v2`, modeled on `EEA_1`)

Replaced the 17 stacked static Plotly charts with an `EEA_1`-style cross-filtered explorer:
- **Sticky Header & Global Controls:** Market Segment dropdown, `Adjusted` vs `Total` basis toggle, `Exclude 'n.d.' imputed records` toggle (`496` rows), profile quick-filter chips (`Startups`, `Exporters`, `Foreign-owned`, `HQ outside Catalonia`, `New since 2019`), and an Active Filters bar with removable chips.
- **Embed Mode (`?embed=1`):** Hides outer title banner/footer and emits `postMessage({ type: 'edtech-dashboard-height', height })` via `ResizeObserver` for seamless `<iframe>` embedding in `edutechcluster.org`.
- **Leaflet Geospatial Explorer (zero API keys):**
  - **Pin View (MarkerCluster):** All `1,484 / 1,484` companies mapped to municipality centroids (`Micro 1–9: 1,057`, `Small 10–49: 294`, `Medium 50–249: 94`, `Large 250+: 39`). Clusters dynamically take the majority company-scale color (Okabe-Ito palette).
  - **Comarques Choropleth View:** 42 simplified Comarca polygons rendered from embedded GeoJSON (works even if external tiles are slow or unavailable; open-source OSM Humanitarian tiles `tile.openstreetmap.fr/hot` sit over an embedded vector backdrop with zero API key or Referer restrictions).
  - **Focus vs. Catalonia Viewport:** Defaults zoomed in on `BCN Metro` (`[41.41, 2.14]`, zoom 11) in both Pin View and Comarques Map, with toggle to `All Catalonia`.
  - **Comarca Intelligence Card:** Opens when any Comarca is clicked, showing top municipalities, top segments, scale/startup shares, and international/2019 panel mix.
- **2-Tab Cross-Filtered Analytics (Chart.js, in-place `.update()`):**
  - *Territory & Scale:* Top Comarques / HQ Origin (`click bar to highlight & filter while keeping peer bars`) + Company Scale Doughnut (`click slice or legend to highlight & filter while keeping all slices`).
  - *Segments & 2017–2022 Growth:* Market Segments (`Companies / Turnover M€ / Jobs`) + 2017→2022 Like-for-Like Growth (`founded ≤ 2017`).
- **Searchable Directory & Slide-Over Company Intelligence Card:** Search by name, municipality, comarca, or CNAE; click any row or map pin `"View Profile →"` to open a visual profile card with monogram header, 4 peer-context KPIs (age percentile, scale share, segment ecosystem, local hub share), Scale Tier vs. Segment Peers chart, Founding Wave vs. Segment Peers chart, trait benchmark bars, and quick filter/locate buttons.

---

## 3. Privacy & Data Boundaries

- **Dropped completely (never embedded in `index.html`):** `NIF` (CIF), `BVD`, `Núm.`, `Codi Postal`, `Font`, all individual `Factuació` columns, and all exact `Núm. treballadors` numbers. `Data fundació` keeps **year only**.
- **Per-company public fields:** `Nom comercial`, `Raó social`, `Web`, `Municipi`, `Comarca`, `Provincia`, `Segmentació`, `Descripció CNAE`, `founded_year`, **Company Scale tier** (`Micro 1-9`, `Small 10-49`, `Medium 50-249`, `Large 250+` from `emp22_t`), and boolean profile flags.
- **Aggregated economics (`min-group >= 3`):** Turnover 2022 (M€), Jobs 2022, and 2017→2022 Growth are pre-aggregated in Python by Segment, Comarca, Province, and Scale for both `adjusted` and `total` bases (and `all` vs `no_nd`), suppressing any group `< 3` companies and never linking financials back to individual records.

---

## 4. Data Cleaning Fixes & Assumptions Preserved in `Scripts/edtech_dashboard.py`

1. **Auto-detect Excel header row (`_detect_header`):** Scans the first 10 rows (`header=1` on the real file, `header=0` on `--demo`).
2. **Sparse flag blanks NOT replaced with `"No"` (`to_flag`, `anonymize`):** Blanks remain `NaN`/blank in `edtech_anonymized.xlsx`. In `index.html` client-side counts, flags like `Startup?` treat `1.0` as `1` and blanks as `0` for cross-filtering.
3. **Date parsing (`to_year`):** Handles Excel serials `1..60000`, strips whitespace, and uses `format="mixed"` so `'\t27/10/1959'` parses to `1959` (`32` `'n.d.'` cells remain `NaN`).
4. **Default `--basis`:** Set to `"adjusted"` (`€3,120.4M` / `38,872` jobs matching ACCIÓ snapshot); `--basis total` (`€9,916.1M` / `79,701` jobs) is toggleable in both CLI and UI.
5. **Like-for-like 2017 filter (`lfl` / `_agg_stats`):** Restricted to `founded_year <= 2017` (`1,196` adjusted / `1,197` total companies) so firms founded after 2017 with backfilled 2017 values are excluded. `'n.d.'` imputed rows (`496`) can be toggled off live in the UI.
6. **`apply_filters` & `EMP_BANDS`:** `--filter` supports boolean tokens (`startup=si`), and `anonymize()` uses `"0-9"` for fractional adjusted employee counts.

---

## 5. Verification Results (`v2`)

- **Real dataset (`1,484` companies):** `1,484 / 1,484` mapped (`100%`), `42` Comarques GeoJSON features, JS syntax check passed (`node`), privacy assertions passed (no `NIF`, `BVD`, `Codi Postal`, `Font`, or individual revenue strings present in `index.html`).
- **CLI smoke tests:** `--demo` (`500` companies) and `--filter startup=si --bands` (`132` companies) both completed cleanly.
- **Note:** Changes are ready in working tree; commit/push only when requested.
