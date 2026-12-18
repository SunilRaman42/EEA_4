#!/usr/bin/env python3
"""
edtech_dashboard.py
-------------------
Reads your local .xlsx (nothing is uploaded anywhere) and produces:

  1. <out-dir>/edtech_anonymized.xlsx  -> shareable spreadsheet without identifiers
  2. <out-dir>/edtech_dashboard.html   -> interactive Leaflet + Chart.js explorer
                                          (ready for GitHub Pages / iframe embed)

The web explorer drops NIF, BVD, postal code, source, individual revenue, and exact
headcount (only company scale bands and group-level aggregates are included).

Install:   pip install pandas openpyxl
Usage:     python edtech_dashboard.py --input my_file.xlsx
           python edtech_dashboard.py --input my_file.xlsx --bands --min-group 5
           python edtech_dashboard.py --input my_file.xlsx --filter provincia=Barcelona
           python edtech_dashboard.py --demo          # test with synthetic data

If a header in your file differs from the ones in CONFIG, edit CONFIG below.
Headers are matched ignoring case, accents, extra spaces and the
"Factuació/Facturació" typo.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import unicodedata
from pathlib import Path

import numpy as np
import pandas as pd

# --------------------------------------------------------------------------
# 1. CONFIG: logical key -> column header in your file
# --------------------------------------------------------------------------
CONFIG = {
    "num": "Núm.",
    "bvd": "BVD",
    "nif": "NIF",
    "in2019": "Present al llistat del 2019?",
    "name": "Raó social",
    "brand": "Nom comercial",
    "founded": "Data fundació",
    "cnae": "CNAE",
    "cnae_desc": "Descripció CNAE",
    "foreign_sub": "Filial a l'estranger?",
    "is_foreign_sub": "És filial d'una empresa estrangera?",
    "exporter": "Exportadora?",
    "reg_exporter": "Exportadora regular?",
    "startup": "Startup?",
    "pime": "PIME?",
    "large": "Gran empresa?",
    "over10": "Es van establir fa més de 10 anys?",
    "municipi": "Municipi",
    "comarca": "Comarca",
    "provincia": "Provincia",
    "cp": "Codi Postal",
    "outside": "Seu fora de Catalunya?",
    "region": "Regió d'origen",
    "presence": "(*) Seu social a Espanya pero algún tipus de presència a Catalunya",
    "intensity": "Intensitat Catalunya (%)",
    "edutech": "% Edutech",
    "last_year": "Últim any disponible",
    "rev22_t": "Factuació 2022 (Total) (en milers d'EUR)",
    "rev22_a": "Factuació 2022 (Ajustat) (en milers d'EUR)",
    "rev17_t": "Factuació 2017 (Total) (en milers d'EUR)",
    "rev17_a": "Facturació 2017 (Ajustat) (en milers d'EUR)",
    "emp22_t": "Núm. treballadors 2022 (Total)",
    "emp22_a": "Núm. treballadors 2022 (Ajustat)",
    "emp17_t": "Núm. treballadors 2017 (Total)",
    "emp17_a": "Núm. treballadors 2017 (Ajustat)",
    "segment": "Segmentació",
    "web": "Web",
    "source": "Font",
}

# Columns removed from the shareable file and never used in the dashboard
SENSITIVE = ["nif", "bvd", "num", "name", "brand", "web", "source", "cp"]

FLAGS = ["in2019", "foreign_sub", "is_foreign_sub", "exporter", "reg_exporter",
         "startup", "pime", "large", "over10", "outside", "presence"]
NUMS = ["intensity", "edutech", "last_year", "rev22_t", "rev22_a", "rev17_t",
        "rev17_a", "emp22_t", "emp22_a", "emp17_t", "emp17_a"]


# --------------------------------------------------------------------------
# 2. Cleaning helpers
# --------------------------------------------------------------------------
def norm(s) -> str:
    s = str(s).replace("’", "'").replace("\xa0", " ")
    s = unicodedata.normalize("NFKD", s)
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = re.sub(r"\s+", " ", s).strip().lower()
    return s.replace("factuacio", "facturacio")


_TRUE = {"si", "s", "yes", "y", "true", "1", "1.0", "x", "verdadero"}
_FALSE = {"no", "n", "false", "0", "0.0", "falso"}


def to_flag(s: pd.Series) -> pd.Series:
    def f(v):
        if pd.isna(v):
            return np.nan
        t = norm(v)
        return 1.0 if t in _TRUE else 0.0 if t in _FALSE else np.nan
    return s.map(f).astype(float)


def _n(v):
    if pd.isna(v):
        return np.nan
    if isinstance(v, (int, float, np.number)):
        return float(v)
    t = str(v).strip().replace("\xa0", "").replace(" ", "").replace("%", "")
    if t.lower() in ("", "-", "nd", "n.d.", "na", "n.a.", "n/a"):
        return np.nan
    if "," in t and "." in t:
        t = t.replace(".", "").replace(",", ".")
    elif "," in t:
        t = t.replace(",", ".")
    try:
        return float(t)
    except ValueError:
        return np.nan


def to_num(s: pd.Series) -> pd.Series:
    return s.map(_n).astype(float)


def to_year(s: pd.Series) -> pd.Series:
    num = pd.to_numeric(s, errors="coerce")
    y = pd.Series(np.nan, index=s.index, dtype=float)
    is_year = num.between(1800, 2100)
    y[is_year] = num[is_year]
    is_serial = num.between(1, 60000) & ~is_year  # Excel serial dates (incl. pre-1954)
    if is_serial.any():
        y[is_serial] = pd.to_datetime(num[is_serial], unit="D",
                                      origin="1899-12-30").dt.year
    rest = ~(is_year | is_serial)
    if rest.any():
        cleaned = s[rest].astype("string").str.strip()
        y[rest] = pd.to_datetime(cleaned, errors="coerce", dayfirst=True, format="mixed").dt.year
    return y


def _detect_header(path: str, sheet, lookup: dict[str, str], max_rows: int = 10) -> int:
    preview = pd.read_excel(path, sheet_name=sheet if sheet else 0, header=None, nrows=max_rows)
    best_row, best_hits = 0, 0
    for idx, row in preview.iterrows():
        hits = sum(1 for v in row if pd.notna(v) and norm(v) in lookup)
        if hits > best_hits:
            best_row, best_hits = int(idx), hits
    return best_row


def load(path: str, sheet, args) -> pd.DataFrame:
    lookup = {norm(h): k for k, h in CONFIG.items()}
    hdr = _detect_header(path, sheet, lookup)
    raw = pd.read_excel(path, sheet_name=sheet if sheet else 0, header=hdr)
    rename, seen, unknown = {}, set(), []
    for c in raw.columns:
        k = lookup.get(norm(c))
        if k and k not in seen:
            rename[c] = k
            seen.add(k)
        else:
            unknown.append(c)
    df = raw.rename(columns=rename)
    if unknown:
        print(f"[info] unmatched columns dropped (not used, not exported): {unknown}")
    df = df[[k for k in CONFIG if k in df.columns]].copy()
    missing = [CONFIG[k] for k in CONFIG if k not in df.columns]
    if missing:
        print(f"[warn] headers not found (related charts will be skipped): {missing}")

    for k in FLAGS:
        if k in df:
            f = to_flag(df[k])
            if k == "presence" and f.isna().all():
                f = df[k].notna().astype(float)
            df[k] = f
    for k in NUMS:
        if k in df:
            df[k] = to_num(df[k])
    for k in ("intensity", "edutech"):
        if k in df and df[k].max() <= 1.0:
            df[k] = df[k] * 100

    if "founded" in df:
        df["founded_year"] = to_year(df["founded"])
        df["age"] = args.ref_year - df["founded_year"]
    for k in ("segment", "comarca", "provincia", "region", "cnae_desc", "municipi"):
        if k in df:
            df[k] = df[k].astype("string").str.strip()
    df["segment"] = df["segment"].fillna("Unclassified") if "segment" in df else "All"

    # Working metrics: Total vs Ajustat (pick with --basis)
    b = "t" if args.basis == "total" else "a"
    for m in ("rev22", "rev17", "emp22", "emp17"):
        df[m] = df[f"{m}_{b}"] if f"{m}_{b}" in df else np.nan
    if {"large", "pime"} <= set(df.columns):
        df["size"] = np.where(df["large"] == 1, "Large",
                              np.where(df["pime"] == 1, "SME", "Other / n.a."))
    return df


def apply_filters(df: pd.DataFrame, filters: list[str]) -> pd.DataFrame:
    for f in filters or []:
        key, _, vals = f.partition("=")
        if key not in df.columns:
            sys.exit(f"--filter: unknown key '{key}'. Keys: {list(CONFIG)}")
        wanted = {norm(v) for v in vals.split(",")}
        if key in FLAGS:
            wanted = {
                "1.0" if w in _TRUE else "0.0" if w in _FALSE else w
                for w in wanted
            }
        df = df[df[key].astype(str).map(norm).isin(wanted)]
    print(f"[info] {len(df)} companies after filters")
    return df


# --------------------------------------------------------------------------
# 3. Anonymized export
# --------------------------------------------------------------------------
REV_BANDS = ([-np.inf, 100, 500, 2000, 10000, 50000, np.inf],
             ["<100k", "100-500k", "0.5-2M", "2-10M", "10-50M", ">50M"])
EMP_BANDS = ([-np.inf, 9, 49, 249, np.inf], ["0-9", "10-49", "50-249", "250+"])


def anonymize(df: pd.DataFrame, bands: bool, seed: int = 1) -> pd.DataFrame:
    keep = [k for k in CONFIG if k in df.columns and k not in SENSITIVE]
    out = df[keep].copy()
    if "founded" in out:
        out["founded"] = df["founded_year"]          # year only
    for k in FLAGS:
        if k in out:
            out[k] = out[k].map({1.0: "Sí", 0.0: "No"})
    if bands:
        for k in out.columns:
            if k.startswith("rev"):
                out[k] = pd.cut(out[k], *REV_BANDS[:1], labels=REV_BANDS[1]).astype("string")
            elif k.startswith("emp"):
                out[k] = pd.cut(out[k], *EMP_BANDS[:1], labels=EMP_BANDS[1]).astype("string")
    out = out.sample(frac=1, random_state=seed).reset_index(drop=True)  # hide row order
    out = out.rename(columns={k: CONFIG[k].strip() for k in keep})
    out.insert(0, "ID", range(1, len(out) + 1))
    return out


# --------------------------------------------------------------------------
# 4. Interactive Explorer Payload & HTML Assembly
# --------------------------------------------------------------------------
SEGMENT_SHORT = {
    "A.": "A. Traditional publishers",
    "B.": "B. Digital content & challengers",
    "C.": "C. Software & digital support tools",
    "D.": "D. School management platforms",
    "E.": "E. Learning management (LMS)",
    "F.": "F. Infrastructure & equipment (Pure)",
    "G.": "G. Digital consultancies (Vertical)",
    "H.": "H. Digital schools & e-learning",
    "I.": "I. Digital consultancies (Capacity)",
    "J.": "J. Venturing & entrepreneurship",
    "K.": "K. Infrastructure & equipment (Capacity)",
}

REGION_LABELS = {
    "CAT": "Catalonia", "US": "United States", "FR": "France", "ES": "Spain (outside CAT)",
    "GB": "United Kingdom", "JP": "Japan", "LU": "Luxembourg", "DE": "Germany",
    "NL": "Netherlands", "BE": "Belgium", "CH": "Switzerland", "FI": "Finland",
    "TW": "Taiwan", "CA": "Canada", "SE": "Sweden", "NZ": "New Zealand",
    "IT": "Italy", "IE": "Ireland", "DK": "Denmark", "AT": "Austria",
    "NO": "Norway", "PT": "Portugal", "IL": "Israel", "CN": "China",
}


def _short_segment(seg: str) -> str:
    s = str(seg or "").strip()
    for prefix, label in SEGMENT_SHORT.items():
        if s.startswith(prefix):
            return label
    return s[:48] + ("…" if len(s) > 48 else "")


def _scale_tier(emp_val) -> str:
    if pd.isna(emp_val) or emp_val <= 9:
        return "Micro (1-9)"
    if emp_val <= 49:
        return "Small (10-49)"
    if emp_val <= 249:
        return "Medium (50-249)"
    return "Large (250+)"


def _norm_muni(s: str) -> str:
    t = norm(s)
    m = re.match(r"^(.+),\s*(l'|el|la|les|els)$", t)
    if m:
        art = m.group(2)
        t = (art + m.group(1)) if art == "l'" else (art + " " + m.group(1))
    aliases = {"bigues i riells del fai": "bigues i riells"}
    return aliases.get(t, t)


def _clean_web(w) -> str:
    if pd.isna(w):
        return ""
    t = str(w).strip()
    if not t or t.lower() in ("n.d.", "na", "n/a", "-"):
        return ""
    if not t.startswith(("http://", "https://")):
        return "https://" + t
    return t


def _load_geo(args) -> tuple[dict, dict, dict]:
    geo_path = Path(__file__).resolve().parent / "catalonia_geo.json"
    geo_data = json.loads(geo_path.read_text(encoding="utf-8")) if geo_path.exists() else {}
    comarques = geo_data.get("comarques", {"type": "FeatureCollection", "features": []})
    if args.comarca_geojson:
        custom = json.loads(Path(args.comarca_geojson).read_text(encoding="utf-8"))
        key_name = args.geo_key.split(".")[-1]
        for f in custom.get("features", []):
            props = f.get("properties", {})
            if "name" not in props and key_name in props:
                props["name"] = props[key_name]
        comarques = custom
    return comarques, geo_data.get("municipalities", {}), geo_data.get("postal_codes", {})


def _load_url_status() -> dict[str, dict]:
    p = Path(__file__).resolve().parent / "url_status.json"
    if not p.exists():
        return {}
    try:
        return json.loads(p.read_text(encoding="utf-8")).get("urls", {})
    except Exception:
        return {}


def _norm_cp(v) -> str:
    if pd.isna(v):
        return ""
    s = re.sub(r"\.0$", "", str(v).strip())
    return s.zfill(5) if re.match(r"^\d{4,5}$", s) else ""


def _agg_stats(sub: pd.DataFrame, basis_suffix: str) -> dict:
    r22 = f"rev22_{basis_suffix}"
    e22 = f"emp22_{basis_suffix}"
    r17 = f"rev17_{basis_suffix}"
    e17 = f"emp17_{basis_suffix}"
    rev22 = float(sub[r22].sum()) if r22 in sub else 0.0
    emp22 = float(sub[e22].sum()) if e22 in sub else 0.0

    lfl_m = pd.Series(True, index=sub.index)
    for col in (r17, r22, e17, e22):
        if col in sub:
            lfl_m &= sub[col].gt(0)
        else:
            lfl_m &= False
    if "founded_year" in sub:
        lfl_m &= sub["founded_year"].le(2017)
    lfl_sub = sub[lfl_m]
    return {
        "n": int(len(sub)),
        "rev22": round(rev22, 2),
        "emp22": round(emp22, 1),
        "lfl_n": int(len(lfl_sub)),
        "lfl_rev17": round(float(lfl_sub[r17].sum()), 2) if len(lfl_sub) else 0.0,
        "lfl_rev22": round(float(lfl_sub[r22].sum()), 2) if len(lfl_sub) else 0.0,
        "lfl_emp17": round(float(lfl_sub[e17].sum()), 1) if len(lfl_sub) else 0.0,
        "lfl_emp22": round(float(lfl_sub[e22].sum()), 1) if len(lfl_sub) else 0.0,
    }


def _flag_mask(df: pd.DataFrame, fk: str) -> pd.Series:
    if fk == "st" and "startup" in df:
        return pd.to_numeric(df["startup"], errors="coerce").eq(1.0)
    if fk == "ex" and "exporter" in df:
        return pd.to_numeric(df["exporter"], errors="coerce").eq(1.0)
    if fk == "fo" and "is_foreign_sub" in df:
        return pd.to_numeric(df["is_foreign_sub"], errors="coerce").eq(1.0)
    if fk == "out" and "outside" in df:
        return pd.to_numeric(df["outside"], errors="coerce").eq(1.0)
    if fk == "p19_new" and "in2019" in df:
        return ~pd.to_numeric(df["in2019"], errors="coerce").eq(1.0)
    return pd.Series(False, index=df.index)


_UI_FLAGS = ("st", "ex", "fo", "out", "p19_new")


def _build_aggregates(df: pd.DataFrame, min_group: int) -> dict:
    def _group1d(sub_df: pd.DataFrame, col: str, suffix: str) -> dict:
        d = {}
        if col in sub_df:
            for val, grp in sub_df.groupby(col, dropna=True):
                k = str(val).strip()
                if k and len(grp) >= min_group:
                    d[k] = _agg_stats(grp, suffix)
        return d

    def _group2d(sub_df: pd.DataFrame, col1: str, col2: str, suffix: str) -> dict:
        d = {}
        if col1 in sub_df and col2 in sub_df:
            for (v1, v2), grp in sub_df.groupby([col1, col2], dropna=True):
                k1, k2 = str(v1).strip(), str(v2).strip()
                if k1 and k2 and len(grp) >= min_group:
                    d[f"{k1}|{k2}"] = _agg_stats(grp, suffix)
        return d

    out = {}
    for basis_name, suffix in (("adjusted", "a"), ("total", "t")):
        out[basis_name] = {}
        for nd_key, sub_all in (("all", df), ("no_nd", df[df["last_year"].notna()] if "last_year" in df else df)):
            flag_masks = {fk: _flag_mask(sub_all, fk) for fk in _UI_FLAGS}

            flags_1d = {}
            for fk, m in flag_masks.items():
                grp = sub_all[m]
                if len(grp) >= min_group:
                    flags_1d[fk] = _agg_stats(grp, suffix)

            pairs = {
                "segment|scale": _group2d(sub_all, "segment", "_scale", suffix),
                "comarca|segment": _group2d(sub_all, "comarca", "segment", suffix),
                "comarca|scale": _group2d(sub_all, "comarca", "_scale", suffix),
                "provincia|segment": _group2d(sub_all, "provincia", "segment", suffix),
                "provincia|scale": _group2d(sub_all, "provincia", "_scale", suffix),
            }

            for dim_key, col in (("segment", "segment"), ("comarca", "comarca"),
                                 ("provincia", "provincia"), ("scale", "_scale")):
                pf = {}
                if col in sub_all:
                    for fk, m in flag_masks.items():
                        sub_f = sub_all[m]
                        if not len(sub_f):
                            continue
                        for val, grp in sub_f.groupby(col, dropna=True):
                            k = str(val).strip()
                            if k and len(grp) >= min_group:
                                pf[f"{k}|{fk}"] = _agg_stats(grp, suffix)
                pairs[f"{dim_key}|flag"] = pf

            ff = {}
            for i, f1 in enumerate(_UI_FLAGS):
                for f2 in _UI_FLAGS[i + 1:]:
                    grp = sub_all[flag_masks[f1] & flag_masks[f2]]
                    if len(grp) >= min_group:
                        ff[f"{f1}|{f2}"] = _agg_stats(grp, suffix)
            pairs["flag|flag"] = ff

            dims = {
                "overall": _agg_stats(sub_all, suffix),
                "segment": _group1d(sub_all, "segment", suffix),
                "comarca": _group1d(sub_all, "comarca", suffix),
                "provincia": _group1d(sub_all, "provincia", suffix),
                "scale": _group1d(sub_all, "_scale", suffix),
                "origin": _group1d(sub_all, "region", suffix),
                "flag": flags_1d,
                "pairs": pairs,
            }
            out[basis_name][nd_key] = dims
    return out


def _build_explorer_payload(df: pd.DataFrame, args) -> dict:
    comarques_gj, mun_centroids, cp_centroids = _load_geo(args)
    url_status = _load_url_status()
    work = df.copy()
    emp_col = "emp22_t" if "emp22_t" in work else "emp22"
    work["_scale"] = work[emp_col].map(_scale_tier) if emp_col in work else "Micro (1-9)"
    work = work.sample(frac=1, random_state=1).reset_index(drop=True)

    def _s(row, col):
        v = row.get(col)
        return "" if pd.isna(v) else str(v).strip()

    def _flag(row, col):
        v = row.get(col)
        return 1 if pd.notna(v) and float(v) == 1.0 else 0

    companies = []
    segment_labels = {}
    region_labels = dict(REGION_LABELS)

    for idx, row in work.iterrows():
        seg = _s(row, "segment") or "Unclassified"
        short_seg = _short_segment(seg)
        segment_labels[seg] = short_seg

        muni = _s(row, "municipi")
        cp_code = _norm_cp(row.get("cp"))
        cp_ll = cp_centroids.get(cp_code) if cp_code else None
        if cp_ll:
            lat, lon = cp_ll
            loc_prec = "district"
        else:
            m_info = mun_centroids.get(_norm_muni(muni)) if muni else None
            lat, lon = m_info["latlon"] if m_info else (None, None)
            loc_prec = "muni" if lat is not None else ""

        web_url = _clean_web(row.get("web"))
        u_info = url_status.get(web_url, {}) if web_url else {}
        u_stat = u_info.get("status", "")
        ws = u_stat if u_stat in ("broken", "verify") else ""
        wr = u_info.get("reason", "") if ws else ""

        brand = _s(row, "brand")
        legal = _s(row, "name")
        fy = row.get("founded_year")
        reg = _s(row, "region")
        if reg and reg not in region_labels:
            region_labels[reg] = reg

        companies.append({
            "id": idx + 1,
            "n": brand or legal or f"Company {idx + 1}",
            "l": legal,
            "w": web_url,
            "ws": ws,
            "wr": wr,
            "m": muni,
            "c": _s(row, "comarca"),
            "p": _s(row, "provincia"),
            "s": seg,
            "sc": short_seg,
            "cn": _s(row, "cnae_desc") or _s(row, "cnae"),
            "y": int(fy) if pd.notna(fy) else None,
            "sz": row["_scale"],
            "st": _flag(row, "startup"),
            "ex": _flag(row, "exporter"),
            "rx": _flag(row, "reg_exporter"),
            "fo": _flag(row, "is_foreign_sub"),
            "fs": _flag(row, "foreign_sub"),
            "out": _flag(row, "outside"),
            "reg": reg,
            "p19": 1 if (pd.notna(row.get("in2019")) and float(row.get("in2019")) == 1.0) else 0,
            "nd": 1 if ("last_year" in work and pd.isna(row.get("last_year"))) else 0,
            "lat": lat,
            "lon": lon,
            "lp": loc_prec,
        })

    return {
        "companies": companies,
        "aggregates": _build_aggregates(work, args.min_group),
        "geo": {"comarques": comarques_gj},
        "meta": {
            "min_group": args.min_group,
            "ref_year": args.ref_year,
            "default_basis": args.basis,
            "segment_labels": segment_labels,
            "region_labels": region_labels,
        },
    }


def build_html(df: pd.DataFrame, args) -> str:
    tpl_path = Path(__file__).resolve().parent / "explorer_template.html"
    tpl = tpl_path.read_text(encoding="utf-8")
    payload = _build_explorer_payload(df, args)
    payload_json = json.dumps(payload, separators=(",", ":"), ensure_ascii=False).replace("</", "<\\/")
    badge = f"{len(df):,} Companies · Catalonia"
    return (
        tpl.replace("__SUBTITLE_BADGE__", badge)
           .replace("__MIN_GROUP__", str(args.min_group))
           .replace("/*__DATA_JSON__*/", payload_json)
    )


# --------------------------------------------------------------------------
# 6. Demo data (to test the script without your real file)
# --------------------------------------------------------------------------
DEMO_SEGMENTS = ["Traditional content providers: publishers",
                 "Providers of content, tools and digital platforms",
                 "Providers of software and digital support tools",
                 "Educational center integrated management platforms",
                 "Learning management platforms",
                 "Infrastructure and equipment providers",
                 "Digital solution implementation consultancies",
                 "Digital schools and e-learning providers",
                 "Venturing and support for entrepreneurship"]
DEMO_COM = {"Barcelonès": ("Barcelona", "Barcelona"), "Vallès Occidental": ("Barcelona", "Sabadell"),
            "Baix Llobregat": ("Barcelona", "Cornellà"), "Maresme": ("Barcelona", "Mataró"),
            "Gironès": ("Girona", "Girona"), "Tarragonès": ("Tarragona", "Tarragona"),
            "Segrià": ("Lleida", "Lleida"), "Vallès Oriental": ("Barcelona", "Granollers"),
            "Garraf": ("Barcelona", "Vilanova")}


def make_demo(path: Path, n: int = 500, seed: int = 7) -> str:
    rng = np.random.default_rng(seed)
    yn = lambda p: np.where(rng.random(n) < p, "Sí", "No")
    com = rng.choice(list(DEMO_COM), n, p=[.45, .15, .12, .08, .05, .05, .04, .03, .03])
    year = rng.integers(1985, 2024, n)
    emp22 = np.maximum(1, rng.lognormal(2.2, 1.2, n)).round()
    rev22 = emp22 * rng.lognormal(4.6, .6, n)
    has17 = (year < 2017) & (rng.random(n) > .1)
    rev17 = np.where(has17, rev22 / rng.lognormal(.3, .3, n), np.nan)
    emp17 = np.where(has17, np.maximum(1, emp22 / rng.lognormal(.2, .2, n)).round(), np.nan)
    outside = rng.random(n) < .1
    seg = rng.choice(DEMO_SEGMENTS, n)
    large = rev22 > 50000
    df = pd.DataFrame({
        CONFIG["num"]: range(1, n + 1), CONFIG["bvd"]: [f"ES{i:08d}" for i in range(n)],
        CONFIG["nif"]: [f"B{i:08d}" for i in range(n)], CONFIG["in2019"]: yn(.55),
        CONFIG["name"]: [f"Company {i}" for i in range(n)],
        CONFIG["brand"]: [f"Brand {i}" for i in range(n)],
        CONFIG["founded"]: pd.to_datetime(year.astype(str) + "-06-15"),
        CONFIG["cnae"]: rng.choice([5811, 6201, 6202, 8559, 8542], n),
        CONFIG["cnae_desc"]: rng.choice(["Book publishing", "Programming", "IT consultancy",
                                         "Other education", "Tertiary education"], n),
        CONFIG["foreign_sub"]: yn(.05), CONFIG["is_foreign_sub"]: yn(.08),
        CONFIG["exporter"]: yn(.23), CONFIG["reg_exporter"]: yn(.1),
        "Startup? ": yn(.09), CONFIG["pime"]: np.where(large, "No", "Sí"),
        CONFIG["large"]: np.where(large, "Sí", "No"), CONFIG["over10"]: np.where(year < 2013, "Sí", "No"),
        CONFIG["municipi"]: [DEMO_COM[c][1] for c in com], CONFIG["comarca"]: np.where(outside, None, com),
        CONFIG["provincia"]: [DEMO_COM[c][0] for c in com], CONFIG["cp"]: "08001",
        CONFIG["outside"]: np.where(outside, "Sí", "No"),
        CONFIG["region"]: np.where(outside, rng.choice(["Madrid", "País Valencià", "Andalusia"], n), None),
        CONFIG["presence"]: np.where(outside, "Sí", None),
        CONFIG["intensity"]: np.where(outside, rng.uniform(1, 40, n).round(1), 100.0),
        CONFIG["edutech"]: rng.uniform(5, 100, n).round(0), CONFIG["last_year"]: 2022,
        CONFIG["rev22_t"]: rev22.round(1), CONFIG["rev22_a"]: (rev22 * .8).round(1),
        CONFIG["rev17_t"]: rev17.round(1), CONFIG["rev17_a"]: (rev17 * .8).round(1),
        CONFIG["emp22_t"]: emp22, CONFIG["emp22_a"]: (emp22 * .8).round(),
        CONFIG["emp17_t"]: emp17, CONFIG["emp17_a"]: (emp17 * .8).round(),
        CONFIG["segment"]: seg, CONFIG["web"]: "www.example.com", CONFIG["source"]: "Orbis",
    })
    path.parent.mkdir(parents=True, exist_ok=True)
    df.to_excel(path, index=False)
    print(f"[demo] synthetic file written to {path}")
    return str(path)


# --------------------------------------------------------------------------
# 7. CLI
# --------------------------------------------------------------------------
def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawTextHelpFormatter)
    p.add_argument("--input", help="path to your .xlsx")
    p.add_argument("--sheet", help="sheet name (default: first sheet)")
    p.add_argument("--out-dir", default="out")
    p.add_argument("--basis", choices=["total", "adjusted"], default="adjusted",
                   help="use the (Total) or (Ajustat) revenue/employee columns (default: adjusted)")
    p.add_argument("--min-group", type=int, default=3,
                   help="hide groups with fewer companies than this (privacy)")
    p.add_argument("--bands", action="store_true",
                   help="replace exact revenue/employees by bands in the anonymized xlsx")
    p.add_argument("--filter", action="append",
                   help="e.g. --filter provincia=Barcelona --filter segment=A,B (keys from CONFIG)")
    p.add_argument("--ref-year", type=int, default=2023, help="year used to compute company age")
    p.add_argument("--comarca-geojson", help="optional GeoJSON of comarques for a choropleth")
    p.add_argument("--geo-key", default="properties.NOMCOMAR",
                   help="GeoJSON property holding the comarca name (adjust to your file)")
    p.add_argument("--offline", action="store_true", help="embed plotly.js (bigger file, no internet)")
    p.add_argument("--demo", action="store_true", help="generate synthetic data and run on it")
    a = p.parse_args()

    out = Path(a.out_dir)
    out.mkdir(parents=True, exist_ok=True)
    if a.demo:
        a.input = make_demo(out / "demo_input.xlsx")
    if not a.input:
        sys.exit("Provide --input FILE.xlsx (or --demo)")

    df = apply_filters(load(a.input, a.sheet, a), a.filter)
    anon = anonymize(df, a.bands)
    anon.to_excel(out / "edtech_anonymized.xlsx", index=False)
    (out / "edtech_dashboard.html").write_text(build_html(df, a), encoding="utf-8")
    print(f"[ok] {out / 'edtech_anonymized.xlsx'}\n[ok] {out / 'edtech_dashboard.html'}")


if __name__ == "__main__":
    main()