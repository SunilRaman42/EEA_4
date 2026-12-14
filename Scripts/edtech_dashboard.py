#!/usr/bin/env python3
"""
edtech_dashboard.py
-------------------
Runs LOCALLY on your xlsx (nothing is uploaded anywhere). Produces:

  1. <out-dir>/edtech_anonymized.xlsx  -> shareable copy without identifiers
  2. <out-dir>/edtech_dashboard.html   -> interactive dashboard (open in a browser)

The dashboard never uses NIF, BVD, names, web, source or postal code.
Charts badged "NEW" are not in the ACCIÓ June 2024 snapshot.

Install:   pip install pandas openpyxl plotly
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
import html as _html
import json
import re
import sys
import unicodedata
from pathlib import Path
from types import SimpleNamespace

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.offline import get_plotlyjs, get_plotlyjs_version
from plotly.subplots import make_subplots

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

PAL = px.colors.qualitative.Safe
BLUE, GREY, TEAL = "#3b6ea5", "#b8bfc9", "#2a9d8f"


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
# 4. Charts
# --------------------------------------------------------------------------
CHARTS = []


def chart(title, new=True, wide=False, note=""):
    def deco(fn):
        CHARTS.append((title, new, wide, note, fn))
        return fn
    return deco


def need(df, *keys):
    miss = [k for k in keys if k not in df.columns or df[k].dropna().empty]
    if miss:
        raise ValueError("missing/empty: " + ", ".join(CONFIG.get(k, k) for k in miss))


def style(fig, h=380):
    fig.update_layout(template="plotly_white", height=h,
                      margin=dict(l=10, r=10, t=40, b=10),
                      font=dict(family="Arial, sans-serif", size=12),
                      legend=dict(orientation="h", y=-0.15))
    return fig


def lfl(df, *cols):
    """Like-for-like: companies founded by 2017 with all the given metrics > 0."""
    m = pd.Series(True, index=df.index)
    for c in cols:
        m &= df[c].gt(0)
    if "founded_year" in df.columns:
        m &= df["founded_year"].le(2017)
    return df[m]


def by_segment(d, cols, min_n):
    g = d.groupby("segment").agg(n=("segment", "size"), **{c: (c, "sum") for c in cols})
    return g[g.n >= min_n]


@chart("Segments: companies, revenue and jobs (2022)", new=False, wide=True)
def c_segments(ctx):
    df = ctx.df
    need(df, "segment")
    g = df.groupby("segment").agg(companies=("segment", "size"),
                                  rev=("rev22", "sum"), emp=("emp22", "sum"))
    g = g[g.companies >= ctx.args.min_group].sort_values("companies")
    fig = make_subplots(rows=1, cols=3, shared_yaxes=True,
                        subplot_titles=("Companies", "Revenue 2022 (M€)", "Employees 2022"))
    for i, (c, div) in enumerate([("companies", 1), ("rev", 1000), ("emp", 1)], 1):
        fig.add_bar(y=g.index, x=g[c] / div, orientation="h",
                    marker_color=PAL[i - 1], showlegend=False, row=1, col=i)
    return style(fig, 120 + 38 * len(g))


@chart("Revenue and jobs 2017 vs 2022 by segment (like-for-like)", wide=True,
       note="Only companies with data in both years, to avoid bias from young firms.")
def c_2017_2022(ctx):
    df = ctx.df
    need(df, "rev17", "rev22", "emp17", "emp22")
    r = by_segment(lfl(df, "rev17", "rev22"), ["rev17", "rev22"], ctx.args.min_group)
    e = by_segment(lfl(df, "emp17", "emp22"), ["emp17", "emp22"], ctx.args.min_group)
    fig = make_subplots(rows=1, cols=2, subplot_titles=("Revenue (M€)", "Employees"))
    for yr, col in (("2017", GREY), ("2022", BLUE)):
        fig.add_bar(x=r.index, y=r[f"rev{yr[2:]}"] / 1000, name=yr, marker_color=col,
                    row=1, col=1, legendgroup=yr)
        fig.add_bar(x=e.index, y=e[f"emp{yr[2:]}"], name=yr, marker_color=col,
                    row=1, col=2, legendgroup=yr, showlegend=False)
    fig.update_layout(barmode="group")
    return style(fig, 420)


@chart("Dumbbell: revenue 2017 → 2022 by segment")
def c_dumbbell(ctx):
    df = ctx.df
    need(df, "rev17", "rev22")
    r = by_segment(lfl(df, "rev17", "rev22"), ["rev17", "rev22"], ctx.args.min_group) / 1
    r = r.drop(columns="n") / 1000
    r["growth"] = (r.rev22 / r.rev17 - 1) * 100
    r = r.sort_values("rev22")
    fig = go.Figure()
    for seg, row in r.iterrows():
        fig.add_scatter(x=[row.rev17, row.rev22], y=[seg, seg], mode="lines",
                        line=dict(color=GREY, width=3), showlegend=False, hoverinfo="skip")
    fig.add_scatter(x=r.rev17, y=r.index, mode="markers", name="2017",
                    marker=dict(color=GREY, size=11))
    fig.add_scatter(x=r.rev22, y=r.index, mode="markers", name="2022",
                    marker=dict(color=BLUE, size=11), customdata=r.growth,
                    hovertemplate="%{y}<br>2022: %{x:,.1f} M€<br>growth: %{customdata:.0f}%")
    fig.update_xaxes(title="Revenue (M€)")
    return style(fig, 120 + 38 * len(r))


@chart("Productivity: revenue per employee (k€)")
def c_productivity(ctx):
    df = ctx.df
    need(df, "rev17", "rev22", "emp17", "emp22")
    d = lfl(df, "rev17", "rev22", "emp17", "emp22")
    g = by_segment(d, ["rev17", "rev22", "emp17", "emp22"], ctx.args.min_group)
    fig = go.Figure()
    fig.add_bar(x=g.index, y=g.rev17 / g.emp17, name="2017", marker_color=GREY)
    fig.add_bar(x=g.index, y=g.rev22 / g.emp22, name="2022", marker_color=BLUE)
    fig.update_layout(barmode="group", yaxis_title="k€ per employee")
    return style(fig)


@chart("Contribution to revenue growth by segment (M€)")
def c_waterfall(ctx):
    df = ctx.df
    need(df, "rev17", "rev22")
    g = by_segment(lfl(df, "rev17", "rev22"), ["rev17", "rev22"], ctx.args.min_group)
    delta = ((g.rev22 - g.rev17) / 1000).sort_values(ascending=False)
    fig = go.Figure(go.Waterfall(
        x=list(delta.index) + ["Total"], y=list(delta.values) + [delta.sum()],
        measure=["relative"] * len(delta) + ["total"],
        increasing=dict(marker=dict(color=TEAL)), decreasing=dict(marker=dict(color="#d1495b")),
        totals=dict(marker=dict(color=BLUE))))
    return style(fig)


@chart("Company size mix by segment (% of companies)")
def c_size_mix(ctx):
    df = ctx.df
    need(df, "size")
    ct = pd.crosstab(df.segment, df["size"])
    ct = ct[ct.sum(axis=1) >= ctx.args.min_group]
    pct = ct.div(ct.sum(axis=1), axis=0) * 100
    fig = px.bar(pct.reset_index().melt("segment"), x="segment", y="value", color="size",
                 labels={"value": "% of companies", "segment": ""},
                 color_discrete_map={"SME": BLUE, "Large": "#e07a5f", "Other / n.a.": GREY})
    return style(fig)


@chart("Sectors (CNAE) by revenue 2022", wide=True)
def c_treemap(ctx):
    df = ctx.df
    key = "cnae_desc" if "cnae_desc" in df and df.cnae_desc.notna().any() else "cnae"
    need(df, key, "rev22")
    d = df[df.rev22 > 0].copy()
    d[key] = d[key].fillna("Unknown").astype(str)
    cnt = d[key].value_counts()
    small = cnt[cnt < ctx.args.min_group].index
    top = d.groupby(key).rev22.sum().nlargest(25).index
    d.loc[d[key].isin(small) | ~d[key].isin(top), key] = "Other"
    g = d.groupby(key, as_index=False).rev22.sum()
    fig = px.treemap(g, path=[px.Constant("All sectors"), key], values="rev22",
                     color_discrete_sequence=PAL)
    return style(fig, 460)


@chart("Profile: exporters, foreign-owned, startups", new=False, wide=True)
def c_donuts(ctx):
    df = ctx.df
    items = [(t, k) for t, k in [("Exporters", "exporter"), ("Regular exporters", "reg_exporter"),
                                 ("Foreign-owned", "is_foreign_sub"),
                                 ("Foreign subsidiaries", "foreign_sub"),
                                 ("Startups", "startup")] if k in df and df[k].notna().any()]
    if not items:
        raise ValueError("no flag columns found")
    cmap = {"Yes": TEAL, "No": GREY, "n/a": "#e9ecef"}
    fig = make_subplots(rows=1, cols=len(items), subplot_titles=[t for t, _ in items],
                        specs=[[{"type": "domain"}] * len(items)])
    for i, (_, k) in enumerate(items, 1):
        vc = df[k].map({1.0: "Yes", 0.0: "No"}).fillna("n/a").value_counts()
        fig.add_trace(go.Pie(labels=vc.index, values=vc.values, hole=.55, sort=False,
                             marker_colors=[cmap[x] for x in vc.index],
                             showlegend=(i == 1)), 1, i)
    return style(fig, 300)


@chart("Company age (years)")
def c_age(ctx):
    need(ctx.df, "age")
    fig = px.histogram(ctx.df[ctx.df.age >= 0], x="age", nbins=20,
                       color_discrete_sequence=[BLUE], labels={"age": "Years since founding"})
    return style(fig)


@chart("Revenue vs employees (log-log), size = % Edutech")
def c_scatter(ctx):
    df = ctx.df
    need(df, "rev22", "emp22")
    d = df[(df.rev22 > 0) & (df.emp22 > 0)].copy()
    d["edu"] = d["edutech"].fillna(0) + 5 if "edutech" in d else 10
    fig = px.scatter(d, x="emp22", y="rev22", color="segment", size="edu", size_max=16,
                     log_x=True, log_y=True, opacity=.7, color_discrete_sequence=PAL,
                     labels={"emp22": "Employees 2022", "rev22": "Revenue 2022 (k€)"},
                     hover_data={"edu": False})
    return style(fig, 420)


@chart("Revenue distribution by segment (log scale)")
def c_box(ctx):
    df = ctx.df
    need(df, "rev22")
    d = df[df.rev22 > 0]
    d = d[d.groupby("segment").segment.transform("size") >= ctx.args.min_group]
    fig = px.box(d, x="segment", y="rev22", log_y=True, color_discrete_sequence=[BLUE],
                 labels={"rev22": "Revenue 2022 (k€)", "segment": ""})
    return style(fig, 420)


@chart("Geography: companies and revenue by comarca", new=False, wide=True,
       note="Pass --comarca-geojson to also get a choropleth map.")
def c_geo(ctx):
    df, a = ctx.df, ctx.args
    need(df, "comarca")
    g = df.groupby("comarca").agg(companies=("comarca", "size"), rev22=("rev22", "sum"))
    g = g[g.companies >= a.min_group]
    figs = []
    if a.comarca_geojson:
        gj = json.load(open(a.comarca_geojson, encoding="utf-8"))
        f = px.choropleth(g.reset_index(), geojson=gj, locations="comarca",
                          featureidkey=a.geo_key, color="companies",
                          color_continuous_scale="Blues")
        f.update_geos(fitbounds="locations", visible=False)
        figs.append(style(f, 480))
    top = g.nlargest(15, "companies").sort_values("companies")
    f = make_subplots(rows=1, cols=2, shared_yaxes=True,
                      subplot_titles=("Companies", "Revenue 2022 (M€)"))
    f.add_bar(y=top.index, x=top.companies, orientation="h", marker_color=BLUE,
              showlegend=False, row=1, col=1)
    f.add_bar(y=top.index, x=top.rev22 / 1000, orientation="h", marker_color=TEAL,
              showlegend=False, row=1, col=2)
    figs.append(style(f, 120 + 26 * len(top)))
    return figs


@chart("Province split (% of companies and of revenue)")
def c_province(ctx):
    df = ctx.df
    need(df, "provincia")
    g = df.groupby("provincia").agg(c=("provincia", "size"), r=("rev22", "sum"))
    g = g[g.c >= ctx.args.min_group]
    fig = go.Figure()
    fig.add_bar(x=g.index, y=g.c / g.c.sum() * 100, name="% companies", marker_color=BLUE)
    fig.add_bar(x=g.index, y=g.r / g.r.sum() * 100, name="% revenue", marker_color=TEAL)
    fig.update_layout(barmode="group", yaxis_title="%")
    return style(fig)


@chart("Companies headquartered outside Catalonia: region of origin")
def c_region(ctx):
    df = ctx.df
    need(df, "region")
    d = df[df.outside == 1] if "outside" in df and (df.outside == 1).any() else df
    vc = d.region.value_counts()
    vc = vc[vc >= ctx.args.min_group]
    if vc.empty:
        raise ValueError(f"no region has >= {ctx.args.min_group} companies")
    fig = px.bar(vc.sort_values(), orientation="h", color_discrete_sequence=[BLUE],
                 labels={"value": "Companies", "index": ""})
    fig.update_layout(showlegend=False)
    return style(fig, 120 + 30 * len(vc))


@chart("Intensity of presence in Catalonia (%)")
def c_intensity(ctx):
    need(ctx.df, "intensity")
    fig = px.histogram(ctx.df, x="intensity", nbins=20, color_discrete_sequence=[TEAL],
                       labels={"intensity": "Intensitat Catalunya (%)"})
    return style(fig)


@chart("Catalonia-based vs outside, by segment")
def c_outside(ctx):
    df = ctx.df
    need(df, "outside")
    d = df.assign(where=df.outside.map({1.0: "HQ outside Catalonia", 0.0: "HQ in Catalonia"}))
    ct = pd.crosstab(d.segment, d["where"])
    ct = ct[ct.sum(axis=1) >= ctx.args.min_group]
    fig = px.bar(ct.reset_index().melt("segment"), x="segment", y="value", color="where",
                 barmode="stack", labels={"value": "Companies", "segment": ""},
                 color_discrete_map={"HQ in Catalonia": BLUE, "HQ outside Catalonia": "#e07a5f"})
    return style(fig)


@chart("Panel change vs 2019 list: continuing vs new, by segment")
def c_panel(ctx):
    df = ctx.df
    need(df, "in2019")
    d = df.assign(st=df.in2019.map({1.0: "Continuing", 0.0: "New"}))
    ct = pd.crosstab(d.segment, d.st)
    ct = ct[ct.sum(axis=1) >= ctx.args.min_group]
    fig = px.bar(ct.reset_index().melt("segment"), x="segment", y="value", color="st",
                 barmode="stack", labels={"value": "Companies", "segment": ""},
                 color_discrete_map={"Continuing": BLUE, "New": TEAL})
    return style(fig)


# --------------------------------------------------------------------------
# 5. KPI cards + HTML assembly
# --------------------------------------------------------------------------
def kpis(df):
    def share(k):
        if k not in df:
            return "n/a"
        s = df[k].dropna()
        if not len(s):
            return "n/a"
        if not (s == 0).any():
            return f"{(df[k] == 1).mean() * 100:.1f}%"
        return f"{s.mean() * 100:.1f}%"

    def growth(a, b):
        d = lfl(df, a, b)
        return f"{(d[b].sum() / d[a].sum() - 1) * 100:+.0f}%" if len(d) else "n/a"

    cards = [("Companies", f"{len(df):,}"),
             ("Revenue 2022", f"{df.rev22.sum() / 1000:,.0f} M€"),
             ("Employees 2022", f"{df.emp22.sum():,.0f}"),
             ("Revenue vs 2017*", growth("rev17", "rev22")),
             ("Employees vs 2017*", growth("emp17", "emp22")),
             ("Startups", share("startup")), ("SMEs", share("pime")),
             ("Large companies", share("large")), ("Exporters", share("exporter")),
             ("Regular exporters", share("reg_exporter")),
             ("Foreign-owned", share("is_foreign_sub")),
             ("Founded 10+ yrs ago", share("over10"))]
    return cards


CSS = """
:root{--bg:#f5f6f8;--card:#fff;--ink:#1f2937;--muted:#6b7280;--line:#e5e7eb;--acc:#3b6ea5}
@media(prefers-color-scheme:dark){:root{--bg:#111827;--card:#1f2937;--ink:#f3f4f6;--muted:#9ca3af;--line:#374151}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font-family:Arial,sans-serif}
header{padding:24px 32px 8px}h1{margin:0;font-size:24px}header p{color:var(--muted);margin:4px 0 0}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:12px;padding:16px 32px}
.kpi{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:14px}
.kpi b{display:block;font-size:22px}.kpi span{color:var(--muted);font-size:12px}
.grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:16px;padding:8px 32px 32px}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:12px 16px}
.card.wide{grid-column:1/-1}.card h2{font-size:15px;margin:4px 0 0}
.badge{font-size:10px;background:var(--acc);color:#fff;border-radius:8px;padding:2px 7px;margin-left:8px;vertical-align:middle}
.note{color:var(--muted);font-size:12px;margin:2px 0 0}footer{padding:0 32px 32px;color:var(--muted);font-size:12px}
@media(max-width:900px){.grid{grid-template-columns:1fr}}
"""


def build_html(df, args) -> str:
    esc = _html.escape
    kp = "".join(f'<div class="kpi"><b>{esc(v)}</b><span>{esc(k)}</span></div>'
                 for k, v in kpis(df))
    cards, skipped = [], []
    first = True
    for title, new, wide, note, fn in CHARTS:
        try:
            figs = fn(SimpleNamespace(df=df, args=args))
            figs = figs if isinstance(figs, list) else [figs]
            body = ""
            for f in figs:
                body += f.to_html(full_html=False, include_plotlyjs=False,
                                  config={"displaylogo": False})
        except Exception as e:  # keep going; report at the end
            skipped.append(f"{title}: {e}")
            continue
        badge = '<span class="badge">NEW</span>' if new else ""
        n = f'<p class="note">{esc(note)}</p>' if note else ""
        cards.append(f'<section class="card{" wide" if wide else ""}">'
                     f"<h2>{esc(title)}{badge}</h2>{n}{body}</section>")
    if skipped:
        print("[warn] skipped charts:\n  - " + "\n  - ".join(skipped))
    js = (f"<script>{get_plotlyjs()}</script>" if args.offline else
          f'<script src="https://cdn.plot.ly/plotly-{get_plotlyjs_version()}.min.js"></script>')
    return f"""<!doctype html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Edtech sector dashboard</title>{js}<style>{CSS}</style></head><body>
<header><h1>Edtech sector dashboard</h1>
<p>{len(df):,} companies · metrics basis: {args.basis} · groups with fewer than {args.min_group} companies are hidden</p></header>
<div class="kpis">{kp}</div><div class="grid">{''.join(cards)}</div>
<footer>* Like-for-like: only companies founded by 2017 with positive data in both 2017 and 2022 (note: source file backfills/imputes 'n.d.' records). Revenue in thousands of EUR in the source, shown here in M€ where stated.
No company names, tax IDs, websites, sources or postal codes are used.</footer></body></html>"""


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