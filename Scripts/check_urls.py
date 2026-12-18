#!/usr/bin/env python3
"""
check_urls.py
-------------
Concurrently verifies company website URLs from the EdTech Excel dataset and produces:
  1. Scripts/url_status.json       -> cached URL status keyed by normalized URL
  2. out/url_check_report.xlsx     -> spreadsheet flagging broken / suspicious URLs for manual review
"""
from __future__ import annotations

import argparse
import json
import ssl
import urllib.error
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone
from pathlib import Path

import pandas as pd

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9,ca;q=0.8,es;q=0.7",
}


def clean_web(w) -> str:
    if pd.isna(w):
        return ""
    t = str(w).strip()
    if not t or t.lower() in ("n.d.", "na", "n/a", "-"):
        return ""
    if not t.startswith(("http://", "https://")):
        return "https://" + t
    return t


def _probe(url: str, method: str, timeout: float, ctx: ssl.SSLContext) -> tuple[int | None, str, str]:
    req = urllib.request.Request(url, headers=HEADERS, method=method)
    with urllib.request.urlopen(req, timeout=timeout, context=ctx) as resp:
        if method == "GET":
            resp.read(4096)
        return resp.status, resp.geturl(), ""


def check_one(url: str, timeout: float = 8.0) -> dict:
    ctx = ssl.create_default_context()
    last_err = ""
    status = None
    final_url = url

    for method in ("HEAD", "GET"):
        try:
            status, final_url, _ = _probe(url, method, timeout, ctx)
            if status in (403, 405, 406, 501) and method == "HEAD":
                continue
            break
        except urllib.error.HTTPError as e:
            status = e.code
            final_url = e.geturl() or url
            last_err = f"HTTP {e.code} {e.reason}"
            if status in (403, 405, 406, 501) and method == "HEAD":
                continue
            break
        except Exception as e:
            last_err = f"{type(e).__name__}: {str(e)[:120]}"
            if method == "HEAD":
                continue

    # If HTTPS failed at transport/SSL level, test HTTP fallback to distinguish dead vs HTTP-only/SSL error
    if status is None and url.startswith("https://"):
        http_url = "http://" + url[len("https://"):]
        try:
            st_http, fin_http, _ = _probe(http_url, "GET", timeout, ctx)
            if 200 <= st_http < 400:
                return {
                    "status": "verify",
                    "code": st_http,
                    "reason": f"HTTPS failed ({last_err}); HTTP works",
                    "final_url": fin_http,
                }
        except Exception:
            pass

    if status is not None and 200 <= status < 400:
        return {"status": "ok", "code": status, "reason": "OK", "final_url": final_url}
    if status in (403, 429, 999):
        return {
            "status": "verify",
            "code": status,
            "reason": f"HTTP {status} (bot protection / needs manual check)",
            "final_url": final_url,
        }
    if status is not None:
        return {
            "status": "broken",
            "code": status,
            "reason": last_err or f"HTTP {status}",
            "final_url": final_url,
        }
    return {
        "status": "broken",
        "code": None,
        "reason": last_err or "Connection failed",
        "final_url": final_url,
    }


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--input", default="provided files/22022023_El sector edutech a Catalunya.xlsx")
    p.add_argument("--sheet", default="2023")
    p.add_argument("--cache", default="Scripts/url_status.json")
    p.add_argument("--report", default="out/url_check_report.xlsx")
    p.add_argument("--workers", type=int, default=40)
    p.add_argument("--timeout", type=float, default=8.0)
    args = p.parse_args()

    df = pd.read_excel(args.input, sheet_name=args.sheet, header=1)
    df["_url"] = df["Web"].map(clean_web)
    urls = sorted({u for u in df["_url"] if u})
    print(f"[info] Checking {len(urls)} unique URLs across {len(df)} rows...")

    results: dict[str, dict] = {}
    with ThreadPoolExecutor(max_workers=args.workers) as pool:
        futs = {pool.submit(check_one, u, args.timeout): u for u in urls}
        done = 0
        for fut in as_completed(futs):
            u = futs[fut]
            results[u] = fut.result()
            done += 1
            if done % 200 == 0 or done == len(urls):
                print(f"[info] {done}/{len(urls)} checked")

    payload = {
        "checked_at": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "urls": results,
    }
    Path(args.cache).write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")

    # Build Excel report
    rows = []
    for _, r in df[df["_url"] != ""].iterrows():
        u = r["_url"]
        res = results.get(u, {})
        rows.append({
            "Nom comercial": r.get("Nom comercial"),
            "Raó social": r.get("Raó social"),
            "Municipi": r.get("Municipi"),
            "Segmentació": r.get("Segmentació"),
            "Raw Web": r.get("Web"),
            "Checked URL": u,
            "Status": res.get("status", ""),
            "HTTP Code": res.get("code"),
            "Reason": res.get("reason", ""),
            "Final URL": res.get("final_url", ""),
        })
    rep_df = pd.DataFrame(rows)
    flagged = rep_df[rep_df["Status"].isin(["broken", "verify"])].sort_values(["Status", "Nom comercial"])
    summary = pd.DataFrame([
        {"Metric": "Total rows with URL", "Count": len(rep_df)},
        {"Metric": "Unique URLs checked", "Count": len(urls)},
        {"Metric": "OK (HTTP 2xx/3xx)", "Count": int((rep_df["Status"] == "ok").sum())},
        {"Metric": "Broken (4xx/5xx/DNS/Timeout/SSL)", "Count": int((rep_df["Status"] == "broken").sum())},
        {"Metric": "Manual verify (HTTP 403/429 or HTTPS->HTTP)", "Count": int((rep_df["Status"] == "verify").sum())},
        {"Metric": "Checked at (UTC)", "Count": payload["checked_at"]},
    ])

    Path(args.report).parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(args.report, engine="openpyxl") as xw:
        summary.to_excel(xw, sheet_name="Summary", index=False)
        flagged.to_excel(xw, sheet_name="Flagged_for_Verification", index=False)
        rep_df.to_excel(xw, sheet_name="All_URLs", index=False)

    print(f"[ok] {args.cache}")
    print(f"[ok] {args.report}")
    print(summary.to_string(index=False))


if __name__ == "__main__":
    main()
