"""
AP Insight Brief — FastAPI backend
Endpoints:
  GET  /              → serve index.html
  POST /analyze       → upload Excel/CSV, stream SSE events
  GET  /analyze-sample → analyze pre-generated sample_invoices.xlsx
"""
import json
import os
import io
import asyncio
from datetime import datetime, date
from pathlib import Path
from typing import AsyncGenerator

import pandas as pd
from fastapi import FastAPI, File, UploadFile, HTTPException
from fastapi.responses import HTMLResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
import anthropic

app = FastAPI()
BASE = Path(__file__).parent
client = anthropic.Anthropic(api_key=os.environ.get("ANTHROPIC_API_KEY", ""))

# ── Column aliases ────────────────────────────────────────────────────────────
COL_ALIASES = {
    "property":  ["property name", "property", "building", "building name", "site"],
    "vendor":    ["vendor name", "vendor", "payee", "supplier"],
    "invoice":   ["invoice number", "invoice #", "invoice no", "inv number", "inv no", "invoice"],
    "inv_date":  ["invoice date", "inv date", "date", "invoice dt"],
    "due_date":  ["due date", "payment due", "due"],
    "post_date": ["post date", "posted date", "posting date"],
    "account":   ["account", "gl account", "gl code", "account number", "acct"],
    "description": ["description", "desc", "memo", "notes"],
    "amount":    ["amount", "invoice amount", "total", "net amount", "amt"],
    "status":    ["status", "inv status", "invoice status", "pay status"],
}

def _normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    rename = {}
    lower_cols = {c.lower().strip(): c for c in df.columns}
    for canonical, aliases in COL_ALIASES.items():
        for alias in aliases:
            if alias in lower_cols:
                rename[lower_cols[alias]] = canonical
                break
    df = df.rename(columns=rename)
    missing = [c for c in ["property", "vendor", "amount"] if c not in df.columns]
    if missing:
        raise ValueError(f"Could not find required columns: {missing}. Found: {list(df.columns)}")
    return df

def _load_file(contents: bytes, filename: str) -> pd.DataFrame:
    if filename.lower().endswith(".csv"):
        df = pd.read_csv(io.BytesIO(contents))
    else:
        df = pd.read_excel(io.BytesIO(contents))
    return _normalize_columns(df)

def _parse_amount(df: pd.DataFrame) -> pd.DataFrame:
    if df["amount"].dtype == object:
        df["amount"] = (df["amount"].astype(str)
                        .str.replace(r"[\$,\s]", "", regex=True)
                        .replace("", "0")
                        .astype(float))
    else:
        df["amount"] = pd.to_numeric(df["amount"], errors="coerce").fillna(0)
    return df

def _parse_dates(df: pd.DataFrame) -> pd.DataFrame:
    for col in ["inv_date", "due_date", "post_date"]:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors="coerce")
    return df

# ── Analysis pipeline ─────────────────────────────────────────────────────────

def _portfolio_summary(df: pd.DataFrame) -> dict:
    total = float(df["amount"].sum())
    by_prop = df.groupby("property")["amount"].sum().sort_values(ascending=False)
    by_vendor = df.groupby("vendor")["amount"].sum().sort_values(ascending=False)

    # month range
    if "inv_date" in df.columns:
        valid_dates = df["inv_date"].dropna()
        if not valid_dates.empty:
            lo = valid_dates.min().strftime("%B %Y")
            hi = valid_dates.max().strftime("%B %Y")
            period = lo if lo == hi else f"{lo} – {hi}"
        else:
            period = "Unknown period"
    else:
        period = "Unknown period"

    return {
        "total_spend": total,
        "invoice_count": len(df),
        "property_count": int(df["property"].nunique()),
        "vendor_count": int(df["vendor"].nunique()),
        "period": period,
        "top_properties": by_prop.head(5).to_dict(),
        "top_vendors": by_vendor.head(5).to_dict(),
    }

def _find_spend_spikes(df: pd.DataFrame) -> list[dict]:
    """Flag vendor+property pairs where a single invoice exceeds 3× the trailing average."""
    if "inv_date" not in df.columns:
        return []

    df2 = df[df["inv_date"].notna()].copy()
    df2["ym"] = df2["inv_date"].dt.to_period("M")

    results = []
    for (prop, vendor), grp in df2.groupby(["property", "vendor"]):
        if len(grp) < 3:
            continue
        monthly = grp.groupby("ym")["amount"].sum().sort_index()
        if len(monthly) < 3:
            continue
        rolling_avg = monthly.iloc[:-1].mean()
        last_val = float(monthly.iloc[-1])
        if rolling_avg > 0 and last_val > rolling_avg * 3 and last_val > 25000:
            spike_month = str(monthly.index[-1])
            rows = grp[grp["ym"] == monthly.index[-1]].copy()
            trace = _rows_to_trace(rows)
            results.append({
                "type": "spend_spike",
                "severity": "critical",
                "property": prop,
                "vendor": vendor,
                "spike_month": spike_month,
                "spike_amount": last_val,
                "baseline_avg": float(rolling_avg),
                "multiple": round(last_val / rolling_avg, 1),
                "trace": trace,
            })

    results.sort(key=lambda x: x["spike_amount"], reverse=True)
    return results[:5]

def _find_duplicates(df: pd.DataFrame) -> list[dict]:
    """Detect invoices with identical number OR (vendor + amount + date) appearing more than once."""
    dupes = []

    if "invoice" in df.columns:
        inv_counts = df.groupby(["property", "vendor", "invoice"]).size()
        multi = inv_counts[inv_counts > 1]
        for (prop, vendor, inv_num), cnt in multi.items():
            rows = df[(df["property"] == prop) & (df["vendor"] == vendor) & (df["invoice"] == inv_num)].copy()
            dupes.append({
                "type": "duplicate_invoice",
                "severity": "critical",
                "property": prop,
                "vendor": vendor,
                "invoice_number": inv_num,
                "occurrence_count": int(cnt),
                "total_amount": float(rows["amount"].sum()),
                "duplicate_amount": float(rows["amount"].iloc[0]),
                "trace": _rows_to_trace(rows),
            })

    # fuzzy: same vendor + amount + approx date (within 5 days)
    if "inv_date" in df.columns and "amount" in df.columns:
        check = df[df["inv_date"].notna()].copy()
        check["date_bin"] = (check["inv_date"].astype("int64") // (5 * 86400 * 10**9))
        fuzzy = check.groupby(["vendor", "amount", "date_bin"]).size()
        fuzzy_multi = fuzzy[fuzzy > 1]
        seen_invs = {d["invoice_number"] for d in dupes if "invoice_number" in d}
        for (vendor, amt, _dbin), cnt in fuzzy_multi.items():
            rows = check[(check["vendor"] == vendor) & (check["amount"] == amt)].copy()
            inv_nums = rows["invoice"].dropna().unique() if "invoice" in rows.columns else []
            if any(i in seen_invs for i in inv_nums):
                continue
            dupes.append({
                "type": "duplicate_amount",
                "severity": "warning",
                "vendor": vendor,
                "amount": float(amt),
                "occurrence_count": int(cnt),
                "total_amount": float(amt * cnt),
                "trace": _rows_to_trace(rows),
            })

    return dupes[:5]

def _summarize_holds(df: pd.DataFrame) -> list[dict]:
    """Invoices in On Hold / Held / Pending status, clustered by vendor."""
    if "status" not in df.columns:
        return []

    hold_mask = df["status"].str.lower().str.contains("hold|held|pending|suspend", na=False)
    held = df[hold_mask].copy()
    if held.empty:
        return []

    results = []
    for vendor, grp in held.groupby("vendor"):
        total = float(grp["amount"].sum())
        count = len(grp)
        props = grp["property"].nunique() if "property" in grp.columns else 1

        age_days = None
        if "inv_date" in grp.columns:
            valid = grp["inv_date"].dropna()
            if not valid.empty:
                oldest = valid.min()
                age_days = (datetime.now() - oldest).days

        results.append({
            "type": "on_hold",
            "severity": "warning",
            "vendor": vendor,
            "held_count": count,
            "held_amount": total,
            "property_count": int(props),
            "oldest_days": age_days,
            "trace": _rows_to_trace(grp.head(10)),
        })

    results.sort(key=lambda x: x["held_amount"], reverse=True)
    return results[:5]

def _find_gl_anomalies(df: pd.DataFrame) -> list[dict]:
    """Vendors posting to atypical GL accounts."""
    if "account" not in df.columns:
        return []

    results = []
    for vendor, grp in df.groupby("vendor"):
        acct_spend = grp.groupby("account")["amount"].sum()
        if len(acct_spend) < 2:
            continue
        primary_acct = acct_spend.idxmax()
        primary_pct = acct_spend.max() / acct_spend.sum()
        if primary_pct < 0.5:
            # vendor spending spread across many unexpected accounts
            rows = grp[grp["account"] != primary_acct].copy()
            if float(rows["amount"].sum()) > 50000:
                results.append({
                    "type": "gl_anomaly",
                    "severity": "warning",
                    "vendor": vendor,
                    "primary_account": primary_acct,
                    "anomalous_amount": float(rows["amount"].sum()),
                    "account_breakdown": acct_spend.to_dict(),
                    "trace": _rows_to_trace(rows.head(10)),
                })

    return results[:3]

def _rows_to_trace(rows: pd.DataFrame) -> list[dict]:
    display_cols = ["property", "vendor", "invoice", "inv_date", "account", "description", "amount", "status"]
    cols = [c for c in display_cols if c in rows.columns]
    out = []
    for _, row in rows[cols].iterrows():
        r = {}
        for c in cols:
            val = row[c]
            if pd.isna(val):
                r[c] = ""
            elif c == "amount":
                r[c] = f"${float(val):,.2f}"
            elif hasattr(val, "strftime"):
                r[c] = val.strftime("%m/%d/%Y")
            else:
                r[c] = str(val)
        out.append(r)
    return out

def _build_analysis(df: pd.DataFrame) -> dict:
    df = _parse_amount(df)
    df = _parse_dates(df)
    summary = _portfolio_summary(df)
    spikes = _find_spend_spikes(df)
    dupes = _find_duplicates(df)
    holds = _summarize_holds(df)
    gl_issues = _find_gl_anomalies(df)
    anomalies = spikes + dupes + holds + gl_issues

    return {
        "summary": summary,
        "anomalies": anomalies,
        "anomaly_count": len(anomalies),
    }

# ── Claude narration ──────────────────────────────────────────────────────────

BRIEF_PROMPT = """You are a senior controller at Rudin Management, a New York City real estate firm managing Class A office and residential properties. You are writing the monthly AP Insight Brief for the CFO.

Below is the output of the deterministic analysis pipeline run against this month's Yardi Invoice Register export. Every figure cited in the analysis is pre-computed and verified. Your job is to write a clear, authoritative narrative memo — not to recompute or second-guess the numbers, but to explain what they mean for the business and what actions are needed.

Analysis data:
{analysis_json}

Write the brief in HTML using these exact section structures:

<div class="brief-section">
  <h2 class="section-head">Executive Summary</h2>
  <p>2–3 sentences covering total portfolio AP activity and the most important findings this month.</p>
</div>

<div class="brief-section">
  <h2 class="section-head">Portfolio Overview</h2>
  <p>Narrative paragraph covering total spend, property count, vendor relationships, and any notable month-over-month patterns.</p>
</div>

For each anomaly, output one anomaly card like:
<div class="anomaly-card anomaly-{severity}" data-anomaly-id="{id}">
  <div class="anomaly-header">
    <span class="anomaly-tag tag-{severity}">{severity_label}</span>
    <h3 class="anomaly-title">{title}</h3>
  </div>
  <p class="anomaly-body">{2–3 sentence explanation of what happened, why it matters, and what to do}</p>
  <button class="trace-toggle" onclick="toggleTrace(this)">View source invoices ▾</button>
</div>

Then close with:
<div class="brief-section">
  <h2 class="section-head">Recommended Actions</h2>
  <ol class="action-list">
    <li>...</li>
  </ol>
</div>

Tone: factual, direct, authoritative. This is an internal controller document, not a presentation. Write in full sentences. Cite exact dollar figures from the analysis data. Do not add figures that aren't in the analysis data. Use only the HTML structures described above — no extra divs, no inline styles, no markdown.
"""

async def _stream_brief(analysis: dict) -> AsyncGenerator[str, None]:
    prompt = BRIEF_PROMPT.format(analysis_json=json.dumps(analysis, indent=2, default=str))

    yield _sse("status", {"message": "Generating narrative with Claude…"})

    # Use streaming so large briefs don't time out
    accumulated = ""
    with client.messages.stream(
        model="claude-opus-4-8",
        max_tokens=4096,
        thinking={"type": "adaptive"},
        messages=[{"role": "user", "content": prompt}],
    ) as stream:
        for text in stream.text_stream:
            accumulated += text

    yield _sse("result", {
        "analysis": analysis,
        "brief_html": accumulated,
    })

def _sse(event: str, data: dict) -> str:
    return f"event: {event}\ndata: {json.dumps(data, default=str)}\n\n"

# ── Routes ────────────────────────────────────────────────────────────────────

@app.get("/", response_class=HTMLResponse)
async def index():
    html_path = BASE / "index.html"
    return html_path.read_text()

@app.post("/analyze")
async def analyze_upload(file: UploadFile = File(...)):
    if not file.filename:
        raise HTTPException(400, "No file provided")
    ext = Path(file.filename).suffix.lower()
    if ext not in (".xlsx", ".xls", ".csv"):
        raise HTTPException(400, "File must be .xlsx, .xls, or .csv")

    contents = await file.read()

    async def stream():
        yield _sse("status", {"message": f"Reading {file.filename}…"})
        await asyncio.sleep(0)

        try:
            df = _load_file(contents, file.filename)
        except ValueError as e:
            yield _sse("error", {"message": str(e)})
            return

        yield _sse("status", {"message": f"Loaded {len(df):,} invoice rows across {df['property'].nunique()} properties…"})
        await asyncio.sleep(0)

        yield _sse("status", {"message": "Running anomaly detection…"})
        await asyncio.sleep(0)

        try:
            analysis = _build_analysis(df)
        except Exception as e:
            yield _sse("error", {"message": f"Analysis error: {e}"})
            return

        count = analysis["anomaly_count"]
        yield _sse("status", {"message": f"Found {count} anomal{'y' if count == 1 else 'ies'}. Composing brief…"})
        await asyncio.sleep(0)

        async for chunk in _stream_brief(analysis):
            yield chunk

    return StreamingResponse(stream(), media_type="text/event-stream",
                              headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"})

@app.get("/analyze-sample")
async def analyze_sample():
    sample_path = BASE / "sample_invoices.xlsx"
    if not sample_path.exists():
        raise HTTPException(404, "sample_invoices.xlsx not found. Run: python generate_sample.py")

    contents = sample_path.read_bytes()

    async def stream():
        yield _sse("status", {"message": "Loading sample Yardi Invoice Register…"})
        await asyncio.sleep(0)

        df = _load_file(contents, "sample_invoices.xlsx")

        yield _sse("status", {"message": f"Loaded {len(df):,} invoice rows across {df['property'].nunique()} properties…"})
        await asyncio.sleep(0)

        yield _sse("status", {"message": "Running anomaly detection…"})
        await asyncio.sleep(0)

        analysis = _build_analysis(df)
        count = analysis["anomaly_count"]
        yield _sse("status", {"message": f"Found {count} anomal{'y' if count == 1 else 'ies'}. Composing brief…"})
        await asyncio.sleep(0)

        async for chunk in _stream_brief(analysis):
            yield chunk

    return StreamingResponse(stream(), media_type="text/event-stream",
                              headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"})
