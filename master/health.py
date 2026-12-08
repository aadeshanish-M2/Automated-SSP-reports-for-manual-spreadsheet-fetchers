"""
Data-health check for every SSP sheet.

Flags a sync that is failing (newest date too old) or that left holes (days with
no rows), by reading the destination sheets themselves. This works even though
run history on Streamlit Cloud is wiped on every reboot: if the sheet is fresh
and complete, the sync is working, whatever the history says.

Used by the dashboard (app.py) and runnable from the command line:
    python master/health.py
"""

from __future__ import annotations

import json
import os
import re
from datetime import date, datetime, timedelta
from pathlib import Path

HERE         = Path(__file__).parent
PROJECT_ROOT = HERE.parent
SSPS_DIR     = PROJECT_ROOT / "ssps"

# How far back to look for missing days, and how many recent days to ignore
# because most SSPs report with a 1–2 day lag.
LOOKBACK_DAYS = 45
LAG_DAYS      = 2

# Newest-date age (days) at which a sheet counts as stale = sync failing.
# 3 allows for a normal 1–2 day reporting lag plus a skipped day.
STALE_AFTER_DAYS = 3
# Ramping SSPs often skip runs with no revenue, leaving the sheet untouched.
STALE_AFTER_DAYS_QUIET = 14

# Low-volume / ramping SSPs legitimately have days with no activity, so missing
# days there are informational only (staleness is still checked).
GAPS_EXPECTED = {
    "Epsilon-S2S HB", "Meetscale-S2S", "Eskimi-S2S", "TrustedStack-S2S HB",
    "Nexxen-S2S HB", "InMobi-S2S HB",
    "Equativ (Server)",   # PrebidServer earns cents/day; true zero days happen (e.g. 2026-11-17)
}

# SSPs whose API omits zero-activity days entirely, so a "missing" day is a day
# with no traffic, not a sync gap (verified against the APIs on 2026-12-08).
# Gaps are ignored; staleness is still checked at the normal threshold.
ZERO_DAYS_OMITTED = {"Yandex", "RichAudience"}

# SSPs that are live but not monetizing, so the sheet legitimately stops
# growing. Staleness is reported as informational instead of a failure.
# Remove an entry once the SSP starts earning again.
IDLE = {
    # API verified 2026-12-08: ~300k requests/day, 0 impressions since 2026-10-24.
    "Epsilon-S2S HB": "no impressions since 2026-10-24 (API checked 2026-12-08)",
}

# Spreadsheet IDs are read straight from each SSP's main.py defaults, so a new SSP
# is picked up automatically. Matches SPREADSHEET_ID, SERVER_SPREADSHEET_ID, etc.
_ID_RE = re.compile(r'^\s*([A-Z_]*SPREADSHEET_ID)\s*=.*?"(1[A-Za-z0-9_-]{40,})"', re.M)


def sheets_for(name: str, folder: Path) -> list[tuple[str, str]]:
    """Return [(label, spreadsheet_id), …] for one runner entry."""
    try:
        src = (folder / "main.py").read_text()
    except Exception:
        return []
    found = _ID_RE.findall(src)
    if len(found) <= 1:
        return [(name, sid) for _, sid in found]
    out = []
    for var, sid in found:
        tag = var.replace("SPREADSHEET_ID", "").strip("_").title() or "Main"
        out.append((f"{name} ({tag})", sid))
    return out


def _credentials():
    from google.oauth2 import service_account
    scopes = ["https://www.googleapis.com/auth/spreadsheets.readonly"]
    sa_json = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON")
    if sa_json:
        return service_account.Credentials.from_service_account_info(json.loads(sa_json), scopes=scopes)
    for f in sorted(SSPS_DIR.glob("*/service_account.json")):
        return service_account.Credentials.from_service_account_file(str(f), scopes=scopes)
    raise RuntimeError("No Google service account found (GOOGLE_SERVICE_ACCOUNT_JSON or ssps/*/service_account.json).")


def _parse_date(v) -> date | None:
    s = str(v).strip()
    if not s:
        return None
    try:
        return datetime.strptime(s[:10], "%Y-%m-%d").date()
    except ValueError:
        pass
    try:  # Sheets date serial (days since 1899-12-30)
        return date(1899, 12, 30) + timedelta(days=int(float(s)))
    except ValueError:
        return None


def check_sheet(service, label: str, sid: str, today: date | None = None) -> dict:
    today = today or date.today()
    res = {"name": label, "sheet_id": sid, "status": "ok", "newest": None,
           "age_days": None, "missing": [], "rows": 0, "message": ""}
    try:
        # A range with no tab name reads the first tab (where every sync writes),
        # so one call per sheet. num_retries backs off on 429 rate limits / 5xx,
        # which otherwise show up as false "could not read" errors.
        vals = service.spreadsheets().values().get(
            spreadsheetId=sid, range="A:B", valueRenderOption="UNFORMATTED_VALUE",
        ).execute(num_retries=5).get("values", [])
    except Exception as e:
        res.update(status="error", message=f"could not read sheet: {str(e)[:120]}")
        return res

    dates = {d for r in vals[1:] if len(r) >= 2 for d in [_parse_date(r[1])] if d}
    res["rows"] = max(len(vals) - 1, 0)
    if not dates:
        res.update(status="error", message="sheet has no dated rows")
        return res

    newest = max(dates)
    res["newest"] = newest.isoformat()
    res["age_days"] = (today - newest).days

    start = max(min(dates), today - timedelta(days=LOOKBACK_DAYS))
    # Holes are counted only up to the newest date; days after it are the
    # staleness check's job (otherwise one skipped run flags every sheet).
    end = min(newest, today - timedelta(days=LAG_DAYS))
    d, missing = start, []
    while d <= end:
        if d not in dates:
            missing.append(d.isoformat())
        d += timedelta(days=1)
    res["missing"] = missing

    base = label.split(" (")[0]
    quiet = base in GAPS_EXPECTED or label in GAPS_EXPECTED
    stale_after = STALE_AFTER_DAYS_QUIET if quiet else STALE_AFTER_DAYS
    problems = []
    idle = IDLE.get(base) or IDLE.get(label)
    if res["age_days"] > stale_after and idle:
        res["message"] = f"idle: {idle}"
        return res
    if res["age_days"] > stale_after:
        problems.append(f"no data for {res['age_days']} days (newest {newest}); the sync is probably failing")
    if missing and not quiet and base not in ZERO_DAYS_OMITTED:
        problems.append(f"{len(missing)} missing day(s) in the last {LOOKBACK_DAYS}: {_compact(missing)}")
    if problems:
        res.update(status="stale" if res["age_days"] > stale_after else "gaps",
                   message="; ".join(problems))
    elif missing:
        why = ("no-traffic days; this API omits them" if base in ZERO_DAYS_OMITTED
               else "expected for a ramping SSP")
        res["message"] = f"{len(missing)} quiet day(s) ({why})"
    return res


def _compact(days: list[str]) -> str:
    """'2026-09-01'…'2026-09-03', '2026-09-05' → 'Sep 1–3, Sep 5'."""
    if not days:
        return ""
    ds = [datetime.strptime(x, "%Y-%m-%d").date() for x in days]
    runs, s, p = [], ds[0], ds[0]
    for d in ds[1:]:
        if d == p + timedelta(days=1):
            p = d
            continue
        runs.append((s, p)); s = p = d
    runs.append((s, p))
    fmt = lambda d: d.strftime("%b ") + str(d.day)
    return ", ".join(fmt(a) if a == b else f"{fmt(a)}–{b.day if a.month == b.month else fmt(b)}" for a, b in runs)


def check_all(ssps: list[tuple[str, Path]], today: date | None = None) -> list[dict]:
    """Check every sheet, in parallel (each sheet takes ~1s of API round trips)."""
    import threading
    from concurrent.futures import ThreadPoolExecutor
    from googleapiclient.discovery import build

    creds = _credentials()
    local = threading.local()   # the API client isn't thread-safe: one per thread

    def _one(label_sid):
        if not hasattr(local, "svc"):
            local.svc = build("sheets", "v4", credentials=creds, cache_discovery=False)
        return check_sheet(local.svc, *label_sid, today)

    jobs, results = [], []
    for name, folder in ssps:
        targets = sheets_for(name, folder)
        if not targets:
            results.append({"name": name, "status": "error", "message": "no SPREADSHEET_ID found in main.py",
                            "newest": None, "age_days": None, "missing": [], "rows": 0})
        jobs.extend(targets)
    with ThreadPoolExecutor(max_workers=8) as pool:
        checked = list(pool.map(_one, jobs))   # map keeps runner order
    # A read can still fail transiently under parallel load (timeouts, quota
    # bursts on Streamlit Cloud). Retry each failed sheet once, sequentially,
    # before reporting "Check failed".
    if any(r["status"] == "error" for r in checked):
        svc = build("sheets", "v4", credentials=creds, cache_discovery=False)
        for i, (job, r) in enumerate(zip(jobs, checked)):
            if r["status"] == "error":
                checked[i] = check_sheet(svc, *job, today)
    results.extend(checked)
    return results


if __name__ == "__main__":
    import sys
    sys.path.insert(0, str(HERE))
    from runner import SSPS
    bad = 0
    for r in check_all(SSPS):
        mark = {"ok": "✓", "gaps": "!", "stale": "✗", "error": "✗"}[r["status"]]
        bad += r["status"] != "ok"
        print(f"{mark} {r['name']:<28} newest={r['newest']} age={r['age_days']}  {r['message']}")
    sys.exit(1 if bad else 0)
