#!/usr/bin/env python3
"""Main job tracker: fetches, filters, scores, deduplicates, and writes jobs.xlsx."""

from __future__ import annotations

import hashlib
import json
import re
import time
from collections import Counter
from datetime import datetime
from typing import Any
from urllib.parse import urlparse, urlunparse

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

import config
from sources import fetch_all_sources


# ---------------------------------------------------------------------------
# Normalization, Filtering & Scoring
# ---------------------------------------------------------------------------

US_STATE_RE = re.compile(
    r"(?:,\s*(?:AL|AK|AZ|AR|CA|CO|CT|DE|FL|GA|HI|ID|IL|IN|IA|KS|KY|LA|ME|MD|"
    r"MA|MI|MN|MS|MO|MT|NE|NV|NH|NJ|NM|NY|NC|ND|OH|OK|OR|PA|RI|SC|SD|TN|TX|"
    r"UT|VT|VA|WA|WV|WI|WY|DC)\b|\b(?:remote\s*[-–/(]\s*us|us\s*[-–/]\s*remote|usa)\b)",
    re.IGNORECASE,
)
EG_CODE_RE = re.compile(r"(?:^|[\s,/-])eg(?:$|[\s,/-])", re.IGNORECASE)
SENIORITY_EXCLUDE_RE = re.compile(config.EXCLUDE_SENIORITY_REGEX, re.IGNORECASE)


def normalize_url(url: str) -> str:
    if not url:
        return ""
    p = urlparse(url.strip())
    # Strip query params like utm_* and trailing slashes, except keep `id` or `gh_jid`
    keep_q = ""
    if p.query and any(k in p.query.lower() for k in ("id=", "gh_jid=", "jobid=")):
        keep_q = p.query
    clean = urlunparse((p.scheme.lower() or "https", p.netloc.lower(), p.path.rstrip("/"), "", keep_q, ""))
    return clean


def make_job_id(company: str, title: str, url: str) -> str:
    norm_u = normalize_url(url)
    if norm_u:
        return hashlib.sha1(norm_u.encode("utf-8")).hexdigest()[:16]
    key = f"{re.sub(r'[^a-z0-9]+', '', company.lower())}|{re.sub(r'[^a-z0-9]+', '', title.lower())}"
    return hashlib.sha1(key.encode("utf-8")).hexdigest()[:16]


def dedupe_signature(company: str, title: str) -> str:
    c = re.sub(r"[^a-z0-9]+", "", company.lower())
    t = re.sub(r"[^a-z0-9]+", "", title.lower())
    return f"{c}::{t}"


def classify_level(title: str, description: str, min_years_exp: int | None) -> str | None:
    """Return normalized level string or None if senior+ (excluded)."""
    t = title.lower()
    if SENIORITY_EXCLUDE_RE.search(t):
        # Allow explicitly dual-labeled Junior/Mid or Mid-Level roles
        if not re.search(r"\b(junior|entry|intern|mid[\s-]*level)\b", t):
            return None
        # Even then, skip "Senior" unless it explicitly says "Mid/Senior" -> user asked intern/junior/mid/unspecified, so skip Senior
        if re.search(r"\b(senior|sr\.?|staff|principal|lead|director|manager|architect)\b", t):
            return None

    if min_years_exp is not None and min_years_exp >= 5:
        return None

    if re.search(r"\b(intern|internship|co-op|trainee|apprentice)\b", t):
        return "Intern"
    if re.search(r"\b(junior|jr\.?|entry[\s-]*level|fresh|grad(?:uate)?|associate|level\s*1|l1|i\b)\b", t):
        return "Junior / Entry"
    if re.search(r"\b(mid[\s-]*level|mid|intermediate|level\s*2|l2|ii\b)\b", t):
        return "Mid-Level"

    # Check experience hint if title didn't specify level
    if min_years_exp is not None:
        if min_years_exp == 0:
            return "Junior / Entry"
        if 1 <= min_years_exp <= 2:
            return "Junior / Entry"
        if 3 <= min_years_exp <= 4:
            return "Mid-Level"

    # Check description for hard 5+/6+/7+/8+ years requirement when title is unspecified
    if re.search(r"\b([6-9]|1[0-5])\+\s*years\s+(?:of\s+)?(?:professional\s+)?experience\b", description.lower()):
        return None

    return "Unspecified"


def is_target_role(title: str) -> bool:
    t = f" {title.lower()} "
    if any(bad in t for bad in config.EXCLUDE_TITLE_KEYWORDS):
        # Exception: allow if explicitly Software Engineer / Backend in title
        if not re.search(r"\b(software\s+engineer|software\s+developer|backend|back-end)\b", t):
            return False
    if any(good in t for good in config.INCLUDE_TITLE_KEYWORDS):
        return True
    # Catch "Engineer" paired with any backend/software engineering keywords
    if "engineer" in t and re.search(
        r"\b(software|backend|back-end|server[\s-]*side|full[\s-]*stack|api|web|distributed|cloud|platform|systems|infrastructure|microservices|application|product\s+engineer|founding\s+engineer|dotnet|\.net|c#|node|typescript|javascript|python|django|fastapi|golang|java|spring|kotlin|rust|php|laravel|ruby|rails|elixir|scala|c\+\+)\b",
        t,
    ):
        return True
    return False


def classify_location(location: str, remote_hint: bool, work_mode_hint: str, title: str) -> str | None:
    """Return normalized Work Mode string or None if location doesn't match Egypt or Egypt-eligible Remote."""
    loc = (location or "").strip()
    loc_l = loc.lower()
    hint_l = (work_mode_hint or "").lower()
    title_l = (title or "").lower()
    combined = f"{loc_l} {hint_l}"

    # 1. Check Egypt (ANY work mode: On-site, Hybrid, Remote)
    is_egypt = any(k in loc_l for k in config.EGYPT_KEYWORDS) or bool(EG_CODE_RE.search(loc_l))
    if is_egypt:
        if "remote" in combined or remote_hint:
            return "Egypt (Remote)"
        if "hybrid" in combined:
            return "Egypt (Hybrid)"
        if "on-site" in combined or "onsite" in combined:
            return "Egypt (On-site)"
        return "Egypt"

    # 2. Check Remote (must be Egypt-compatible: Worldwide, EMEA, MENA, Africa, or unrestricted Remote)
    is_remote = (
        remote_hint
        or "remote" in combined
        or "anywhere" in loc_l
        or "worldwide" in loc_l
        or "remote" in title_l
    )
    if not is_remote:
        return None

    # Allow if explicitly worldwide / EMEA / MENA / Africa / Egypt
    explicitly_global = any(g in loc_l for g in config.GLOBAL_REMOTE_ALLOW)
    if explicitly_global:
        if "emea" in loc_l or "mena" in loc_l or "africa" in loc_l or "middle east" in loc_l:
            return "Remote (EMEA / MENA)"
        return "Remote (Worldwide)"

    # Filter out country/region-locked remote listings that exclude Egypt (check both location and title)
    if (
        US_STATE_RE.search(loc)
        or any(r in loc_l for r in config.RESTRICTED_REMOTE_REGIONS)
        or any(r in title_l for r in ("north america", "us only", "usa only", "u.s. only", "canada only", "uk only", "latam"))
    ):
        return None

    # Bare "Remote", "Flexible", or empty location on a remote board -> Remote (Global / Check)
    if loc_l in ("", "remote", "remote (worldwide)", "remote (anywhere)", "anywhere", "flexible", "unspecified"):
        return "Remote (Worldwide)"

    # Anything else that says remote without hitting a restricted region
    return "Remote (Check Eligibility)"


def score_and_extract_skills(job: dict[str, Any], level: str, work_mode: str) -> tuple[int, str, list[str]]:
    """Compute a 0-100 framework- & technology-agnostic SWE/Backend relevance score."""
    title = job.get("title", "")
    desc = job.get("description", "")
    tags_text = " ".join(str(t) for t in job.get("tags", []))
    full_text = f"{title} {tags_text} {desc}".lower()
    title_l = title.lower()

    score = 45
    matched: list[str] = []

    lang_hits = 0
    for skill, patterns in config.BACKEND_LANGUAGES_FRAMEWORKS.items():
        if any(re.search(p, full_text, re.IGNORECASE) for p in patterns):
            matched.append(skill)
            lang_hits += 1
    score += min(lang_hits * 8, 24)

    infra_hits = 0
    for skill, patterns in config.BACKEND_INFRA_SKILLS.items():
        if any(re.search(p, full_text, re.IGNORECASE) for p in patterns):
            matched.append(skill)
            infra_hits += 1
    score += min(infra_hits * 4, 20)

    # Role alignment bonus (technology-agnostic)
    if re.search(r"\b(backend|back-end|server[\s-]*side|distributed|api\s+engineer|platform\s+engineer)\b", title_l):
        score += 12
    elif re.search(r"\b(software\s+engineer|software\s+developer|software\s+development\s+engineer|sde|full[\s-]*stack)\b", title_l):
        score += 9
    elif re.search(r"\b(developer|engineer)\b", title_l):
        score += 5

    # Location & level bonuses
    if work_mode.startswith("Egypt"):
        score += 6
    elif "Worldwide" in work_mode or "EMEA" in work_mode:
        score += 4

    if level in ("Intern", "Junior / Entry", "Mid-Level"):
        score += 4

    score = max(0, min(100, score))
    if score >= 75:
        priority = "High"
    elif score >= 55:
        priority = "Medium"
    else:
        priority = "Low"
    return score, priority, matched


# ---------------------------------------------------------------------------
# Persistence & Manual Edit Preservation
# ---------------------------------------------------------------------------

def load_db() -> dict[str, Any]:
    if config.DB_PATH.exists():
        try:
            return json.loads(config.DB_PATH.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {"jobs": {}, "runs": []}


def save_db(db: dict[str, Any]) -> None:
    tmp = config.DB_PATH.with_suffix(".tmp")
    tmp.write_text(json.dumps(db, indent=2, ensure_ascii=False), encoding="utf-8")
    tmp.replace(config.DB_PATH)


def read_user_edits_from_xlsx() -> dict[str, dict[str, str]]:
    """Read back Status and Notes edits made by the user in jobs.xlsx."""
    edits: dict[str, dict[str, str]] = {}
    if not config.XLSX_PATH.exists():
        return edits
    try:
        wb = openpyxl.load_workbook(config.XLSX_PATH, data_only=True)
        if "Opportunities" not in wb.sheetnames:
            return edits
        ws = wb["Opportunities"]
        headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
        idx = {h: i + 1 for i, h in enumerate(headers) if h}
        url_col = idx.get("Apply Link")
        status_col = idx.get("Status")
        notes_col = idx.get("Notes")
        if not url_col:
            return edits
        for r in range(2, ws.max_row + 1):
            cell = ws.cell(r, url_col)
            url_val = (cell.hyperlink.target if cell.hyperlink else None) or str(cell.value or "").strip()
            norm = normalize_url(url_val)
            if not norm:
                continue
            status_val = str(ws.cell(r, status_col).value or "").strip() if status_col else ""
            notes_val = str(ws.cell(r, notes_col).value or "").strip() if notes_col else ""
            edits[norm] = {"status": status_val, "notes": notes_val}
    except Exception:
        pass
    return edits


# ---------------------------------------------------------------------------
# Excel Workbook Generation
# ---------------------------------------------------------------------------

def write_xlsx(db: dict[str, Any], last_run: dict[str, Any]) -> None:
    wb = openpyxl.Workbook()

    # Styles
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10)
    link_font = Font(name="Calibri", size=10, color="0563C1", underline="single")
    bold_font = Font(name="Calibri", size=10, bold=True)
    title_font = Font(name="Calibri", size=14, bold=True, color="1F4E78")
    section_font = Font(name="Calibri", size=11, bold=True, color="1F4E78")

    priority_fills = {
        "High": PatternFill("solid", fgColor="D9EAD3"),
        "Medium": PatternFill("solid", fgColor="FFF2CC"),
        "Low": PatternFill("solid", fgColor="EFEFEF"),
    }
    state_fills = {
        "Open": PatternFill("solid", fgColor="E2EFDA"),
        "Stale": PatternFill("solid", fgColor="FCE4D6"),
    }
    thin = Side(border_style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # ---------------- Sheet 1: Opportunities ----------------
    ws = wb.active
    ws.title = "Opportunities"
    columns = [
        ("Match Score", 12),
        ("Priority", 10),
        ("Status", 14),
        ("Company", 22),
        ("Role Title", 38),
        ("Level", 15),
        ("Work Mode", 22),
        ("Location", 26),
        ("Matched Stack", 30),
        ("Salary", 18),
        ("Source", 22),
        ("Posted Date", 13),
        ("First Seen", 17),
        ("Listing State", 13),
        ("Apply Link", 44),
        ("Notes", 28),
    ]

    for col_idx, (name, width) in enumerate(columns, start=1):
        c = ws.cell(1, col_idx, name)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.row_dimensions[1].height = 24

    jobs_list = list(db["jobs"].values())
    # Sort: Open first, then Match Score desc, then First Seen desc
    jobs_list.sort(
        key=lambda j: (
            0 if j.get("listing_state", "Open") == "Open" else 1,
            -int(j.get("match_score", 0)),
            -(int(j.get("first_seen_ts", 0))),
        )
    )

    for row_idx, job in enumerate(jobs_list, start=2):
        vals = [
            job.get("match_score", 0),
            job.get("priority", "Low"),
            job.get("user_status", "New"),
            job.get("company", ""),
            job.get("title", ""),
            job.get("level", "Unspecified"),
            job.get("work_mode", ""),
            job.get("location", ""),
            ", ".join(job.get("matched_skills", [])),
            job.get("salary", ""),
            job.get("source", ""),
            job.get("posted_date", ""),
            job.get("first_seen", ""),
            job.get("listing_state", "Open"),
            job.get("url", ""),
            job.get("user_notes", ""),
        ]
        for col_idx, val in enumerate(vals, start=1):
            cell = ws.cell(row_idx, col_idx, val)
            cell.font = body_font
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=(col_idx in (5, 8, 9, 16)))

            if col_idx == 1:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.font = bold_font
            elif col_idx == 2:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                fill = priority_fills.get(str(val))
                if fill:
                    cell.fill = fill
            elif col_idx in (3, 6, 12, 13, 14):
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if col_idx == 14:
                    fill = state_fills.get(str(val))
                    if fill:
                        cell.fill = fill
            elif col_idx == 15 and val:
                cell.hyperlink = str(val)
                cell.font = link_font

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{max(2, len(jobs_list) + 1)}"

    # Dropdown validation for Status column (C)
    dv = DataValidation(
        type="list",
        formula1='"New,Saved,Applied,Interviewing,Offer,Rejected,Ignored"',
        allow_blank=True,
    )
    ws.add_data_validation(dv)
    dv.add(f"C2:C{max(500, len(jobs_list) + 100)}")

    # ---------------- Sheet 2: Summary ----------------
    ws_sum = wb.create_sheet("Summary")
    ws_sum["A1"] = "Marwan Osama — Job Opportunity Tracker Summary"
    ws_sum["A1"].font = title_font

    open_jobs = [j for j in jobs_list if j.get("listing_state", "Open") == "Open"]
    kpis = [
        ("Last Updated", last_run.get("timestamp", "")),
        ("Total Tracked Jobs", len(jobs_list)),
        ("Currently Open Jobs", len(open_jobs)),
        ("New Jobs Added (Last Run)", last_run.get("new_added", 0)),
        ("Raw Listings Scanned (Last Run)", last_run.get("raw_fetched", 0)),
        ("High Priority Open Jobs", sum(1 for j in open_jobs if j.get("priority") == "High")),
        ("Egypt Open Jobs", sum(1 for j in open_jobs if str(j.get("work_mode", "")).startswith("Egypt"))),
        ("Remote Open Jobs", sum(1 for j in open_jobs if str(j.get("work_mode", "")).startswith("Remote"))),
    ]
    for i, (k, v) in enumerate(kpis, start=3):
        ws_sum.cell(i, 1, k).font = bold_font
        ws_sum.cell(i, 2, v).font = body_font

    def write_counter_table(start_row: int, start_col: int, heading: str, counter: Counter) -> None:
        ws_sum.cell(start_row, start_col, heading).font = section_font
        ws_sum.cell(start_row + 1, start_col, "Category").fill = header_fill
        ws_sum.cell(start_row + 1, start_col).font = header_font
        ws_sum.cell(start_row + 1, start_col + 1, "Open Count").fill = header_fill
        ws_sum.cell(start_row + 1, start_col + 1).font = header_font
        for idx, (label, cnt) in enumerate(counter.most_common(20), start=start_row + 2):
            ws_sum.cell(idx, start_col, label).font = body_font
            ws_sum.cell(idx, start_col + 1, cnt).font = body_font

    write_counter_table(13, 1, "By Work Mode", Counter(j.get("work_mode", "") for j in open_jobs))
    write_counter_table(13, 4, "By Seniority Level", Counter(j.get("level", "") for j in open_jobs))
    write_counter_table(13, 7, "By Top Sources", Counter(j.get("source", "").split(" (")[0] for j in open_jobs))

    for col_letter, width in [("A", 32), ("B", 24), ("D", 22), ("E", 14), ("G", 24), ("H", 14)]:
        ws_sum.column_dimensions[col_letter].width = width

    # ---------------- Sheet 3: Run Log ----------------
    ws_log = wb.create_sheet("Run Log")
    log_headers = [
        ("Timestamp", 22),
        ("Duration (s)", 14),
        ("Raw Fetched", 14),
        ("Matched Filter", 15),
        ("New Added", 12),
        ("Total DB Jobs", 14),
        ("Sources OK", 12),
        ("Source Errors", 14),
    ]
    for col_idx, (h, w) in enumerate(log_headers, start=1):
        c = ws_log.cell(1, col_idx, h)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws_log.column_dimensions[get_column_letter(col_idx)].width = w

    for r_idx, run in enumerate(reversed(db.get("runs", [])[-200:]), start=2):
        vals = [
            run.get("timestamp", ""),
            run.get("duration_sec", 0),
            run.get("raw_fetched", 0),
            run.get("matched", 0),
            run.get("new_added", 0),
            run.get("total_db", 0),
            run.get("sources_ok", 0),
            run.get("source_errors", 0),
        ]
        for col_idx, val in enumerate(vals, start=1):
            c = ws_log.cell(r_idx, col_idx, val)
            c.font = body_font
            c.alignment = Alignment(horizontal="center", vertical="center")
    ws_log.freeze_panes = "A2"

    tmp_xlsx = config.XLSX_PATH.with_suffix(".tmp.xlsx")
    wb.save(tmp_xlsx)
    tmp_xlsx.replace(config.XLSX_PATH)


# ---------------------------------------------------------------------------
# Main Execution
# ---------------------------------------------------------------------------

def run_tracker() -> dict[str, Any]:
    t0 = time.time()
    now = datetime.now()
    now_str = now.strftime("%Y-%m-%d %H:%M")
    now_ts = int(now.timestamp())

    db = load_db()
    user_edits = read_user_edits_from_xlsx()

    # Sync any manual Status/Notes edits from existing jobs.xlsx into DB
    for j in db["jobs"].values():
        norm = normalize_url(j.get("url", ""))
        if norm in user_edits:
            if user_edits[norm]["status"]:
                j["user_status"] = user_edits[norm]["status"]
            j["user_notes"] = user_edits[norm]["notes"]

    raw_jobs, source_counts, errors = fetch_all_sources()

    # Build lookup of existing dedupe signatures
    sig_to_id: dict[str, str] = {}
    for jid, j in db["jobs"].items():
        sig_to_id[dedupe_signature(j.get("company", ""), j.get("title", ""))] = jid

    seen_ids_this_run: set[str] = set()
    matched_count = 0
    new_jobs: list[dict[str, Any]] = []

    for job in raw_jobs:
        title = job.get("title", "").strip()
        url = job.get("url", "").strip()
        if not title or not url:
            continue
        if not is_target_role(title):
            continue
        level = classify_level(title, job.get("description", ""), job.get("min_years_exp"))
        if level is None:
            continue
        work_mode = classify_location(
            job.get("location", ""),
            job.get("remote_hint", False),
            job.get("work_mode_hint", ""),
            title,
        )
        if work_mode is None:
            continue

        matched_count += 1
        score, priority, matched_skills = score_and_extract_skills(job, level, work_mode)
        jid = make_job_id(job["company"], title, url)
        sig = dedupe_signature(job["company"], title)

        existing_id = jid if jid in db["jobs"] else sig_to_id.get(sig)
        if existing_id and existing_id in db["jobs"]:
            seen_ids_this_run.add(existing_id)
            rec = db["jobs"][existing_id]
            rec["last_seen"] = now_str
            rec["last_seen_ts"] = now_ts
            rec["missed_runs"] = 0
            rec["listing_state"] = "Open"
            # Refresh stack & score with current tech-agnostic scoring
            rec["match_score"] = score
            rec["priority"] = priority
            rec["matched_skills"] = matched_skills
            if not rec.get("salary") and job.get("salary"):
                rec["salary"] = job["salary"]
        else:
            record = {
                "id": jid,
                "company": job["company"],
                "title": title,
                "url": url,
                "location": job["location"],
                "work_mode": work_mode,
                "level": level,
                "source": job["source"],
                "salary": job.get("salary", ""),
                "posted_date": job.get("posted_date", ""),
                "match_score": score,
                "priority": priority,
                "matched_skills": matched_skills,
                "first_seen": now_str,
                "first_seen_ts": now_ts,
                "last_seen": now_str,
                "last_seen_ts": now_ts,
                "missed_runs": 0,
                "listing_state": "Open",
                "user_status": "New",
                "user_notes": "",
            }
            db["jobs"][jid] = record
            sig_to_id[sig] = jid
            seen_ids_this_run.add(jid)
            new_jobs.append(record)

    # Mark listings that disappear for 6+ consecutive runs as Stale (never deletes user data)
    for jid, rec in db["jobs"].items():
        if jid not in seen_ids_this_run and rec.get("source") != "Manual":
            rec["missed_runs"] = int(rec.get("missed_runs", 0)) + 1
            if rec["missed_runs"] >= 6:
                rec["listing_state"] = "Stale"

    duration = round(time.time() - t0, 1)
    run_summary = {
        "timestamp": now_str,
        "duration_sec": duration,
        "raw_fetched": len(raw_jobs),
        "matched": matched_count,
        "new_added": len(new_jobs),
        "total_db": len(db["jobs"]),
        "sources_ok": len(source_counts),
        "source_errors": len(errors),
    }
    db.setdefault("runs", []).append(run_summary)
    db["runs"] = db["runs"][-500:]

    save_db(db)
    write_xlsx(db, run_summary)

    # Append concise line to tracker.log
    with config.LOG_PATH.open("a", encoding="utf-8") as f:
        f.write(
            f"[{now_str}] raw={len(raw_jobs)} matched={matched_count} new={len(new_jobs)} "
            f"total={len(db['jobs'])} ok={len(source_counts)} err={len(errors)} dur={duration}s\n"
        )

    # Print structured summary for stdout / agent inspection
    new_jobs.sort(key=lambda j: -j["match_score"])
    output = {
        "summary": run_summary,
        "top_new_jobs": [
            {
                "score": j["match_score"],
                "priority": j["priority"],
                "company": j["company"],
                "title": j["title"],
                "level": j["level"],
                "work_mode": j["work_mode"],
                "stack": j["matched_skills"],
                "source": j["source"],
                "url": j["url"],
            }
            for j in new_jobs[:15]
        ],
        "errors_sample": errors[:10],
    }
    print(json.dumps(output, indent=2, ensure_ascii=False))
    return output


if __name__ == "__main__":
    run_tracker()
