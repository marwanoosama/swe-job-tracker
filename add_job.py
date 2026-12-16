#!/usr/bin/env python3
"""Manually add a job (e.g., from LinkedIn, email, or a company website) into jobs.xlsx."""

from __future__ import annotations

import argparse
from datetime import datetime

import tracker


def main() -> None:
    p = argparse.ArgumentParser(description="Add a manual job opportunity to Marwan's tracker.")
    p.add_argument("--company", required=True)
    p.add_argument("--title", required=True)
    p.add_argument("--url", required=True)
    p.add_argument("--location", default="Egypt")
    p.add_argument("--work-mode", default="Egypt")
    p.add_argument("--level", default="Unspecified")
    p.add_argument("--source", default="Manual")
    p.add_argument("--salary", default="")
    p.add_argument("--notes", default="")
    p.add_argument("--stack", default="", help="Comma-separated stack keywords for scoring")
    args = p.parse_args()

    db = tracker.load_db()
    edits = tracker.read_user_edits_from_xlsx()
    for j in db["jobs"].values():
        norm = tracker.normalize_url(j.get("url", ""))
        if norm in edits:
            if edits[norm]["status"]:
                j["user_status"] = edits[norm]["status"]
            j["user_notes"] = edits[norm]["notes"]

    now = datetime.now()
    now_str = now.strftime("%Y-%m-%d %H:%M")
    jid = tracker.make_job_id(args.company, args.title, args.url)

    score, priority, matched = tracker.score_and_extract_skills(
        {"title": args.title, "description": args.stack, "tags": args.stack.split(",")},
        args.level,
        args.work_mode,
    )
    db["jobs"][jid] = {
        "id": jid,
        "company": args.company.strip(),
        "title": args.title.strip(),
        "url": args.url.strip(),
        "location": args.location.strip(),
        "work_mode": args.work_mode.strip(),
        "level": args.level.strip(),
        "source": args.source.strip(),
        "salary": args.salary.strip(),
        "posted_date": now.strftime("%Y-%m-%d"),
        "match_score": score,
        "priority": priority,
        "matched_skills": matched,
        "first_seen": now_str,
        "first_seen_ts": int(now.timestamp()),
        "last_seen": now_str,
        "last_seen_ts": int(now.timestamp()),
        "missed_runs": 0,
        "listing_state": "Open",
        "user_status": "New",
        "user_notes": args.notes.strip(),
    }
    tracker.save_db(db)
    last_run = db["runs"][-1] if db.get("runs") else {"timestamp": now_str, "new_added": 1, "raw_fetched": 1}
    tracker.write_xlsx(db, last_run)
    print(f"Added: {args.company} — {args.title} (score={score}, priority={priority})")


if __name__ == "__main__":
    main()
