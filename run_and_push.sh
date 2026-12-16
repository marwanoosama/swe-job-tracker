#!/usr/bin/env bash
set -euo pipefail

cd /home/marwan/job-tracker

# Run the multi-source job tracker and print its JSON summary
/home/marwan/job-tracker/.venv/bin/python /home/marwan/job-tracker/tracker.py

# Commit and push updated tracker files to GitHub
git add jobs.xlsx jobs_db.json
if ! git diff --cached --quiet; then
    TS=$(date "+%Y-%m-%d %H:%M")
    git commit -m "chore(jobs): hourly update (${TS})" >/dev/null
    git push origin main
    echo "GIT_PUSH_STATUS=PUSHED (${TS})" >&2
else
    echo "GIT_PUSH_STATUS=NO_CHANGES" >&2
fi
