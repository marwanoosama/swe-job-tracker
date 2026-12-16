# Job Opportunity Tracker

Automated multi-source job tracker tailored to Marwan Osama's Software Engineering / Backend (.NET & Node.js) profile.

## Files
- `jobs.xlsx` — Live formatted Excel workbook with 3 sheets:
  - **Opportunities**: Clickable links, resume match score (0–100), priority badge, status dropdown (`New`, `Saved`, `Applied`, `Interviewing`, `Offer`, `Rejected`, `Ignored`), matched stack, work mode, level, and notes.
  - **Summary**: Live dashboard counts by work mode, seniority, priority, and source.
  - **Run Log**: Audit log of every hourly run.
- `config.py` — Keywords, seniority/location filters, resume skill weights, and ATS company lists.
- `sources.py` — Public job board APIs, RSS feeds, Wuzzuf (Egypt), and 100+ direct company ATS career boards (Greenhouse, Ashby, Lever, Workable, SmartRecruiters).
- `tracker.py` — Main runner. Preserves any manual edits you make to **Status** and **Notes** in `jobs.xlsx`.
- `add_job.py` — CLI helper to add any LinkedIn or external job URL manually without duplicates.
- `jobs_db.json` — Persistent state database.

## Automation (GitHub Actions CI)
- `.github/workflows/hourly-tracker.yml` runs automatically at the top of every hour (`0 * * * *`) on GitHub Actions (`ubuntu-latest`, Cairo timezone), updates `jobs.xlsx` and `jobs_db.json`, writes a markdown summary in the Actions tab, and commits directly to `main` — even when your PC and Antigravity are closed.
- You can also trigger an immediate run anytime from GitHub → **Actions** → **Hourly SWE Job Tracker** → **Run workflow**.
- To grab the latest sheet on your PC:
```bash
cd /home/marwan/job-tracker && git pull
```

## Manual Commands
Run a fresh scan right now:
```bash
/home/marwan/job-tracker/.venv/bin/python /home/marwan/job-tracker/tracker.py
```

Add a job manually (e.g., from LinkedIn):
```bash
/home/marwan/job-tracker/.venv/bin/python /home/marwan/job-tracker/add_job.py \
  --company "Example Corp" \
  --title "Backend Software Engineer (.NET)" \
  --url "https://www.linkedin.com/jobs/view/123456" \
  --location "Cairo, Egypt" \
  --work-mode "Egypt (Hybrid)" \
  --level "Junior / Entry" \
  --source "LinkedIn" \
  --stack ".NET, C#, PostgreSQL, Redis"
```
