"""Multi-source public job fetchers (APIs, RSS feeds, Egypt boards, and ATS career pages)."""

from __future__ import annotations

import html
import re
import time
import xml.etree.ElementTree as ET
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone
from email.utils import parsedate_to_datetime
from typing import Any

import requests
from bs4 import BeautifulSoup

import config


def _session() -> requests.Session:
    s = requests.Session()
    s.headers.update({"User-Agent": config.USER_AGENT})
    return s


def _strip_html(raw: str | None) -> str:
    if not raw:
        return ""
    text = BeautifulSoup(raw, "html.parser").get_text(" ", strip=True)
    return re.sub(r"\s+", " ", html.unescape(text)).strip()


def _iso_date(val: Any) -> str:
    if not val:
        return ""
    if isinstance(val, (int, float)):
        ts = val / 1000.0 if val > 1e12 else float(val)
        try:
            return datetime.fromtimestamp(ts, tz=timezone.utc).strftime("%Y-%m-%d")
        except Exception:
            return ""
    s = str(val).strip()
    if not s:
        return ""
    # Try ISO prefix YYYY-MM-DD
    m = re.match(r"(\d{4}-\d{2}-\d{2})", s)
    if m:
        return m.group(1)
    # Try MM/DD/YYYY (Wuzzuf format)
    m2 = re.match(r"(\d{1,2})/(\d{1,2})/(\d{4})", s)
    if m2:
        mm, dd, yyyy = int(m2.group(1)), int(m2.group(2)), int(m2.group(3))
        return f"{yyyy:04d}-{mm:02d}-{dd:02d}"
    # Try RFC 2822 (RSS pubDate)
    try:
        dt = parsedate_to_datetime(s)
        return dt.strftime("%Y-%m-%d")
    except Exception:
        return s[:10]


def _make_job(
    *,
    company: str,
    title: str,
    url: str,
    location: str,
    source: str,
    description: str = "",
    posted_date: str = "",
    salary: str = "",
    remote_hint: bool = False,
    min_years_exp: int | None = None,
    work_mode_hint: str = "",
    tags: list[str] | None = None,
) -> dict[str, Any]:
    return {
        "company": (company or "Unknown").strip(),
        "title": (title or "").strip(),
        "url": (url or "").strip(),
        "location": (location or "Unspecified").strip(),
        "source": source,
        "description": description[:4000],
        "posted_date": _iso_date(posted_date),
        "salary": (salary or "").strip(),
        "remote_hint": bool(remote_hint),
        "min_years_exp": min_years_exp,
        "work_mode_hint": work_mode_hint,
        "tags": tags or [],
    }


# ---------------------------------------------------------------------------
# 1. Public Remote & Global Job APIs / RSS Feeds
# ---------------------------------------------------------------------------

def fetch_remotive() -> list[dict[str, Any]]:
    s = _session()
    r = s.get(
        "https://remotive.com/api/remote-jobs",
        params={"category": "software-dev"},
        timeout=config.REQUEST_TIMEOUT,
    )
    r.raise_for_status()
    jobs = []
    for item in r.json().get("jobs", []):
        jobs.append(
            _make_job(
                company=item.get("company_name", ""),
                title=item.get("title", ""),
                url=item.get("url", ""),
                location=item.get("candidate_required_location") or "Remote",
                source="Remotive",
                description=_strip_html(item.get("description")),
                posted_date=item.get("publication_date"),
                salary=item.get("salary", ""),
                remote_hint=True,
                tags=item.get("tags") or [],
            )
        )
    return jobs


def fetch_remoteok() -> list[dict[str, Any]]:
    s = _session()
    r = s.get("https://remoteok.com/api", timeout=config.REQUEST_TIMEOUT)
    r.raise_for_status()
    data = r.json()
    jobs = []
    for item in data[1:] if isinstance(data, list) else []:
        if not isinstance(item, dict) or not item.get("position"):
            continue
        sal_min = item.get("salary_min") or 0
        sal_max = item.get("salary_max") or 0
        salary = f"${sal_min:,}-${sal_max:,}" if sal_min or sal_max else ""
        jobs.append(
            _make_job(
                company=item.get("company", ""),
                title=item.get("position", ""),
                url=item.get("apply_url") or item.get("url") or "",
                location=item.get("location") or "Remote (Worldwide)",
                source="RemoteOK",
                description=_strip_html(item.get("description")),
                posted_date=item.get("date") or item.get("epoch"),
                salary=salary,
                remote_hint=True,
                tags=item.get("tags") or [],
            )
        )
    return jobs


def fetch_arbeitnow() -> list[dict[str, Any]]:
    s = _session()
    jobs = []
    for page in (1, 2):
        r = s.get(
            "https://www.arbeitnow.com/api/job-board-api",
            params={"page": page},
            timeout=config.REQUEST_TIMEOUT,
        )
        r.raise_for_status()
        data = r.json().get("data", [])
        if not data:
            break
        for item in data:
            jobs.append(
                _make_job(
                    company=item.get("company_name", ""),
                    title=item.get("title", ""),
                    url=item.get("url", ""),
                    location=item.get("location") or ("Remote" if item.get("remote") else ""),
                    source="Arbeitnow",
                    description=_strip_html(item.get("description")),
                    posted_date=item.get("created_at"),
                    remote_hint=bool(item.get("remote")),
                    tags=item.get("tags") or [],
                )
            )
    return jobs


def fetch_himalayas() -> list[dict[str, Any]]:
    s = _session()
    jobs = []
    for offset in (0, 20, 40, 60, 80):
        r = s.get(
            "https://himalayas.app/jobs/api",
            params={"limit": 20, "offset": offset},
            timeout=config.REQUEST_TIMEOUT,
        )
        r.raise_for_status()
        items = r.json().get("jobs", [])
        if not items:
            break
        for item in items:
            locs = item.get("locationRestrictions") or []
            loc_str = ", ".join(locs) if locs else "Remote (Worldwide)"
            sal_min = item.get("minSalary")
            sal_max = item.get("maxSalary")
            curr = item.get("currency") or "USD"
            salary = f"{curr} {sal_min:,}-{sal_max:,}" if sal_min and sal_max else ""
            jobs.append(
                _make_job(
                    company=item.get("companyName", ""),
                    title=item.get("title", ""),
                    url=item.get("applicationLink") or item.get("guid") or "",
                    location=loc_str,
                    source="Himalayas",
                    description=_strip_html(item.get("description") or item.get("excerpt")),
                    posted_date=item.get("pubDate"),
                    salary=salary,
                    remote_hint=True,
                    tags=item.get("categories") or [],
                )
            )
    return jobs


def fetch_workingnomads() -> list[dict[str, Any]]:
    s = _session()
    r = s.get("https://www.workingnomads.com/api/exposed_jobs/", timeout=config.REQUEST_TIMEOUT)
    r.raise_for_status()
    jobs = []
    for item in r.json():
        tags = [t.strip() for t in (item.get("tags") or "").split(",") if t.strip()]
        jobs.append(
            _make_job(
                company=item.get("company_name", ""),
                title=item.get("title", ""),
                url=item.get("url", ""),
                location=item.get("location") or "Remote",
                source="WorkingNomads",
                description=_strip_html(item.get("description")),
                posted_date=item.get("pub_date"),
                remote_hint=True,
                tags=tags,
            )
        )
    return jobs


def fetch_weworkremotely() -> list[dict[str, Any]]:
    s = _session()
    feeds = [
        "https://weworkremotely.com/categories/remote-back-end-programming-jobs.rss",
        "https://weworkremotely.com/categories/remote-full-stack-programming-jobs.rss",
        "https://weworkremotely.com/categories/remote-programming-jobs.rss",
    ]
    jobs = []
    seen_urls = set()
    for url in feeds:
        try:
            r = s.get(url, timeout=config.REQUEST_TIMEOUT)
            r.raise_for_status()
            root = ET.fromstring(r.content)
        except Exception:
            continue
        for item in root.findall("./channel/item"):
            link = (item.findtext("link") or "").strip()
            if not link or link in seen_urls:
                continue
            seen_urls.add(link)
            raw_title = (item.findtext("title") or "").strip()
            if ":" in raw_title:
                company, title = [p.strip() for p in raw_title.split(":", 1)]
            else:
                company, title = "Unknown", raw_title
            region = (item.findtext("region") or "Remote (Anywhere)").strip()
            desc = _strip_html(item.findtext("description"))
            pub = item.findtext("pubDate") or ""
            jobs.append(
                _make_job(
                    company=company,
                    title=title,
                    url=link,
                    location=region,
                    source="WeWorkRemotely",
                    description=desc,
                    posted_date=pub,
                    remote_hint=True,
                )
            )
    return jobs


def fetch_landingjobs() -> list[dict[str, Any]]:
    s = _session()
    r = s.get("https://landing.jobs/api/v1/jobs", params={"limit": 50}, timeout=config.REQUEST_TIMEOUT)
    r.raise_for_status()
    jobs = []
    for item in r.json():
        locs = [
            f"{loc.get('city', '')}, {loc.get('country_code', '')}".strip(", ")
            for loc in (item.get("locations") or [])
        ]
        loc_str = "; ".join(locs) or ("Remote" if item.get("remote") else "Europe")
        jobs.append(
            _make_job(
                company=str(item.get("company_name") or item.get("company_id") or "Landing.jobs Company"),
                title=item.get("title", ""),
                url=item.get("url", ""),
                location=loc_str,
                source="Landing.jobs",
                description=_strip_html(item.get("role_description") or item.get("main_requirements")),
                posted_date=item.get("published_at") or item.get("updated_at"),
                remote_hint=bool(item.get("remote")),
                tags=item.get("tags") or [],
            )
        )
    return jobs


def fetch_hn_whoshiring() -> list[dict[str, Any]]:
    """Fetch comments from the latest Hacker News 'Ask HN: Who is hiring?' thread."""
    s = _session()
    r = s.get(
        "https://hn.algolia.com/api/v1/search_by_date",
        params={"tags": "story,author_whoishiring", "query": "Who is hiring", "hitsPerPage": 3},
        timeout=config.REQUEST_TIMEOUT,
    )
    r.raise_for_status()
    hits = r.json().get("hits", [])
    story_id = None
    for h in hits:
        if "who is hiring" in (h.get("title") or "").lower():
            story_id = h.get("objectID")
            break
    if not story_id:
        return []

    r2 = s.get(
        "https://hn.algolia.com/api/v1/search_by_date",
        params={"tags": f"comment,story_{story_id}", "hitsPerPage": 200},
        timeout=config.REQUEST_TIMEOUT,
    )
    r2.raise_for_status()
    jobs = []
    for c in r2.json().get("hits", []):
        # Top-level comments only
        if str(c.get("parent_id")) != str(story_id):
            continue
        text = _strip_html(c.get("comment_text"))
        if not text:
            continue
        first_line = text.split("\n")[0][:200]
        parts = [p.strip() for p in first_line.split("|")]
        if len(parts) < 2:
            continue
        company = parts[0][:80]
        title = parts[1][:120]
        location = " | ".join(parts[2:4]) if len(parts) > 2 else "Remote/Check Post"
        remote_hint = "remote" in first_line.lower()
        url = f"https://news.ycombinator.com/item?id={c.get('objectID')}"
        jobs.append(
            _make_job(
                company=company,
                title=title,
                url=url,
                location=location,
                source="HN Who's Hiring",
                description=text,
                posted_date=c.get("created_at"),
                remote_hint=remote_hint,
            )
        )
    return jobs


# ---------------------------------------------------------------------------
# 2. Egypt Job Board: Wuzzuf Public API (polite, rate-limit-aware)
# ---------------------------------------------------------------------------

def fetch_wuzzuf() -> list[dict[str, Any]]:
    """Fetch active Egypt tech jobs from Wuzzuf's public JSON:API using targeted queries."""
    s = _session()
    api_headers = {
        "Content-Type": "application/vnd.api+json",
        "Accept": "application/vnd.api+json",
        "User-Agent": config.USER_AGENT,
    }
    id_to_company: dict[str, str] = {}
    ordered_ids: list[str] = []
    seen_ids: set[str] = set()

    for query in config.WUZZUF_QUERIES:
        payload = {
            "startIndex": 0,
            "pageSize": 30,
            "longitude": "0",
            "latitude": "0",
            "query": query,
            "searchFilters": {},
        }
        r = s.post(
            "https://wuzzuf.net/api/search/job",
            json=payload,
            headers=api_headers,
            timeout=config.REQUEST_TIMEOUT,
        )
        if r.status_code == 429:
            break
        if r.status_code != 200:
            continue
        for row in r.json().get("data", []):
            jid = row.get("id")
            if not jid or jid in seen_ids:
                continue
            seen_ids.add(jid)
            comp = ""
            for cf in row.get("attributes", {}).get("computedFields", []):
                if cf.get("name") == "company_name" and cf.get("value"):
                    comp = str(cf["value"][0])
                    break
            id_to_company[jid] = comp
            ordered_ids.append(jid)
        time.sleep(0.8)

    jobs = []
    # Hydrate job details in batches of 20
    for i in range(0, len(ordered_ids), 20):
        batch = ordered_ids[i : i + 20]
        r2 = s.get(
            "https://wuzzuf.net/api/job",
            params={"filter[id]": ",".join(batch)},
            headers=api_headers,
            timeout=config.REQUEST_TIMEOUT,
        )
        if r2.status_code == 429:
            break
        if r2.status_code != 200:
            continue
        for item in r2.json().get("data", []):
            attrs = item.get("attributes", {})
            if attrs.get("status") != "active":
                continue
            jid = item.get("id", "")
            loc_obj = attrs.get("location") or {}
            loc_parts = [
                (loc_obj.get("area") or {}).get("name"),
                (loc_obj.get("city") or {}).get("name"),
                (loc_obj.get("country") or {}).get("name"),
            ]
            loc_str = ", ".join([p for p in loc_parts if p]) or "Egypt"
            workplace = (attrs.get("workplaceArrangement") or {}).get("displayedName") or ""
            uri = attrs.get("uri") or ""
            url = f"https://wuzzuf.net/{uri.lstrip('/')}" if uri else ""
            sal_obj = attrs.get("salary") or {}
            salary = ""
            if sal_obj.get("min") or sal_obj.get("max"):
                curr = (sal_obj.get("currency") or {}).get("name") or "EGP"
                smin = sal_obj.get("min") or ""
                smax = sal_obj.get("max") or ""
                salary = f"{smin}-{smax} {curr}".strip()
            exp_obj = attrs.get("workExperienceYears") or {}
            min_exp = exp_obj.get("min")
            keywords = [k.get("name", "") for k in (attrs.get("keywords") or []) if k.get("name")]
            career = (attrs.get("careerLevel") or {}).get("name") or ""
            desc = (
                f"Career Level: {career}. "
                + _strip_html(attrs.get("description"))
                + " "
                + _strip_html(attrs.get("requirements"))
            )
            jobs.append(
                _make_job(
                    company=id_to_company.get(jid) or "Egypt Employer (Wuzzuf)",
                    title=attrs.get("title", ""),
                    url=url,
                    location=loc_str,
                    source="Wuzzuf (Egypt)",
                    description=desc,
                    posted_date=attrs.get("postedAt"),
                    salary=salary,
                    remote_hint="remote" in workplace.lower(),
                    min_years_exp=min_exp if isinstance(min_exp, int) else None,
                    work_mode_hint=workplace,
                    tags=keywords,
                )
            )
        time.sleep(0.8)
    return jobs


# ---------------------------------------------------------------------------
# 3. Direct Company ATS Boards (Greenhouse, Ashby, Lever, Workable, SmartRecruiters)
# ---------------------------------------------------------------------------

def _fetch_greenhouse_one(token: str) -> list[dict[str, Any]]:
    s = _session()
    r = s.get(
        f"https://boards-api.greenhouse.io/v1/boards/{token}/jobs",
        params={"content": "true"},
        timeout=config.REQUEST_TIMEOUT,
    )
    if r.status_code != 200:
        return []
    jobs = []
    company = token.replace("-", " ").title()
    for item in r.json().get("jobs", []):
        loc = (item.get("location") or {}).get("name") or ""
        desc = _strip_html(item.get("content"))
        jobs.append(
            _make_job(
                company=company,
                title=item.get("title", ""),
                url=item.get("absolute_url", ""),
                location=loc,
                source=f"Greenhouse ({token})",
                description=desc,
                posted_date=item.get("updated_at") or item.get("first_published"),
                remote_hint="remote" in loc.lower() or "anywhere" in loc.lower(),
            )
        )
    return jobs


def _fetch_ashby_one(token: str) -> list[dict[str, Any]]:
    s = _session()
    r = s.get(
        f"https://api.ashbyhq.com/posting-api/job-board/{token}",
        timeout=config.REQUEST_TIMEOUT,
    )
    if r.status_code != 200:
        return []
    jobs = []
    company = token.replace("-", " ").title()
    for item in r.json().get("jobs", []):
        loc = item.get("location") or ""
        is_remote = bool(item.get("isRemote")) or "remote" in loc.lower()
        workplace = item.get("workplaceType") or ""
        if is_remote and "remote" not in loc.lower():
            loc = f"{loc} (Remote)".strip()
        desc = _strip_html(item.get("descriptionHtml") or item.get("descriptionPlain"))
        jobs.append(
            _make_job(
                company=company,
                title=item.get("title", ""),
                url=item.get("jobUrl") or item.get("applyUrl") or "",
                location=loc or ("Remote" if is_remote else ""),
                source=f"Ashby ({token})",
                description=desc,
                posted_date=item.get("publishedAt"),
                remote_hint=is_remote,
                work_mode_hint=workplace,
            )
        )
    return jobs


def _fetch_lever_one(token: str) -> list[dict[str, Any]]:
    s = _session()
    r = s.get(
        f"https://api.lever.co/v0/postings/{token}",
        params={"mode": "json"},
        timeout=config.REQUEST_TIMEOUT,
    )
    if r.status_code != 200:
        return []
    data = r.json()
    if not isinstance(data, list):
        return []
    jobs = []
    company = token.replace("-", " ").title()
    for item in data:
        cats = item.get("categories") or {}
        loc = cats.get("location") or ""
        workplace = item.get("workplaceType") or ""
        is_remote = workplace.lower() == "remote" or "remote" in loc.lower()
        desc = _strip_html(item.get("descriptionPlain") or item.get("description"))
        jobs.append(
            _make_job(
                company=company,
                title=item.get("text", ""),
                url=item.get("hostedUrl") or item.get("applyUrl") or "",
                location=loc or ("Remote" if is_remote else ""),
                source=f"Lever ({token})",
                description=desc,
                posted_date=item.get("createdAt"),
                remote_hint=is_remote,
                work_mode_hint=workplace,
            )
        )
    return jobs


def _fetch_workable_one(token: str) -> list[dict[str, Any]]:
    s = _session()
    r = s.get(
        f"https://apply.workable.com/api/v1/widget/accounts/{token}",
        timeout=config.REQUEST_TIMEOUT,
    )
    if r.status_code != 200:
        return []
    data = r.json()
    company = data.get("name") or token.title()
    jobs = []
    for item in data.get("jobs", []):
        loc_parts = [item.get("city"), item.get("state"), item.get("country")]
        loc = ", ".join([p for p in loc_parts if p])
        is_remote = bool(item.get("telecommuting"))
        if is_remote and "remote" not in loc.lower():
            loc = f"{loc} (Remote)".strip()
        jobs.append(
            _make_job(
                company=company,
                title=item.get("title", ""),
                url=item.get("url") or item.get("application_url") or "",
                location=loc or ("Remote" if is_remote else ""),
                source=f"Workable ({token})",
                description=item.get("department") or "",
                posted_date=item.get("published_on"),
                remote_hint=is_remote,
            )
        )
    return jobs


def _fetch_smartrecruiters_one(token: str) -> list[dict[str, Any]]:
    s = _session()
    jobs = []
    seen_ids = set()
    # Query Egypt tech postings + general software/backend postings
    queries = [
        {"country": "eg", "q": "software", "limit": 50},
        {"country": "eg", "q": "developer", "limit": 50},
        {"country": "eg", "q": "engineer", "limit": 50},
        {"q": "backend", "limit": 50},
        {"q": ".net", "limit": 50},
        {"q": "node", "limit": 50},
    ]
    for params in queries:
        r = s.get(
            f"https://api.smartrecruiters.com/v1/companies/{token}/postings",
            params=params,
            timeout=config.REQUEST_TIMEOUT,
        )
        if r.status_code != 200:
            continue
        for item in r.json().get("content", []):
            pid = item.get("id")
            if not pid or pid in seen_ids:
                continue
            seen_ids.add(pid)
            loc_obj = item.get("location") or {}
            loc_parts = [loc_obj.get("city"), loc_obj.get("region"), loc_obj.get("country")]
            loc = ", ".join([p for p in loc_parts if p])
            is_remote = bool(loc_obj.get("remote"))
            is_hybrid = bool(loc_obj.get("hybrid"))
            workplace = "Remote" if is_remote else ("Hybrid" if is_hybrid else "On-site")
            company = (item.get("company") or {}).get("name") or token
            url = f"https://jobs.smartrecruiters.com/{token}/{pid}"
            jobs.append(
                _make_job(
                    company=company,
                    title=item.get("name", ""),
                    url=url,
                    location=loc,
                    source=f"SmartRecruiters ({token})",
                    description=(item.get("department") or {}).get("label", ""),
                    posted_date=item.get("releasedDate"),
                    remote_hint=is_remote,
                    work_mode_hint=workplace,
                )
            )
    return jobs


def _fetch_breezy_one(slug: str) -> list[dict[str, Any]]:
    s = _session()
    r = s.get(f"https://{slug}.breezy.hr/json", timeout=config.REQUEST_TIMEOUT)
    if r.status_code != 200:
        return []
    data = r.json()
    if not isinstance(data, list):
        return []
    jobs = []
    company = slug.replace("-", " ").title()
    for item in data:
        loc_obj = item.get("location") or {}
        country = (loc_obj.get("country") or {}).get("name") or ""
        city = loc_obj.get("city") or ""
        is_remote = bool(loc_obj.get("is_remote"))
        loc = ", ".join([p for p in (city, country) if p])
        if is_remote and "remote" not in loc.lower():
            loc = f"{loc} (Remote)".strip()
        jobs.append(
            _make_job(
                company=company,
                title=item.get("name", ""),
                url=item.get("url", ""),
                location=loc or ("Remote" if is_remote else ""),
                source=f"BreezyHR ({slug})",
                description=item.get("department") or "",
                posted_date=item.get("published_date"),
                remote_hint=is_remote,
            )
        )
    return jobs


def _fetch_bamboohr_one(slug: str) -> list[dict[str, Any]]:
    s = _session()
    r = s.get(f"https://{slug}.bamboohr.com/careers/list", timeout=config.REQUEST_TIMEOUT)
    if r.status_code != 200:
        return []
    jobs = []
    company = slug.replace("-", " ").title()
    for item in r.json().get("result", []):
        jid = item.get("id")
        loc_obj = item.get("location") or {}
        ats_loc = item.get("atsLocation") or {}
        city = loc_obj.get("city") or ats_loc.get("city") or ""
        state = loc_obj.get("state") or ats_loc.get("state") or ""
        country = ats_loc.get("country") or ""
        loc = ", ".join([p for p in (city, state, country) if p])
        is_remote = bool(item.get("isRemote")) or str(item.get("locationType")) == "1"
        if not loc and slug in ("instabug", "bosta", "dsquares"):
            loc = "Cairo, Egypt"
        url = f"https://{slug}.bamboohr.com/careers/{jid}" if jid else ""
        jobs.append(
            _make_job(
                company=company,
                title=item.get("jobOpeningName", ""),
                url=url,
                location=loc or ("Remote" if is_remote else ""),
                source=f"BambooHR ({slug})",
                description=item.get("departmentLabel") or "",
                remote_hint=is_remote,
            )
        )
    return jobs


def _fetch_pinpoint_one(slug: str) -> list[dict[str, Any]]:
    s = _session()
    r = s.get(f"https://{slug}.pinpointhq.com/postings.json", timeout=config.REQUEST_TIMEOUT)
    if r.status_code != 200:
        return []
    jobs = []
    company = slug.replace("-", " ").title()
    for item in r.json().get("data", []):
        loc_obj = item.get("location") or {}
        loc_parts = [loc_obj.get("city"), loc_obj.get("province")]
        loc = ", ".join([p for p in loc_parts if p]) or loc_obj.get("name") or ""
        workplace = item.get("workplace_type_text") or item.get("workplace_type") or ""
        is_remote = "remote" in workplace.lower()
        desc = _strip_html(item.get("description")) + " " + _strip_html(item.get("skills_knowledge_expertise"))
        jobs.append(
            _make_job(
                company=company,
                title=item.get("title", ""),
                url=item.get("url", ""),
                location=loc,
                source=f"Pinpoint ({slug})",
                description=desc,
                remote_hint=is_remote,
                work_mode_hint=workplace,
            )
        )
    return jobs


def fetch_all_sources() -> tuple[list[dict[str, Any]], dict[str, int], list[str]]:
    """Run all source fetchers concurrently and return (jobs, source_counts, errors)."""
    tasks: list[tuple[str, Any]] = [
        ("Remotive", fetch_remotive),
        ("RemoteOK", fetch_remoteok),
        ("Arbeitnow", fetch_arbeitnow),
        ("Himalayas", fetch_himalayas),
        ("WorkingNomads", fetch_workingnomads),
        ("WeWorkRemotely", fetch_weworkremotely),
        ("Landing.jobs", fetch_landingjobs),
        ("HN Who's Hiring", fetch_hn_whoshiring),
        ("Wuzzuf", fetch_wuzzuf),
    ]
    for t in config.GREENHOUSE_BOARDS:
        tasks.append((f"GH:{t}", lambda tok=t: _fetch_greenhouse_one(tok)))
    for t in config.ASHBY_BOARDS:
        tasks.append((f"Ashby:{t}", lambda tok=t: _fetch_ashby_one(tok)))
    for t in config.LEVER_BOARDS:
        tasks.append((f"Lever:{t}", lambda tok=t: _fetch_lever_one(tok)))
    for t in config.WORKABLE_BOARDS:
        tasks.append((f"Workable:{t}", lambda tok=t: _fetch_workable_one(tok)))
    for t in config.SMARTRECRUITERS_BOARDS:
        tasks.append((f"SR:{t}", lambda tok=t: _fetch_smartrecruiters_one(tok)))
    for t in config.BREEZY_BOARDS:
        tasks.append((f"Breezy:{t}", lambda tok=t: _fetch_breezy_one(tok)))
    for t in config.BAMBOOHR_BOARDS:
        tasks.append((f"BambooHR:{t}", lambda tok=t: _fetch_bamboohr_one(tok)))
    for t in config.PINPOINT_BOARDS:
        tasks.append((f"Pinpoint:{t}", lambda tok=t: _fetch_pinpoint_one(tok)))

    all_jobs: list[dict[str, Any]] = []
    source_counts: dict[str, int] = {}
    errors: list[str] = []

    with ThreadPoolExecutor(max_workers=20) as ex:
        fut_to_name = {ex.submit(fn): name for name, fn in tasks}
        for fut in as_completed(fut_to_name):
            name = fut_to_name[fut]
            try:
                res = fut.result()
                source_counts[name] = len(res)
                all_jobs.extend(res)
            except Exception as e:
                errors.append(f"{name}: {e}")

    return all_jobs, source_counts, errors
