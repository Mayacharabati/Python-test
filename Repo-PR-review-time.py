import sys
import requests
from datetime import datetime
from collections import defaultdict

GITHUB_TOKEN = ""

def parse_iso8601(dt_str):
    """Parse GitHub ISO8601 timestamps like '2025-01-10T12:34:56Z' into datetime objects."""
    return datetime.strptime(dt_str, "%Y-%m-%dT%H:%M:%SZ")


def _format_seconds_to_dhm(seconds):
    """Convert seconds to (days, hours, minutes)."""
    s = int(round(seconds))
    days = s // 86400
    s %= 86400
    hours = s // 3600
    s %= 3600
    minutes = s // 60
    return days, hours, minutes

def get_closed_prs(repo_name, start_date, end_date):
    """Fetch closed PRs between two dates using GitHub API."""
    prs = []
    url = f"https://api.github.com/repos/{repo_name}/pulls"
    params = {
        "state": "closed",
        "per_page": 100,
        "sort": "updated",
        "direction": "desc"
    }
    headers = {"Authorization": f"token {GITHUB_TOKEN}"}

    while url:
        response = requests.get(url, headers=headers, params=params)
        if response.status_code != 200:
            raise Exception(f"GitHub API error: {response.status_code} {response.text}")

        data = response.json()
        for pr in data:
            closed_at = pr.get("closed_at")
            created_at = pr.get("created_at")
            if not closed_at or not created_at:
                continue

            closed_dt = parse_iso8601(closed_at)
            if start_date <= closed_dt <= end_date:
                prs.append({
                    "number": pr["number"],
                    "created_at": parse_iso8601(created_at),
                    "closed_at": closed_dt,
                    "comments_url": pr["comments_url"]
                })

        # pagination
        url = response.links.get("next", {}).get("url")
        params = None  # Only needed for first request

    return prs

def get_comment_count(comments_url):
    """Fetch number of comments for a given PR."""
    headers = {"Authorization": f"token {GITHUB_TOKEN}"}
    response = requests.get(comments_url, headers=headers)
    if response.status_code != 200:
        return 0
    return len(response.json())

def group_by_month(prs):
    """Group PRs by closing month (YYYY-MM)."""
    grouped = defaultdict(list)
    for pr in prs:
        key = pr["closed_at"].strftime("%Y-%m")
        grouped[key].append(pr)
    return grouped

def main():
    repo_name = input("Enter the repository name (e.g. octocat/Hello-World): ")
    start_date = input("Enter the start date (dd-mm-yyyy): ")
    end_date = input("Enter the end date (dd-mm-yyyy): ")

    start_date = datetime.strptime(start_date, "%d-%m-%Y")
    end_date = datetime.strptime(end_date, "%d-%m-%Y")

    print(f"Fetching closed PRs between {start_date.date()} and {end_date.date()}...")

    prs = get_closed_prs(repo_name, start_date, end_date)
    grouped = group_by_month(prs)

    print(f"\nFound {len(prs)} closed PRs in that period.\n")

    for month, prs_in_month in grouped.items():
        total_comments = 0
        total_seconds_to_close = 0.0

        for pr in prs_in_month:
            comments = get_comment_count(pr["comments_url"])
            total_comments += comments
            delta_td = (pr["closed_at"] - pr["created_at"])  # timedelta
            total_seconds_to_close += delta_td.total_seconds()

        avg_comments = total_comments / len(prs_in_month)
        avg_seconds_to_close = total_seconds_to_close / len(prs_in_month)
        d, h, m = _format_seconds_to_dhm(avg_seconds_to_close)

        print(f"📅 {month}")
        print(f"  - Avg comments per PR: {avg_comments:.2f}")
        print(f"  - Avg time to close: {d} days, {h} hours, {m} minutes\n")

if __name__ == "__main__":
    main()
