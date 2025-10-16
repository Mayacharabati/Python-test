import sys
import requests
from datetime import datetime, timezone, timedelta

def _parse_date(s: str) -> datetime:
    # Inclusive end of day handling is done by caller
    return datetime.strptime(s, "%b %d %Y").replace(tzinfo=timezone.utc)

def avg_pr_comments(repo, branch, start_date, end_date, token=None, debug=False):
    """
    Average # of comments per PR (issue + review) for PRs targeting `branch`
    with created_at within [start_date, end_date] inclusive.
    Dates are strings like "Oct 1 2025".
    """
    start_dt = _parse_date(start_date)
    end_dt = _parse_date(end_date) + timedelta(days=1)  # make end inclusive

    token = ""
    if not token:
        raise RuntimeError("Set GITHUB_TOKEN or pass token=...")

    headers = {"Authorization": f"Bearer {token}", "Accept": "application/vnd.github+json"}

    # 1) Page through PRs (newest first) filtered by base branch
    page = 1
    per_page = 100
    pr_numbers = []

    while True:
        r = requests.get(
            f"https://api.github.com/repos/{repo}/pulls",
            headers=headers,
            params={
                "state": "all",
                "base": branch,
                "sort": "created",
                "direction": "desc",
                "per_page": per_page,
                "page": page,
            },
            timeout=30,
        )
        r.raise_for_status()
        prs = r.json()
        if not prs:
            break

        stop = False
        for pr in prs:
            created = datetime.fromisoformat(pr["created_at"].replace("Z", "+00:00"))
            if created < start_dt:
                stop = True
                break
            if start_dt <= created < end_dt:
                pr_numbers.append(pr["number"])
                if debug:
                    print(f"Will count comments on PR #{pr['number']} created {created.isoformat()}")
        if stop:
            break
        page += 1

    if not pr_numbers:
        return 0.0, 0, 0  # avg, pr_count, total_comments

    # 2) For each PR, fetch issue comments and review comments explicitly
    total_comments = 0
    for num in pr_numbers:
        # Issue (conversation) comments
        ic = _count_paginated(
            f"https://api.github.com/repos/{repo}/issues/{num}/comments",
            headers
        )
        # Review (diff) comments
        rc = _count_paginated(
            f"https://api.github.com/repos/{repo}/pulls/{num}/comments",
            headers
        )
        if debug:
            print(f"PR #{num}: issue_comments={ic}, review_comments={rc}, total={ic+rc}")
        total_comments += ic + rc

    avg = total_comments / len(pr_numbers)
    return round(avg, 2), len(pr_numbers), total_comments

def _count_paginated(url, headers):
    """Return total number of items across all pages for a list API."""
    total = 0
    page = 1
    per_page = 100
    while True:
        r = requests.get(url, headers=headers, params={"per_page": per_page, "page": page}, timeout=30)
        r.raise_for_status()
        items = r.json()
        total += len(items)
        if len(items) < per_page:
            break
        page += 1
    return total

if __name__ == "__main__":
    # python avg_pr_comments_strict.py owner/repo base_branch "Oct 14 2025" "Oct 14 2025" [--debug]
    if len(sys.argv) < 5:
        print('Usage: python avg_pr_comments_strict.py owner/repo branch "Oct 1 2025" "Oct 14 2025" [--debug]')
        sys.exit(1)
    repo = sys.argv[1]
    branch = sys.argv[2]
    start_date = sys.argv[3]
    end_date = sys.argv[4]
    debug = len(sys.argv) > 5 and sys.argv[5] == "--debug"
    avg, pr_count, total = avg_pr_comments(repo, branch, start_date, end_date, debug=debug)
    print(f"PRs counted: {pr_count}")
    print(f"Total comments: {total}")
    print(f"Average comments/PR: {avg}")

    #python Repo-PR-reviews.py Mayacharabati/test_git_repo main "Oct 1 2025" "Oct 15 2025"
