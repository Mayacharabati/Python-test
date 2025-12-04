#!/usr/bin/env python3
"""
GitHub PR Metrics Script

Usage:
    python github_pr_metrics.py --repos org/repo1,org/repo2 --start 2025-11-01 --end 2025-11-30 --scope merged --branch main --out report.xlsx
    python github_pr_metrics.py --repos microsoft/vscode --start 2025-01-01 --end 2025-01-31 --scope created --branch main --token YOUR_TOKEN --out report.xlsx

Environment:
    GITHUB_TOKEN: GitHub personal access token (alternative to --token)
"""

import argparse
import os
import re
import time
from datetime import datetime, timezone
from collections import defaultdict
import requests
import pandas as pd
import openpyxl

# Configuration
GITHUB_API_BASE = "https://api.github.com"
PER_PAGE = 100
MAX_RETRIES = 3
RETRY_BACKOFF = 2


def parse_args():
    """Parse command line arguments."""
    parser = argparse.ArgumentParser(description="Generate GitHub PR metrics report")
    parser.add_argument("--repos", required=True, help="Comma-separated list of repos (org/repo)")
    parser.add_argument("--start", required=True, help="Start date YYYY-MM-DD (inclusive, UTC)")
    parser.add_argument("--end", required=True, help="End date YYYY-MM-DD (inclusive, UTC)")
    parser.add_argument("--scope", required=True, choices=["created", "merged"], 
                        help="Scope: created (PRs created in window) or merged (PRs merged in window)")
    parser.add_argument("--branch", required=True, help="Target branch for PRs (e.g., main, master, develop)")
    parser.add_argument("--out", default="report.xlsx", help="Output Excel file path")
    parser.add_argument("--token", help="GitHub token (or use GITHUB_TOKEN env var)")
    return parser.parse_args()


def get_headers(token):
    """Build headers for GitHub API requests."""
    headers = {
        "Accept": "application/vnd.github.v3+json",
        "User-Agent": "GitHub-PR-Metrics-Script"
    }
    if token:
        headers["Authorization"] = f"token {token}"
    return headers


def handle_rate_limit(response):
    """Handle rate limiting by sleeping until reset."""
    if response.status_code == 403 and "X-RateLimit-Reset" in response.headers:
        reset_time = int(response.headers["X-RateLimit-Reset"])
        sleep_duration = reset_time - int(time.time()) + 2
        if sleep_duration > 0:
            print(f"Rate limit hit. Sleeping for {sleep_duration} seconds...")
            time.sleep(sleep_duration)
        return True
    return False


def make_request(url, headers, params=None):
    """Make a GitHub API request with retry logic."""
    for attempt in range(MAX_RETRIES):
        try:
            response = requests.get(url, headers=headers, params=params, timeout=30)
            
            if response.status_code == 200:
                return response
            
            if handle_rate_limit(response):
                continue
            
            if response.status_code >= 500:
                if attempt < MAX_RETRIES - 1:
                    sleep_time = RETRY_BACKOFF ** attempt
                    print(f"Server error {response.status_code}, retrying in {sleep_time}s...")
                    time.sleep(sleep_time)
                    continue
            
            response.raise_for_status()
            
        except requests.exceptions.RequestException as e:
            if attempt < MAX_RETRIES - 1:
                sleep_time = RETRY_BACKOFF ** attempt
                print(f"Request failed: {e}, retrying in {sleep_time}s...")
                time.sleep(sleep_time)
            else:
                raise
    
    raise Exception(f"Failed to fetch {url} after {MAX_RETRIES} attempts")


def search_prs(repo, start_date, end_date, scope, branch, headers):
    """Search for PRs using GitHub Search API."""
    # Format dates for GitHub search (YYYY-MM-DD)
    start_str = start_date.strftime("%Y-%m-%d")
    end_str = end_date.strftime("%Y-%m-%d")
    
    # Build search query based on scope
    if scope == "created":
        query = f"repo:{repo} is:pr base:{branch} created:{start_str}..{end_str}"
    else:  # merged
        query = f"repo:{repo} is:pr is:merged base:{branch} merged:{start_str}..{end_str}"
    
    print(f"  Searching: {query}")
    
    prs = []
    page = 1
    
    while True:
        url = f"{GITHUB_API_BASE}/search/issues"
        params = {
            "q": query,
            "per_page": PER_PAGE,
            "page": page,
            "sort": "created",
            "order": "asc"
        }
        
        response = make_request(url, headers, params)
        data = response.json()
        
        items = data.get("items", [])
        if not items:
            break
        
        prs.extend(items)
        print(f"    Fetched page {page}: {len(items)} PRs (total so far: {len(prs)})")
        
        # Check if there are more pages
        if len(items) < PER_PAGE or len(prs) >= data.get("total_count", 0):
            break
        
        page += 1
        time.sleep(0.5)  # Be nice to the API
    
    return prs


def get_pr_details(repo, pr_number, headers):
    """Get PR details including additions/deletions."""
    url = f"{GITHUB_API_BASE}/repos/{repo}/pulls/{pr_number}"
    response = make_request(url, headers)
    return response.json()


def get_commits_for_branch(repo, branch, start_date, end_date, headers):
    """Get all commits for a branch within the date range."""
    print(f"\n  Fetching commits from branch '{branch}'...")
    
    # Convert dates to ISO format for GitHub API
    start_dt = datetime.combine(start_date, datetime.min.time()).replace(tzinfo=timezone.utc)
    end_dt = datetime.combine(end_date, datetime.max.time()).replace(tzinfo=timezone.utc)
    
    commits = []
    page = 1
    
    while True:
        url = f"{GITHUB_API_BASE}/repos/{repo}/commits"
        params = {
            "sha": branch,
            "since": start_dt.isoformat(),
            "until": end_dt.isoformat(),
            "per_page": PER_PAGE,
            "page": page
        }
        
        response = make_request(url, headers, params)
        data = response.json()
        
        if not data:
            break
        
        commits.extend(data)
        print(f"    Fetched page {page}: {len(data)} commits (total so far: {len(commits)})")
        
        if len(data) < PER_PAGE:
            break
        
        page += 1
        time.sleep(0.3)
    
    return commits


def get_commit_details(repo, commit_sha, headers):
    """Get detailed commit information including stats."""
    url = f"{GITHUB_API_BASE}/repos/{repo}/commits/{commit_sha}"
    response = make_request(url, headers)
    return response.json()


def is_pr_merge_commit(commit, all_pr_merge_commits):
    """Check if a commit is a PR merge commit."""
    sha = commit.get("sha")
    message = commit.get("commit", {}).get("message", "")
    
    # Check if this commit SHA is in our PR merge commits
    if sha in all_pr_merge_commits:
        return True
    
    # Also check for common PR merge commit patterns
    pr_patterns = [
        r"^Merge pull request #\d+",
        r"^Merged in .+ \(pull request #\d+\)",
        r"\(#\d+\)$"
    ]
    
    for pattern in pr_patterns:
        if re.search(pattern, message):
            return True
    
    return False


def get_user_name(login, headers, user_cache):
    """Get user's full name from GitHub API (cached)."""
    if login in user_cache:
        return user_cache[login]
    
    try:
        url = f"{GITHUB_API_BASE}/users/{login}"
        response = make_request(url, headers)
        data = response.json()
        name = data.get("name") or login
        user_cache[login] = name
        return name
    except Exception:
        user_cache[login] = login
        return login


def parse_iso_date(date_str):
    """Parse ISO date string to datetime."""
    if not date_str:
        return None
    # Handle GitHub's ISO format
    if date_str.endswith('Z'):
        date_str = date_str[:-1] + '+00:00'
    return datetime.fromisoformat(date_str.replace('Z', '+00:00'))


def calculate_cycle_time_hours(created_at, merged_at):
    """Calculate cycle time in hours."""
    if not created_at or not merged_at:
        return None
    created = parse_iso_date(created_at)
    merged = parse_iso_date(merged_at)
    if created and merged:
        delta = merged - created
        return delta.total_seconds() / 3600
    return None


def collect_pr_data(repos, start_date, end_date, scope, branch, headers, user_cache):
    """Collect all PR data from specified repos."""
    all_prs = []
    pr_merge_shas = set()
    
    for repo in repos:
        print(f"\nProcessing repo: {repo}")
        
        # Search for PRs
        prs = search_prs(repo, start_date, end_date, scope, branch, headers)
        
        # Get detailed info for each PR
        for i, pr in enumerate(prs, 1):
            pr_number = pr["number"]
            
            if i % 10 == 0:
                print(f"    Fetching PR details: {i}/{len(prs)}")
            
            details = get_pr_details(repo, pr_number, headers)
            
            # Extract merge commit SHA
            merge_commit_sha = details.get("merge_commit_sha")
            if merge_commit_sha:
                pr_merge_shas.add(merge_commit_sha)
            
            # Extract data
            pr_data = {
                "repo": repo,
                "number": pr_number,
                "login": details.get("user", {}).get("login", "unknown"),
                "created_at": details.get("created_at"),
                "merged_at": details.get("merged_at"),
                "additions": details.get("additions", 0),
                "deletions": details.get("deletions", 0),
                "state": details.get("state"),
                "merge_commit_sha": merge_commit_sha,
            }
            
            all_prs.append(pr_data)
            time.sleep(0.2)  # Be nice to the API
    
    return all_prs, pr_merge_shas


def collect_direct_commit_data(repos, start_date, end_date, branch, headers, pr_merge_shas):
    """Collect data for direct commits (non-PR commits) to the branch."""
    direct_commits_by_author = defaultdict(lambda: {
        "commits": 0,
        "loc_added": 0,
        "loc_deleted": 0,
    })
    
    for repo in repos:
        print(f"\nProcessing direct commits for repo: {repo}")
        
        # Get all commits on the branch
        commits = get_commits_for_branch(repo, branch, start_date, end_date, headers)
        
        print(f"  Analyzing {len(commits)} commits...")
        
        # Filter out PR merge commits and collect stats
        direct_commit_count = 0
        for i, commit in enumerate(commits, 1):
            if i % 20 == 0:
                print(f"    Processing commit {i}/{len(commits)}")
            
            # Skip if this is a PR merge commit
            if is_pr_merge_commit(commit, pr_merge_shas):
                continue
            
            # Get commit details for stats
            sha = commit["sha"]
            details = get_commit_details(repo, sha, headers)
            
            # Get author login
            author_info = commit.get("author") or {}
            author_login = author_info.get("login", "unknown")
            
            # Some commits might not have a GitHub user (e.g., imported commits)
            if not author_login or author_login == "unknown":
                # Try to get from commit details
                commit_author = commit.get("commit", {}).get("author", {})
                # Skip if we can't identify the author
                if not author_login or author_login == "unknown":
                    continue
            
            # Get stats
            stats = details.get("stats", {})
            additions = stats.get("additions", 0)
            deletions = stats.get("deletions", 0)
            
            # Record the direct commit
            direct_commits_by_author[author_login]["commits"] += 1
            direct_commits_by_author[author_login]["loc_added"] += additions
            direct_commits_by_author[author_login]["loc_deleted"] += deletions
            direct_commit_count += 1
            
            time.sleep(0.3)  # Be nice to the API
        
        print(f"  ✓ Found {direct_commit_count} direct commits (non-PR)")
    
    return direct_commits_by_author


def calculate_metrics(all_prs, direct_commits_data, start_date, end_date, user_cache, headers):
    """Calculate per-developer metrics."""
    dev_data = defaultdict(lambda: {
        "prs_opened": 0,
        "prs_merged": 0,
        "cycle_times": [],
        "loc_added": 0,
        "loc_deleted": 0,
        "loc_modified": 0,
        "pr_sizes": [],
        "direct_commits": 0,
        "direct_loc_added": 0,
        "direct_loc_deleted": 0,
    })
    
    # Convert dates to datetime for comparison
    start_dt = datetime.combine(start_date, datetime.min.time()).replace(tzinfo=timezone.utc)
    end_dt = datetime.combine(end_date, datetime.max.time()).replace(tzinfo=timezone.utc)
    
    # Process PR data
    for pr in all_prs:
        login = pr["login"]
        additions = pr["additions"]
        deletions = pr["deletions"]
        created_at = pr["created_at"]
        merged_at = pr["merged_at"]
        
        # PRs opened (in scope)
        dev_data[login]["prs_opened"] += 1
        
        # PRs merged (check if merged_at is in window)
        if merged_at:
            merged_dt = parse_iso_date(merged_at)
            if merged_dt and start_dt <= merged_dt <= end_dt:
                dev_data[login]["prs_merged"] += 1
                
                # Cycle time
                cycle_time = calculate_cycle_time_hours(created_at, merged_at)
                if cycle_time is not None:
                    dev_data[login]["cycle_times"].append(cycle_time)
        
        # LOC metrics (from PRs)
        dev_data[login]["loc_added"] += additions
        dev_data[login]["loc_deleted"] += deletions
        dev_data[login]["loc_modified"] += min(additions, deletions)
        
        # PR size (churn)
        churn = additions + deletions
        dev_data[login]["pr_sizes"].append(churn)
    
    # Process direct commit data
    for login, data in direct_commits_data.items():
        dev_data[login]["direct_commits"] = data["commits"]
        dev_data[login]["direct_loc_added"] = data["loc_added"]
        dev_data[login]["direct_loc_deleted"] = data["loc_deleted"]
    
    # Calculate final metrics
    results = []
    for login, data in dev_data.items():
        # Get developer name
        dev_name = get_user_name(login, headers, user_cache)
        
        # Calculate averages
        avg_pr_size = sum(data["pr_sizes"]) / len(data["pr_sizes"]) if data["pr_sizes"] else 0
        
        # Calculate median cycle time
        cycle_times = sorted(data["cycle_times"])
        if cycle_times:
            n = len(cycle_times)
            if n % 2 == 0:
                median_cycle_time = (cycle_times[n//2 - 1] + cycle_times[n//2]) / 2
            else:
                median_cycle_time = cycle_times[n//2]
        else:
            median_cycle_time = 0
        
        results.append({
            "developer_login": login,
            "developer_name": dev_name,
            "prs_opened": data["prs_opened"],
            "prs_merged": data["prs_merged"],
            "avg_pr_size_churn": round(avg_pr_size, 2),
            "median_cycle_time_hours": round(median_cycle_time, 2),
            "loc_added": data["loc_added"],
            "loc_deleted": data["loc_deleted"],
            "loc_modified_approx": data["loc_modified"],
            "direct_commits": data["direct_commits"],
            "direct_loc_added": data["direct_loc_added"],
            "direct_loc_deleted": data["direct_loc_deleted"],
        })
    
    # Sort by prs_merged desc, then loc_added desc
    results.sort(key=lambda x: (-x["prs_merged"], -x["loc_added"]))
    
    return results


def create_excel_report(results, repos, start_date, end_date, scope, branch, output_path):
    """Create Excel report with metrics."""
    # Developer metrics sheet
    df_metrics = pd.DataFrame(results)
    
    # Metadata sheet
    metadata = {
        "Metric": ["Repositories", "Start Date", "End Date", "Scope", "Target Branch", "Generated At"],
        "Value": [
            ", ".join(repos),
            start_date.strftime("%Y-%m-%d"),
            end_date.strftime("%Y-%m-%d"),
            scope,
            branch,
            datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")
        ]
    }
    df_metadata = pd.DataFrame(metadata)
    
    # Write to Excel
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df_metrics.to_excel(writer, sheet_name="Developer Metrics", index=False)
        df_metadata.to_excel(writer, sheet_name="Metadata", index=False)
    
    print(f"\n✓ Report written to: {output_path}")


def main():
    """Main execution function."""
    args = parse_args()
    
    # Get token
    token = args.token or os.environ.get("GITHUB_TOKEN")
    if not token:
        print("Warning: No GitHub token provided. Rate limits will be very restrictive.")
        print("Provide token via --token or GITHUB_TOKEN environment variable.")
    
    # Parse repos
    repos = [r.strip() for r in args.repos.split(",")]
    
    # Parse dates
    start_date = datetime.strptime(args.start, "%Y-%m-%d").date()
    end_date = datetime.strptime(args.end, "%Y-%m-%d").date()
    
    print(f"GitHub PR Metrics Report")
    print(f"========================")
    print(f"Repos: {', '.join(repos)}")
    print(f"Period: {start_date} to {end_date}")
    print(f"Scope: {args.scope}")
    print(f"Branch: {args.branch}")
    print(f"Output: {args.out}")
    print()
    
    # Prepare API headers
    headers = get_headers(token)
    
    # User cache for names
    user_cache = {}
    
    # Collect PR data
    print("Collecting PR data...")
    all_prs, pr_merge_shas = collect_pr_data(repos, start_date, end_date, args.scope, args.branch, headers, user_cache)
    
    print(f"\n✓ Collected {len(all_prs)} PRs")
    
    # Collect direct commit data
    print("\nCollecting direct commit data (non-PR commits)...")
    direct_commits_data = collect_direct_commit_data(repos, start_date, end_date, args.branch, headers, pr_merge_shas)
    
    total_direct_commits = sum(data["commits"] for data in direct_commits_data.values())
    print(f"\n✓ Collected {total_direct_commits} direct commits")
    
    if not all_prs and not direct_commits_data:
        print("No PRs or direct commits found in the specified time window.")
        return
    
    # Calculate metrics
    print("\nCalculating metrics...")
    results = calculate_metrics(all_prs, direct_commits_data, start_date, end_date, user_cache, headers)
    
    # Create Excel report
    print("\nGenerating Excel report...")
    create_excel_report(results, repos, start_date, end_date, args.scope, args.branch, args.out)
    
    # Summary
    print(f"\nSummary:")
    print(f"  Total PRs processed: {len(all_prs)}")
    print(f"  Total direct commits: {total_direct_commits}")
    print(f"  Unique developers: {len(results)}")
    print(f"  Output file: {args.out}")


if __name__ == "__main__":
    main()
