#!/usr/bin/env python3
"""
GitHub Organization Commit Metrics Script

Analyzes all commits across all repositories in a GitHub organization
and generates metrics for each developer.

Usage:
    python github_org_commit_metrics.py --org myorg --start 2025-01-01 --end 2025-12-31 --out report.xlsx
    python github_org_commit_metrics.py --org microsoft --start 2024-01-01 --end 2024-12-31 --token YOUR_TOKEN --out metrics.xlsx

Environment:
    GITHUB_TOKEN: GitHub personal access token (alternative to --token)
"""

import argparse
import os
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
    parser = argparse.ArgumentParser(description="Generate GitHub organization commit metrics report")
    parser.add_argument("--org", required=True, help="GitHub organization name")
    parser.add_argument("--start", required=True, help="Start date YYYY-MM-DD (inclusive, UTC)")
    parser.add_argument("--end", required=True, help="End date YYYY-MM-DD (inclusive, UTC)")
    parser.add_argument("--out", default="report.xlsx", help="Output Excel file path")
    parser.add_argument("--token", help="GitHub token (or use GITHUB_TOKEN env var)")
    return parser.parse_args()


def get_headers(token):
    """Build headers for GitHub API requests."""
    headers = {
        "Accept": "application/vnd.github.v3+json",
        "User-Agent": "GitHub-Org-Commit-Metrics-Script"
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


def get_org_repos(org, headers):
    """Get all repositories in an organization."""
    print(f"Fetching repositories for organization: {org}")
    
    repos = []
    page = 1
    
    while True:
        url = f"{GITHUB_API_BASE}/orgs/{org}/repos"
        params = {
            "type": "all",
            "per_page": PER_PAGE,
            "page": page,
            "sort": "updated",
            "direction": "desc"
        }
        
        response = make_request(url, headers, params)
        data = response.json()
        
        if not data:
            break
        
        repos.extend(data)
        print(f"  Fetched page {page}: {len(data)} repos (total so far: {len(repos)})")
        
        if len(data) < PER_PAGE:
            break
        
        page += 1
        time.sleep(0.3)
    
    print(f"✓ Found {len(repos)} repositories")
    return repos


def get_commits_for_repo(org, repo_name, start_date, end_date, headers):
    """Get all commits for a repository within the date range."""
    # Convert dates to ISO format for GitHub API
    start_dt = datetime.combine(start_date, datetime.min.time()).replace(tzinfo=timezone.utc)
    end_dt = datetime.combine(end_date, datetime.max.time()).replace(tzinfo=timezone.utc)
    
    commits = []
    page = 1
    
    while True:
        url = f"{GITHUB_API_BASE}/repos/{org}/{repo_name}/commits"
        params = {
            "since": start_dt.isoformat(),
            "until": end_dt.isoformat(),
            "per_page": PER_PAGE,
            "page": page
        }
        
        try:
            response = make_request(url, headers, params)
            data = response.json()
            
            if not data:
                break
            
            commits.extend(data)
            
            if len(data) < PER_PAGE:
                break
            
            page += 1
            time.sleep(0.2)
            
        except Exception as e:
            # Skip repos that have issues (deleted, archived, etc.)
            print(f"    Warning: Could not fetch commits from {repo_name}: {e}")
            break
    
    return commits


def get_commit_details(org, repo_name, commit_sha, headers):
    """Get detailed commit information including stats."""
    url = f"{GITHUB_API_BASE}/repos/{org}/{repo_name}/commits/{commit_sha}"
    try:
        response = make_request(url, headers)
        return response.json()
    except Exception:
        return None


def parse_iso_date(date_str):
    """Parse ISO date string to datetime."""
    if not date_str:
        return None
    # Handle GitHub's ISO format
    if date_str.endswith('Z'):
        date_str = date_str[:-1] + '+00:00'
    return datetime.fromisoformat(date_str.replace('Z', '+00:00'))


def collect_commit_data(org, repos, start_date, end_date, headers, user_cache):
    """Collect commit data from all repos in the organization."""
    commit_metrics_by_author = defaultdict(lambda: {
        "commits": 0,
        "loc_added": 0,
        "loc_deleted": 0,
        "repos_contributed": set(),
        "commit_shas": set(),
    })
    
    total_repos = len(repos)
    
    for repo_idx, repo in enumerate(repos, 1):
        repo_name = repo["name"]
        print(f"\n[{repo_idx}/{total_repos}] Processing repository: {repo_name}")
        
        # Get all commits for this repo
        commits = get_commits_for_repo(org, repo_name, start_date, end_date, headers)
        print(f"  Found {len(commits)} commits")
        
        # Process each commit
        for i, commit in enumerate(commits, 1):
            if i % 50 == 0:
                print(f"    Processing commit {i}/{len(commits)}")
            
            sha = commit["sha"]
            
            # Skip if we've already processed this commit
            if sha in [s for author_data in commit_metrics_by_author.values() 
                      for s in author_data["commit_shas"]]:
                continue
            
            # Get author login
            author_info = commit.get("author")
            if not author_info:
                continue
            
            author_login = author_info.get("login")
            if not author_login:
                continue
            
            # Get detailed commit info for stats
            details = get_commit_details(org, repo_name, sha, headers)
            if not details:
                continue
            
            # Get stats
            stats = details.get("stats", {})
            additions = stats.get("additions", 0)
            deletions = stats.get("deletions", 0)
            
            # Record the commit
            commit_metrics_by_author[author_login]["commits"] += 1
            commit_metrics_by_author[author_login]["loc_added"] += additions
            commit_metrics_by_author[author_login]["loc_deleted"] += deletions
            commit_metrics_by_author[author_login]["repos_contributed"].add(repo_name)
            commit_metrics_by_author[author_login]["commit_shas"].add(sha)
            
            time.sleep(0.1)  # Be nice to the API
    
    return commit_metrics_by_author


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


def calculate_metrics(commit_metrics_by_author, headers, user_cache):
    """Calculate per-developer metrics."""
    results = []
    
    for login, data in commit_metrics_by_author.items():
        # Get developer name
        dev_name = get_user_name(login, headers, user_cache)
        
        # Calculate net changes
        net_change = data["loc_added"] - data["loc_deleted"]
        
        results.append({
            "developer_login": login,
            "developer_name": dev_name,
            "commits": data["commits"],
            "loc_added": data["loc_added"],
            "loc_deleted": data["loc_deleted"],
            "net_change": net_change,
            "avg_loc_per_commit": round(data["loc_added"] / data["commits"], 2) if data["commits"] > 0 else 0,
            "repos_contributed": len(data["repos_contributed"]),
            "repos_list": ", ".join(sorted(data["repos_contributed"])),
        })
    
    # Sort by commits desc, then loc_added desc
    results.sort(key=lambda x: (-x["commits"], -x["loc_added"]))
    
    return results


def create_excel_report(results, org, start_date, end_date, output_path):
    """Create Excel report with metrics."""
    # Developer metrics sheet
    df_metrics = pd.DataFrame(results)
    
    # Summary sheet
    summary = {
        "Metric": [
            "Organization",
            "Start Date",
            "End Date",
            "Generated At",
            "Total Developers",
            "Total Commits",
            "Total LOC Added",
            "Total LOC Deleted",
            "Total Net Change"
        ],
        "Value": [
            org,
            start_date.strftime("%Y-%m-%d"),
            end_date.strftime("%Y-%m-%d"),
            datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC"),
            len(results),
            df_metrics["commits"].sum(),
            df_metrics["loc_added"].sum(),
            df_metrics["loc_deleted"].sum(),
            df_metrics["net_change"].sum(),
        ]
    }
    df_summary = pd.DataFrame(summary)
    
    # Write to Excel
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df_summary.to_excel(writer, sheet_name="Summary", index=False)
        df_metrics.to_excel(writer, sheet_name="Developer Metrics", index=False)
    
    # Auto-adjust column widths
    try:
        from openpyxl.utils import get_column_letter
        
        workbook = openpyxl.load_workbook(output_path)
        
        for sheet_name in workbook.sheetnames:
            worksheet = workbook[sheet_name]
            for column in worksheet.columns:
                max_length = 0
                column_letter = get_column_letter(column[0].column)
                
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                
                adjusted_width = min(max_length + 2, 50)
                worksheet.column_dimensions[column_letter].width = adjusted_width
        
        workbook.save(output_path)
    except Exception:
        pass  # If column adjustment fails, just skip it
    
    print(f"\n✓ Report written to: {output_path}")


def main():
    """Main execution function."""
    args = parse_args()
    
    # Get token
    token = args.token or os.environ.get("GITHUB_TOKEN")
    if not token:
        print("Warning: No GitHub token provided. Rate limits will be very restrictive.")
        print("Provide token via --token or GITHUB_TOKEN environment variable.")
    
    # Parse dates
    start_date = datetime.strptime(args.start, "%Y-%m-%d").date()
    end_date = datetime.strptime(args.end, "%Y-%m-%d").date()
    
    print(f"GitHub Organization Commit Metrics Report")
    print(f"==========================================")
    print(f"Organization: {args.org}")
    print(f"Period: {start_date} to {end_date}")
    print(f"Output: {args.out}")
    print()
    
    # Prepare API headers
    headers = get_headers(token)
    
    # User cache for names
    user_cache = {}
    
    # Get all repos in organization
    try:
        repos = get_org_repos(args.org, headers)
    except Exception as e:
        print(f"Error: Could not fetch organization {args.org}: {e}")
        return
    
    if not repos:
        print("No repositories found in the organization.")
        return
    
    # Collect commit data from all repos
    print(f"\nCollecting commit data from {len(repos)} repositories...")
    print(f"Period: {start_date} to {end_date}")
    commit_metrics_by_author = collect_commit_data(args.org, repos, start_date, end_date, headers, user_cache)
    
    total_commits = sum(data["commits"] for data in commit_metrics_by_author.values())
    print(f"\n✓ Collected {total_commits} commits from {len(commit_metrics_by_author)} developers")
    
    if not commit_metrics_by_author:
        print("No commits found in the specified time window.")
        return
    
    # Calculate metrics
    print("\nCalculating metrics...")
    results = calculate_metrics(commit_metrics_by_author, headers, user_cache)
    
    # Create Excel report
    print("\nGenerating Excel report...")
    create_excel_report(results, args.org, start_date, end_date, args.out)
    
    # Summary
    print(f"\nSummary:")
    print(f"  Total commits processed: {total_commits}")
    print(f"  Unique developers: {len(results)}")
    print(f"  Output file: {args.out}")
    print()
    
    # Top 5 developers
    print("Top 5 developers by commits:")
    for i, dev in enumerate(results[:5], 1):
        print(f"  {i}. {dev['developer_name']} ({dev['developer_login']}): {dev['commits']} commits, {dev['loc_added']} LOC added")


if __name__ == "__main__":
    main()
