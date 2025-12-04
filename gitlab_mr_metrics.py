#!/usr/bin/env python3
"""
GitLab MR Metrics Script

Usage:
    python gitlab_mr_metrics.py --repos group/project1,group/project2 --start 2025-11-01 --end 2025-11-30 --scope merged --branch main --out report.xlsx
    python gitlab_mr_metrics.py --repos mygroup/myproject --start 2025-01-01 --end 2025-01-31 --scope created --branch main --token YOUR_TOKEN --out report.xlsx

Environment:
    GITLAB_TOKEN: GitLab personal access token (alternative to --token)
    GITLAB_URL: GitLab instance URL (default: https://gitlab.com)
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
GITLAB_API_BASE = os.environ.get("GITLAB_URL", "https://gitlab.com")
PER_PAGE = 100
MAX_RETRIES = 3
RETRY_BACKOFF = 2


def parse_args():
    """Parse command line arguments."""
    parser = argparse.ArgumentParser(description="Generate GitLab MR metrics report")
    parser.add_argument("--repos", required=True, help="Comma-separated list of projects (group/project)")
    parser.add_argument("--start", required=True, help="Start date YYYY-MM-DD (inclusive, UTC)")
    parser.add_argument("--end", required=True, help="End date YYYY-MM-DD (inclusive, UTC)")
    parser.add_argument("--scope", required=True, choices=["created", "merged"], 
                        help="Scope: created (MRs created in window) or merged (MRs merged in window)")
    parser.add_argument("--branch", required=True, help="Target branch for MRs (e.g., main, master, develop)")
    parser.add_argument("--out", default="report.xlsx", help="Output Excel file path")
    parser.add_argument("--token", help="GitLab token (or use GITLAB_TOKEN env var)")
    return parser.parse_args()


def get_headers(token):
    """Build headers for GitLab API requests."""
    headers = {
        "Accept": "application/json",
    }
    if token:
        headers["PRIVATE-TOKEN"] = token
    return headers


def handle_rate_limit(response):
    """Handle rate limiting by sleeping until reset."""
    if response.status_code == 429 and "RateLimit-Reset" in response.headers:
        reset_time = int(response.headers["RateLimit-Reset"])
        sleep_duration = reset_time - int(time.time()) + 2
        if sleep_duration > 0:
            print(f"Rate limit hit. Sleeping for {sleep_duration} seconds...")
            time.sleep(sleep_duration)
        return True
    return False


def make_request(url, headers, params=None):
    """Make a GitLab API request with retry logic."""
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


def get_project_id(project_path, headers):
    """Get project ID from project path."""
    url = f"{GITLAB_API_BASE}/api/v4/projects"
    params = {
        "search": project_path.split("/")[-1],
        "per_page": 100
    }
    
    response = make_request(url, headers, params)
    data = response.json()
    
    for project in data:
        if project["path_with_namespace"] == project_path:
            return project["id"]
    
    raise Exception(f"Project {project_path} not found")


def search_mrs(project_id, start_date, end_date, scope, branch, headers):
    """Search for MRs using GitLab API."""
    # Format dates for GitLab API (YYYY-MM-DD)
    start_str = start_date.strftime("%Y-%m-%d")
    end_str = end_date.strftime("%Y-%m-%d")
    
    print(f"  Searching for MRs (scope: {scope}, branch: {branch}, dates: {start_str} to {end_str})")
    
    mrs = []
    page = 1
    
    while True:
        url = f"{GITLAB_API_BASE}/api/v4/projects/{project_id}/merge_requests"
        
        # Build params based on scope
        params = {
            "target_branch": branch,
            "per_page": PER_PAGE,
            "page": page,
            "order_by": "created_at",
            "sort": "asc"
        }
        
        if scope == "created":
            params["created_after"] = f"{start_str}T00:00:00Z"
            params["created_before"] = f"{end_str}T23:59:59Z"
        else:  # merged
            params["merged_after"] = f"{start_str}T00:00:00Z"
            params["merged_before"] = f"{end_str}T23:59:59Z"
            params["state"] = "merged"
        
        response = make_request(url, headers, params)
        data = response.json()
        
        if not data:
            break
        
        mrs.extend(data)
        print(f"    Fetched page {page}: {len(data)} MRs (total so far: {len(mrs)})")
        
        if len(data) < PER_PAGE:
            break
        
        page += 1
        time.sleep(0.5)  # Be nice to the API
    
    return mrs


def get_mr_changes(project_id, mr_iid, headers):
    """Get MR changes including additions/deletions."""
    url = f"{GITLAB_API_BASE}/api/v4/projects/{project_id}/merge_requests/{mr_iid}/changes"
    response = make_request(url, headers)
    return response.json()


def get_commits_for_branch(project_id, branch, start_date, end_date, headers):
    """Get all commits for a branch within the date range."""
    print(f"\n  Fetching commits from branch '{branch}'...")
    
    # Convert dates to ISO format for GitLab API
    start_dt = datetime.combine(start_date, datetime.min.time()).replace(tzinfo=timezone.utc)
    end_dt = datetime.combine(end_date, datetime.max.time()).replace(tzinfo=timezone.utc)
    
    commits = []
    page = 1
    
    while True:
        url = f"{GITLAB_API_BASE}/api/v4/projects/{project_id}/repository/commits"
        params = {
            "ref_name": branch,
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


def get_commit_diff(project_id, commit_sha, headers):
    """Get detailed commit diff information including stats."""
    url = f"{GITLAB_API_BASE}/api/v4/projects/{project_id}/repository/commits/{commit_sha}/diff"
    response = make_request(url, headers)
    return response.json()


def is_mr_merge_commit(commit, all_mr_merge_commits):
    """Check if a commit is an MR merge commit."""
    sha = commit.get("id")
    message = commit.get("message", "")
    
    # Check if this commit SHA is in our MR merge commits
    if sha in all_mr_merge_commits:
        return True
    
    # Also check for common MR merge commit patterns
    mr_patterns = [
        r"^Merge branch .+ into",
        r"Merge request !(\d+)",
        r"!(\d+)$"
    ]
    
    for pattern in mr_patterns:
        if re.search(pattern, message):
            return True
    
    return False


def get_user_info(username, headers, user_cache):
    """Get user info from GitLab API (cached)."""
    if username in user_cache:
        return user_cache[username]
    
    try:
        url = f"{GITLAB_API_BASE}/api/v4/users"
        params = {"username": username}
        response = make_request(url, headers, params)
        data = response.json()
        
        if data:
            user_data = data[0]
            name = user_data.get("name") or username
            user_cache[username] = name
            return name
    except Exception:
        pass
    
    user_cache[username] = username
    return username


def parse_iso_date(date_str):
    """Parse ISO date string to datetime."""
    if not date_str:
        return None
    # Handle GitLab's ISO format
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


def count_changes_in_diff(diff_list):
    """Count additions and deletions from diff list."""
    additions = 0
    deletions = 0
    
    for diff in diff_list:
        # Count lines in the diff
        if "diff" in diff:
            lines = diff["diff"].split("\n")
            for line in lines:
                if line.startswith("+") and not line.startswith("+++"):
                    additions += 1
                elif line.startswith("-") and not line.startswith("---"):
                    deletions += 1
    
    return additions, deletions


def collect_mr_data(projects, start_date, end_date, scope, branch, headers, user_cache):
    """Collect all MR data from specified projects."""
    all_mrs = []
    mr_merge_shas = set()
    
    for project_path in projects:
        print(f"\nProcessing project: {project_path}")
        
        # Get project ID
        project_id = get_project_id(project_path, headers)
        
        # Search for MRs
        mrs = search_mrs(project_id, start_date, end_date, scope, branch, headers)
        
        # Get detailed info for each MR
        for i, mr in enumerate(mrs, 1):
            mr_iid = mr["iid"]
            
            if i % 10 == 0:
                print(f"    Fetching MR details: {i}/{len(mrs)}")
            
            changes = get_mr_changes(project_id, mr_iid, headers)
            
            # Extract merge commit SHA
            merge_commit_sha = changes.get("merge_commit_sha")
            if merge_commit_sha:
                mr_merge_shas.add(merge_commit_sha)
            
            # Calculate additions/deletions from changes
            additions, deletions = count_changes_in_diff(changes.get("changes", []))
            
            # Extract data
            mr_data = {
                "project": project_path,
                "iid": mr_iid,
                "login": mr.get("author", {}).get("username", "unknown"),
                "created_at": mr.get("created_at"),
                "merged_at": mr.get("merged_at"),
                "additions": additions,
                "deletions": deletions,
                "state": mr.get("state"),
                "merge_commit_sha": merge_commit_sha,
            }
            
            all_mrs.append(mr_data)
            time.sleep(0.2)  # Be nice to the API
    
    return all_mrs, mr_merge_shas


def collect_direct_commit_data(projects, start_date, end_date, branch, headers, mr_merge_shas):
    """Collect data for direct commits (non-MR commits) to the branch."""
    direct_commits_by_author = defaultdict(lambda: {
        "commits": 0,
        "loc_added": 0,
        "loc_deleted": 0,
    })
    
    for project_path in projects:
        print(f"\nProcessing direct commits for project: {project_path}")
        
        # Get project ID
        project_id = get_project_id(project_path, headers)
        
        # Get all commits on the branch
        commits = get_commits_for_branch(project_id, branch, start_date, end_date, headers)
        
        print(f"  Analyzing {len(commits)} commits...")
        
        # Filter out MR merge commits and collect stats
        direct_commit_count = 0
        for i, commit in enumerate(commits, 1):
            if i % 20 == 0:
                print(f"    Processing commit {i}/{len(commits)}")
            
            # Skip if this is an MR merge commit
            if is_mr_merge_commit(commit, mr_merge_shas):
                continue
            
            # Get commit diff for stats
            sha = commit["id"]
            try:
                diff_list = get_commit_diff(project_id, sha, headers)
                additions, deletions = count_changes_in_diff(diff_list)
            except Exception:
                # If we can't get diff, skip this commit
                continue
            
            # Get author login
            author_info = commit.get("author_name", "unknown")
            author_email = commit.get("author_email", "")
            
            # Try to get username from committer info
            author_login = commit.get("committer_name")
            if not author_login:
                # Use email prefix as fallback
                author_login = author_email.split("@")[0] if author_email else "unknown"
            
            if not author_login or author_login == "unknown":
                continue
            
            # Record the direct commit
            direct_commits_by_author[author_login]["commits"] += 1
            direct_commits_by_author[author_login]["loc_added"] += additions
            direct_commits_by_author[author_login]["loc_deleted"] += deletions
            direct_commit_count += 1
            
            time.sleep(0.3)  # Be nice to the API
        
        print(f"  ✓ Found {direct_commit_count} direct commits (non-MR)")
    
    return direct_commits_by_author


def calculate_metrics(all_mrs, direct_commits_data, start_date, end_date, user_cache, headers):
    """Calculate per-developer metrics."""
    dev_data = defaultdict(lambda: {
        "mrs_opened": 0,
        "mrs_merged": 0,
        "cycle_times": [],
        "loc_added": 0,
        "loc_deleted": 0,
        "loc_modified": 0,
        "mr_sizes": [],
        "direct_commits": 0,
        "direct_loc_added": 0,
        "direct_loc_deleted": 0,
    })
    
    # Convert dates to datetime for comparison
    start_dt = datetime.combine(start_date, datetime.min.time()).replace(tzinfo=timezone.utc)
    end_dt = datetime.combine(end_date, datetime.max.time()).replace(tzinfo=timezone.utc)
    
    # Process MR data
    for mr in all_mrs:
        login = mr["login"]
        additions = mr["additions"]
        deletions = mr["deletions"]
        created_at = mr["created_at"]
        merged_at = mr["merged_at"]
        
        # MRs opened (in scope)
        dev_data[login]["mrs_opened"] += 1
        
        # MRs merged (check if merged_at is in window)
        if merged_at:
            merged_dt = parse_iso_date(merged_at)
            if merged_dt and start_dt <= merged_dt <= end_dt:
                dev_data[login]["mrs_merged"] += 1
                
                # Cycle time
                cycle_time = calculate_cycle_time_hours(created_at, merged_at)
                if cycle_time is not None:
                    dev_data[login]["cycle_times"].append(cycle_time)
        
        # LOC metrics (from MRs)
        dev_data[login]["loc_added"] += additions
        dev_data[login]["loc_deleted"] += deletions
        dev_data[login]["loc_modified"] += min(additions, deletions)
        
        # MR size (churn)
        churn = additions + deletions
        dev_data[login]["mr_sizes"].append(churn)
    
    # Process direct commit data
    for login, data in direct_commits_data.items():
        dev_data[login]["direct_commits"] = data["commits"]
        dev_data[login]["direct_loc_added"] = data["loc_added"]
        dev_data[login]["direct_loc_deleted"] = data["loc_deleted"]
    
    # Calculate final metrics
    results = []
    for login, data in dev_data.items():
        # Get developer name
        dev_name = get_user_info(login, headers, user_cache)
        
        # Calculate averages
        avg_mr_size = sum(data["mr_sizes"]) / len(data["mr_sizes"]) if data["mr_sizes"] else 0
        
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
            "mrs_opened": data["mrs_opened"],
            "mrs_merged": data["mrs_merged"],
            "avg_mr_size_churn": round(avg_mr_size, 2),
            "median_cycle_time_hours": round(median_cycle_time, 2),
            "loc_added": data["loc_added"],
            "loc_deleted": data["loc_deleted"],
            "loc_modified_approx": data["loc_modified"],
            "direct_commits": data["direct_commits"],
            "direct_loc_added": data["direct_loc_added"],
            "direct_loc_deleted": data["direct_loc_deleted"],
        })
    
    # Sort by mrs_merged desc, then loc_added desc
    results.sort(key=lambda x: (-x["mrs_merged"], -x["loc_added"]))
    
    return results


def create_excel_report(results, projects, start_date, end_date, scope, branch, output_path):
    """Create Excel report with metrics."""
    # Developer metrics sheet
    df_metrics = pd.DataFrame(results)
    
    # Metadata sheet
    metadata = {
        "Metric": ["Projects", "Start Date", "End Date", "Scope", "Target Branch", "Generated At"],
        "Value": [
            ", ".join(projects),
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
    token = args.token or os.environ.get("GITLAB_TOKEN")
    if not token:
        print("Warning: No GitLab token provided. Rate limits will be very restrictive.")
        print("Provide token via --token or GITLAB_TOKEN environment variable.")
    
    # Parse projects
    projects = [p.strip() for p in args.repos.split(",")]
    
    # Parse dates
    start_date = datetime.strptime(args.start, "%Y-%m-%d").date()
    end_date = datetime.strptime(args.end, "%Y-%m-%d").date()
    
    print(f"GitLab MR Metrics Report")
    print(f"========================")
    print(f"Projects: {', '.join(projects)}")
    print(f"Period: {start_date} to {end_date}")
    print(f"Scope: {args.scope}")
    print(f"Branch: {args.branch}")
    print(f"Output: {args.out}")
    print()
    
    # Prepare API headers
    headers = get_headers(token)
    
    # User cache for names
    user_cache = {}
    
    # Collect MR data
    print("Collecting MR data...")
    all_mrs, mr_merge_shas = collect_mr_data(projects, start_date, end_date, args.scope, args.branch, headers, user_cache)
    
    print(f"\n✓ Collected {len(all_mrs)} MRs")
    
    # Collect direct commit data
    print("\nCollecting direct commit data (non-MR commits)...")
    direct_commits_data = collect_direct_commit_data(projects, start_date, end_date, args.branch, headers, mr_merge_shas)
    
    total_direct_commits = sum(data["commits"] for data in direct_commits_data.values())
    print(f"\n✓ Collected {total_direct_commits} direct commits")
    
    if not all_mrs and not direct_commits_data:
        print("No MRs or direct commits found in the specified time window.")
        return
    
    # Calculate metrics
    print("\nCalculating metrics...")
    results = calculate_metrics(all_mrs, direct_commits_data, start_date, end_date, user_cache, headers)
    
    # Create Excel report
    print("\nGenerating Excel report...")
    create_excel_report(results, projects, start_date, end_date, args.scope, args.branch, args.out)
    
    # Summary
    print(f"\nSummary:")
    print(f"  Total MRs processed: {len(all_mrs)}")
    print(f"  Total direct commits: {total_direct_commits}")
    print(f"  Unique developers: {len(results)}")
    print(f"  Output file: {args.out}")


if __name__ == "__main__":
    main()
