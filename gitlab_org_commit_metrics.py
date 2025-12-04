#!/usr/bin/env python3
"""
GitLab Group Commit Metrics Script

Analyzes all commits across all projects in a GitLab group
and generates metrics for each developer.

Usage:
    python gitlab_org_commit_metrics.py --group mygroup --start 2025-01-01 --end 2025-12-31 --out report.xlsx
    python gitlab_org_commit_metrics.py --group mygroup --start 2024-01-01 --end 2024-12-31 --token YOUR_TOKEN --out metrics.xlsx

Environment:
    GITLAB_TOKEN: GitLab personal access token (alternative to --token)
    GITLAB_URL: GitLab instance URL (defaults to https://gitlab.com)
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
GITLAB_URL = os.environ.get("GITLAB_URL", "https://gitlab.com")
GITLAB_API_BASE = f"{GITLAB_URL}/api/v4"
PER_PAGE = 100
MAX_RETRIES = 3
RETRY_BACKOFF = 2


def parse_args():
    """Parse command line arguments."""
    parser = argparse.ArgumentParser(description="Generate GitLab group commit metrics report")
    parser.add_argument("--group", required=True, help="GitLab group name or ID")
    parser.add_argument("--start", required=True, help="Start date YYYY-MM-DD (inclusive, UTC)")
    parser.add_argument("--end", required=True, help="End date YYYY-MM-DD (inclusive, UTC)")
    parser.add_argument("--out", default="report.xlsx", help="Output Excel file path")
    parser.add_argument("--token", help="GitLab token (or use GITLAB_TOKEN env var)")
    return parser.parse_args()


def get_headers(token):
    """Build headers for GitLab API requests."""
    headers = {
        "User-Agent": "GitLab-Group-Commit-Metrics-Script"
    }
    if token:
        headers["PRIVATE-TOKEN"] = token
    return headers


def handle_rate_limit(response):
    """Handle rate limiting by sleeping until reset."""
    if response.status_code == 429:
        retry_after = response.headers.get("Retry-After", "60")
        try:
            sleep_duration = int(retry_after)
        except ValueError:
            sleep_duration = 60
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


def get_group_projects(group, headers):
    """Get all projects in a GitLab group."""
    print(f"Fetching projects for group: {group}")
    
    projects = []
    page = 1
    
    while True:
        url = f"{GITLAB_API_BASE}/groups/{group}/projects"
        params = {
            "per_page": PER_PAGE,
            "page": page,
            "archived": "false",
            "order_by": "last_activity_at",
            "sort": "desc",
            "include_subgroups": "true"
        }
        
        response = make_request(url, headers, params)
        data = response.json()
        
        if not data:
            break
        
        projects.extend(data)
        print(f"  Fetched page {page}: {len(data)} projects (total so far: {len(projects)})")
        
        if len(data) < PER_PAGE:
            break
        
        page += 1
        time.sleep(0.3)
    
    print(f"✓ Found {len(projects)} projects")
    return projects


def get_commits_for_project(project_id, start_date, end_date, headers):
    """Get all commits for a project within the date range."""
    # Convert dates to ISO format for GitLab API
    start_dt = datetime.combine(start_date, datetime.min.time()).replace(tzinfo=timezone.utc)
    end_dt = datetime.combine(end_date, datetime.max.time()).replace(tzinfo=timezone.utc)
    
    commits = []
    page = 1
    
    while True:
        url = f"{GITLAB_API_BASE}/projects/{project_id}/repository/commits"
        params = {
            "since": start_dt.isoformat(),
            "until": end_dt.isoformat(),
            "per_page": PER_PAGE,
            "page": page,
            "with_stats": "true"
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
            print(f"    Warning: Could not fetch commits from project {project_id}: {e}")
            break
    
    return commits


def parse_iso_date(date_str):
    """Parse ISO date string to datetime."""
    if not date_str:
        return None
    # Handle GitLab's ISO format
    if date_str.endswith('Z'):
        date_str = date_str[:-1] + '+00:00'
    return datetime.fromisoformat(date_str.replace('Z', '+00:00'))


def collect_commit_data(group, projects, start_date, end_date, headers, user_cache):
    """Collect commit data from all projects in the group."""
    commit_metrics_by_author = defaultdict(lambda: {
        "commits": 0,
        "loc_added": 0,
        "loc_deleted": 0,
        "projects_contributed": set(),
        "commit_shas": set(),
    })
    
    total_projects = len(projects)
    
    for proj_idx, project in enumerate(projects, 1):
        project_id = project["id"]
        project_name = project["name"]
        print(f"\n[{proj_idx}/{total_projects}] Processing project: {project_name}")
        
        # Get all commits for this project
        commits = get_commits_for_project(project_id, start_date, end_date, headers)
        print(f"  Found {len(commits)} commits")
        
        # Process each commit
        for i, commit in enumerate(commits, 1):
            if i % 50 == 0:
                print(f"    Processing commit {i}/{len(commits)}")
            
            sha = commit["id"]
            
            # Skip if we've already processed this commit
            if sha in [s for author_data in commit_metrics_by_author.values() 
                      for s in author_data["commit_shas"]]:
                continue
            
            # Get author info
            author_name = commit.get("author_name", "unknown")
            author_email = commit.get("author_email", "unknown")
            
            # Use email as unique identifier if name is not available
            author_login = author_name if author_name != "unknown" else author_email
            
            if not author_login or author_login == "unknown":
                continue
            
            # Get stats (GitLab includes stats in the commit response)
            stats = commit.get("stats", {})
            additions = stats.get("additions", 0)
            deletions = stats.get("deletions", 0)
            
            # Record the commit
            commit_metrics_by_author[author_login]["commits"] += 1
            commit_metrics_by_author[author_login]["loc_added"] += additions
            commit_metrics_by_author[author_login]["loc_deleted"] += deletions
            commit_metrics_by_author[author_login]["projects_contributed"].add(project_name)
            commit_metrics_by_author[author_login]["commit_shas"].add(sha)
            
            time.sleep(0.05)  # Be nice to the API
    
    return commit_metrics_by_author


def calculate_metrics(commit_metrics_by_author):
    """Calculate per-developer metrics."""
    results = []
    
    for login, data in commit_metrics_by_author.items():
        # Calculate net changes
        net_change = data["loc_added"] - data["loc_deleted"]
        
        results.append({
            "developer_login": login,
            "developer_name": login,
            "commits": data["commits"],
            "loc_added": data["loc_added"],
            "loc_deleted": data["loc_deleted"],
            "net_change": net_change,
            "avg_loc_per_commit": round(data["loc_added"] / data["commits"], 2) if data["commits"] > 0 else 0,
            "projects_contributed": len(data["projects_contributed"]),
            "projects_list": ", ".join(sorted(data["projects_contributed"])),
        })
    
    # Sort by commits desc, then loc_added desc
    results.sort(key=lambda x: (-x["commits"], -x["loc_added"]))
    
    return results


def create_excel_report(results, group, start_date, end_date, output_path):
    """Create Excel report with metrics."""
    # Developer metrics sheet
    df_metrics = pd.DataFrame(results)
    
    # Summary sheet
    summary = {
        "Metric": [
            "Group",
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
            group,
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
    token = args.token or os.environ.get("GITLAB_TOKEN")
    if not token:
        print("Warning: No GitLab token provided. Rate limits will be very restrictive.")
        print("Provide token via --token or GITLAB_TOKEN environment variable.")
    
    # Parse dates
    start_date = datetime.strptime(args.start, "%Y-%m-%d").date()
    end_date = datetime.strptime(args.end, "%Y-%m-%d").date()
    
    print(f"GitLab Group Commit Metrics Report")
    print(f"===================================")
    print(f"GitLab URL: {GITLAB_URL}")
    print(f"Group: {args.group}")
    print(f"Period: {start_date} to {end_date}")
    print(f"Output: {args.out}")
    print()
    
    # Prepare API headers
    headers = get_headers(token)
    
    # User cache for names
    user_cache = {}
    
    # Get all projects in group
    try:
        projects = get_group_projects(args.group, headers)
    except Exception as e:
        print(f"Error: Could not fetch group {args.group}: {e}")
        return
    
    if not projects:
        print("No projects found in the group.")
        return
    
    # Collect commit data from all projects
    print(f"\nCollecting commit data from {len(projects)} projects...")
    print(f"Period: {start_date} to {end_date}")
    commit_metrics_by_author = collect_commit_data(args.group, projects, start_date, end_date, headers, user_cache)
    
    total_commits = sum(data["commits"] for data in commit_metrics_by_author.values())
    print(f"\n✓ Collected {total_commits} commits from {len(commit_metrics_by_author)} developers")
    
    if not commit_metrics_by_author:
        print("No commits found in the specified time window.")
        return
    
    # Calculate metrics
    print("\nCalculating metrics...")
    results = calculate_metrics(commit_metrics_by_author)
    
    # Create Excel report
    print("\nGenerating Excel report...")
    create_excel_report(results, args.group, start_date, end_date, args.out)
    
    # Summary
    print(f"\nSummary:")
    print(f"  Total commits processed: {total_commits}")
    print(f"  Unique developers: {len(results)}")
    print(f"  Output file: {args.out}")
    print()
    
    # Top 5 developers
    print("Top 5 developers by commits:")
    for i, dev in enumerate(results[:5], 1):
        print(f"  {i}. {dev['developer_name']}: {dev['commits']} commits, {dev['loc_added']} LOC added")


if __name__ == "__main__":
    main()
