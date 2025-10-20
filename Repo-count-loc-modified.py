import subprocess
from datetime import datetime
from dateutil.relativedelta import relativedelta

def added_loc_by_month(repo_path=".", branch="HEAD", start_date=None, end_date=None):
    if not start_date or not end_date:
        raise ValueError("Both start_date and end_date must be provided in 'YYYY-MM-DD' format.")

    start_date = datetime.strptime(start_date, "%Y-%m-%d")
    end_date = datetime.strptime(end_date, "%Y-%m-%d")

    if start_date > end_date:
        raise ValueError("start_date must be earlier than end_date.")

    results = {}
    current_start = start_date

    while current_start < end_date:
        current_end = (current_start + relativedelta(months=1)).replace(day=1)
        if current_end > end_date:
            current_end = end_date

        cmd = [
            "git", "log", branch,
            f"--since={current_start.strftime('%Y-%m-%d')}",
            f"--until={current_end.strftime('%Y-%m-%d')}",
            "--pretty=tformat:", "--numstat"
        ]
        out = subprocess.run(cmd, cwd=repo_path, check=True, capture_output=True, text=True).stdout
        total = 0
        for line in out.splitlines():
            parts = line.split("\t")
            if len(parts) >= 3:
                added = parts[0]
                deleted = parts[1]
                filename = parts[2]
                # skip binary files and empty lines
                if added == '-' or deleted == '-':
                    continue
                added = int(added)
                deleted = int(deleted)
                # skip lines where both are zero (no change)
                if added == 0 and deleted == 0:
                    continue
                # count total modified lines (added + deleted)
                total += added + deleted
        month_label = current_start.strftime("%B %Y")
        results[month_label] = total
        current_start = current_end

    # Check for incomplete month
    if (end_date - start_date).days % 30 != 0:
        results["Incomplete Month"] = "The range includes an incomplete month."

    return results

if __name__ == "__main__":
    repo_path = input("Enter the repository path: ")
    start_date = input("Enter the start date (YYYY-MM-DD): ")
    end_date = input("Enter the end date (YYYY-MM-DD): ")
    results = added_loc_by_month(repo_path, start_date=start_date, end_date=end_date)
    for month, loc in results.items():
        print(f"{month}: {loc}")

#python
