import os
import sys
import re
import glob
import tomllib
import win32com.client as win32

# ==========================================
# CONFIGURATION MANAGEMENT (loaded from config.toml)
# ==========================================

def load_config():
    """Loads job settings and email recipient from config.toml, sitting next to this script."""
    config_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.toml")
    with open(config_path, "rb") as f:
        data = tomllib.load(f)
    return data

_config = load_config()
JOBS_CONFIG = _config["jobs"]
EMAIL_RECIPIENT = _config["email"]["recipient"]

def get_newest_log(log_folder):
    """Finds the newest .log file in the specified directory."""
    search_path = os.path.join(log_folder, "*.log")
    list_of_files = glob.glob(search_path)
    if not list_of_files:
        raise FileNotFoundError(f"No .log files found in: {log_folder}")
    return max(list_of_files, key=os.path.getctime)

def parse_pair_match_log(log_path):
    """
    Parses JOB1/JOB2 format: extracts table names and their sequential counts.
    Matches blocks by their appearance order.
    """
    extracted_data = []
    table_regex = re.compile(r"from\s+([A-Za-z0-9_\.]+)", re.IGNORECASE)

    with open(log_path, 'r', encoding='utf-8', errors='ignore') as f:
        lines = f.readlines()

    for i, line in enumerate(lines):
        if "select count(*)" in line.lower() and "from" in line.lower():
            match = table_regex.search(line)
            table_name = match.group(1) if match else "UNKNOWN_TABLE"

            count_value = None
            for j in range(1, 6):
                if i + j < len(lines):
                    next_line = lines[i + j].strip()
                    if next_line.isdigit():
                        count_value = int(next_line)
                        break

            extracted_data.append({
                "table": table_name,
                "count": count_value,
                "original_line": line.strip()
            })

    mismatches = []
    for idx in range(0, len(extracted_data) - 1, 2):
        pair1 = extracted_data[idx]
        pair2 = extracted_data[idx + 1]

        if pair1["count"] != pair2["count"] or pair1["count"] is None:
            mismatches.append((pair1, pair2))

    return mismatches


def parse_sum_check_log(log_path):
    """
    Parses JOB3 format: for each master table, checks that
    registered_count + deleted_count == read/imported total.

    Returns a list of mismatch dicts (empty list if everything reconciles).
    """
    with open(log_path, 'r', encoding='utf-8', errors='ignore') as f:
        lines = f.readlines()

    # --- 1. Read/imported totals per table ---
    read_totals = {}
    current_table = None
    table_heading_re = re.compile(r"○([A-Za-z0-9_]+)\.([A-Za-z0-9_]+)")

    for line in lines:
        m = table_heading_re.search(line)
        if m:
            current_table = m.group(2)
        if "読み込まれた論理レコードの合計" in line and current_table:
            nums = re.findall(r"\d+", line)
            if nums:
                read_totals[current_table] = int(nums[-1])

    # --- 2. Unlabeled delete-count lines ---
    delete_counts = []
    for line in lines:
        if "行が削除されました" in line:
            nums = re.findall(r"\d+", line)
            if nums:
                delete_counts.append(int(nums[0]))

    # --- 3. Registered counts (including _WORK variants) ---
    registered = {}
    start_idx = None
    for i, line in enumerate(lines):
        if "マスタDB登録件数" in line:
            start_idx = i
            break

    if start_idx is not None:
        i = start_idx + 1
        pending_table = None
        while i < len(lines):
            stripped = lines[i].strip()
            if stripped in ("TBL", "CNT") or (stripped and set(stripped) <= {"-"}) or stripped == "":
                i += 1
                continue
            if stripped.isdigit():
                if pending_table:
                    registered[pending_table] = int(stripped)
                    pending_table = None
            else:
                pending_table = stripped
            i += 1

    # --- 4. Compare: registered + deleted should equal read_total ---
    mismatches = []
    remaining_deletes = list(delete_counts)

    for table, read_total in read_totals.items():
        reg_count = registered.get(table)

        if reg_count is None:
            mismatches.append({
                "table": table,
                "read_total": read_total,
                "registered": None,
                "reason": f"No registered count found in the log for table '{table}'."
            })
            continue

        diff = read_total - reg_count

        if diff == 0:
            continue  # exact match, no delete needed

        if diff in remaining_deletes:
            remaining_deletes.remove(diff)
            continue  # accounted for by a deletion

        mismatches.append({
            "table": table,
            "read_total": read_total,
            "registered": reg_count,
            "reason": (
                f"read={read_total}, registered={reg_count}, difference={diff} "
                f"was not found among the delete counts in the log ({delete_counts})."
            )
        })

    return mismatches


def create_outlook_draft_pair_match(job_name, log_path, mismatches, subject):
    """Opens a desktop Outlook draft window with pair-match mismatch details."""
    try:
        outlook = win32.Dispatch('Outlook.Application')
        mail = outlook.CreateItem(0)
        mail.To = EMAIL_RECIPIENT
        mail.Subject = subject

        body = f"<p><strong>Log File Path:</strong> {log_path}</p>"
        body += "<h3>Mismatches Found:</h3><table border='1' cellpadding='5' style='border-collapse: collapse;'>"
        body += "<tr><th>Block A (Table / Count)</th><th>Block B (Table / Count)</th></tr>"

        for p1, p2 in mismatches:
            body += f"<tr><td>{p1['table']} (<b>{p1['count']}</b>)</td><td>{p2['table']} (<b>{p2['count']}</b>)</td></tr>"
        body += "</table>"

        mail.HTMLBody = body
        mail.Display()
        print(f"[{job_name}] Outlook draft generated successfully.")
    except Exception as e:
        print(f"Error communicating with Outlook: {e}")


def create_outlook_draft_sum_check(job_name, log_path, mismatches, subject):
    """Opens a desktop Outlook draft window with sum-check mismatch details."""
    try:
        outlook = win32.Dispatch('Outlook.Application')
        mail = outlook.CreateItem(0)
        mail.To = EMAIL_RECIPIENT
        mail.Subject = subject

        body = f"<p><strong>Log File Path:</strong> {log_path}</p>"
        body += "<h3>Mismatches Found:</h3><table border='1' cellpadding='5' style='border-collapse: collapse;'>"
        body += "<tr><th>Table</th><th>Read/Imported Total</th><th>Registered Count</th><th>Reason</th></tr>"

        for m in mismatches:
            body += (
                f"<tr><td>{m['table']}</td><td>{m['read_total']}</td>"
                f"<td>{m['registered']}</td><td>{m['reason']}</td></tr>"
            )
        body += "</table>"

        mail.HTMLBody = body
        mail.Display()
        print(f"[{job_name}] Outlook draft generated successfully.")
    except Exception as e:
        print(f"Error communicating with Outlook: {e}")


def main():
    if len(sys.argv) < 2:
        print("Error: Missing target job argument. Example: script.py JOB1")
        sys.argv = [sys.argv[0], "JOB1"]

    target_job = sys.argv[1]
    if target_job not in JOBS_CONFIG:
        print(f"Error: Job '{target_job}' is not defined in the configuration.")
        return

    config = JOBS_CONFIG[target_job]
    print(f"Starting analysis for {target_job}...")

    try:
        newest_log = get_newest_log(config["log_folder"])
        print(f"Parsing newest log file: {newest_log}")

        if config["validation_type"] == "pair-match":
            mismatches = parse_pair_match_log(newest_log)
            if mismatches:
                print("Mismatches detected! Generating Outlook draft...")
                create_outlook_draft_pair_match(target_job, newest_log, mismatches, config["email_subject"])
            else:
                print("Success: All counts match. No action taken.")

        elif config["validation_type"] == "sum-check":
            mismatches = parse_sum_check_log(newest_log)
            if mismatches:
                print("Mismatches detected! Generating Outlook draft...")
                create_outlook_draft_sum_check(target_job, newest_log, mismatches, config["email_subject"])
            else:
                print("Success: All tables reconcile (registered + deleted = read total). No action taken.")

        else:
            print(f"Error: Unknown validation_type '{config['validation_type']}' for job {target_job}.")

    except Exception as e:
        print(f"An execution error occurred: {e}")

if __name__ == "__main__":
    main()