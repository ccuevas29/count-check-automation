import os
import sys
import re
import glob
import win32com.client as win32

# ==========================================
# CONFIGURATION MANAGEMENT (Phased Approach)
# ==========================================
JOBS_CONFIG = {
    "JOB1": {
        "bat_path": r"...\ARMS\01.マスタ更新確認\runttl.bat",
        "working_dir": r"...\ARMS\01.マスタ更新確認",
        "log_folder": r"...\01.マスタ更新確認\log",
        "email_subject": "[Alert] Count check mismatch detected - JOB1",
        "validation_type": "pair-match"
    },
    # Phase 2 Placeholders (Will be activated later)
    # "JOB2": { ... },
    # "JOB3": { ... }
}

EMAIL_RECIPIENT = "takeshi.b.takahashi@jp.ricoh.com"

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
    
    # Regex to capture the table name from the query line
    table_regex = re.compile(r"from\s+([A-Za-z0-9_\.]+)", re.IGNORECASE)
    
    with open(log_path, 'r', encoding='utf-8', errors='ignore') as f:
        lines = f.readlines()
        
    for i, line in enumerate(lines):
        if "select count(*)" in line.lower() and "from" in line.lower():
            # 1. Extract table name
            match = table_regex.search(line)
            table_name = match.group(1) if match else "UNKNOWN_TABLE"
            
            # 2. Look ahead for the numeric count line (purely digits)
            count_value = None
            # Scan the next 5 lines for a purely numeric row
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
            
    # Pair up the results sequentially (1st vs 2nd, 3rd vs 4th...)
    mismatches = []
    for idx in range(0, len(extracted_data) - 1, 2):
        pair1 = extracted_data[idx]
        pair2 = extracted_data[idx + 1]
        
        if pair1["count"] != pair2["count"] or pair1["count"] is None:
            mismatches.append((pair1, pair2))
            
    return mismatches

def create_outlook_draft(job_name, log_path, mismatches, subject):
    """Opens a desktop Outlook draft window with the mismatch details."""
    try:
        outlook = win32.Dispatch('Outlook.Application')
        mail = outlook.CreateItem(0) # 0 = olMailItem
        mail.To = EMAIL_RECIPIENT
        mail.Subject = subject
        
        # Build a readable HTML body summarizing the mismatches
        body = f"<p><strong>Log File Path:</strong> {log_path}</p>"
        body += "<h3>Mismatches Found:</h3><table border='1' cellpadding='5' style='border-collapse: collapse;'>"
        body += "<tr><th>Block A (Table / Count)</th><th>Block B (Table / Count)</th></tr>"
        
        for p1, p2 in mismatches:
            body += f"<tr><td>{p1['table']} (<b>{p1['count']}</b>)</td><td>{p2['table']} (<b>{p2['count']}</b>)</td></tr>"
        body += "</table>"
        
        mail.HTMLBody = body
        mail.Display() # Opens draft for manual review instead of auto-sending
        print(f"[{job_name}] Outlook draft generated successfully.")
    except Exception as e:
        print(f"Error communicating with Outlook: {e}")

def main():
    # Ensure a Job argument was provided via command line (e.g. script.py JOB1)
    if len(sys.argv) < 2:
        print("Error: Missing target job argument. Example: script.py JOB1")
        sys.argv = [sys.argv[0], "JOB1"] # Fallback for local IDE testing
        
    target_job = sys.argv[1]
    if target_job not in JOBS_CONFIG:
        print(f"Error: Job '{target_job}' is not defined in the configuration.")
        return

    config = JOBS_CONFIG[target_job]
    print(f"Starting analysis for {target_job}...")

    # NOTE: Add your subprocess execution for run.bat here if you want Python to trigger it.
    # For Phase 1, Task Scheduler handles the schedule, but we assume the bat has run.
    
    try:
        # 1. Locate latest log
        newest_log = get_newest_log(config["log_folder"])
        print(f"Parsing newest log file: {newest_log}")
        
        # 2. Parse based on logic type
        if config["validation_type"] == "pair-match":
            mismatches = parse_pair_match_log(newest_log)
            
            # 3. Handle results
            if mismatches:
                print(f"Mismatches detected! Generating Outlook draft...")
                create_outlook_draft(target_job, newest_log, mismatches, config["email_subject"])
            else:
                print("Success: All counts match. No action taken.")
                
    except Exception as e:
        print(f"An execution error occurred: {e}")

if __name__ == "__main__":
    main()