import os
import sys
import re
import glob
import time
import subprocess
import tomllib
import win32com.client as win32
import win32gui
import win32con

# ==========================================
# AUTOMATIC LOG REDIRECTION
# ==========================================
log_directory = os.path.join(os.path.dirname(os.path.abspath(__file__)), "log")
os.makedirs(log_directory, exist_ok=True)
sys.stdout = open(os.path.join(log_directory, "execution.log"), "w", encoding="utf-8")
sys.stderr = sys.stdout

print(f"\n--- Execution Started: {time.strftime('%Y-%m-%d %H:%M:%S')} ---")

# ==========================================
# CONFIGURATION MANAGEMENT
# ==========================================
def load_config():
    config_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.toml")
    with open(config_path, "rb") as f:
        return tomllib.load(f)

_config = load_config()
JOBS_CONFIG = _config["jobs"]
EMAIL_RECIPIENT = _config["email"]["recipient"]

def launch_bat_nonblocking(bat_path, working_dir):
    creationflags = 0
    if sys.platform == "win32":
        creationflags = subprocess.CREATE_NO_WINDOW
    return subprocess.Popen(
        [bat_path], cwd=working_dir, shell=True,
        stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
        creationflags=creationflags
    )

def wait_for_new_log(log_folder, since_time, timeout_seconds=180, poll_interval=2):
    deadline = time.time() + timeout_seconds
    while time.time() < deadline:
        candidates = glob.glob(os.path.join(log_folder, "*.log"))
        fresh = [f for f in candidates if os.path.getmtime(f) >= since_time - 2]
        if fresh:
            return max(fresh, key=os.path.getmtime)
        time.sleep(poll_interval)
    raise TimeoutError(f"No new .log file appeared in {log_folder} within {timeout_seconds} seconds.")

def cleanup_bat_process(proc):
    try:
        proc.wait(timeout=5)
    except subprocess.TimeoutExpired:
        try:
            subprocess.call(["taskkill", "/PID", str(proc.pid), "/T", "/F"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        except Exception as e:
            print(f"Could not force-terminate bat process: {e}")

def close_notepad_window(log_path):
    target_filename = os.path.basename(log_path)
    def callback(hwnd, _):
        if win32gui.IsWindowVisible(hwnd):
            title = win32gui.GetWindowText(hwnd)
            if target_filename in title and "Notepad" in title:
                win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
        return True
    win32gui.EnumWindows(callback, None)

# ==========================================
# PARSER ENGINE
# ==========================================
def parse_pair_match_log(log_path, validation_targets):
    """Parses Oracle import logs, extracts dynamic basis maps across multiple matrices,
    and runs clean validations against the log basis records.
    """
    mismatches = []
    reason_msg = "Database is not reflected in real-time"

    try:
        with open(log_path, 'r', encoding='utf-8', errors='ignore') as f:
            raw_content = f.read()

        # Strip all ANSI styling strings and trailing console junk
        content = re.sub(r'\x1b\[[0-9;]*[a-zA-Z]', '', raw_content)
        content = re.sub(r'\[[0-9;]*[a-zA-Z]', '', content)

        # Scan for all distinct "論理レコードの合計" basis counts dynamically
        basis_map = {}
        basis_pattern = r'([A-Z0-9_]+)（[^）]+）\s*\n\s*読み込まれた論理レコードの合計:\s*(\d+)'
        basis_blocks = re.findall(basis_pattern, content, re.IGNORECASE)
        for tbl_name, total_val in basis_blocks:
            basis_map[tbl_name.upper()] = int(total_val)

        print(f"Extracted Dynamic Log Basis Matrix: {basis_map}")

        # Extract numeric results of SQL statements
        lines_list = [line.strip() for line in content.split('\n')]
        extracted_counts = {target["label"]: None for target in validation_targets}

        for idx, line in enumerate(lines_list):
            clean_check_line = line.replace("SQL>", "").strip().lower()

            for target in validation_targets:
                if all(kw.lower() in clean_check_line for kw in target["keywords"]):
                    for offset in range(1, 6):
                        if idx + offset < len(lines_list):
                            check_line = lines_list[idx + offset].split('(')[0]
                            check_line = re.sub(r'\s+', '', check_line)
                            if check_line.isdigit():
                                extracted_counts[target["label"]] = int(check_line)
                                break

        # Run target evaluations strictly against the basis map
        for target in validation_targets:
            label = target["label"]
            actual_value = extracted_counts[label]
            compare_type = target["compare_to"]

            if actual_value is None:
                mismatches.append({'table': label, 'expected': 'FOUND', 'actual': 'NOT FOUND', 'reason': 'Missing Log Section'})
                continue

            basis_key = compare_type.split("basis:")[1].upper()
            expected_val = basis_map.get(basis_key)

            if expected_val is None:
                mismatches.append({
                    'table': label,
                    'expected': f'Basis Log Total for {basis_key}',
                    'actual': f'{actual_value}',
                    'reason': 'Could not locate the basis target inside the log file header block.'
                })
            elif actual_value != expected_val:
                mismatches.append({
                    'table': label,
                    'expected': f"{expected_val}",
                    'actual': f"{actual_value}",
                    'reason': reason_msg
                })

    except Exception as e:
        print(f"Parser encountered an error reading pair-match log: {e}")

    return mismatches

def parse_sum_check_log(log_path):
    """Parses deletion offsets and compares master vs work rows for sum-check targets (JOB3)."""
    mismatches = []
    try:
        with open(log_path, 'r', encoding='utf-8', errors='ignore') as f:
            raw_content = f.read()

        content = re.sub(r'\x1b\[[0-9;]*[a-zA-Z]', '', raw_content)
        content = re.sub(r'\[[0-9;]*[a-zA-Z]', '', content)

        deletions = [int(x) for x in re.findall(r'(\d+)\s*行が削除されました', content)]
        
        basis_counts = {}
        basis_matches = re.findall(r'([A-Z0-9_]+)（[^）]+）\s*\n\s*読み込まれた論理レコードの合計:\s*(\d+)', content)
        for tbl, val in basis_matches:
            basis_counts[tbl.upper()] = int(val)

        db_counts = {}
        db_blocks = re.findall(r'([A-Z0-9_]+)\n\s*(\d+)', content)
        for tbl, val in db_blocks:
            db_counts[tbl.upper()] = int(val)

        for tbl_name, read_total in basis_counts.items():
            registered = db_counts.get(tbl_name)
            if registered is None:
                mismatches.append({"table": tbl_name, "read_total": read_total, "registered": "NOT FOUND", "reason": "Missing DB status row"})
                continue

            # Check production table directly against log basis minus deletions
            diff = read_total - registered
            if diff != 0 and diff not in deletions:
                mismatches.append({
                    "table": tbl_name,
                    "read_total": read_total,
                    "registered": registered,
                    "reason": f"read={read_total}, registered={registered}, difference={diff} not accounted for in deletion logs."
                })

            # Check work table directly against log basis (Work tables shouldn't have deletion impacts)
            work_name = f"{tbl_name}_WORK"
            if work_name in db_counts and db_counts[work_name] != read_total:
                mismatches.append({
                    "table": work_name,
                    "read_total": read_total,
                    "registered": db_counts[work_name],
                    "reason": f"Work table row count does not match log basis value ({read_total})."
                })

    except Exception as e:
        print(f"Parser encountered an error reading sum-check log: {e}")
    return mismatches

# ==========================================
# OUTLOOK DELIVERY SERVICES
# ==========================================
def create_outlook_draft_pair_match(job_name, log_path, mismatches, subject):
    try:
        outlook = win32.Dispatch('Outlook.Application')
        mail = outlook.CreateItem(0)
        mail.To = EMAIL_RECIPIENT
        mail.Subject = subject

        font_style = "font-family: 'Segoe UI', Arial, sans-serif; font-size: 14px; color: #333333;"
        body = f"<p style='{font_style}'>高橋さん</p><p style='{font_style}'>お疲れ様です。</p>"
        body += f"<p style='{font_style}'><strong>Log File Path:</strong> {log_path}</p>"
        body += f"<h3 style=\"font-family: 'Segoe UI', Arial, sans-serif; color: #333333; margin-top: 20px;\">Mismatches Found against Basis:</h3>"
        
        body += "<table width='800' border='0' cellspacing='0' cellpadding='6' style='font-family: \"Segoe UI\", Arial, sans-serif; font-size: 14px; color: #333333;'>"
        body += (
            "<tr style='border-bottom: 2px solid #d0d0d0;'>\n"
            "<th width='380' align='left' style='padding-bottom: 10px; font-weight: bold; color: #555555; border-bottom: 2px solid #d0d0d0;'>Target Validation Step</th>\n"
            "<th width='100' align='left' style='padding-bottom: 10px; font-weight: bold; color: #555555; border-bottom: 2px solid #d0d0d0;'>Expected Value</th>\n"
            "<th width='100' align='left' style='padding-bottom: 10px; font-weight: bold; color: #555555; border-bottom: 2px solid #d0d0d0;'>Actual Value</th>\n"
            "<th width='220' align='left' style='padding-bottom: 10px; font-weight: bold; color: #555555; border-bottom: 2px solid #d0d0d0;'>Reason</th>\n"
            "</tr>"
        )
        for item in mismatches:
            body += (
                "<tr style='border-bottom: 1px solid #e8e8e8;'>\n"
                f"<td width='380' align='left' style='padding: 10px 0; border-bottom: 1px solid #e8e8e8;'>{item['table']}</td>\n"
                f"<td width='100' align='left' style='padding: 10px 0; border-bottom: 1px solid #e8e8e8;'><b>{item['expected']}</b></td>\n"
                f"<td width='100' align='left' style='padding: 10px 0; border-bottom: 1px solid #e8e8e8; color: #cc0000;'><b>{item['actual']}</b></td>\n"
                f"<td width='220' align='left' style='padding: 10px 0; border-bottom: 1px solid #e8e8e8; color: #666666;'>{item['reason']}</td>\n"
                "</tr>"
            )
        body += "</table>"
        mail.HTMLBody = body
        mail.Display()
    except Exception as e:
        print(f"Error communicating with Outlook: {e}")

def create_outlook_draft_sum_check(job_name, log_path, mismatches, subject):
    try:
        outlook = win32.Dispatch('Outlook.Application')
        mail = outlook.CreateItem(0)
        mail.To = EMAIL_RECIPIENT
        mail.Subject = subject

        font_style = "font-family: 'Segoe UI', Arial, sans-serif; font-size: 14px; color: #333333;"
        body = f"<p style='{font_style}'>高橋さん</p><p style='{font_style}'>お疲れ様 es。</p>"
        body += f"<p style='{font_style}'><strong>Log File Path:</strong> {log_path}</p>"
        body += f"<h3 style=\"font-family: 'Segoe UI', Arial, sans-serif; color: #333333; margin-top: 20px;\">Mismatches Found (Reconciliation Variance):</h3>"
        
        body += "<table width='800' border='0' cellspacing='0' cellpadding='6' style='font-family: \"Segoe UI\", Arial, sans-serif; font-size: 14px; color: #333333;'>"
        body += (
            "<tr style='border-bottom: 2px solid #d0d0d0;'>\n"
            "<th width='300' align='left' style='padding-bottom: 10px; font-weight: bold; color: #555555; border-bottom: 2px solid #d0d0d0;'>Target Master Table</th>\n"
            "<th width='120' align='left' style='padding-bottom: 10px; font-weight: bold; color: #555555; border-bottom: 2px solid #d0d0d0;'>Read Total</th>\n"
            "<th width='120' align='left' style='padding-bottom: 10px; font-weight: bold; color: #555555; border-bottom: 2px solid #d0d0d0;'>Registered</th>\n"
            "<th width='260' align='left' style='padding-bottom: 10px; font-weight: bold; color: #555555; border-bottom: 2px solid #d0d0d0;'>Variance Root Cause</th>\n"
            "</tr>"
        )
        for item in mismatches:
            body += (
                "<tr style='border-bottom: 1px solid #e8e8e8;'>\n"
                f"<td width='300' align='left' style='padding: 10px 0; border-bottom: 1px solid #e8e8e8;'>{item['table']}</td>\n"
                f"<td width='120' align='left' style='padding: 10px 0; border-bottom: 1px solid #e8e8e8;'>{item['read_total']}</td>\n"
                f"<td width='120' align='left' style='padding: 10px 0; border-bottom: 1px solid #e8e8e8; color: #cc0000;'><b>{item['registered']}</b></td>\n"
                f"<td width='260' align='left' style='padding: 10px 0; border-bottom: 1px solid #e8e8e8; color: #666666;'>{item['reason']}</td>\n"
                "</tr>"
            )
        body += "</table>"
        mail.HTMLBody = body
        mail.Display()
    except Exception as e:
        print(f"Error communicating with Outlook: {e}")

# ==========================================
# MAIN OPERATIONAL RUNTIME (PRODUCTION MODE)
# ==========================================
def main():
    if len(sys.argv) < 2:
        print("Error: Missing target job argument. Example: script.py JOB1")
        return

    target_job = sys.argv[1]
    if target_job not in JOBS_CONFIG:
        print(f"Error: Job '{target_job}' is not defined in the configuration.")
        return

    config = JOBS_CONFIG[target_job]
    
    # Live production automation flow sequence
    print(f"Initializing process tracker context for: {target_job}")
    start_time = time.time()
    
    # 1. Automatically launch the live batch script process
    proc = launch_bat_nonblocking(config["bat_path"], config["working_dir"])
    
    try:
        # 2. Automatically wait for the database execution tool to generate a new log file
        newest_log = wait_for_new_log(config["log_folder"], start_time)
        
        # ----------------------------------
        # MODE 1: PAIR-MATCH VALIDATION ROUTINE [JOB1 / JOB2]
        # ----------------------------------
        if config["validation_type"] == "pair-match":
            if target_job == "JOB1":
                targets = [
                    {"label": "DEVICE_MST_WORK Count", "keywords": ["device_mst_work", "count(*)"], "compare_to": "basis:DEVICE_MST"},
                    {"label": "DEVICE_MST Count", "keywords": ["device_mst;", "count(*)"], "compare_to": "basis:DEVICE_MST"},
                    {"label": "DEVICE_MODEL_MST_WORK Count", "keywords": ["device_model_mst_work", "count(*)"], "compare_to": "basis:DEVICE_MODEL_MST"},
                    {"label": "DEVICE_MODEL_MST Count", "keywords": ["device_model_mst;", "count(*)"], "compare_to": "basis:DEVICE_MODEL_MST"},
                    {"label": "SITE_MST_WORK Count", "keywords": ["site_mst_work", "count(*)"], "compare_to": "basis:SITE_MST"},
                    {"label": "SITE_MST Count", "keywords": ["site_mst;", "count(*)"], "compare_to": "basis:SITE_MST"},
                ]
            else:  # JOB2 Layout Setup
                targets = [
                    {"label": "REGULAR_INFO_PPC_MST_WORK Count", "keywords": ["regular_info_ppc_mst_work", "count(*)"], "compare_to": "basis:REGULAR_INFO_PPC_MST"},
                    {"label": "REGULAR_INFO_PPC_MST Center Null Count", "keywords": ["regular_info_ppc_mst", "center_id is null", "count(*)"], "compare_to": "basis:REGULAR_INFO_PPC_MST"},
                    {"label": "PPC_MODELNAME_MST_WORK Count", "keywords": ["ppc_modelname_mst_work", "count(*)"], "compare_to": "basis:PPC_MODELNAME_MST"},
                    {"label": "PPC_MODELNAME_MST Count", "keywords": ["ppc_modelname_mst;", "count(*)"], "compare_to": "basis:PPC_MODELNAME_MST"},
                    {"label": "SITE_MST_WORK Count", "keywords": ["site_mst_work", "count(*)"], "compare_to": "basis:SITE_MST"},
                    {"label": "SITE_MST Count (-1)", "keywords": ["site_mst", "count(*)-1"], "compare_to": "basis:SITE_MST"},
                ]

            mismatches = parse_pair_match_log(newest_log, targets)
            if mismatches:
                print(f"Mismatches isolated in {target_job}. Creating Outlook notification.")
                create_outlook_draft_pair_match(target_job, newest_log, mismatches, config["email_subject"])
            else:
                print(f"All pair-match criteria for {target_job} resolved successfully. System clean.")

        # ----------------------------------
        # MODE 2: SUM-CHECK VALIDATION ROUTINE [JOB3]
        # ----------------------------------
        elif config["validation_type"] == "sum-check":
            mismatches = parse_sum_check_log(newest_log)
            if mismatches:
                print(f"Variance isolated in {target_job}. Creating Outlook notification.")
                create_outlook_draft_sum_check(target_job, newest_log, mismatches, config["email_subject"])
            else:
                print(f"All sum-check reconciliation fields for {target_job} verified successfully. System clean.")

        # 3. Clean up environments and target interface layers automatically
        if proc is not None:
            close_notepad_window(newest_log)
            cleanup_bat_process(proc)
            
        print("--- Run Completed Successfully ---")

    except Exception as e:
        print(f"An execution error occurred: {e}")
        if proc is not None:
            cleanup_bat_process(proc)

if __name__ == "__main__":
    main()

# ==========================================
# MAIN OPERATIONAL RUNTIME (TESTING VERSION)
# ==========================================
# def main():
#     # Force the user to provide both the Job ID and the Mock Log Path
#     if len(sys.argv) < 3:
#         print("Error: Missing arguments for testing mode.")
#         print("Usage:  python your_script.py <JOB_ID> <PATH_TO_MOCK_LOG>")
#         print("Example: python your_script.py JOB1 \"C:\\Test\\universal_test_mismatch.log\"")
#         return

#     target_job = sys.argv[1]
#     newest_log = sys.argv[2]

#     if target_job not in JOBS_CONFIG:
#         print(f"Error: Job '{target_job}' is not defined in the configuration.")
#         return

#     config = JOBS_CONFIG[target_job]
    
#     print(f"\n--- !!! STRICT TESTING MODE ACTIVATED !!! ---")
#     print(f"Target Job Profile: {target_job}")
#     print(f"Parsing Mock Log File: {newest_log}")
#     print(f"Bypassing all .bat execution hooks. (Safe Mode)\n")

#     # Set process tracker context to None so cleanups are bypassed
#     proc = None

#     try:
#         # ----------------------------------
#         # MODE 1: PAIR-MATCH VALIDATION ROUTINE [JOB1 / JOB2]
#         # ----------------------------------
#         if config["validation_type"] == "pair-match":
#             if target_job == "JOB1":
#                 targets = [
#                     {"label": "DEVICE_MST_WORK Count", "keywords": ["device_mst_work", "count(*)"], "compare_to": "basis:DEVICE_MST"},
#                     {"label": "DEVICE_MST Count", "keywords": ["device_mst;", "count(*)"], "compare_to": "basis:DEVICE_MST"},
#                     {"label": "DEVICE_MODEL_MST_WORK Count", "keywords": ["device_model_mst_work", "count(*)"], "compare_to": "basis:DEVICE_MODEL_MST"},
#                     {"label": "DEVICE_MODEL_MST Count", "keywords": ["device_model_mst;", "count(*)"], "compare_to": "basis:DEVICE_MODEL_MST"},
#                     {"label": "SITE_MST_WORK Count", "keywords": ["site_mst_work", "count(*)"], "compare_to": "basis:SITE_MST"},
#                     {"label": "SITE_MST Count", "keywords": ["site_mst;", "count(*)"], "compare_to": "basis:SITE_MST"},
#                 ]
#             else:  # JOB2 Layout Setup
#                 targets = [
#                     {"label": "REGULAR_INFO_PPC_MST_WORK Count", "keywords": ["regular_info_ppc_mst_work", "count(*)"], "compare_to": "basis:REGULAR_INFO_PPC_MST"},
#                     {"label": "REGULAR_INFO_PPC_MST Center Null Count", "keywords": ["regular_info_ppc_mst", "center_id is null", "count(*)"], "compare_to": "basis:REGULAR_INFO_PPC_MST"},
#                     {"label": "PPC_MODELNAME_MST_WORK Count", "keywords": ["ppc_modelname_mst_work", "count(*)"], "compare_to": "basis:PPC_MODELNAME_MST"},
#                     {"label": "PPC_MODELNAME_MST Count", "keywords": ["ppc_modelname_mst;", "count(*)"], "compare_to": "basis:PPC_MODELNAME_MST"},
#                     {"label": "SITE_MST_WORK Count", "keywords": ["site_mst_work", "count(*)"], "compare_to": "basis:SITE_MST"},
#                     {"label": "SITE_MST Count (-1)", "keywords": ["site_mst", "count(*)-1"], "compare_to": "basis:SITE_MST"},
#                 ]

#             mismatches = parse_pair_match_log(newest_log, targets)
#             if mismatches:
#                 print(f"-> Mismatches isolated in {target_job}. Generating Outlook draft popup...")
#                 create_outlook_draft_pair_match(target_job, newest_log, mismatches, config["email_subject"])
#             else:
#                 print(f"-> Verification successful! No mismatches found in {target_job} log layout.")

#         # ----------------------------------
#         # MODE 2: SUM-CHECK VALIDATION ROUTINE [JOB3]
#         # ----------------------------------
#         elif config["validation_type"] == "sum-check":
#             mismatches = parse_sum_check_log(newest_log)
#             if mismatches:
#                 print(f"-> Variance isolated in {target_job}. Generating Outlook draft popup...")
#                 create_outlook_draft_sum_check(target_job, newest_log, mismatches, config["email_subject"])
#             else:
#                 print(f"-> Verification successful! No sum-check variance found in {target_job} log layout.")
            
#         print("\n--- Test Run Completed Safely ---")

#     except Exception as e:
#         print(f"An execution error occurred during parsing: {e}")

# if __name__ == "__main__":
#     main()