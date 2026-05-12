import win32com.client
import re
import os
import subprocess

BATCH_PATH = r"Y:\Utils\Open_CD_Script"
SUBJECT_FILTER = "Trigger Sanity Execution"

def get_life_cycle_value(body):
    match = re.search(r'Life_cycle_value\s*:\s*(r\d+)', body, re.IGNORECASE)
    return match.group(1).upper() if match else None

def run_batch_for_life_cycle(life_cycle_value):
    batch_file = f"start_CD_ENV_{life_cycle_value}.bat"
    batch_path = os.path.join(BATCH_PATH, batch_file)
    if os.path.exists(batch_path):
        print(f"Running: {batch_path}")
        subprocess.run(['cmd.exe', '/c', batch_path], check=True, cwd=BATCH_PATH)
    else:
        print(f"Batch file not found: {batch_path}")

def main():
    outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    inbox = outlook.GetDefaultFolder(5)
    messages = inbox.Items.Restrict(f"@SQL=\"urn:schemas:httpmail:subject\" LIKE '%{SUBJECT_FILTER}%' ")
    messages.Sort("ReceivedTime", True)
    if messages.Count > 0:
        latest_mail = messages[0]
        body = latest_mail.Body
        life_cycle_value = get_life_cycle_value(body)
        if life_cycle_value:
            run_batch_for_life_cycle(life_cycle_value)
        else:
            print("No life_cycle_value found in the latest mail.")
    else:
        print("No mail found with the specified subject.")

if __name__ == "__main__":
    main()
