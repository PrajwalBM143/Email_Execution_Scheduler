import re
import os
import time
import win32com.client
from datetime import datetime

# Configuration
SUBJECT_FILTER = "Trigger Sanity Execution"
ATTACHMENT_SAVE_PATH = r"Y:\\Utils\\CT\\Flash_Files"  # Save attachments here
FLASH_FILES_PATH_TXT = r"Y:\\Utils\\CT\\Flash_Files\\Flash_files_path.txt"  # Path to txt file
CHECK_INTERVAL_SECONDS = 60  # Check every 60 seconds

if not os.path.exists(ATTACHMENT_SAVE_PATH):
    os.makedirs(ATTACHMENT_SAVE_PATH)

def extract_build_from_body(body):
    match = re.search(r'Build[:=]\s*(\d+)', body)
    return match.group(1) if match else None

def save_attachments_and_print(mail):
    print(f"\n--- New Email ---")
    print(f"Subject: {mail.Subject}")
    print(f"Received: {mail.ReceivedTime}")
    print(f"Sender: {mail.SenderName}")
    print(f"Body:\n{mail.Body}")
    paths = []
    for attachment in mail.Attachments:
        att_path = os.path.join(ATTACHMENT_SAVE_PATH, attachment.FileName)
        attachment.SaveAsFile(att_path)
        print(f"Attachment saved: {att_path}")
        paths.append(att_path)
    # Overwrite the txt file with only the new batch of paths
    if paths:
        with open(FLASH_FILES_PATH_TXT, 'w') as f:
            for p in paths:
                f.write(p + '\n')

def ExecuteSingleSequence(ExecutionObj, Sequence_Name):
    SubBlockObj = ExecutionObj.SubBlocks.Item(Sequence_Name)
    ExecName = time.strftime("%Y-%m-%d %H-%M-%S", time.localtime())
    SubBlockObj.Execute("Result_%s" % ExecName, "COM API, Execute each sequence")
    print('%s is executed.' % SubBlockObj.Name)

def verify_and_flash(mail):
    # Read all file paths from the .txt file
    if not os.path.exists(FLASH_FILES_PATH_TXT):
        print("No flash files path txt found. Aborting AutomationDesk execution.")
        return
    with open(FLASH_FILES_PATH_TXT, 'r') as f:
        paths = [line.strip() for line in f if line.strip()]
    # Check if all files exist
    all_exist = all(os.path.exists(p) for p in paths)
    if not all_exist:
        print("Not all files exist. Aborting AutomationDesk execution.")
        return
    print("All files exist. Launching AutomationDesk and running Flashing_Seq...")
    build_value = extract_build_from_body(mail.Body)
    try:
        TAMObj = win32com.client.Dispatch("AutomationDesk.TAM")
        TAMObj.Visible = 1
        print("AutomationDesk is running")
        template_path = r"Y:\\HIL_Config\\Aud_Lib\\TestCaseTemplate\\"  # Change this path as needed
        zip_file_name = os.path.join(template_path, "MMA_Automation_Template.zip")
        if not os.path.exists(zip_file_name):
            print(f"Project zip file not found: {zip_file_name}")
            return
        ProjsObj = TAMObj.Projects
        ProjsObj.CloseAll()
        ProjObj = ProjsObj.Import(zip_file_name, 1)
        print(f'Project {ProjObj.Name} imported.')
        ProjObj.Synchronize()
        ExecuteSingleSequence(ProjObj, "Flashing_Seq")
    except Exception as e:
        print("Error running AutomationDesk:", e)

def monitor_outlook():
    outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    inbox = outlook.GetDefaultFolder(6)  # 6 = Inbox
    last_processed_id = None
    print("Monitoring Outlook inbox for the latest mail with subject: 'Trigger Sanity Execution'...")
    while True:
        messages = inbox.Items.Restrict(f"@SQL=\"urn:schemas:httpmail:subject\" LIKE '%{SUBJECT_FILTER}%' ")
        messages.Sort("ReceivedTime", True)
        if messages.Count > 0:
            latest_mail = messages[0]
            if latest_mail.EntryID != last_processed_id:
                save_attachments_and_print(latest_mail)
                verify_and_flash(latest_mail)
                last_processed_id = latest_mail.EntryID
        time.sleep(CHECK_INTERVAL_SECONDS)

if __name__ == "__main__":
    monitor_outlook()