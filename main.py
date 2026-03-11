import win32com.client
import re
import pandas as pd
import datetime
import os
from tqdm import tqdm

# 1. Connect to Outlook
outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")

target_email = "intern-institutional@gentercap.com"
intern_inbox = None

for store in outlook.Stores:
    if target_email.lower() in store.DisplayName.lower():
        intern_inbox = store.GetRootFolder().Folders("Inbox")
        break

if not intern_inbox:
    print(f"Error: Could not find account {target_email}")
    exit()

# 2. Navigate to the GIPS Subfolder
try:
    gips_folder = intern_inbox.Folders("GIPS")
    print(f"Connected to folder: {gips_folder.Name} in {target_email}")
except Exception:
    print(f"Error: Could not find 'GIPS' subfolder.")
    exit()

# 3. Apply Date Filter (2025 and on)
start_date = datetime.datetime(2025, 1, 1)
outlook_date_str = start_date.strftime("%m/%d/%Y %H:%M %p")
filtered_items = gips_folder.Items.Restrict(f"[ReceivedTime] >= '{outlook_date_str}'")
filtered_items.Sort("[ReceivedTime]", True)

total_count = filtered_items.Count
data_list = []

# --- DEFINE TARGET DOMAINS ---
target_domains = [
    "@edwardjones.com", 
    "@schwab.com", 
    "@wellsfargo.com", 
    "@wellsfargoadvisors.com", 
    "@texascapital.com", 
    "@avantaxplanningpartners.com",
    "@truist.com",
    "@opco.com",
    "@raymondjames.com",
    "@lpl.com"
]

print(f"Parsing {total_count} emails from the GIPS folder...")

# 4. Loop and Extract
for message in tqdm(filtered_items, total=total_count, desc="Extracting Data"):
    try:
        received_at = message.ReceivedTime.strftime('%m/%d/%Y')
        forwarder = message.SenderName
        subject = message.Subject
        body = message.Body
        
        # --- Parse 'To' Line for Email ---
        lines = body.split('\n')
        to_line = ""
        for line in lines:
            if line.strip().startswith("To:"):
                to_line = line.strip()
                break 

        advisor_email = ""
        advisor_name = ""

        if to_line:
            email_pattern = r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}"
            email_match = re.search(email_pattern, to_line)
            
            if email_match:
                advisor_email = email_match.group(0).lower()
                
                # --- Formula-Based Name Logic ---
                # Check if the email belongs to one of our target firms
                if any(domain in advisor_email for domain in target_domains):
                    username = advisor_email.split('@')[0]
                    
                    # Replace underscores with dots to handle Texas Capital variants
                    clean_username = username.replace('_', '.')
                    
                    if '.' in clean_username:
                        parts = clean_username.split('.')
                        if len(parts) >= 2:
                            # Takes the first part and the very last part (ignoring middle initials)
                            first_name = parts[0].capitalize()
                            last_name = parts[-1].capitalize()
                            advisor_name = f"{first_name} {last_name}"
                        else:
                            advisor_name = clean_username.capitalize()
                    else:
                        advisor_name = clean_username.capitalize()
                else:
                    advisor_name = "" # Blank for other domains
            else:
                advisor_email = "Email Not Found"
        
        # --- Attachment Logic (No images, no extensions, new lines) ---
        clean_attachments = []
        for att in message.Attachments:
            raw_name = att.FileName
            file_name_only = os.path.splitext(raw_name)[0]
            if re.match(r'^image\d+$', file_name_only.lower()):
                continue
            clean_attachments.append(file_name_only)
        
        att_str = "\n".join(clean_attachments) if clean_attachments else "No Attachments"

        data_list.append({
            "Date of Distribution": received_at,
            "GIPS Report Version or File Name": att_str,
            "Prospect Name": advisor_name,
            "Prospect Email": advisor_email,
            "Method of Delivery": "Email",
            "Provided By": forwarder,
            "Subject (for lookup/reference)": subject,
            "Address (for mail shippings)": ""
        })

    except Exception:
        continue

# 5. Export to Excel
if data_list:
    df = pd.DataFrame(data_list)
    output_file = "GIPS_Intern_Report_2025-26.xlsx"    
    writer = pd.ExcelWriter(output_file, engine='xlsxwriter')
    df.to_excel(writer, index=False, sheet_name='Report')
    
    workbook = writer.book
    worksheet = writer.sheets['Report']    
    wrap_format = workbook.add_format({'text_wrap': True, 'valign': 'top', 'font_name': 'Aptos Narrow'})
    header_format = workbook.add_format({'bold': True, 'bg_color': '#CFE2F3', 'border': 1, 'font_name': 'Aptos Narrow'})
    worksheet.set_column('A:A', 18, wrap_format)    
    worksheet.set_column('B:B', 55, wrap_format)     
    worksheet.set_column('C:C', 25, wrap_format)    
    worksheet.set_column('D:D', 35, wrap_format)    
    worksheet.set_column('E:E', 18, wrap_format)    
    worksheet.set_column('F:F', 25, wrap_format)    
    worksheet.set_column('G:G', 30, wrap_format)
    for col_num, value in enumerate(df.columns.values):
        worksheet.write(0, col_num, value, header_format)

    writer.close()
    print(f"\nSuccess! Exported {len(data_list)} records to {output_file}")