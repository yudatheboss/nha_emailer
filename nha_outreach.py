import os
import sys
import pandas as pd
import smtplib
import getpass
from datetime import datetime
from email.mime.text import MIMEText
from tkinter import Tk, filedialog

# Ensure Excel support
try:
    import openpyxl
except ImportError:
    print("Error: 'openpyxl' is required for Excel support.\nPlease install it in your venv:\n    pip install openpyxl")
    sys.exit(1)

US_STATES = [
    "Alabama","Alaska","Arizona","Arkansas","California","Colorado","Connecticut",
    "Delaware","Florida","Georgia","Hawaii","Idaho","Illinois","Indiana","Iowa",
    "Kansas","Kentucky","Louisiana","Maine","Maryland","Massachusetts","Michigan",
    "Minnesota","Mississippi","Missouri","Montana","Nebraska","Nevada",
    "New Hampshire","New Jersey","New Mexico","New York","North Carolina",
    "North Dakota","Ohio","Oklahoma","Oregon","Pennsylvania","Rhode Island",
    "South Carolina","South Dakota","Tennessee","Texas","Utah","Vermont",
    "Virginia","Washington","West Virginia","Wisconsin","Wyoming"
]

def choose_file():
    root = Tk()
    root.withdraw()
    path = filedialog.askopenfilename(
        title="Select CSV or Excel file",
        filetypes=[("CSV files", "*.csv"), ("Excel files", "*.xls *.xlsx")]
    )
    root.destroy()
    return path

def load_data(path):
    ext = os.path.splitext(path)[1].lower()
    return pd.read_excel(path) if ext in ('.xls', '.xlsx') else pd.read_csv(path)

def get_sent_log(path='sent_emails_log.csv'):
    if os.path.exists(path):
        return set(pd.read_csv(path)['email'].tolist())
    with open(path, 'w') as f:
        f.write('email,timestamp\n')
    return set()

def append_to_log(email, path='sent_emails_log.csv'):
    ts = datetime.now().isoformat()
    with open(path, 'a') as f:
        f.write(f"{email},{ts}\n")

def main():
    # 1) Pick your data file
    data_path = choose_file()
    if not data_path:
        print("No file selected, exiting.")
        return

    # 2) Load into DataFrame
    try:
        df = load_data(data_path)
    except Exception as e:
        print(f"Failed to load data: {e}")
        return

    # 3) Show columns and let user pick by number
    cols = list(df.columns)
    print("\nAvailable columns:")
    for idx, col in enumerate(cols):
        print(f"  [{idx}] {col}")
    try:
        email_idx = int(input("\nEnter the index for the EMAIL column: "))
        first_idx = int(input("Enter the index for the FIRST-NAME column: "))
        lic_idx   = int(input("Enter the index for the LICENSE-DATE column: "))
        email_col   = cols[email_idx]
        first_col   = cols[first_idx]
        license_col = cols[lic_idx]
    except (ValueError, IndexError):
        print("Invalid selection, exiting.")
        return

    # 4) List all US states and pick by number
    print("\nAvailable states:")
    for idx, s in enumerate(US_STATES):
        print(f"  [{idx}] {s}")
    try:
        state_idx = int(input("\nEnter the index of the state to insert: "))
        state = US_STATES[state_idx]
    except (ValueError, IndexError):
        print("Invalid state selection, exiting.")
        return

    # 5) Outlook SMTP setup (Office 365)
    smtp_host = "smtp.office365.com"
    smtp_port = 587
    smtp_user = input("\nYour Outlook email address: ").strip()
    smtp_pass = getpass.getpass("Your Outlook password or app-specific password: ")

    # 6) Load sent-log to avoid duplicates
    sent_emails = get_sent_log()

    # 7) Send loop
    with smtplib.SMTP(smtp_host, smtp_port) as server:
        server.starttls()
        server.login(smtp_user, smtp_pass)

        for _, row in df.iterrows():
            email = row.get(email_col)
            if not email or pd.isna(email) or email in sent_emails:
                continue

            first = row.get(first_col)
            raw_date = row.get(license_col)

            # Format the license date or fallback
            if pd.notna(raw_date):
                try:
                    lic_date = pd.to_datetime(raw_date).strftime("%-m/%-d/%Y")
                except:
                    lic_date = str(raw_date)
            else:
                lic_date = "N/A"

            body = f"""{first},

We are working with an active buyer currently deploying close to $700M acquiring Nursing Facilities throughout {state}.

I saw that you are licensed as an Administrator (as of {lic_date}) and wanted to reach out directly. We have found that reaching out to experienced operators like yourself often leads to meaningful conversations.

We are looking for off-market opportunities and were wondering if you currently operate a facility that you would consider selling.

If it makes sense to connect, happy to set up a quick call.

Best regards,

Yehuda Lapidus
Investment Sales Director
Rosewood Realty Group
152 West 57th St – 5th Floor
New York, NY 10019
Mobile: (917)-319-3068
Ylapidus@Rosewoodrg.com
"""
            msg = MIMEText(body)
            msg["Subject"] = "lets connect!"
            msg["From"] = smtp_user
            msg["To"] = email

            try:
                server.send_message(msg)
                print(f"Sent to {email}")
                append_to_log(email)
            except Exception as e:
                print(f"Failed to send to {email}: {e}")

if __name__ == "__main__":
    main()
