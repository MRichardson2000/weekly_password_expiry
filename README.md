💻 Password Expiry Report
This tool runs a powershell script (as admin) via task scheduler to update the spreadsheet with a fresh report. Then it runs the 
main.py file which sends the email to the helpdesk with the attachment of expired passwords. they need to run 5 minutes apart from
each other. 

-- THIS IS CURRENTLY ON MY LAPTOP. IT WILL NOT WORK ON A VM --

📦 Features
- The Ps1 file runs first to update the spreadsheet (runs weekly on Mondays at 9am)
- Then main.py runs to send the email to helpdesk with the spreadsheet attachment (runs weekly on Mondays at 9.05am)

🧰 Requirements
- Python 3.8+
- The ps1 needs to run as admin via task scheduler
- pywin32 (for Outlook integration)


Install dependencies:
run uv sync to pull dependencies from the toml file



📁 File Structure
project/
│
├── main.py                # Main script
├── README.md              # Documentation
├── update_passwords.ps1   # PowerShell script to update the password spreadsheet
├── run_update.cmd         # CMD file to run the PowerShell script
└── run_main.bat           # BAT file to run main.py


🚀 Usage
Set up a scheduled task to run the ps1 file and change the user to your adm account. Set this to run once a week on Mondays at 9am.
Set up a batch file with the below, put your user path in and then specify on your c drive where you cloned the repo. This is just where most of my stuff went:
C:\Users\YOURUSERPATHHERE\AppData\Local\Programs\Python\Python313\python.exe C:\Utilities\Python\PasswordExpiry\main.py
Then set up a schedule task to run once a week on Mondays at 9.05am that targets this batch file and runs it. This needs to run as your standard user


This will:
- update the password report spreadsheet
- then email it to the helpdesk

✉️ Email Setup
The script uses win32com.client to send emails via Outlook. The recipient is currently set to:
mail.To = ""


You can change this to any valid email address or distribution list.

🧪 Testing
To test with alternate emails just change the email field temporarily

📌 Notes
- The ps1/cmd file has to be run as admin or it will not work. 
- run a uv sync in the terminal to pull the dependencies from the toml
- if you need uv, run pip install uv in the terminal to add to your global scope, then run uv sync
