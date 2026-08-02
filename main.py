import win32com.client as win32
from datetime import datetime, timedelta
from pathlib import Path
import pandas as pd


PASSWORD_EXPIRY_REPORT = (Path(__file__).parent / "password_report.csv").resolve()
CLEANED_PASSWORD_REPORT = (
    Path(__file__).parent / "cleaned_password_report.csv"
).resolve()


def clean_csv(
    csv_input_file: Path = PASSWORD_EXPIRY_REPORT,
    csv_output_file: Path = CLEANED_PASSWORD_REPORT,
) -> None:
    exclusions = []
    df = pd.read_csv(csv_input_file)
    df = df[df["Displayname"].notna() & ~df["Displayname"].isin(exclusions)]
    df["ExpiryDate"] = pd.to_datetime(df["ExpiryDate"], dayfirst=True)
    today = datetime.today()
    ten_days = today + timedelta(days=10)
    df = df[(df["ExpiryDate"] >= today) & (df["ExpiryDate"] <= ten_days)]
    df = df.sort_values("ExpiryDate")
    df["ExpiryDate"] = df["ExpiryDate"].dt.strftime("%d-%m-%Y")
    df.to_csv(csv_output_file, index=False)


def send_pw_expiry_email():
    outlook = win32.Dispatch("outlook.application")
    mail = outlook.CreateItem(0)
    mail.To = "EmailAddressHere"
    mail.Subject = "Password Expiry Report"
    mail.Body = """
    Good morning!
    
    The report was refreshed at 9am this morning - see attached.
    
    See below for template to copy and paste for easy access. 

    Hi all, 
 
    Hope you had a nice weekend. 
    
    Please note that your password is due to expire in the next 7 days, see below for the exact date. At your earliest convenience can you reset your password. You can do this by following the below steps.


    *insert list of users here with their dates*
    

                    1. If you are working from home, you need to use the VPN - please connect before changing your password.
                    2. Press control-alt-delete on the keyboard and then click change password. Now create a new password.
                    3. Once you have changed your password you just need to lock your screen by pressing the windows key and L. You then need to sign into your laptop with your new password. This will synchronise your new password with your laptop. 
    
    If anyone has any issues or needs assistance, please raise a ticket or call the helpdesk on -PhoneNumberHere.

    Many thanks

    """
    mail.Attachments.Add(str(CLEANED_PASSWORD_REPORT))
    mail.Send()


def main() -> None:
    clean_csv()
    send_pw_expiry_email()


if __name__ == "__main__":
    main()
