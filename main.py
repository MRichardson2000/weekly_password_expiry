import win32com.client as win32 

def send_pw_expiry_email():
    outlook = win32.Dispatch('outlook.application')
    mail = outlook.CreateItem(0)
    mail.To = "marcus.richardson@ecology.co.uk"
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
    
    If anyone has any issues or needs assistance, please raise a ticket or call the helpdesk on 01535 282 386.

    Many thanks

    """ 
    attachment = "K:/IT/Restricted/Ecology Network/devops_automation_mr/password_expiry/password_report.csv"
    mail.Attachments.Add(attachment)
    mail.Send()
    
send_pw_expiry_email()



        








