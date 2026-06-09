import win32com.client as win32

outlook = win32.Dispatch('outlook.application')
mail = outlook.CreateItem(0)

mail.To = "divya.n@cae.com"
mail.Subject = "Test Email - AIP Monitor"
mail.Body = "If you see this, Outlook automation works!"

mail.Send()

print("✅ Sent")