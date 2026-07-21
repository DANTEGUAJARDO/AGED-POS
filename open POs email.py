
import pandas as pd
import win32com.client as win32

file = r"C:\Users\dmartin4\OneDrive - AutoZone Parts, Inc\Copy of Daily_Aged_POs_17JUL2026.xlsx"

po = pd.read_excel(file, sheet_name="Daily_Aged_POs")
contacts = pd.read_excel(file, sheet_name="CONTACT")

data = po.merge(
    contacts[["VEND","CONTACT"]],
    on="VEND",
    how="left"
)

data = data[
    data["PO_ACTION"] != "Do Not Action - PO < 1 Week Late"
]

outlook = win32.Dispatch("Outlook.Application")

for email, grp in data.groupby("CONTACT"):

    html = grp[
        ["VEND","VENDOR_NAME","PO","SUFFIX","Days_late","PO_ACTION"]
    ].to_html(index=False)

    mail = outlook.CreateItem(0)
    mail.To = email
    mail.Subject = "Action Required - Aged Purchase Orders"
    mail.HTMLBody = f"""
    Hello,<br><br>
    The following aged POs require action:<br><br>
    {html}
    <br><br>
    Thank you
    """

    mail.Send()
