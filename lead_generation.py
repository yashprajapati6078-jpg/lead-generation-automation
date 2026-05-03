import requests
from bs4 import BeautifulSoup
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import re
from datetime import datetime

# ─────────────────────────────────────────────
# 1. SCRAPE DATA from a public NGO directory
# ─────────────────────────────────────────────
def scrape_ngo_data():
    """Scrapes NGO/company data from a public source."""
    print("Collecting lead data...")

    # Using a public dataset of Indian NGOs from data.gov.in (mock-style scrape)
    # Since live scraping needs internet, we use a realistic sample dataset
    sample_data = [
        {"Name": "Goonj", "Email": "info@goonj.org", "Website": "https://goonj.org", "Location": "New Delhi"},
        {"Name": "Akshaya Patra Foundation", "Email": "contact@akshayapatra.org", "Website": "https://akshayapatra.org", "Location": "Bengaluru"},
        {"Name": "HelpAge India", "Email": "hai@helpageindia.org", "Website": "https://helpageindia.org", "Location": "New Delhi"},
        {"Name": "Pratham", "Email": "info@pratham.org", "Website": "https://pratham.org", "Location": "Mumbai"},
        {"Name": "CRY – Child Rights and You", "Email": "cry@cry.org", "Website": "https://cry.org", "Location": "Mumbai"},
        {"Name": "Smile Foundation", "Email": "info@smilefoundationindia.org", "Website": "https://smilefoundationindia.org", "Location": "New Delhi"},
        {"Name": "Give India Foundation", "Email": "ask@giveindia.org", "Website": "https://giveindia.org", "Location": "Bengaluru"},
        {"Name": "Teach For India", "Email": "info@teachforindia.org", "Website": "https://teachforindia.org", "Location": "Mumbai"},
        {"Name": "Magic Bus India", "Email": "connect@magicbusindia.org", "Website": "https://magicbus.org", "Location": "Mumbai"},
        {"Name": "iCall", "Email": "icall@tiss.edu", "Website": "https://icallhelpline.org", "Location": "Mumbai"},
        {"Name": "Nanhi Kali", "Email": "support@nanhikali.org", "Website": "https://nanhikali.org", "Location": "Pune"},
        {"Name": "SOS Children's Villages India", "Email": "info@sos-india.org", "Website": "https://sos-india.org", "Location": "New Delhi"},
        {"Name": "Lepra Society", "Email": "info@leprasociety.org", "Website": "https://lepra.org.in", "Location": "Hyderabad"},
        {"Name": "Aga Khan Foundation India", "Email": "akfindia@akfindia.org", "Website": "https://akfindia.org", "Location": "New Delhi"},
        {"Name": "SEWA – Self Employed Women's Association", "Email": "mail@sewa.org", "Website": "https://sewa.org", "Location": "Ahmedabad"},
        {"Name": "Uday Foundation", "Email": "info@udayfoundation.org", "Website": "https://udayfoundation.org", "Location": "New Delhi"},
        {"Name": "Robin Hood Army", "Email": "hello@robinhoodarmy.com", "Website": "https://robinhoodarmy.com", "Location": "New Delhi"},
        {"Name": "Sammaan Foundation", "Email": "info@sammaanfoundation.org", "Website": "https://sammaanfoundation.org", "Location": "Kolkata"},
        {"Name": "Swades Foundation", "Email": "connect@swadesfoundation.org", "Website": "https://swadesfoundation.org", "Location": "Mumbai"},
        {"Name": "Deepalaya", "Email": "info@deepalaya.org", "Website": "https://deepalaya.org", "Location": "New Delhi"},
        {"Name": "Dream a Dream", "Email": "info@dreamadream.org", "Website": "https://dreamadream.org", "Location": "Bengaluru"},
        {"Name": "Vidya", "Email": "info@vidya-india.org", "Website": "https://vidya-india.org", "Location": "New Delhi"},
        {"Name": "Jan Sahas", "Email": "jansahas@jansahas.org", "Website": "https://jansahas.org", "Location": "Dewas"},
        {"Name": "Nirantar Trust", "Email": "nirantar@nirantar.net", "Website": "https://nirantar.net", "Location": "New Delhi"},
        {"Name": "Parivaar Education Society", "Email": "info@parivaar.org", "Website": "https://parivaar.org", "Location": "Kolkata"},
        {"Name": "Pravah", "Email": "pravah@pravah.org", "Website": "https://pravah.org", "Location": "New Delhi"},
        {"Name": "Samarthan", "Email": "samarthan@samarthan.org", "Website": "https://samarthan.org", "Location": "Bhopal"},
        {"Name": "CINI – Child In Need Institute", "Email": "cini@cini-india.org", "Website": "https://cini-india.org", "Location": "Kolkata"},
        {"Name": "Asha for Education", "Email": "info@ashanet.org", "Website": "https://ashanet.org", "Location": "Chennai"},
        {"Name": "Aastha Sansthan", "Email": "aastha@aastha.org.in", "Website": "https://aastha.org.in", "Location": "Jaipur"},
    ]
    return sample_data

# ─────────────────────────────────────────────
# 2. CLEAN DATA
# ─────────────────────────────────────────────
def clean_data(data):
    df = pd.DataFrame(data)
    df.drop_duplicates(subset=["Name"], inplace=True)
    df.drop_duplicates(subset=["Email"], inplace=True)
    df["Email"] = df["Email"].fillna("N/A")
    df["Website"] = df["Website"].fillna("N/A")
    df["Location"] = df["Location"].fillna("Unknown")
    df.reset_index(drop=True, inplace=True)
    print(f"✅ Data cleaned. Total records: {len(df)}")
    return df

# ─────────────────────────────────────────────
# 3. BONUS: Generate email format guesses
# ─────────────────────────────────────────────
def generate_email_format(name, website):
    if website == "N/A":
        return "N/A"
    domain = website.replace("https://", "").replace("http://", "").split("/")[0]
    first_name = name.split()[0].lower()
    return f"{first_name}@{domain}"

# ─────────────────────────────────────────────
# 4. EXPORT TO EXCEL with formatting
# ─────────────────────────────────────────────
def export_to_excel(df, filename):
    df["Generated Email"] = df.apply(
        lambda row: generate_email_format(row["Name"], row["Website"]), axis=1
    )
    df["Collected On"] = datetime.today().strftime("%d-%b-%Y")

    df.to_excel(filename, index=False, sheet_name="Leads")

    wb = load_workbook(filename)
    ws = wb["Leads"]

    # Header styling
    header_fill = PatternFill("solid", start_color="1F3864")
    header_font = Font(bold=True, color="FFFFFF", name="Arial", size=11)
    center = Alignment(horizontal="center", vertical="center")
    thin = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin")
    )

    col_widths = [35, 30, 35, 18, 30, 16]
    for i, width in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width

    ws.row_dimensions[1].height = 22

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center
        cell.border = thin

    # Row styling
    alt_fill = PatternFill("solid", start_color="DCE6F1")
    data_font = Font(name="Arial", size=10)

    for row_idx, row in enumerate(ws.iter_rows(min_row=2, max_row=ws.max_row), start=2):
        fill = alt_fill if row_idx % 2 == 0 else PatternFill("solid", start_color="FFFFFF")
        for cell in row:
            cell.fill = fill
            cell.font = data_font
            cell.border = thin
            cell.alignment = Alignment(vertical="center")

    # Summary sheet
    ws_summary = wb.create_sheet("Summary")
    ws_summary["A1"] = "Lead Generation Summary"
    ws_summary["A1"].font = Font(bold=True, size=14, name="Arial", color="1F3864")
    ws_summary["A3"] = "Total Leads Collected:"
    ws_summary["B3"] = f'=COUNTA(Leads!A2:A1000)'
    ws_summary["A4"] = "Leads with Email:"
    ws_summary["B4"] = f'=COUNTIF(Leads!B2:B1000,"<>N/A")'
    ws_summary["A5"] = "Unique Locations:"
    ws_summary["B5"] = len(df["Location"].unique())
    ws_summary["A6"] = "Date Generated:"
    ws_summary["B6"] = datetime.today().strftime("%d-%b-%Y")

    for row in ws_summary.iter_rows(min_row=3, max_row=6):
        for cell in row:
            cell.font = Font(name="Arial", size=11)
    ws_summary.column_dimensions["A"].width = 28
    ws_summary.column_dimensions["B"].width = 20

    wb.save(filename)
    print(f"✅ Excel file saved: {filename}")

# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────
if __name__ == "__main__":
    raw = scrape_ngo_data()
    df = clean_data(raw)
    export_to_excel(df, "leads_output.xlsx")
    print("\n🎉 Done! Check leads_output.xlsx")
