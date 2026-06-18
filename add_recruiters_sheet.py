"""Append a 'Recruiters Outreach' sheet to target_companies.xlsx.
ponytail: re-run to regenerate the sheet (drops & recreates it).
Records the recruiter connection requests sent 2026-06-18.
"""
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

SENT = "2026-06-18"

# (Name, Target/Company, Title, Location, Profile URL, Status, Date sent)
rows = [
    ("Irin Raj", "Sanofi", "Talent Acquisition Partner (pharma/clinical)", "Bengaluru, IN", "https://www.linkedin.com/in/irin-raj-882751b1/", "Sent", SENT),
    ("Charlotte Demay-Liegaut", "Excelya", "Senior Talent Acquisition Partner", "Paris, FR", "https://www.linkedin.com/in/charlotte-demay-liegaut/", "Sent", SENT),
    ("Sabrina Oliveira Da Silva", "Excelya (now Eiffage)", "Talent Manager Lead", "Paris, FR", "https://www.linkedin.com/in/sabrina-oliveira-da-silva-975b5b97/", "Sent", SENT),
    ("Shweta Gaikar", "Eli Lilly", "Recruiter / Talent Acquisition", "Toronto, CA", "https://www.linkedin.com/in/shwetagaikar/", "Sent", SENT),
    ("Anthony Garba", "AstraZeneca (ex) / NHS", "Global TA Partner – Bio-Pharma R&D DS/AI", "London, UK", "https://www.linkedin.com/in/agarba/", "Sent", SENT),
    ("Sabrina Morris", "AstraZeneca", "Global Talent Acquisition Partner (R&D)", "Toronto, CA", "https://www.linkedin.com/in/sabrinaamorris/", "Sent", SENT),
    ("Simon Wright", "Sandoz (ex-GSK)", "Global Lead Technical TA Partner", "Leicester, UK", "https://www.linkedin.com/in/simon-wright-022290210/", "Sent", SENT),
    ("Edem Kudjodji", "Acuity (ex-GSK)", "Senior TA Partner – AI sourcing, EN/FR", "Toronto, CA", "https://www.linkedin.com/in/edem-kudjodji-ctmp-89284918/", "Sent", SENT),
    ("S. Amit Salam", "Emmes (CRO)", "Manager, Global Talent Acquisition", "New York, US", "https://www.linkedin.com/in/amitsalam/", "Sent", SENT),
    ("Deluckshi Wijayakumar", "Klick", "Talent Acquisition Partner", "Toronto, CA", "https://www.linkedin.com/in/deluckshi-wijayakumar-96b900b4/", "Sent", SENT),
    ("Michal Kaplan", "Klick", "Senior Talent Acquisition Partner", "Toronto, CA", "https://www.linkedin.com/in/michal-kaplan/", "Sent", SENT),
    ("Luciano P.", "Klick", "Director, Talent Intelligence & Innovation (AI)", "Toronto, CA", "https://www.linkedin.com/in/palancio/", "Sent", SENT),
    ("Lauren MacArthur", "Veeva Systems", "Senior Talent Partner (tech/data)", "New York, US", "https://www.linkedin.com/in/lauren-macarthur-b60b695b/", "Sent", SENT),
    ("Vikas Vats", "Scotiabank (ex-Klick)", "Sr Talent Acquisition Partner – Technology", "Toronto, CA", "https://www.linkedin.com/in/vikas-vats-57273353/", "Sent", SENT),
    ("Kayla Leon", "ICON (ex) / life sciences", "TA / HR Business Partner – Clinical", "New York, US", "https://www.linkedin.com/in/kayla-leon/", "Sent", SENT),
    ("Michael J. Shelton", "ICON (ex) / life sciences", "Talent Acquisition Lead", "Philadelphia, US", "https://www.linkedin.com/in/michaeljshelton1/", "Sent", SENT),
    ("Chris Busche", "ProTrials Research (CRO)", "Senior Clinical Recruiter", "US", "https://www.linkedin.com/in/chris-busche-ms-781b996/", "Sent", SENT),
    ("Klara Feltl", "Merck", "Talent Acquisition Advisor (pharma)", "US", "https://www.linkedin.com/in/klarafeltl/", "Sent", SENT),
    ("Violaine Desbenoit", "ELITYS (life sciences)", "Talent Acquisition Manager – Life Sciences", "Lyon, FR", "https://www.linkedin.com/in/violaine-desbenoit/", "Sent", SENT),
    ("Felipe B.", "Safesanté (ex-Excelya)", "Medical Recruiter", "Paris, FR", "https://www.linkedin.com/in/felipeombarbosa/", "Sent", SENT),
    ("Roshan Singh", "Akkodis", "Senior Technical Recruiter (incl. pharma/CSV)", "Montreal, CA", "https://www.linkedin.com/in/roshan-singh-560943234/", "Sent", SENT),
    ("Karthikeyan Uthayasankar", "Agility IT (ex-Cognizant)", "Sr Recruiter – Data Science / GenAI", "Toronto, CA", "https://www.linkedin.com/in/karthikeyan-uthayasankar-425a3453/", "Sent", SENT),
    ("Diptimoyee Patnaik", "Experian", "Talent Acquisition Specialist – AI hiring", "Hyderabad, IN", "https://www.linkedin.com/in/patnaikdiptimoyee/", "Sent", SENT),
    # Attempted but LinkedIn would not open an invite dialog (follow/locked):
    ("Matt O'Donnell", "AstraZeneca", "Global Executive Talent Scout R&D", "Boston, US", "https://www.linkedin.com/in/mattodonnell1/", "Failed – no invite dialog", ""),
]

path = "/home/sliosb2000/Linkedin_tools/target_companies.xlsx"
wb = load_workbook(path)
title = "Recruiters Outreach"
if title in wb.sheetnames:
    del wb[title]
ws = wb.create_sheet(title)

headers = ["Recruiter", "Company / Target", "Title", "Location", "Profile URL", "Status", "Date sent"]
ws.append(headers)

hdr_fill = PatternFill("solid", fgColor="1F4E78")
hdr_font = Font(bold=True, color="FFFFFF", size=11)
thin = Side(style="thin", color="D9D9D9")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
sent_fill = PatternFill("solid", fgColor="EAF7EE")
fail_fill = PatternFill("solid", fgColor="FBEAEA")

for c, h in enumerate(headers, 1):
    cell = ws.cell(row=1, column=c)
    cell.fill = hdr_fill; cell.font = hdr_font
    cell.alignment = Alignment(vertical="center"); cell.border = border

for r, row in enumerate(rows, start=2):
    ws.append(row)
    fill = fail_fill if row[5].startswith("Failed") else sent_fill
    for c in range(1, 8):
        cell = ws.cell(row=r, column=c)
        cell.fill = fill; cell.border = border
        cell.alignment = Alignment(vertical="top", wrap_text=(c == 3))

widths = {"A": 24, "B": 24, "C": 42, "D": 16, "E": 52, "F": 22, "G": 12}
for col, w in widths.items():
    ws.column_dimensions[col].width = w
ws.freeze_panes = "A2"
ws.auto_filter.ref = f"A1:G{len(rows)+1}"

wb.save(path)
sent = sum(1 for r in rows if r[5] == "Sent")
print(f"Wrote '{title}' to {path}: {sent} sent, {len(rows)-sent} failed, {len(rows)} total")
