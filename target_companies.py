"""Build target_companies.xlsx — pharma/industry Data Scientist targets.
ponytail: one-shot generator, re-run to regenerate the sheet.
Data hand-curated from LinkedIn job searches (2026-06-18) + strong-fit employers.
"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# (Company, Country, Sector, Why it fits Benjamin, Source)
rows = [
    # ---- France ----
    ("Sanofi", "France", "Big Pharma", "Multiple live DS/AI roles (Lyon 'Accelerator Data Scientist', Paris 'Data & AI Engineer'); your Lyon base + pharma GxP background is a direct match.", "Live LinkedIn posting"),
    ("IQVIA", "France", "Pharma data / CRO", "'Data Scientist Confirmé' open in Courbevoie; IQVIA is the global leader in healthcare data — exactly your pharma+data niche.", "Live LinkedIn posting"),
    ("Excelya", "France", "CRO", "'Data Scientist - Drug Discovery & AI' (Saclay); clinical/drug-discovery DS aligns with your genomics & life-sciences work.", "Live LinkedIn posting"),
    ("AIXIAL Group", "France", "CRO / Biometrics", "'Data Scientist / Bioinformaticien – Préclinique'; matches your Lyon CHU genomic variant-discovery project.", "Live LinkedIn posting"),
    ("bioMérieux", "France", "Diagnostics / Industry", "Former client (you cut their stability-study reporting 7d->45min). Lyon-based, in-vitro diagnostics — warm intro + proven fit.", "Strong fit (ex-client)"),
    ("Servier", "France", "Big Pharma", "France-HQ pharma investing heavily in data science for R&D; classic GxP environment matching your ALCOA+/CSV experience.", "Strong fit"),
    # ---- United States ----
    ("Eli Lilly", "United States", "Big Pharma", "Former client (APR data evaluation, cGMP/ALCOA+). You already know their standards — strongest warm lead in the US.", "Strong fit (ex-client)"),
    ("Pfizer", "United States", "Big Pharma", "'AI/ML Engineer - Vaccines Modeling & Antigen Discovery'; deep-learning + biological data, matches your CNN/biometric modeling work.", "Live LinkedIn posting"),
    ("Bayer", "United States", "Pharma / Industry", "'Sr ML Researcher - Scientific ML' (remote); pharma + crop-science industry blend fits your dual pharma/industry profile.", "Live LinkedIn posting"),
    ("GE HealthCare", "United States", "MedTech", "'AI Scientist' role; medical imaging/devices ML — adjacent to your computer-vision & quality-inspection experience.", "Live LinkedIn posting"),
    ("CVS Health", "United States", "Healthcare", "'Data Scientist - Clinical AI' (remote); healthcare data at scale, regulated environment you're comfortable in.", "Live LinkedIn posting"),
    # ---- Canada ----
    ("Klick Health", "Canada", "Pharma marketing / Health", "Toronto-based; freelance + FTE DS roles serving pharma clients. Combines your Toronto location, pharma domain & app-building.", "Live LinkedIn posting"),
    ("Scotiabank", "Canada", "Finance (Global AI/ML)", "'Scientist - Global AI & ML' (Toronto); strong DS org if you broaden from pharma — 5 of your connections work there.", "Live LinkedIn posting"),
    ("BNP Paribas", "Canada", "Finance", "Montreal DS role; 55 ESILV alumni there (your school) — strong referral network for a pivot beyond pharma.", "Live LinkedIn posting"),
    ("Connect Life Sciences", "Canada", "Life Sciences staffing", "'Statistical Programmer' (Quebec, remote); life-sciences-focused, gateway to multiple pharma DS contracts in Canada.", "Live LinkedIn posting"),
    ("Apotex", "Canada", "Pharma (generics)", "Largest Canadian-owned pharma (Toronto); GMP manufacturing + growing data/AI function — local + domain match.", "Strong fit"),
    # ---- Switzerland ----
    ("Roche", "Switzerland", "Big Pharma", "Basel pharma/diagnostics giant, huge personalized-healthcare DS investment; your diagnostics (bioMérieux) + genomics work transfers directly.", "Strong fit"),
    ("Novartis", "Switzerland", "Big Pharma", "Basel; 'data42' and AI-in-drug-development programs actively hiring DS with GxP awareness — core fit.", "Strong fit"),
    ("ELCA Group", "Switzerland", "Tech / Data consulting", "'Cloud Data/AI Architect - Azure, AWS, Databricks' (Zurich); your Azure + consulting background maps 1:1.", "Live LinkedIn posting"),
    # ---- Australia ----
    ("CSL", "Australia", "Biotech / Plasma", "Melbourne-HQ global biotech; expanding data-science & manufacturing-analytics teams — fits your industrial-pharma blend.", "Strong fit"),
    ("Roche Diagnostics Australia", "Australia", "Diagnostics", "Diagnostics DS roles; same group as your diagnostics experience, English-speaking market you're targeting.", "Strong fit"),
    ("TELUS Digital AI", "Australia", "AI data solutions", "'Data Scientist - English Speakers' (APAC remote); flexible entry point into the Australian market.", "Live LinkedIn posting"),
    # ---- United Kingdom ----
    ("AstraZeneca", "United Kingdom", "Big Pharma", "Cambridge-HQ; one of the most aggressive pharma AI/ML hirers (R&D, manufacturing analytics) — flagship GxP DS target.", "Strong fit"),
    ("GSK", "United Kingdom", "Big Pharma", "London; large 'AI/ML for drug discovery' org, values GxP + cloud DS profiles like yours.", "Strong fit"),
    ("Veeva Systems", "United Kingdom", "Life-sciences software", "'Insights Analyst/Data Scientist - Analytics Business Consulting'; life-sciences SaaS, consulting-style DS = your EFOR experience.", "Live LinkedIn posting"),
    ("ICON plc", "United Kingdom", "CRO", "'Data Scientist' (hybrid); global CRO, clinical-trial data — direct pharma-data career path.", "Live LinkedIn posting"),
    ("MEDiSTRAVA (Inizio)", "United Kingdom", "Pharma comms / consulting", "Remote 'Data Scientist'; pharma-focused consultancy, mirrors your consultant-in-pharma role at EFOR.", "Live LinkedIn posting"),
]

wb = Workbook()
ws = wb.active
ws.title = "Target Companies"

headers = ["Company", "Country", "Sector", "Why it could interest you", "Source"]
ws.append(headers)

# styling
hdr_fill = PatternFill("solid", fgColor="1F4E78")
hdr_font = Font(bold=True, color="FFFFFF", size=11)
thin = Side(style="thin", color="D9D9D9")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
country_colors = {
    "France": "EAF1FB", "United States": "FBEAEA", "Canada": "EAF7EE",
    "Switzerland": "FBF6EA", "Australia": "F2EAFB", "United Kingdom": "EAF9FB",
}

for c, h in enumerate(headers, 1):
    cell = ws.cell(row=1, column=c)
    cell.fill = hdr_fill
    cell.font = hdr_font
    cell.alignment = Alignment(vertical="center", horizontal="left")
    cell.border = border

for r, row in enumerate(rows, start=2):
    ws.append(row)
    fill = PatternFill("solid", fgColor=country_colors.get(row[1], "FFFFFF"))
    for c in range(1, 6):
        cell = ws.cell(row=r, column=c)
        cell.fill = fill
        cell.border = border
        cell.alignment = Alignment(vertical="top", wrap_text=(c == 4))

widths = {"A": 26, "B": 17, "C": 26, "D": 70, "E": 22}
for col, w in widths.items():
    ws.column_dimensions[col].width = w
ws.freeze_panes = "A2"
ws.auto_filter.ref = f"A1:E{len(rows)+1}"

out = "/home/sliosb2000/Linkedin_tools/target_companies.xlsx"
wb.save(out)

# sanity check
assert len(rows) >= 20, "need at least 20 companies"
from collections import Counter
print(f"Saved {out} with {len(rows)} companies")
print("By country:", dict(Counter(r[1] for r in rows)))
print("By source:", dict(Counter(r[4].split(' (')[0] for r in rows)))
