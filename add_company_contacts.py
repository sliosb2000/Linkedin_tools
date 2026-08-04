"""Append new rows to the 'Company Contacts' sheet in target_companies.xlsx.
Unlike add_recruiters_sheet.py (which rebuilds from a hardcoded list), this
script APPENDS: it reads existing Profile URLs from the sheet first and skips
any that are already tracked, so re-running it for a new company (or the same
company later) never double-connects someone.

Usage: edit NEW_ROWS below with the batch to add, then run the script.
"""
from datetime import date
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

PATH = "/home/sliosb2000/Linkedin_tools/target_companies.xlsx"
SHEET = "Company Contacts"
HEADERS = ["Name", "Company", "Title", "Location", "Profile URL", "Status", "Date"]

SENT = "2026-07-20"
SENT5 = "2026-07-21"
SENT6 = "2026-07-21"
SENT7 = "2026-07-21"
SENT8 = "2026-07-21"

# (Name, Company, Title, Location, Profile URL, Status, Date)
NEW_ROWS = [
    ("Amir G.", "Scortex", "Machine Learning Researcher", "Greater Paris, FR", "https://www.linkedin.com/in/amir-g-04a04a120/", "Sent (no note)", SENT),
    ("Pierre Gutierrez", "Scortex", "Principal Machine Learning Consultant (ex-Scortex)", "Greater Paris, FR", "https://www.linkedin.com/in/pierre-gutierrez-aaa92727/", "Sent (no note)", SENT),
    ("Aurèle Macé", "Scortex", "Ingénieur mécanique", "France", "https://www.linkedin.com/in/maceau/", "Sent (no note)", SENT),
    ("Antoine Givry", "Scortex", "Field Application Engineer", "Paris, FR", "https://www.linkedin.com/in/antoine-givry-939093166/", "Sent (no note)", SENT),
    ("Romain PAJON", "Scortex", "Ingénieur en Systèmes Embarqués", "Paris, FR", "https://www.linkedin.com/in/romain-pajon-56936221b/", "Sent (no note)", SENT),
    ("Quentin AMIEL", "Scortex", "Machine Learning Engineer", "Paris, FR", "https://www.linkedin.com/in/quentin-amiel/", "Sent (no note)", SENT),
    ("Yann CHÉNÉ", "Scortex", "Machine Learning Engineer (Computer Vision / Anomaly Detection)", "Greater Paris, FR", "https://www.linkedin.com/in/chenecomputervision/", "Sent (no note)", SENT),
    ("Valentine B.", "Scortex", "Mechanical & Industrialization Engineer", "Paris, FR", "https://www.linkedin.com/in/valentine-b-59a562200/", "Sent (no note)", SENT),
    ("Nassim Abdelkader", "Scortex", "Lead Field Application Engineer", "Vanves, FR", "https://www.linkedin.com/in/nassim-abdelkader-15a938121/", "Sent (no note)", SENT),
    # 2026-07-21 batch: EFOR Business Managers + Talent Acquisition
    ("Julien Poinat", "EFOR", "Business Unit Manager", "Toronto, CA", "https://www.linkedin.com/in/julienpoinat/", "Sent (no note)", SENT5),
    ("Benjamin Buis", "EFOR", "Business Manager", "Lyon, FR", "https://www.linkedin.com/in/benjamin-buis/", "Sent (no note)", SENT5),
    ("Paul Ferrand", "EFOR", "Business Manager", "Rouen, FR", "https://www.linkedin.com/in/paulferrand10/", "Sent (no note)", SENT5),
    ("Clara Naud", "EFOR", "Business Manager Life Sciences", "Paris, FR", "https://www.linkedin.com/in/clara-naud3/", "Sent (no note)", SENT5),
    ("Luca Brassart", "EFOR", "Business Manager", "Braine-le-Comte, BE", "https://www.linkedin.com/in/luca-brassart-4ba06b235/", "Failed (invite dialog unavailable)", SENT5),
    ("Emmanuel CAZADE", "EFOR", "Business Manager", "France", "https://www.linkedin.com/in/emmanuel-cazade-761362150/", "Sent (no note)", SENT5),
    ("Giovanni T.", "EFOR", "Business Manager (Senior QA/Process Engineer)", "Basel, CH", "https://www.linkedin.com/in/giovanni-t-b9bb75168/", "Sent (no note)", SENT5),
    ("Chloé Sambardier", "EFOR", "Talent Acquisition Principal", "Lyon, FR", "https://www.linkedin.com/in/chloesambardier/", "Failed (invite dialog unavailable)", SENT5),
    ("Sarah Arici", "EFOR", "Talent Acquisition Principal", "Lille, FR", "https://www.linkedin.com/in/sarah-arici-604aa4169/", "Sent (no note)", SENT5),
    ("Margaux STEFANI", "EFOR", "Talent Acquisition Manager / HRBP", "Milan, IT", "https://www.linkedin.com/in/margaux-stefani/", "Sent (no note)", SENT5),
    ("Emma Cachia", "EFOR", "Talent Acquisition Life Sciences", "Champagne-au-Mont-d'Or, FR", "https://www.linkedin.com/in/emma-cachia-31b222204/", "Sent (no note)", SENT5),
    ("Fréalise ADEM", "EFOR", "Talent Acquisition Principal - Global Industries & IT", "Strasbourg, FR", "https://www.linkedin.com/in/fréalise-adem-958756194/", "Sent (no note)", SENT5),
    ("Clément Dumeyniou", "EFOR", "Talent Acquisition Specialist", "France", "https://www.linkedin.com/in/clément-dumeyniou/", "Sent (no note)", SENT5),
    ("Dalila Gueye", "EFOR", "Talent Acquisition Principal Life Sciences", "Toulouse, FR", "https://www.linkedin.com/in/dalila-gueye/", "Sent (no note)", SENT5),
    ("Charline Laboussole", "EFOR", "Talent Acquisition Manager", "Levallois-Perret, FR", "https://www.linkedin.com/in/charline-laboussole-6b6083106/", "Failed (invite dialog unavailable)", SENT5),
    ("Corentin Vermot-Desroches", "EFOR", "Talent Acquisition Principal", "Switzerland", "https://www.linkedin.com/in/corentin-vermot-desroches-4177bb176/", "Sent (no note)", SENT5),
    ("Cyril VONG", "EFOR", "Talent Acquisition Principal", "Val-de-Reuil, FR", "https://www.linkedin.com/in/cyril-vong-87177411a/", "Sent (no note)", SENT5),
    ("Flore CALLET", "EFOR", "Business Unit Manager", "Rouen, FR", "https://www.linkedin.com/in/flore-callet-064817a6/", "Sent (no note)", SENT5),
    ("Gauthier Hanus-Reichlin", "EFOR", "Business Unit Manager", "Strasbourg, FR", "https://www.linkedin.com/in/gauthier-hanus-reichlin-187019140/", "Sent (no note)", SENT5),
    ("Antoine Defaye", "EFOR", "Business Unit Manager", "Basel, CH", "https://www.linkedin.com/in/antoine-defaye-573869150/", "Sent (no note)", SENT5),
    ("Mounia Mokri", "EFOR", "Responsable d'Activité (Business Manager)", "France", "https://www.linkedin.com/in/mounia-mokri-894466175/", "Sent (no note)", SENT5),
    ("Paul SIVIGNON", "EFOR", "Business Unit Manager - Denmark", "Denmark", "https://www.linkedin.com/in/paul-sivignon/", "Sent (no note)", SENT5),
    ("Arthur Vaulry", "EFOR", "Business Unit Manager Sud Ouest", "Bordeaux, FR", "https://www.linkedin.com/in/arthur-vaulry-098812130/", "Sent (no note)", SENT5),
    ("Marlon Cassano", "EFOR", "Responsable d'Activités (Senior Business Manager)", "France", "https://www.linkedin.com/in/marloncassano/", "Sent (no note)", SENT5),
    ("Julien D.", "EFOR", "Directeur de Business Unit - Associé", "Greater Lyon Area, FR", "https://www.linkedin.com/in/julien-d-477924b0/", "Sent (no note)", SENT5),
    ("Pierre-Olivier Couture", "EFOR", "Senior Business Manager - USA MidWest", "Cambridge, MA, US", "https://www.linkedin.com/in/pierre-olivier-couture-a81804223/", "Sent (no note)", SENT5),
    ("Juliette Mazard", "EFOR", "Responsable d'activité (Business Manager)", "Lyon, FR", "https://www.linkedin.com/in/juliettemazardkedge/", "Sent (no note)", SENT5),
    ("Kathleen Scherrer", "EFOR", "Talent Acquisition Specialist", "Basel, CH", "https://www.linkedin.com/in/kathleen-scherrer/", "Sent (no note)", SENT5),
    ("Cal Sheehy", "EFOR", "Talent Acquisition Specialist (PDP)", "Canada", "https://www.linkedin.com/in/cal-sheehy-173397220/", "Sent (no note)", SENT5),
    ("Charline Stemmelen", "EFOR", "Talent Acquisition", "Strasbourg, FR", "https://www.linkedin.com/in/charline-stemmelen-00254219a/", "Sent (no note)", SENT5),
    ("Swann Lhermie", "EFOR", "Talent Acquisition Specialist", "Toulouse, FR", "https://www.linkedin.com/in/swann-lhermie-24516017b/", "Sent (no note)", SENT5),
    ("Julie Moynaton", "EFOR", "Talent Acquisition", "Paris, FR", "https://www.linkedin.com/in/julie-moynaton/", "Sent (no note)", SENT5),
    # 2026-07-21 batch: 15 AI/ML/Data/Tech recruiters at Orange / Orange Business
    ("Renaud Vanderstraeten", "Orange", "Talent Business Partner - Hiring Data & AI professionals @ Orange Business", "Brussels, BE", "https://www.linkedin.com/in/renaudvanderstraeten/", "Sent (no note)", SENT6),
    ("Bharat Bhadoria", "Orange", "Senior TA Specialist | AI-Driven Recruiter & GenAI Certified", "Gurugram, IN", "https://www.linkedin.com/in/bharat-bhadoria-486473134/", "Sent (no note)", SENT6),
    ("Cécilia TONG", "Orange", "Chargée de recrutement Data/Digital/Cloud @ Orange Business", "Nantes, FR", "https://www.linkedin.com/in/céciliatong/", "Sent (no note)", SENT6),
    ("Sonia Dos Santos", "Orange", "Tech Recruiter Senior - Orange Business #Digital #Data #Cloud", "Paris, FR", "https://www.linkedin.com/in/sonia-dos-santos-6a492989/", "Sent (no note)", SENT6),
    ("Clément Col", "Orange", "Chargé de Recrutement Orange Business (DATA/DIGITAL)", "Lyon, FR", "https://www.linkedin.com/in/clément-col-a35b9324b/", "Sent (no note)", SENT6),
    ("Gaëlle Lévrien", "Orange", "Talent Recruiter @ Orange", "France", "https://www.linkedin.com/in/gaëlle-lévrien-433b28187/", "Sent (no note)", SENT6),
    ("Fiona Rozan", "Orange", "Chargée de Recrutement chez Orange Business", "Croissy-sur-Seine, FR", "https://www.linkedin.com/in/fiona-rozan-049636197/", "Sent (no note)", SENT6),
    ("Michał Żurawski", "Orange", "Senior IT & Tech Recruiter at Orange", "Poland", "https://www.linkedin.com/in/michal-zurawski-recruiter/", "Sent (no note)", SENT6),
    ("Anshul Agrawal", "Orange", "Talent Acquisition Partner || Orange Business", "India", "https://www.linkedin.com/in/anshul-agrawal-087a6164/", "Sent (no note)", SENT6),
    ("Florin Ilie", "Orange", "Recruiter", "Voluntari, RO", "https://www.linkedin.com/in/florin-ilie-78a3b9241/", "Sent (no note)", SENT6),
    ("Fatima Ezzahra B.", "Orange", "Talent Acquisition & Career Mobility Manager | Tech Recruitment Expert", "Casablanca, MA", "https://www.linkedin.com/in/fatima-ezzahra-b-36852810b/", "Sent (no note)", SENT6),
    ("Amr Marzouk", "Orange", "Talent Acquisition Specialist at Orange Egypt | Technical Recruiter", "New Cairo, EG", "https://www.linkedin.com/in/amr-marzouk-705516184/", "Failed (no Connect action exposed)", SENT6),
    ("Vivian Barbosa", "Orange", "Senior TA Specialist / Tech Recruiter / Executive Search", "São Paulo, BR", "https://www.linkedin.com/in/vivian-barbosa-9523395/", "Sent (no note)", SENT6),
    ("Julia Węgorowska", "Orange", "Recruiter | HR Consultant", "Lublin, PL", "https://www.linkedin.com/in/julia-wegorowska/", "Sent (no note)", SENT6),
    ("Divya Sharma", "Orange", "Senior TA Specialist @ Orange Business | AI/ML, Cloud & Cybersecurity Hiring", "Greater Delhi Area, IN", "https://www.linkedin.com/in/divya-sharma-a475008b/", "Sent (no note)", SENT6),
    ("Isabel Haugeland", "Orange", "Talent Acquisition Manager Nordics at Orange Business", "Oslo, NO", "https://www.linkedin.com/in/isabel-haugeland-236b95169/", "Sent (no note)", SENT6),
    # 2026-07-21 batch: 15 TA/HR recruiters at Amadeus, Sophia Antipolis (Nice/Antibes/Biot/Mougins, PACA France)
    ("Juliette Bourgeoisat", "Amadeus", "Learning, Talent & Career Management at Amadeus", "Cannes, FR", "https://www.linkedin.com/in/juliette-bourgeoisat-abb42628a/", "Sent (no note)", SENT7),
    ("Ioanna Kostopoulou", "Amadeus", "Senior Talent Acquisition Specialist", "France", "https://www.linkedin.com/in/ioannakostopoulou/", "Sent (no note)", SENT7),
    ("Ana Soffe", "Amadeus", "Talent Acquisition Sourcer @ Amadeus", "Barcelona, ES", "https://www.linkedin.com/in/ana-soffe/", "Sent (no note)", SENT7),
    ("Olivier Desplechin", "Amadeus", "Talent Management Specialist chez Amadeus", "Antibes, FR", "https://www.linkedin.com/in/olivier-desplechin-a8a2b8154/", "Failed (no invite dialog)", SENT7),
    ("Clemence Molies", "Amadeus", "Talent Lead | Talent Acquisition | Learning | Talent Development", "Cannes, FR", "https://www.linkedin.com/in/clemence-molies-87041a5/", "Sent (no note)", SENT7),
    ("Siham C.", "Amadeus", "Human Ressources Amadeus", "Antibes, FR", "https://www.linkedin.com/in/siham-c-808a37176/", "Sent (no note)", SENT7),
    ("Vanessa Castaing", "Amadeus", "Learning & Talent Strategist | AI-Powered Upskilling & Skills Intelligence", "Mougins, FR", "https://www.linkedin.com/in/vanessa-castaing/", "Sent (no note)", SENT7),
    ("Armelle Cassar-Arnaud", "Amadeus", "People & Culture Lead at Amadeus France", "Paris, FR", "https://www.linkedin.com/in/armelle-cassar-arnaud-2a222b5/", "Sent (no note)", SENT7),
    ("Amélie L.", "Amadeus", "HR Business Partner chez Amadeus", "Nice, FR", "https://www.linkedin.com/in/amélielaurent/", "Sent (no note)", SENT7),
    ("Nicolas Cottineau", "Amadeus", "Global Human Resources Business Partner at Amadeus IT Group", "Antibes, FR", "https://www.linkedin.com/in/nicolas-cottineau-5b69171/", "Sent (no note)", SENT7),
    ("Claire Trilling (Rissel)", "Amadeus", "People & Culture Business Partner", "Villeneuve-Loubet, FR", "https://www.linkedin.com/in/claire-trilling-rissel-339019b/", "Sent (no note)", SENT7),
    ("Carola Russo", "Amadeus", "HR People Partner at Amadeus", "Mandelieu-la-Napoule, FR", "https://www.linkedin.com/in/carola-russo-b963b71a5/", "Sent (no note)", SENT7),
    ("Bague Marine", "Amadeus", "Global HR BP at Amadeus IT Group", "Greater Nice Area, FR", "https://www.linkedin.com/in/baguemarine/", "Failed (no invite dialog)", SENT7),
    ("Najeth Geuffroy", "Amadeus", "Senior Specialist, Employee Experience", "Greater Nice Area, FR", "https://www.linkedin.com/in/najeth-geuffroy-8739406/", "Sent (no note)", SENT7),
    ("Jean-Francois Mailly", "Amadeus", "HRIS Workday France at Amadeus IT Group", "Antibes, FR", "https://www.linkedin.com/in/jean-francois-mailly-76448ab1/", "Sent (no note)", SENT7),
    ("Celia Regis", "Amadeus", "Talent Management & HRBP | Talent Acquisition", "Greater Nice Area, FR", "https://www.linkedin.com/in/celia-regis-356b42/", "Sent (no note)", SENT7),
    ("Jennifer Bacquere", "Amadeus", "Global HRBP, Engineering", "Greater Nice Area, FR", "https://www.linkedin.com/in/jennifer-bacquere-783a5b104/", "Sent (no note)", SENT7),
    # 2026-07-21 batch: 20 more, Amadeus + Thales Alenia Space / Thales, Sophia Antipolis-Cannes-Toulouse-Paris HR/TA staff
    ("Sarah ORGEL", "Thales Alenia Space", "Team Leader Talent Acquisition, Thales Alenia Space France", "Cannes, FR", "https://www.linkedin.com/in/sarah-orgel-recrute17891716/", "Sent (no note)", SENT8),
    ("Houleymata Kebe", "Thales Alenia Space", "Conseillère Talent Acquisition", "Greater Toulouse Area, FR", "https://www.linkedin.com/in/houleymata-kebe-377616158/", "Failed (no Connect action exposed)", SENT8),
    ("Mathieu GAUCHER", "Thales Alenia Space", "HR Specialist, Talent Mobility & TA Partner, Cannes & Toulouse", "Cannes, FR", "https://www.linkedin.com/in/mathieu-gaucher-ab19338a/", "Failed (no Connect action exposed)", SENT8),
    ("Gustavo DE GODOI", "Thales Alenia Space", "Talent Acquisition at Thales", "Toulouse, FR", "https://www.linkedin.com/in/gustavodegodoi/", "Failed (no Connect action exposed)", SENT8),
    ("Morgane Houssais", "Thales Alenia Space", "HR Business Partner", "Greater Nice Area, FR", "https://www.linkedin.com/in/morgane-houssais-4a9a6592/", "Sent (no note)", SENT8),
    ("Julie Cardenti Gestin", "Thales Alenia Space", "HR Business Partner", "Toulouse, FR", "https://www.linkedin.com/in/julie-cardenti-gestin/", "Sent (no note)", SENT8),
    ("Elodie Walencik", "Thales Alenia Space", "Responsable Talent & Performance, D&I France", "Toulouse, FR", "https://www.linkedin.com/in/elodie-walencik-06091a89/", "Sent (no note)", SENT8),
    ("Burak Kınık", "Amadeus", "Senior TA Specialist | Global Talent Sourcing & Market Intelligence", "France (Sophia Antipolis)", "https://www.linkedin.com/in/burak-kınık-0a5292128/", "Sent (no note)", SENT8),
    ("Patricia Bleheen", "Amadeus", "Talent Acquisition Leader", "Greater Boston, US", "https://www.linkedin.com/in/patbleheen/", "Sent (no note)", SENT8),
    ("Rachel Ibarrientos", "Amadeus", "Recruitment Specialist", "Calabarzon, PH", "https://www.linkedin.com/in/rachel-ibarrientos-77369162/", "Sent (no note)", SENT8),
    ("Anna Earley", "Amadeus", "Internal Mobility & Talent Development", "France", "https://www.linkedin.com/in/anna-earley-318b4ba7/", "Sent (no note)", SENT8),
    ("Delphine ARNAUD", "Amadeus", "People Partner, Amadeus IT Group", "France", "https://www.linkedin.com/in/delphine-arnaud-98364532/", "Sent (no note)", SENT8),
    ("Amandine Crespel", "Amadeus", "Global HR | Talent Development", "Biot, FR", "https://www.linkedin.com/in/amandine-crespel-581a0116/", "Failed (no Connect action exposed)", SENT8),
    ("Florie Gallon", "Amadeus", "Recruitment & Candidate Experience", "Nice, FR", "https://www.linkedin.com/in/floriegallon/", "Failed (no Connect action exposed)", SENT8),
    ("Isabelle Bouvier", "Amadeus", "Senior HRBP | HR Generalist", "Nice, FR", "https://www.linkedin.com/in/isabelle-bouvier-04074aa0/", "Sent (no note)", SENT8),
    ("Cecilia Navarra", "Thales Alenia Space", "Vice President HR", "Cannes, FR", "https://www.linkedin.com/in/cecilia-navarra-110a65/", "Sent (no note)", SENT8),
    ("Odile DAUMONT", "Thales Alenia Space", "HR Business Partner Operational Functions", "Cannes, FR", "https://www.linkedin.com/in/odile-daumont-922ab459/", "Sent (no note)", SENT8),
    ("Alicia Barriga Visiedo", "Amadeus", "Internal Communications Senior Specialist", "Madrid, ES", "https://www.linkedin.com/in/abarrigavisiedo/", "Sent (no note)", SENT8),
    ("Corinne Miran-Bué", "Amadeus", "Associate Director, Head of Global D&I, Wellbeing & EXD PMO", "Nice, FR", "https://www.linkedin.com/in/corinne-miran-bué-b229391/", "Failed (no Connect action exposed)", SENT8),
    ("Alix Boucher", "Amadeus", "Talent Acquisition Specialist - School Relationship", "Nice, FR", "https://www.linkedin.com/in/alix-boucher/", "Sent (no note)", SENT8),
    ("Cristina Arana", "Amadeus", "Corporate Talent & Learning | HRIS & People Analytics", "Nice, FR", "https://www.linkedin.com/in/cristinaarana/", "Failed (no Connect action exposed)", SENT8),
    ("Camille Janet", "Amadeus", "Global People & Culture Business Partner", "Málaga, ES", "https://www.linkedin.com/in/camille-janet-13182616/", "Failed (no Connect action exposed)", SENT8),
    ("Rianne Schaap", "Amadeus", "Talent Acquisition | People & Culture | International HR", "Madrid, ES", "https://www.linkedin.com/in/rianne-schaap-13223856/", "Sent (no note)", SENT8),
    ("Sibylle Lerat", "Thales", "Talent Acquisition Partner", "Toulouse, FR", "https://www.linkedin.com/in/sibylle-lerat-b0b872216/", "Sent (no note)", SENT8),
    ("Manon Marty", "Thales", "Talent Acquisition Team Leader", "Toulouse, FR", "https://www.linkedin.com/in/manon-marty/", "Sent (no note)", SENT8),
    ("Éva Bryche", "Thales", "Talent Acquisition Partner", "Vélizy-Villacoublay, FR", "https://www.linkedin.com/in/éva-bryche-3b88b6209/", "Sent (no note)", SENT8),
    ("Cécilia Roué", "Thales", "Talent Acquisition Partner", "Brest, FR", "https://www.linkedin.com/in/céciliaroué/", "Failed (no Connect action exposed)", SENT8),
    ("Delphine Gall", "Thales", "Talent Acquisition Partner Early Careers", "Paris, FR", "https://www.linkedin.com/in/delphine-gall-2b711116b/", "Sent (no note)", SENT8),
    ("Laetitia T.", "Thales", "Head of Talent Acquisition Campus France", "Paris, FR", "https://www.linkedin.com/in/laetitia-tari/", "Failed (no Connect action exposed)", SENT8),
    ("Iwona Piskulska", "Thales", "Talent Acquisition Team Leader", "Vélizy-Villacoublay, FR", "https://www.linkedin.com/in/iwona-piskulska-a797b615/", "Failed (no Connect action exposed)", SENT8),
    ("Mathieu M.", "Thales", "Director Talent Acquisition France", "Boulogne-Billancourt, FR", "https://www.linkedin.com/in/mathieumotillon/", "Failed (no Connect action exposed)", SENT8),
    ("Émilie Bergamini", "Thales", "Talent Acquisition Partner", "Greater Bordeaux Area, FR", "https://www.linkedin.com/in/émilie-bergamini-ba1b97bb/", "Sent (no note)", SENT8),
]

wb = load_workbook(PATH)
if SHEET in wb.sheetnames:
    ws = wb[SHEET]
    existing_urls = {ws.cell(row=r, column=5).value for r in range(2, ws.max_row + 1)}
else:
    ws = wb.create_sheet(SHEET)
    ws.append(HEADERS)
    hdr_fill = PatternFill("solid", fgColor="1F4E78")
    hdr_font = Font(bold=True, color="FFFFFF", size=11)
    for c, h in enumerate(HEADERS, 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = hdr_fill; cell.font = hdr_font
        cell.alignment = Alignment(vertical="center")
    ws.freeze_panes = "A2"
    existing_urls = set()

thin = Side(style="thin", color="D9D9D9")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
sent_fill = PatternFill("solid", fgColor="EAF7EE")
fail_fill = PatternFill("solid", fgColor="FBEAEA")
skip_fill = PatternFill("solid", fgColor="F2F2F2")

added, skipped = 0, 0
for row in NEW_ROWS:
    url = row[4]
    if url in existing_urls:
        skipped += 1
        continue
    ws.append(row)
    r = ws.max_row
    fill = fail_fill if row[5].startswith("Failed") else sent_fill
    for c in range(1, len(HEADERS) + 1):
        cell = ws.cell(row=r, column=c)
        cell.fill = fill; cell.border = border
        cell.alignment = Alignment(vertical="top", wrap_text=(c == 3))
    existing_urls.add(url)
    added += 1

widths = {"A": 24, "B": 24, "C": 42, "D": 20, "E": 52, "F": 22, "G": 12}
for col, w in widths.items():
    ws.column_dimensions[col].width = w
ws.auto_filter.ref = f"A1:{chr(64+len(HEADERS))}{ws.max_row}"

wb.save(PATH)
print(f"'{SHEET}': added {added}, skipped {skipped} duplicates, {ws.max_row - 1} total tracked")
