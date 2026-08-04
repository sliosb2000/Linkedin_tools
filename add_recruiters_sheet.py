"""Append a 'Recruiters Outreach' sheet to target_companies.xlsx.
ponytail: re-run to regenerate the sheet (drops & recreates it).
Records the recruiter connection requests sent 2026-06-18, 2026-06-23 and 2026-06-26.
2026-06-23 batch was sent note-less: the free-tier monthly personalized-invite
limit was reached (3 left), so those went out without a message.
2026-06-26 batch (47 sends) pivots from pharma/CRO TA toward REMOTE DATA/AI
CONSULTING recruitment: data/AI-specialist recruiters, fractional AI/data talent
partners, life-sciences DS staffing, big consulting-firm TA, and AI-startup talent
partners. All note-less. LinkedIn returned no weekly-cap error (ceiling not hit);
stopped when high-relevance supply ran out rather than spamming low-fit profiles.
2026-07-20 batch (5 sends) continues the remote DS/AI consulting recruitment push:
specialist AI/ML recruiters and startup talent partners found via targeted LinkedIn
people search. All note-less.
2026-07-20 second batch (19 attempts, 17 sent / 2 failed) broadens the search further:
pharma/life-sciences staffing, boutique AI/ML executive search, RPO and offshore
tech-hiring recruiters, and remote-first company talent partners. Two invites
(Vinay S., Mukesh Sangwan) failed with "no usable invite dialog" rather than a
weekly-cap error, consistent with prior findings that the cap never surfaces
explicitly.
2026-07-20 third batch (6 sends, all succeeded) targets AI-lab and robotics/AI-startup
recruiters (Anthropic, Google Intrinsic, Skydio) plus GTM-facing AI startup and
Amazon executive search recruiters. All note-less.
2026-07-20 fourth batch (25 sends, all succeeded) casts the widest net yet: healthcare/
biotech AI recruiters, fintech/insurance/quant TA, e-commerce & product recruiters,
gaming/media recruiters, big-consulting-firm (EY) AI hiring, robotics/AI-lab recruiters
(RAI Institute), and general boutique/agency technical recruiters across US/Canada/UK/
India/France/UAE. All note-less.
2026-07-22 batch (20 sends, all succeeded) narrows to Amazon/AWS ML & AI Ops technical
recruiters specifically, 5 each across Toronto, Montreal, France, and the US. All
note-less. Two picks are close-but-imperfect geo matches (found via LinkedIn's search
location facet, which is unreliable for this account tier): Fatima Cobano Gil is
Spain-based, not France; Abhi Trehan is Seattle-based, not Montreal.
2026-07-23 batch (30 attempted, 24 sent / 6 failed) targets Data Science and AI
automation recruiters across North America (city-keyword sweep: SF, NYC, Toronto,
Boston, Austin, Seattle, Chicago, Denver, Vancouver, LA -- location filter still
unreliable, worked around via city keywords). Failures were all "no usable Connect
action" (profile likely follow-only or already pending), not a weekly-cap signal.
"""
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

SENT = "2026-06-18"
SENT2 = "2026-06-23"
SENT3 = "2026-06-26"
SENT4 = "2026-07-20"
SENT5 = "2026-07-22"
SENT6 = "2026-07-23"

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
    # ---- 2026-06-23 batch: one recruiter per still-uncovered target company (note-less) ----
    ("Meryl Marquié-Recton", "bioMérieux", "EMEA Talent Acquisition Partner (ex-client, warm)", "Lyon, FR", "https://www.linkedin.com/in/meryl-marquié-recton-a2478014/", "Sent (no note)", SENT2),
    ("Georgia Rizoulis", "Roche", "Strategic Talent Acquisition Partner", "Toronto, CA", "https://www.linkedin.com/in/georgia-rizoulis-5241b430/", "Sent (no note)", SENT2),
    ("Jennie Hang", "Novartis", "Senior TA Business Partner – R&D", "San Diego, US", "https://www.linkedin.com/in/jenniehang/", "Sent (no note)", SENT2),
    ("Lisa Ishihara", "Servier", "Talent Recruiter – R&D / Industrial", "Paris, FR", "https://www.linkedin.com/in/lisa-ishihara-hr/", "Sent (no note)", SENT2),
    ("Shannon Cavanagh", "Bayer", "Talent Acquisition Manager (Canada)", "Toronto, CA", "https://www.linkedin.com/in/scavanagh/", "Sent (no note)", SENT2),
    ("Sandy Fong", "Apotex", "Senior Talent Acquisition Partner (ex-Eli Lilly)", "Toronto, CA", "https://www.linkedin.com/in/fongsandy/", "Sent (no note)", SENT2),
    ("Ellen Klizos", "CSL (Behring)", "Talent Acquisition Partner – R&D / AI & Analytics", "New Jersey, US", "https://www.linkedin.com/in/ellen-klizos-5665393/", "Sent (no note)", SENT2),
    ("Cassie Charleston", "GE HealthCare", "Talent Acquisition Partner", "Naperville, US", "https://www.linkedin.com/in/cassiecharleston/", "Sent (no note)", SENT2),
    ("Remya Sankar", "CVS Health", "Talent Acquisition Partner – Corporate", "Boston, US", "https://www.linkedin.com/in/remya-sankar/", "Sent (no note)", SENT2),
    ("Vincent Graziano", "IQVIA", "Senior Recruiter, TA – Life Sciences / CRA", "New Jersey, US", "https://www.linkedin.com/in/vgraziano/", "Sent (no note)", SENT2),
    ("Carmen Hoehn Alberigi", "Pfizer", "Senior AI/ML Talent Advisor – R&D", "San Francisco, US", "https://www.linkedin.com/in/carmenhoehn/", "Sent (no note)", SENT2),
    ("Sabrina Diaf", "AIXIAL Group", "Talent Acquisition Manager – CRO / biometrics", "Paris, FR", "https://www.linkedin.com/in/sabrina-diaf-22b74058/", "Sent (no note)", SENT2),
    ("Sandrine Lancet", "ELCA Group", "Senior Manager Talent Acquisition / HRBP", "Geneva, CH", "https://www.linkedin.com/in/sandrine-lancet-0186b92/", "Sent (no note)", SENT2),
    ("Steve Stiles", "Connect Life Sciences", "Recruitment Team Lead (clinical/biometrics)", "Boston, US", "https://www.linkedin.com/in/steve-stiles-recruiting1975/", "Sent (no note)", SENT2),
    ("Moudy Bakr", "TELUS Digital (AI Business)", "Talent Acquisition Consultant – AI", "Poland", "https://www.linkedin.com/in/moudy-bakr-3780a4215/", "Sent (no note)", SENT2),
    ("Nina M.", "Roche Diagnostics", "Global TA Partner – in-vitro diagnostics", "UK", "https://www.linkedin.com/in/nina-miles/", "Sent (no note)", SENT2),
    # ---- 2026-06-23 (cont.): additional recruiters per company (note-less, "until rate limit" run) ----
    ("Clémentine Nicolas", "bioMérieux", "Talent Acquisition Partner", "Lyon, FR", "https://www.linkedin.com/in/clémentine-nicolas-435b1085/", "Sent (no note)", SENT2),
    ("Lauren Kirkconnell", "Novartis", "Sr TA Business Partner – Commercial Sales NA", "Savannah, US", "https://www.linkedin.com/in/lauren-kirkconnell-cpsp-83334875/", "Sent (no note)", SENT2),
    ("Adrienne Fragomeni", "Novartis", "TA Business Partner – Technical Operations", "US", "https://www.linkedin.com/in/adrienne-fragomeni/", "Sent (no note)", SENT2),
    ("Christina W.", "Bayer", "Global Executive Search & Talent Acquisition", "St. Louis, US", "https://www.linkedin.com/in/christinawatts1/", "Sent (no note)", SENT2),
    ("Filomena DiPierdomenico", "Bayer", "Senior TA Advisor & Principal Recruiter", "Toronto, CA", "https://www.linkedin.com/in/filomena-dipierdomenico-b4655651/", "Sent (no note)", SENT2),
    ("Ana Pavelić", "Novartis (Lek/Sandoz)", "Talent Acquisition Partner", "Ljubljana, SI", "https://www.linkedin.com/in/anapavelic/", "Sent (no note)", SENT2),
    ("Priyanka Mehta", "Novartis", "Sr Talent Acquisition Business Partner", "Hyderabad, IN", "https://www.linkedin.com/in/priyanka-mehta-65468268/", "Sent (no note)", SENT2),
    ("Sandrine Silvestre-Amar", "Bayer Crop Science", "TA Expert / Sr TA Business Partner", "Lyon, FR", "https://www.linkedin.com/in/sssilv/", "Sent (no note)", SENT2),
    ("Rashima Sharma Mahendru", "Apotex", "Senior TA Partner (via AMS)", "Toronto, CA", "https://www.linkedin.com/in/rashima-sharma-mahendru-99266a4/", "Sent (no note)", SENT2),
    ("Chandni Arora", "Apotex", "Sr TA Business Partner", "Toronto, CA", "https://www.linkedin.com/in/chandni-arora-rpr-8593365a/", "Sent (no note)", SENT2),
    ("Stephanie Sigan", "CSL (Behring)", "Senior TA Consultant – Biopharma", "Chicago, US", "https://www.linkedin.com/in/stephanie-sigan-phr-31180514/", "Sent (no note)", SENT2),
    ("Pompa Das", "GE HealthCare", "Talent Acquisition Partner", "Bengaluru, IN", "https://www.linkedin.com/in/pompa-das-09444932/", "Sent (no note)", SENT2),
    ("Roohi Saraff", "CVS Health", "Sr Analyst TA – Data/Tech early careers", "Rhode Island, US", "https://www.linkedin.com/in/roohi-saraff-b96492236/", "Sent (no note)", SENT2),
    ("Tara de Jonge", "Roche", "Director, Talent Acquisition Canada", "Canada", "https://www.linkedin.com/in/taradejonge/", "Sent (no note)", SENT2),
    ("Elena Ristić", "ELCA Group", "TA Specialist – IT / Data", "Geneva, CH", "https://www.linkedin.com/in/elena-ristić-1a040b18b/", "Sent (no note)", SENT2),
    ("Pankaj S.", "Sanofi", "Global TA Partner – AI/ML/Data Science", "Hyderabad, IN", "https://www.linkedin.com/in/pankaj-s-258b9368/", "Sent (no note)", SENT2),
    ("Rinat Nazmutdinov", "Sanofi", "TA Partner – Digital, Data & AI", "London, UK", "https://www.linkedin.com/in/rinatnaz/", "Sent (no note)", SENT2),
    ("Paula Ponticorvo", "Sanofi", "Talent Acquisition Partner", "Barcelona, ES", "https://www.linkedin.com/in/paulaponticorvo/", "Sent (no note)", SENT2),
    ("Erin-Ashley Talucci", "AstraZeneca", "Global Talent Acquisition Partner", "Toronto, CA", "https://www.linkedin.com/in/erin-ashley-talucci-mped-b5058765/", "Sent (no note)", SENT2),
    ("Joanna Qu", "AstraZeneca", "R&D Global TA / Intelligence / Analytics", "Toronto, CA", "https://www.linkedin.com/in/joannaqurecruitment/", "Sent (no note)", SENT2),
    ("George Perez", "Sanofi (Cielo RPO)", "Life Sciences Recruiter", "North Carolina, US", "https://www.linkedin.com/in/george-perez-9b27b5194/", "Sent (no note)", SENT2),
    ("Sachin Prasad", "Sanofi", "Talent Acquisition Sourcer", "Hyderabad, IN", "https://www.linkedin.com/in/sachin-prasad-0905b1163/", "Sent (no note)", SENT2),
    ("Sarah Beaton", "Eli Lilly Canada (Brunel RPO)", "Talent Advisor / RPO Team Lead", "Toronto, CA", "https://www.linkedin.com/in/sarahbeaton/", "Sent (no note)", SENT2),
    ("Conor Cronin", "Eli Lilly", "Manager – Talent Acquisition Recruiter", "Cork, IE", "https://www.linkedin.com/in/conorjohncronin/", "Sent (no note)", SENT2),
    ("Manvendra Singh", "Eli Lilly", "Senior Manager – Talent Acquisition", "Bengaluru, IN", "https://www.linkedin.com/in/manvendrasngh/", "Sent (no note)", SENT2),
    ("Anisha Jain Bardhan", "Merck (IBM RPO)", "Global Talent Acquisition Partner", "Canada", "https://www.linkedin.com/in/anisha-jain-bardhan/", "Sent (no note)", SENT2),
    ("Michelle Le Marquand", "Klick", "Director, Talent Acquisition", "Mississauga, CA", "https://www.linkedin.com/in/mlemarquand/", "Sent (no note)", SENT2),
    ("Julie Rightmyer", "ICON plc", "Senior Manager – Global Talent Acquisition", "Philadelphia, US", "https://www.linkedin.com/in/julierightmyer/", "Sent (no note)", SENT2),
    ("Amani Yousef", "ICON plc", "Talent Acquisition Business Partner (EMEA)", "Reading, UK", "https://www.linkedin.com/in/amani-yousef-83ab25167/", "Sent (no note)", SENT2),
    ("Jypson Jose", "ICON plc", "Talent Acquisition Business Partner", "Bengaluru, IN", "https://www.linkedin.com/in/jypsonjose/", "Sent (no note)", SENT2),
    ("Mai Takanashi", "ICON plc", "Talent Acquisition Business Partner – Clinical Ops", "Tokyo, JP", "https://www.linkedin.com/in/mai-takanashi/", "Sent (no note)", SENT2),
    ("Chitra Mangra", "Roche/Genentech", "Executive Talent Strategy Partner (Global, R&D)", "Mississauga, CA", "https://www.linkedin.com/in/chitra-mangra-54a6923/", "Sent (no note)", SENT2),
    ("Puay Kua", "Roche/Genentech", "Strategic Talent Acquisition Partner", "San Francisco, US", "https://www.linkedin.com/in/puaykua/", "Sent (no note)", SENT2),
    ("Shannon Noonan", "Roche/Genentech", "Early in Career Partner (Americas)", "San Francisco, US", "https://www.linkedin.com/in/shannon-noonan/", "Sent (no note)", SENT2),
    ("Erin Killeen", "Pfizer", "R&D Talent Acquisition Lead (Oncology/I&I/Clin Dev)", "Philadelphia, US", "https://www.linkedin.com/in/erin-recruits/", "Sent (no note)", SENT2),
    ("Rick Lustig", "Pfizer", "TA Manager – R&D (Oncology/Vaccines/I&I)", "New Jersey, US", "https://www.linkedin.com/in/ricklustig/", "Sent (no note)", SENT2),
    ("Mariangela DiMatteo", "CVS Health (Oak Street)", "Healthcare Recruiter, Talent Acquisition", "Hartford, US", "https://www.linkedin.com/in/mariangela-dimatteo-352702/", "Sent (no note)", SENT2),
    # Attempted but LinkedIn would not open an invite dialog (follow/locked):
    ("Matt O'Donnell", "AstraZeneca", "Global Executive Talent Scout R&D", "Boston, US", "https://www.linkedin.com/in/mattodonnell1/", "Failed – no invite dialog", ""),
    ("Suresh Kolahalam", "Eli Lilly", "Associate Director – Talent Acquisition", "Hyderabad, IN", "https://www.linkedin.com/in/sureshkolahalam/", "Failed – no Connect action", ""),
    # Not contacted 2026-06-23 (no fit found): BNP Paribas (no Canada recruiter in network;
    # value was ESILV alumni referral pool, not TA), MEDiSTRAVA/Inizio (no recruiter surfaced).
    # ---- 2026-06-26 batch: REMOTE DATA/AI CONSULTING recruitment targets (note-less) ----
    # Data/AI-specialist recruiters
    ("Luke Johnson", "Data Scout Recruiting", "Founder / Data Recruiter – DS/ML/AI agency (remote USA/CAN)", "Waterloo, CA", "https://www.linkedin.com/in/luke-johnson-6a832167/", "Sent (no note)", SENT3),
    ("Spiro Michas", "Aveema", "Sr Recruiting & Staffing Leader – BioPharma Data Science & Analytics (fractional/contract)", "Philadelphia, US", "https://www.linkedin.com/in/smichas/", "Sent (no note)", SENT3),
    ("Diane Thorburn", "Practice Better", "Staff TA Partner – Technical (DS/AI/ML, Remote Ready)", "Ottawa, CA", "https://www.linkedin.com/in/diane-thorburn/", "Sent (no note)", SENT3),
    ("Corey Abramowitz", "Rarefind Recruiting", "Recruiter – Biotech/Biopharma + AI/digital (retained/contingent/fractional)", "New York, US", "https://www.linkedin.com/in/coreit/", "Sent (no note)", SENT3),
    # AI/ML talent partners & boutique staffing founders
    ("Mabel Espeche", "Kantic", "Founder / AI Talent Partner – GenAI engineers & data scientists", "Cordoba, AR", "https://www.linkedin.com/in/mabel-espeche/", "Sent (no note)", SENT3),
    ("Eti Shubaev", "Affinity.co", "Sr Fractional Recruiter – AI/ML focus", "Toronto, CA", "https://www.linkedin.com/in/etisepia/", "Sent (no note)", SENT3),
    ("Yuliia Kozerenko", "array talent", "Talent Partner – AI/ML (VC-backed startups)", "Alicante, ES", "https://www.linkedin.com/in/yuliia-kozerenko/", "Sent (no note)", SENT3),
    ("Steven So", "Emerald AI", "Head of People & Talent (NVIDIA-backed AI company)", "Toronto, CA", "https://www.linkedin.com/in/stevenso/", "Sent (no note)", SENT3),
    ("Robert Tabios", "Swoon", "Senior Recruiter – talent & consulting firm", "Toronto, CA", "https://www.linkedin.com/in/roberttabios/", "Sent (no note)", SENT3),
    ("Rup Jolly", "Acquird.io", "Founder & Recruiter – technical talent for startups", "Toronto, CA", "https://www.linkedin.com/in/rupjolly/", "Sent (no note)", SENT3),
    ("Neil Wiseman", "Wiseman Talent / Top Tier", "Founder / Technical Recruiter – AI integration", "Toronto, CA", "https://www.linkedin.com/in/nwiseman/", "Sent (no note)", SENT3),
    ("Zubair Khan", "Agile Staffing", "Founder & Lead Recruiter – Tech / AI-ML", "Toronto, CA", "https://www.linkedin.com/in/zubairrecruitment/", "Sent (no note)", SENT3),
    ("Anusha Arshad", "Conselance", "Founder / Head Recruiter – Tech & Healthcare (Canada/USA)", "Toronto, CA", "https://www.linkedin.com/in/anusha-arshad-a01352139/", "Sent (no note)", SENT3),
    # Big consulting-firm TA (remote delivery)
    ("Yvonne Hale", "CGI", "Manager – Talent Acquisition (IT/business consulting)", "Ottawa, CA", "https://www.linkedin.com/in/yvonne-hale/", "Sent (no note)", SENT3),
    ("Bibina Nikhil", "CGI", "Senior Talent Acquisition Partner (IT consulting)", "Toronto, CA", "https://www.linkedin.com/in/bibinanikhil/", "Sent (no note)", SENT3),
    ("Pragya G.", "Tata Consultancy Services", "Director / Natl Mgr TA – Analytics & Experienced Hiring", "Toronto, CA", "https://www.linkedin.com/in/pragsgupta/", "Sent (no note)", SENT3),
    ("Jayan Chhaya", "Infosys", "Practice Lead – Talent Acquisition (US Digital / AI)", "Toronto, CA", "https://www.linkedin.com/in/jkchhaya/", "Sent (no note)", SENT3),
    ("Ashish Tiwari", "Capgemini", "Recruitment Manager – TA (Analytics/Cloud/AI)", "Pune, IN", "https://www.linkedin.com/in/ashishtiwari-talentacquistion/", "Sent (no note)", SENT3),
    ("Adrian Campeanu", "Maplesoft Group (SEB)", "Technology Recruiter / Headhunter – DS/ML/AI", "Canada", "https://www.linkedin.com/in/adrian-campeanu-17378012/", "Sent (no note)", SENT3),
    ("Gautam Pathak", "Randstad Canada", "TA Specialist – Finance/IT (data/risk reqs; weakest fit)", "Toronto, CA", "https://www.linkedin.com/in/pathakgautam/", "Sent (no note)", SENT3),
    # Round 2 – data/AI & talent-intelligence recruiters
    ("Saba Rahman", "Cognizant", "Sr TA Partner – AI/ML, Life Sciences (NA, remote)", "Toronto, CA", "https://www.linkedin.com/in/rahmansaba0918/", "Sent (no note)", SENT3),
    ("Rami Tellou", "Freelance (ex-CIBC/AMS)", "TA & Talent Intelligence Consultant – Tech", "Toronto, CA", "https://www.linkedin.com/in/ramitellou/", "Sent (no note)", SENT3),
    ("Kate Zlatkina", "KUBRA", "Technical TA & Intelligence Partner – DS/AI/ML, pharma", "Toronto, CA", "https://www.linkedin.com/in/kate-zlatkina/", "Sent (no note)", SENT3),
    ("Santiago Gorosito", "Aloware / Talent Pulse", "Sr Technical Recruiter – remote tech (NA/LATAM)", "Scottsdale, US", "https://www.linkedin.com/in/santigorositorecruiter/", "Sent (no note)", SENT3),
    # Round 3 – AI/ML exec search + in-house AI-data TA
    ("Nicolas Cambi", "Executive Search Partners", "Executive Recruiter – Quant/ML/Data Science", "Boston, US", "https://www.linkedin.com/in/nicolas-cambi-703b5332/", "Sent (no note)", SENT3),
    ("Jason Breines", "Nebius", "Sr Technical Recruiter – ML/AI infra (ex-Meta AI/ML sourcer)", "New York, US", "https://www.linkedin.com/in/jason-breines-619a4411/", "Sent (no note)", SENT3),
    ("Abhishek Gupta", "Redpin (ex-Talent Analytica)", "Global Head of TA – Data Science exec search", "Hyderabad, IN", "https://www.linkedin.com/in/abhishekgupta276/", "Sent (no note)", SENT3),
    ("Alain Robineau", "Jane App", "Staff TA Partner – Data/ML, AI-enabled recruiting", "Ottawa, CA", "https://www.linkedin.com/in/alainrobineau/", "Sent (no note)", SENT3),
    ("Vinny Lussoke", "Manulife", "Manager – TA Technology NA (AI/ML/Data)", "Toronto, CA", "https://www.linkedin.com/in/vinnylussoke/", "Sent (no note)", SENT3),
    ("Aloysius Michael", "PwC Canada (ex-Accenture/Capgemini)", "TA Advisor – Data Science / consulting", "Toronto, CA", "https://www.linkedin.com/in/aloysius-michael/", "Sent (no note)", SENT3),
    ("Kyle Ybarra", "Empower Pharmacy (ex-Amazon)", "Lead Technical Recruiter – remote DS/MLE", "San Diego, US", "https://www.linkedin.com/in/kybarra/", "Sent (no note)", SENT3),
    ("Omair Ahmad", "Spotify", "Senior Technical Recruiter – Tech/Data", "London, UK", "https://www.linkedin.com/in/omairahmad1/", "Sent (no note)", SENT3),
    # Round 4 – fractional AI/data talent partners + life-sciences DS staffing
    ("Patrick R. Bitoumbou", "CDAO Services", "Fractional Head of Talent – AI/Data (FR/EN, remote CA/US)", "Montreal, CA", "https://www.linkedin.com/in/patrick-r-bitoumbou-29671875/", "Sent (no note)", SENT3),
    ("Chinmay Jagtiani", "Microsoft AI / Coffee Room Consulting", "Sr TA – AI/ML (fractional)", "Vancouver, CA", "https://www.linkedin.com/in/chinmay-jagtiani-cj-b-e-mba-b3512812/", "Sent (no note)", SENT3),
    ("Lorraine Atik", "World Tech Recruiting", "Founder / Fractional Talent Partner – AI/ML SaaS (FR/EN/ES)", "Ottawa, CA", "https://www.linkedin.com/in/lorraineatik/", "Sent (no note)", SENT3),
    ("Smruti Kulkarni", "DB E.C.O. / Thrively", "TA Partner – Life Sciences & AI/ML (fractional)", "SF Bay, US", "https://www.linkedin.com/in/smruti-kulkarni/", "Sent (no note)", SENT3),
    ("Derek Pyper", "Biotech Recruiters", "Principal – Genomics & Bioinformatics recruiting", "Nashville, US", "https://www.linkedin.com/in/dpyper/", "Sent (no note)", SENT3),
    ("Dwarakamai Swathi", "ACL Digital", "Lead US TAG – Life Sciences recruitment", "Vijayawada, IN", "https://www.linkedin.com/in/dwarakamai-swathi-2b4310249/", "Sent (no note)", SENT3),
    # Round 5 – AI-startup talent partners
    ("Richard Altamura", "Agentic Alpha Partners", "Partner – AI startup talent (Seed→C, LLM/RAG/agents)", "New York, US", "https://www.linkedin.com/in/raltamura/", "Sent (no note)", SENT3),
    ("David Kharrazi", "Arcadia", "Principal Technical Recruiter – AI/ML (incl. Toronto roles)", "New York, US", "https://www.linkedin.com/in/david-kharrazi/", "Sent (no note)", SENT3),
    ("Nishtha Khanna", "PwC Canada", "ex-Experienced TA – Data Analytics consulting", "Toronto, CA", "https://www.linkedin.com/in/nishtha-khanna-69877346/", "Sent (no note)", SENT3),
    ("Dineke Mulder", "Impact First Tech", "Founder / Tech Recruiter – AI startups", "Haarlem, NL", "https://www.linkedin.com/in/dinekemulder/", "Sent (no note)", SENT3),
    ("Rashmi P.", "ex-Google/Ericsson", "Sr TA Partner – IT/Analytics/Data Science", "Halifax, CA", "https://www.linkedin.com/in/rashmi-p-9aa954b9/", "Sent (no note)", SENT3),
    # Round 6 – Toronto fractional talent / AI-hiring founders
    ("Neha Khurram", "Coach Neha Khurram", "Fractional Head of Talent (tech/startups)", "Toronto, CA", "https://www.linkedin.com/in/neha-khurram/", "Sent (no note)", SENT3),
    ("Julien Gagnier", "Virvell", "Founder/CEO (Voice AI for hiring) + Fractional HR (FR/EN)", "Toronto, CA", "https://www.linkedin.com/in/juliengagnier/", "Sent (no note)", SENT3),
    ("Nikko Iannantuono", "IQ PARTNERS", "Director Client Services – Technology (data/AI/security search)", "Toronto, CA", "https://www.linkedin.com/in/nikko-iannantuono-53b6aab5/", "Sent (no note)", SENT3),
    ("Himani S", "IntelliPro", "Recruiter – AI/Big Data/Cloud, US & Canada (ex-data analyst)", "Toronto, CA", "https://www.linkedin.com/in/himanihimani/", "Sent (no note)", SENT3),
    # ---- 2026-06-26 EXPANDED-SCOPE continuation: general data/AI/tech recruiters & staffing ----
    # (user asked to push to the weekly cap; LinkedIn returned NO cap error even at 72 sends/day)
    ("Tina Lieu", "Vision Talent / Jarvis Consulting", "Talent Advisor – Databricks/Data/AI/Cloud", "Toronto, CA", "https://www.linkedin.com/in/tinalieu/", "Sent (no note)", SENT3),
    ("Priyal Maniar", "Infosys", "Sr Technical Recruiter – SAP/Cloud/Data Eng (AI-driven)", "Toronto, CA", "https://www.linkedin.com/in/priyal-maniar-07a07996/", "Sent (no note)", SENT3),
    ("Jishnu Jayaramachandran", "Microsoft / AMS", "Technical Recruiter – Data Center/Cloud Ops", "Toronto, CA", "https://www.linkedin.com/in/jishnujayaramachandran/", "Sent (no note)", SENT3),
    ("Shahrukh Khan", "Alltech Consulting", "Sr Recruiter – Python/Cloud/AI/Data", "Montreal, CA", "https://www.linkedin.com/in/shahrukh-khan-190838175/", "Sent (no note)", SENT3),
    ("David Osei-Kwaku", "JJE Consulting", "Recruiter – Data/AI/Cloud (specialist agency)", "London, UK", "https://www.linkedin.com/in/david-osei-kwaku-90178727/", "Sent (no note)", SENT3),
    ("Nicholas C. Grant", "Braze (ex-BenchSci/Shakepay)", "Sr Technical Recruiter – SWE/Data/ML", "Toronto, CA", "https://www.linkedin.com/in/nicholascgrant/", "Sent (no note)", SENT3),
    ("Diana Francis", "LinkedIn (ex-Meta AI)", "Sr AI/ML Specialist Sourcer", "SF Bay, US", "https://www.linkedin.com/in/diana-francis-43664146/", "Sent (no note)", SENT3),
    ("Nikhil Bhatnagar", "Sensation Business Consulting", "Technical Recruiter – remote AI/GenAI/Data contract", "Victoria, CA", "https://www.linkedin.com/in/nikhil-bhatnagar-b327a7207/", "Sent (no note)", SENT3),
    ("Shervan Vafa", "Mistplay (ex-Amazon/TD)", "Head of Data & Analytics (DS hiring leader)", "Toronto, CA", "https://www.linkedin.com/in/vafasherv/", "Sent (no note)", SENT3),
    ("Riley King", "TekRek", "Co-Founder/Director – AI/Data/SW Eng recruitment", "Toronto, CA", "https://www.linkedin.com/in/rileytekrek/", "Sent (no note)", SENT3),
    ("Ursula Singh", "Sud Recruiting", "Sr Executive Recruiter – GenAI/Data Science/BI", "New York, US", "https://www.linkedin.com/in/ursulasingh/", "Sent (no note)", SENT3),
    ("Guy Gomis", "Brainworks", "SVP/Partner – Tech/Data/AI executive search", "New Jersey, US", "https://www.linkedin.com/in/guy-gomis-4836a9/", "Sent (no note)", SENT3),
    ("Daniel Curtin", "nitruc", "Executive Tech Recruiter – AI/ML/DS/Cloud", "New York, US", "https://www.linkedin.com/in/danielcurtin/", "Sent (no note)", SENT3),
    ("John Xu", "Scotiabank (ex-RBC/Huawei)", "Sr Mgr TA – AI/ML/Data Analytics", "Vaughan, CA", "https://www.linkedin.com/in/johnxinweixu/", "Sent (no note)", SENT3),
    ("Vicky Merchant", "Onica / Rackspace", "Executive Search Mgr – AI/ML/MLOps/cloud", "Toronto, CA", "https://www.linkedin.com/in/vickymerchant/", "Sent (no note)", SENT3),
    ("Ishika Hastir", "Co-operators", "Sr TA Leader – technical/AI-enabled recruiting", "Toronto, CA", "https://www.linkedin.com/in/ishikahastir/", "Sent (no note)", SENT3),
    ("JingYao Lin", "UniSysTech Consulting", "IT Recruiter", "Toronto, CA", "https://www.linkedin.com/in/jingyao-lin-13a5b684/", "Sent (no note)", SENT3),
    ("Yogesh Arora", "YuJa (ex-TMC)", "TA Specialist – IT/Engineering", "Toronto, CA", "https://www.linkedin.com/in/yogesh-arora-4bb818161/", "Sent (no note)", SENT3),
    ("Amita Bhatnagar", "WilsonHCG (RPO)", "Talent Attraction Specialist – tech", "Toronto, CA", "https://www.linkedin.com/in/amita-bhatnagar-4730915b/", "Sent (no note)", SENT3),
    ("Yvonne Huang", "Synapse (ex-Huawei Noah's Ark)", "Sr Recruiter – AI/ML/DL/NLP/CV", "Vancouver, CA", "https://www.linkedin.com/in/yvonne-huang-cn-ca/", "Sent (no note)", SENT3),
    ("Antony Varghese", "HomeEquity Bank (ex-Vaco)", "Sr Recruiter – tech/Data Eng/ML/DS", "Toronto, CA", "https://www.linkedin.com/in/antony-varghese-3bbab815/", "Sent (no note)", SENT3),
    ("Paul Park", "Lime", "Staff Technical Recruiter – Eng/ML/Data", "New York, US", "https://www.linkedin.com/in/paulparktor/", "Sent (no note)", SENT3),
    ("Pravin Augustine", "Poshmark", "Staff Tech Recruiter – ML Engineers", "Chennai, IN", "https://www.linkedin.com/in/pravin-augustine/", "Sent (no note)", SENT3),
    ("Gila Mann", "Klue", "Sr Talent Partner – AI Ops & Eng (AI-powered TA)", "Vancouver, CA", "https://www.linkedin.com/in/gilamann/", "Sent (no note)", SENT3),
    ("Kiana Lo", "David AI (ex-Zoox/Embark)", "Sr Technical Recruiter – ML/AI engineering", "SF Bay, US", "https://www.linkedin.com/in/kiana-lo/", "Sent (no note)", SENT3),
    # ---- 2026-06-26 batch incl. DATA SCIENTISTS (peers, DS leaders/hiring mgrs, life-sci DS) + more recruiters ----
    ("Hamed Shahir", "Siteimprove", "Head of AI & Data Science (DS hiring leader)", "Toronto, CA", "https://www.linkedin.com/in/hamed-shahir/", "Sent (no note)", SENT3),
    ("Theebak Sothilingam", "Venterra Realty", "Director, Data Science (hiring leader)", "Toronto, CA", "https://www.linkedin.com/in/theebak-sothilingam/", "Sent (no note)", SENT3),
    ("Henry Wang", "TD", "Head of AI Innovation Lab / Dir AI/ML (hiring leader)", "Toronto, CA", "https://www.linkedin.com/in/henry-wang-a5407b4a/", "Sent (no note)", SENT3),
    ("Ary Bressane", "Aspen Technology", "Sr Director of Data Science (hiring leader)", "Montreal, CA", "https://www.linkedin.com/in/arybressane/", "Sent (no note)", SENT3),
    ("Ammar Rashed", "Keak", "Head of Data Science, PhD", "Canada", "https://www.linkedin.com/in/ammarrashed/", "Sent (no note)", SENT3),
    ("Jose Carlos Bozelli Jr", "Independent Consultant", "Omics Data Science consultant – biotech/pharma (life-sci niche)", "Hamilton, CA", "https://www.linkedin.com/in/jose-carlos-bozelli-jr-9b2a4181/", "Sent (no note)", SENT3),
    ("Gwang Jin Kim", "Freelance", "Bioinformatics/DS consultant – genomics, AI/ML life sciences", "Zurich, CH", "https://www.linkedin.com/in/gwangjin/", "Sent (no note)", SENT3),
    ("Xavier Tizon", "xvrtzn", "Data Scientist – Pharma/Life Sciences/Biomedical", "Dijon, FR", "https://www.linkedin.com/in/xtizon/", "Sent (no note)", SENT3),
    ("Negar Taherian", "Nestlé", "Senior Data Scientist (same client as Benjamin's Nestlé work)", "Toronto, CA", "https://www.linkedin.com/in/negar-taherian-a7510212a/", "Sent (no note)", SENT3),
    ("Pengyu Wang", "Phreesia (ex-Shopify)", "Data Scientist & MLE – AI Agents", "Toronto, CA", "https://www.linkedin.com/in/pengyupatrik/", "Sent (no note)", SENT3),
    ("Jerry (Jia) Yu", "Manulife", "Data Scientist / ML Engineer", "Kitchener, CA", "https://www.linkedin.com/in/jerry-yu-ds/", "Sent (no note)", SENT3),
    ("Mohammad Khodadad", "BASF", "ML Scientist / Data Scientist – AI for biology/chemistry", "Toronto, CA", "https://www.linkedin.com/in/mohammad-khodadad-b5bba1179/", "Sent (no note)", SENT3),
    ("Sadegh Sheikhaei", "FutureCite", "Data Scientist / MLE – LLMs/MLOps", "Richmond Hill, CA", "https://www.linkedin.com/in/sadegh-sheikhaei/", "Sent (no note)", SENT3),
    ("Prachi Singla", "Fynite Corp.", "ML Engineer / Data Scientist", "Toronto, CA", "https://www.linkedin.com/in/prachi-singla-3b20909a/", "Sent (no note)", SENT3),
    ("Shubham Gupta (Shaun)", "Iris Software", "Technical Recruiter – BFSI / AI-ML", "Toronto, CA", "https://www.linkedin.com/in/gargshaun/", "Sent (no note)", SENT3),
    ("Arun Akula", "Motorola (ex-Meta)", "Technical Recruiter – Engineering & AI/ML", "Vancouver, CA", "https://www.linkedin.com/in/arungakula/", "Sent (no note)", SENT3),
    ("Jeff Vadukumcherry", "Netflix", "AI/ML Recruiting – eng & research", "Chicago, US", "https://www.linkedin.com/in/jeffvadukumcherry/", "Sent (no note)", SENT3),
    ("Awais Khan", "Adastra (ex-NTT DATA)", "Sr TA Specialist – AI/ML/Cyber/Eng", "Canada", "https://www.linkedin.com/in/awais-khan-833962243/", "Sent (no note)", SENT3),
    ("Anum Ali", "TD (Layer 6 AI)", "Sr Talent Acquisition Partner – AI, ML & Research", "Canada", "https://www.linkedin.com/in/anum-muhammad-ali/", "Sent (no note)", SENT3),
    ("Riad Bazzo", "Cerebras", "Sr Technical Recruiter – AI infrastructure / ML systems", "Toronto, CA", "https://www.linkedin.com/in/riad-bazzo-478567130/", "Sent (no note)", SENT3),
    ("Jess Coughlin", "Syndesus", "Technical Recruiter – AI/ML & Engineering (US/Canada)", "Kitchener, CA", "https://www.linkedin.com/in/jess-coughlin-9331b689/", "Sent (no note)", SENT3),
    ("Ali Assafiri", "ex-KPMG Data Science", "Head of AI Projects (DS leader/consultant)", "Canada", "https://www.linkedin.com/in/ali-assafiri/", "Sent (no note)", SENT3),
    ("Amir Ketata", "D2D Analytics", "CEO/Architect – GenAI/ML/Data, remote (FR/EN)", "Ottawa, CA", "https://www.linkedin.com/in/amir-ketata/", "Sent (no note)", SENT3),
    # ---- 2026-07-20 batch: specialist AI/ML recruiters and startup talent partners ----
    ("Priyanka Rishi", "AI71 (ex-McKinsey)", "Executive Recruiter & Talent Advisor – Consulting, AI & Tech", "Dubai, AE", "https://www.linkedin.com/in/prishi/", "Sent (no note)", SENT4),
    ("David H.", "Unearth Talent", "Co-Founder & ML Recruiter – Data Science/AI Research", "United Kingdom", "https://www.linkedin.com/in/david-h-719a029a/", "Sent (no note)", SENT4),
    ("Debora Rubin", "BNV Recruiting", "Talent Partner to VC-Backed Startups – FinTech, AI & SaaS", "Toronto, CA", "https://www.linkedin.com/in/deborarubin/", "Sent (no note)", SENT4),
    ("Megha Pathak", "Databricks", "Recruiting – Software Engineering & AI", "New York City, US", "https://www.linkedin.com/in/meghapathak/", "Sent (no note)", SENT4),
    ("Tribeni Mazumdar", "Capital One", "Recruiting – Machine Learning and AI", "Bengaluru, IN", "https://www.linkedin.com/in/tribeni-mazumdar-401a53115/", "Sent (no note)", SENT4),
    # ---- 2026-07-20 second batch: broader sweep of AI/ML, pharma & remote-first recruiters ----
    ("Harini Madireddy", "KoreRPO", "Recruiter – IT/Engineering/Life Sciences RPO", "Hyderabad, IN", "https://www.linkedin.com/in/harini-madireddy-2270a8187/", "Sent (no note)", SENT4),
    ("Ridha Lachhab", "QCS Staffing", "Talent Magnet – Pharma & Life Sciences", "Raleigh, US", "https://www.linkedin.com/in/scot-in-the-carolinas/", "Sent (no note)", SENT4),
    ("Vinay S.", "Unicon Pharma Inc", "Life Sciences & Pharma Hiring Professional", "Hyderabad, IN", "https://www.linkedin.com/in/vinay-s-a06a15105/", "Failed – no invite dialog", SENT4),
    ("Lori F.", "Arcadia", "Senior Technical Recruiter – Startups/Scaleups, AI/ML", "Toronto, CA", "https://www.linkedin.com/in/lorifung/", "Sent (no note)", SENT4),
    ("Glen Burrows", "Strive Recruitment", "Senior Recruitment Specialist", "Vancouver, CA", "https://www.linkedin.com/in/glenburrows1/", "Sent (no note)", SENT4),
    ("Chris Beers", "TechKnow Search", "Founder – Executive Search, AI/ML/Cloud/Data Eng", "Toronto, CA", "https://www.linkedin.com/in/chrisbeers/", "Sent (no note)", SENT4),
    ("Faiza Razi", "Logan Talent / ElitePath Consulting", "Global TA & Executive Search Leader – AI, SaaS, Finance", "Toronto, CA", "https://www.linkedin.com/in/faiza-razi/", "Sent (no note)", SENT4),
    ("Stéphane St-Louis", "Talent4Tech", "Bilingual Sr TA Specialist – Cloud, AI, DevOps, SRE", "Canada", "https://www.linkedin.com/in/sstlouis1/", "Sent (no note)", SENT4),
    ("Ryan DiRuzza", "Johnson & Johnson", "TA Leader – AI, Data Science, Digital Health", "Tampa, US", "https://www.linkedin.com/in/ryan-diruzza/", "Sent (no note)", SENT4),
    ("Sergio del Valle Arrabal", "ESW", "IT Recruiter – Technical Talent Acquisition", "Wroclaw, PL", "https://www.linkedin.com/in/sergiodva/", "Sent (no note)", SENT4),
    ("Nandi Toroosian", "AJ FLX", "Senior Technical Talent Partner – Data, Cloud & Product", "United Kingdom", "https://www.linkedin.com/in/nanditoroosian/", "Sent (no note)", SENT4),
    ("Youvika Jain", "InfoCepts", "Assistant Manager TA – Data, AI, Cloud & Analytics", "Pune, IN", "https://www.linkedin.com/in/youvika-jain-63a2a7a2/", "Sent (no note)", SENT4),
    ("Brandon Murray", "ML6 Search + Talent Advisory", "Manager, Technology Recruitment", "Toronto, CA", "https://www.linkedin.com/in/brandon-scott-murray/", "Sent (no note)", SENT4),
    ("Manvendra Singh", "Incedo Inc.", "Assistant Manager TA – Data & AI hiring", "Gurgaon, IN", "https://www.linkedin.com/in/manvendra-singh-a14848b2/", "Sent (no note)", SENT4),
    ("Chris Hirst", "RJ-Search", "Headhunter – Technology-first companies, ex-Revolut", "London, UK", "https://www.linkedin.com/in/chris-hirst-17838046/", "Sent (no note)", SENT4),
    ("Mukesh Sangwan", "RBC", "Sr Technical TA Advisor – ex-VMware & Accenture", "Toronto, CA", "https://www.linkedin.com/in/mukesh-sangwan-a906174/", "Failed – no invite dialog", SENT4),
    ("Iyad Hamed", "Realtor.com (ex-LinkedIn)", "Senior Technical Recruiter – Engineering, Data Science & Product", "Tracy, US", "https://www.linkedin.com/in/iyadhamed/", "Sent (no note)", SENT4),
    ("Sreelakshmi T V", "Rippling", "Talent Acquisition (remote-first company)", "Bengaluru, IN", "https://www.linkedin.com/in/sreelakshmi-t-v-18964310a/", "Sent (no note)", SENT4),
    ("Tarannom Lotfi", "Reportage Properties / Stridge", "Technical Recruiter / HRBP", "Dubai, AE", "https://www.linkedin.com/in/tarannom-lotfi-83b954199/", "Sent (no note)", SENT4),
    # ---- 2026-07-20 third batch: AI-lab, robotics/AI-startup & big-tech exec search recruiters ----
    ("Conrad Rios", "Intrinsic (Google AI Robotics)", "Senior Recruiter – AI Robotics", "San Jose, US", "https://www.linkedin.com/in/conradrios/", "Sent (no note)", SENT4),
    ("Chris Hayes", "Confidential AI Startup", "Senior Technical Recruiter – Engineering, AI & GTM", "Toronto, CA", "https://www.linkedin.com/in/christhayes/", "Sent (no note)", SENT4),
    ("Kristin Lester", "Anthropic", "Engineering Recruiting", "San Francisco, US", "https://www.linkedin.com/in/kristintlester/", "Sent (no note)", SENT4),
    ("Paul Gresia", "Skydio", "Lead Recruiter – Autonomy/AI/Robotics", "San Mateo, US", "https://www.linkedin.com/in/paulgresia/", "Sent (no note)", SENT4),
    ("Monisha Mohanan", "Lumenalta", "Full-Cycle Recruiter – Tech, Product & GTM, AI-Driven TA", "Toronto, CA", "https://www.linkedin.com/in/monisha-mohanan/", "Sent (no note)", SENT4),
    ("Lisa Ross, SPHR", "Amazon", "Global Executive Recruiting Leader – AI-Driven Talent Strategy", "Seattle, US", "https://www.linkedin.com/in/lisa-crowe-ross-sphr/", "Sent (no note)", SENT4),
    # ---- 2026-07-20 fourth batch: widest net across industries and geographies ----
    ("Barbara Burns", "RAI Institute (ex-Boston Dynamics)", "Principal Technical Recruiter – Robotics & AI", "Boston, US", "https://www.linkedin.com/in/barbburns/", "Sent (no note)", SENT4),
    ("Deborah Peter", "Qonto", "Global Senior Recruiter & TA Manager – Tech & AI", "Bordeaux, FR", "https://www.linkedin.com/in/deborah-peter/", "Sent (no note)", SENT4),
    ("Rico Curry", "Plaid (ex-Meta, Google, Airbnb)", "Senior Technical Recruiter/Recruiting Leader", "San Francisco, US", "https://www.linkedin.com/in/rico-curry-20516040/", "Sent (no note)", SENT4),
    ("Shubham Sharma", "Vision Talent Co.", "Senior Technical Recruiter", "Toronto, CA", "https://www.linkedin.com/in/shubhamsharma-recruitment/", "Sent (no note)", SENT4),
    ("Nawal Javaid", "workabot.ai", "Senior Technical Recruiter – AI Engineers, GTM, FinTech, SaaS", "Dubai, AE", "https://www.linkedin.com/in/nawaljavaid/", "Sent (no note)", SENT4),
    ("Dimple Madaan", "Connex Telecommunications", "Talent Strategy Lead – AI/Data Science Practice", "Toronto, CA", "https://www.linkedin.com/in/dimplemadaan/", "Sent (no note)", SENT4),
    ("Marta Seoane Mayer", "AMS Solutions", "Senior International Tech Recruiter – AI, Data & Engineering", "United Kingdom", "https://www.linkedin.com/in/martasmayer/", "Sent (no note)", SENT4),
    ("Bhaskar S.", "VBeyond Corporation", "Senior Manager – Search & HR Consulting", "New Jersey, US", "https://www.linkedin.com/in/bhaskar-s-a6772041/", "Sent (no note)", SENT4),
    ("Kevin Cruz", "Huawei Technologies", "Strategic Talent Intelligence Partner – AI/ML & Data Infra", "Toronto, CA", "https://www.linkedin.com/in/kevin-cruz-76b66468/", "Sent (no note)", SENT4),
    ("Jon Busbee", "Anthropic", "Talent – Recruiting", "Seattle, US", "https://www.linkedin.com/in/jbusbee/", "Sent (no note)", SENT4),
    ("Chris Huston", "Elements", "Technical Talent Acquisition – Engineering, Data & AI", "United Kingdom", "https://www.linkedin.com/in/cjhuston/", "Sent (no note)", SENT4),
    ("Derek Besley", "LG Electronics / ISG Partners", "Expert Technical Recruiter and Talent Strategist", "Atlanta, US", "https://www.linkedin.com/in/derekbesley/", "Sent (no note)", SENT4),
    ("Monica A", "The Fathom Talent Group", "Headhunter – Tech, Sales & Leadership Hiring", "Toronto, CA", "https://www.linkedin.com/in/monica-a-39679330/", "Sent (no note)", SENT4),
    ("Abhinav S.", "EY", "Senior Consultant – AI & Data Recruitment", "Toronto, CA", "https://www.linkedin.com/in/abhinavsinghey/", "Sent (no note)", SENT4),
    ("Neha Nangia", "Robert Half", "Senior Technical Recruiter / TA Specialist", "Edmonton, CA", "https://www.linkedin.com/in/nehanangia/", "Sent (no note)", SENT4),
    ("Rahul Sood", "Zinnia (ex-BlackRock, Tokopedia)", "Strategic Talent Acquisition – Tech, Product, Data & AI", "Noida, IN", "https://www.linkedin.com/in/merahulsood/", "Sent (no note)", SENT4),
    ("Margaux Henry", "Axpo Group", "Senior Talent Acquisition Manager", "Paris, FR", "https://www.linkedin.com/in/margaux-henry-137720102/", "Sent (no note)", SENT4),
    ("Richa Tailang", "Black Turtle", "Director – Talent Acquisition (India/US/Canada/APAC/MENA)", "Ohio, US", "https://www.linkedin.com/in/richatailang/", "Sent (no note)", SENT4),
    ("Moriah Banks", "Amazon/Intuit/Wayfair/Starbucks alum", "Senior Technical Recruiter – Engineering, ML/AI, Mobile & Product", "United States", "https://www.linkedin.com/in/moriahbanks/", "Sent (no note)", SENT4),
    ("Jessica Lee", "Plaid (ex-Lyft)", "Global Talent Acquisition Leader – Talent Advisor", "New York, US", "https://www.linkedin.com/in/jessicadlee/", "Sent (no note)", SENT4),
    ("Oleg Spradze, SHRM", "Barclays", "Talent Acquisition Manager", "Toronto, CA", "https://www.linkedin.com/in/oleg-spradze-shrm-27909043/", "Sent (no note)", SENT4),
    ("Chandrasekar K", "Vonage", "TA Strategist – Telecom & SaaS Hiring, Engineering & Product", "Bengaluru, IN", "https://www.linkedin.com/in/chandru-talent-acquisition/", "Sent (no note)", SENT4),
    ("Cheikh Diop", "SAP", "Senior Technical Recruiter – Recruiting for Generative AI", "Toronto, CA", "https://www.linkedin.com/in/cheikhd/", "Sent (no note)", SENT4),
    ("Olivier G.", "Federation of Canadian Municipalities", "Manager, Talent Acquisition", "Ottawa, CA", "https://www.linkedin.com/in/ogosselin/", "Sent (no note)", SENT4),
    # ---- 2026-07-22 batch: Amazon/AWS ML & AI Ops technical recruiters, 5x Toronto/Montreal/France/US ----
    ("Priyanka Sharma", "Amazon", "Strategic TA Partner - Tech/GTM/Exec Hiring, AI-Powered Sourcing", "Greater Toronto Area, CA", "https://www.linkedin.com/in/priyanka-sharma-canada/", "Sent (no note)", SENT5),
    ("Bharathi Rajasekar", "Amazon", "Senior Technical Recruiter - Hiring for Tech Teams", "Greater Toronto Area, CA", "https://www.linkedin.com/in/bharathi-rajasekar-巴拉蒂-バラティ-98473224/", "Sent (no note)", SENT5),
    ("Pranjal Singh", "Amazon", "Technical Recruiter", "Toronto, CA", "https://www.linkedin.com/in/pranjalsingh11/", "Sent (no note)", SENT5),
    ("Glen Hegarty", "Amazon Web Services (AWS)", "Technical Recruiter II", "Toronto, CA", "https://www.linkedin.com/in/glen-hegarty-b7746ab1/", "Sent (no note)", SENT5),
    ("Reetu Chhajjal", "Amazon", "Senior Technical Recruiter - AI-Driven Sourcing, Scaling Tech Teams Canada/USA", "Canada", "https://www.linkedin.com/in/reetu-chhajjal/", "Sent (no note)", SENT5),
    ("Jaoued Bourzik", "Amazon Web Services (AWS)", "Bilingual Full Life Cycle Recruiter", "Montreal, CA", "https://www.linkedin.com/in/jaouedbourzik/", "Sent (no note)", SENT5),
    ("Catherine Fontaine", "Amazon Canada", "Talent Advisor / Bar Raiser / Senior Recruiter - PXT TA", "Greater Montreal, CA", "https://www.linkedin.com/in/catherine-fontaine-3667b582/", "Sent (no note)", SENT5),
    ("Andréanne Légaré", "Amazon", "Sourcing Recruiter", "Québec, CA", "https://www.linkedin.com/in/andreannelegare/", "Sent (no note)", SENT5),
    ("Valerie Brauer Tremblay", "Amazon", "Regional Staffing Manager", "Greater Montreal, CA", "https://www.linkedin.com/in/valerie-brauer-tremblay/", "Sent (no note)", SENT5),
    ("Abhi Trehan", "Amazon", "Sr. Recruiting Business Partner - Early Career Talent (Global) [geo mismatch: Seattle, not Montreal]", "Seattle, US", "https://www.linkedin.com/in/abhitrehan/", "Sent (no note)", SENT5),
    ("Enis TAHIRI", "Amazon Web Services (AWS)", "Senior HR Regional Partner, EMEA", "Greater Paris, FR", "https://www.linkedin.com/in/enis-tahiri/", "Sent (no note)", SENT5),
    ("Nonso Achigbu", "Amazon Web Services (AWS)", "Talent Acquisition - Solutions Architects, AI/ML specialists, Cloud Sales (EMEA)", "Greater Paris, FR", "https://www.linkedin.com/in/nachigbu/", "Sent (no note)", SENT5),
    ("Anna Karina Moldovan", "Amazon Web Services (AWS)", "Senior Recruiter / Lead Talent Partner", "Courbevoie, FR", "https://www.linkedin.com/in/anna-karina-moldovan-bbb873aa/", "Sent (no note)", SENT5),
    ("Mehdi Dudenhoeffer", "Amazon Web Services (AWS)", "Tech Talent Acquisition Manager", "Paris, FR", "https://www.linkedin.com/in/mehdid/", "Sent (no note)", SENT5),
    ("Fátima Cobano Gil", "Amazon Web Services (AWS)", "Technical Recruiter - Utility Computing [geo mismatch: Spain, not France]", "Spain", "https://www.linkedin.com/in/fatimacobanogil/", "Sent (no note)", SENT5),
    ("Mark DeAddio", "Amazon AGI", "Science Recruiter - PhD Research Scientists & Language Engineers (NLP, LLMs)", "St Augustine, US", "https://www.linkedin.com/in/mdeaddio/", "Sent (no note)", SENT5),
    ("Nikoe Navarro", "Amazon", "Recruiting Lead - AI, Science & Machine Learning, Amazon Entertainment", "Arlington, US", "https://www.linkedin.com/in/nikoe-navarro/", "Sent (no note)", SENT5),
    ("Kelly (Xuyin) Zhou", "Amazon Web Services (AWS)", "Technical Recruiter - AI/ML/Quantum Computing", "United States", "https://www.linkedin.com/in/xuyinzhou/", "Sent (no note)", SENT5),
    ("John Persem", "Amazon Web Services (AWS)", "Technical Recruiter - Gen AI, NLP, Machine Learning", "Seattle, US", "https://www.linkedin.com/in/johnpersem/", "Sent (no note)", SENT5),
    ("Jayesh Hirani", "Amazon", "Principal Technical Recruiter, Amazon Robotics - Frontier AI & Robotics", "New York, US", "https://www.linkedin.com/in/jayeshhirani/", "Sent (no note)", SENT5),
    # ---- 2026-07-23 batch: Data Science & AI automation recruiters across North America ----
    ("Titi O.", "League", "Talent Acquisition Lead - AI-Driven Hiring, Tech/GTM/Exec Recruiting", "Canada", "https://www.linkedin.com/in/titi-o/", "Sent (no note)", SENT6),
    ("Allan Medhurst, CHRP, CTMP", "MealSuite", "Talent Acquisition Leader - Data-Driven Hiring, North America", "Cambridge, ON, CA", "https://www.linkedin.com/in/allanmedhurst/", "Sent (no note)", SENT6),
    ("Bhaskar Mulakaluri", "Altimetrik", "Head of Talent Acquisition - North America", "San Francisco Bay Area, US", "https://www.linkedin.com/in/bhaskarmulakaluri/", "Sent (no note)", SENT6),
    ("Kristian Vizcocho", "Glean", "Manager, Technical Recruiting - R&D Hiring, AI Enablement", "San Jose, US", "https://www.linkedin.com/in/kristian-vizcocho/", "Sent (no note)", SENT6),
    ("Megha Ananthakrishna", "BackOps AI (ex-Sigma)", "Founding Talent Partner - Scaling Engineering & AI Teams", "San Francisco Bay Area, US", "https://www.linkedin.com/in/megha-ananthakrishna-79a1592/", "Sent (no note)", SENT6),
    ("Matt Stabile", "Stabile Search", "President/Founder - Quant Finance, AI, Data Science & ML Recruiter", "New York, US", "https://www.linkedin.com/in/mattstabile/", "Sent (no note)", SENT6),
    ("Irina Tiurina", "Security Compass", "Senior Recruiter - Engineering/Product/GTM, Fintech/Crypto/AI", "Toronto, CA", "https://www.linkedin.com/in/irina-tiurina-9b0651234/", "Sent (no note)", SENT6),
    ("Jonathan Frankel", "Robinhood", "Senior Recruiter - Technical Recruiting, AI Automation SME", "Canada", "https://www.linkedin.com/in/frankeljonathan/", "Sent (no note)", SENT6),
    ("Aly Budny", "Viridian Therapeutics", "Talent Partner - Biotech DS/AI/R&D hiring", "Boston, US", "https://www.linkedin.com/in/alybudnyscientificrecruiting/", "Sent (no note)", SENT6),
    ("John Shaughnessy", "Tricentis", "Lead Technical Recruiter - AI/GenAI & SWE Hiring, ex-Meta/AWS", "Austin, US", "https://www.linkedin.com/in/john-shaughnessy-ab9a9367/", "Sent (no note)", SENT6),
    ("Logan Sloan", "Oracle", "Principal AI Talent Architect, ex-Meta/Boring Co/Samsung/Amazon", "Austin, US", "https://www.linkedin.com/in/logan-sloan-0025b645/", "Sent (no note)", SENT6),
    ("Ru Meng (Dan) Wang", "OpenAI", "Staff Technical Sourcer/Recruiter", "Greater Seattle Area, US", "https://www.linkedin.com/in/rumeng-dan-wang/", "Sent (no note)", SENT6),
    ("Ryan T.", "Databricks", "R&D Talent Acquisition, Sr. Staff Recruiter", "Bellevue, US", "https://www.linkedin.com/in/temanr/", "Sent (no note)", SENT6),
    ("Shirley Alexander", "Deel", "Sr. Talent Acquisition Partner", "United States", "https://www.linkedin.com/in/shirleyleaalexander/", "Sent (no note)", SENT6),
    ("Sherita Green", "NielsenIQ", "Technical Recruiter (Generative AI for Recruiting certified)", "Chicago, US", "https://www.linkedin.com/in/sheritagreen/", "Sent (no note)", SENT6),
    ("Arthur Riddle", "Waymo", "Technical Recruiter - Science, AI/ML, SWE", "Boston, US", "https://www.linkedin.com/in/arthur-riddle-63a35a101/", "Sent (no note)", SENT6),
    ("Bryan Myers", "Apex Fintech Solutions", "Senior Recruiter - ML/AI/Data, Meta alum", "Chicago, US", "https://www.linkedin.com/in/bryan-myers2/", "Sent (no note)", SENT6),
    ("DT Thapar", "PayPal", "Strategic Talent Advisor - IT/AI/ML recruiting (ex-Andiamo)", "Greater Vancouver, CA", "https://www.linkedin.com/in/dt-thapar-7b1047152/", "Sent (no note)", SENT6),
    ("Termeh D, CIR, CDR", "AbbVie", "Talent Acquisition - Data Science Research Opportunities", "Los Angeles, US", "https://www.linkedin.com/in/termeh-djahed/", "Sent (no note)", SENT6),
    ("John Krumpholz", "NVIDIA", "Senior Technical Recruiter", "Arvada, CO, US", "https://www.linkedin.com/in/john-krumpholz/", "Sent (no note)", SENT6),
    ("Matt Lorman", "Cisco", "Talent Advisor, Early Talent - AI-era engineering pipelines", "Denver, US", "https://www.linkedin.com/in/matthewlorman/", "Sent (no note)", SENT6),
    ("Jeremiah Waters", "Google", "Senior Technical Recruiter", "Denver, US", "https://www.linkedin.com/in/jeremiah-waters-8866a936/", "Sent (no note)", SENT6),
    ("Eddie Pak, MBA", "Vanta", "Talent Acquisition, ex-Meta/Netflix/Google", "Los Angeles, US", "https://www.linkedin.com/in/eddiepak93/", "Sent (no note)", SENT6),
    ("Garvey Camilien", "Google", "Recruiting Manager", "Los Angeles, US", "https://www.linkedin.com/in/garvey-camilien-1889847/", "Sent (no note)", SENT6),
    # Attempted but LinkedIn exposed no usable Connect action (follow-only/locked):
    ("Viviane Nguyen", "IDEKA Services Conseils", "Principal Technical Recruiter - Canada/USA", "Montreal, CA", "https://www.linkedin.com/in/vivianen/", "Failed - no invite dialog", ""),
    ("Jamelia Quiet", "Waymo", "Senior Talent Practice Recruiter, ex-Meta", "San Francisco Bay Area, US", "https://www.linkedin.com/in/jameliaquiethudson/", "Failed - no invite dialog", ""),
    ("Mariia Koval", "Level Access", "Global Tech & Product Recruiter - AI Champion", "Toronto, CA", "https://www.linkedin.com/in/mariia-koval/", "Failed - no invite dialog", ""),
    ("Aaron Walker", "Xanadu", "Head of Talent", "Toronto, CA", "https://www.linkedin.com/in/aaronwalkerxanadu/", "Failed - no invite dialog", ""),
    ("Ryan Graves", "Raya Advisory", "Principal Recruiter - AI, Startup and Enterprise Hiring", "Greater Seattle Area, US", "https://www.linkedin.com/in/ryangraves/", "Failed - no invite dialog", ""),
    ("Michelle-Marie H.", "GEICO", "Talent for Agentic AI - Sr Principal AI Technical Recruiter", "San Jose, US", "https://www.linkedin.com/in/4mhayes/", "Failed - no invite dialog", ""),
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
sent = sum(1 for r in rows if r[5].startswith("Sent"))
failed = sum(1 for r in rows if r[5].startswith("Failed"))
print(f"Wrote '{title}' to {path}: {sent} sent, {failed} failed, {len(rows)} total")
