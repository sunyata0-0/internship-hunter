import pandas as pd
import smtplib
from email.message import EmailMessage
import time
import re
from html import unescape
import os

# ── CONFIGURATION ────────────────────────────────────────────────
SENDER_EMAIL    = "yeah@yeah.yeah"  # ur email
SENDER_PASSWORD = "yeah yeah yeah yeah"   # ur email app password (16 characters not real password)
CV_FILE_PATH    = "mahdi_benhamadi_cv.pdf" # cv path
DEMANDE_FILE_PATH = "demande_de_stage.pdf"  # request path
EXCEL_FILE_PATH = "companies_extracted_TE.xlsx" # excel path

SMTP_SERVER = "smtp.gmail.com" # simple email transmission
SMTP_PORT   = 465 # yeah

# filtering for relevant companies (checks EntrepriseTechnologie column)
KEYWORDS = [
    "data", "ia", "intelligence artificielle", "machine learning",
    "big data", "cloud", "iot", "robotique", "impression 3d"
]

# companies whose names/descriptions suggest English is appropriate
# (add keywords that appear in company names or activity descriptions)
ENGLISH_HINTS = ["international", "consulting", "inc", "ltd", "cyclad", "cognitus", "ceed", "wgency"]

# ── HELPERS ──────────────────────────────────────────────────────
def clean_html(raw: str) -> str:
    """Strip HTML tags and unescape entities"""
    text = re.sub(r"<[^>]+>", " ", str(raw))
    '''substitutes strings that have ('<', [^>]+ any one or more character that is not '>', and ends with '>') with space'''
    return unescape(text).strip()

def format_contact_name(raw_name: str) -> str:
    # turn 'BENHAMADI Mahdi' or 'M. Benhamadi' or 'Mahdi BENHAMADI' into 'M. Benhamadi'
    if not raw_name or pd.isna(raw_name):
        return None

    name = str(raw_name).strip()

    # has a prefix — extract last name only
    prefix_match = re.match(r'^(M\.|Mme\.?|Mr\.?|Dr\.?)\s+(.+)', name, re.IGNORECASE) #checks if start of name is 'M' 'Mme' 'Mr' Dr' and optional'.' \s is space '.+' is rest
    if prefix_match:
        rest = prefix_match.group(2).strip()
        # rest could be "LASTNAME Firstname" or just "Lastname"
        parts = rest.split()
        # take first token as the name to address
        last = parts[0].capitalize()
        return f"M. {last}"

    # pattern: ALL CAPS LAST + mixed Firstname  e.g. "BENHAMADI Mahdi"
    parts = name.split()
    if len(parts) >= 2:
        # heuristic: if first token is all caps → it's the last name
        if parts[0].isupper():
            last = parts[0].capitalize()
            return f"M. {last}"
        # otherwise first token is first name, last is second
        else:
            last = parts[-1].capitalize()
            return f"M. {last}"

    # single name fallback
    return f"M. {name.capitalize()}"

def is_english_company(company_name: str, activity: str) -> bool:
    """heuristic: use english if company name/activity has english hints"""
    combined = (str(company_name) + " " + str(activity)).lower()
    return any(hint in combined for hint in ENGLISH_HINTS)

def make_short_intro(activity_html: str, max_chars: int = 120) -> str:
    """extract a short clean description from the HTML activity field."""
    text = clean_html(activity_html)
    if len(text) > max_chars:
        text = text[:max_chars].rsplit(" ", 1)[0] + "…" # splits from the right to the first space then replaces it with ...
    return text

# ── EMAIL BODIES ─────────────────────────────────────────────────
def body_french(contact_salutation: str, company_name: str, company_short_desc: str) -> str:
    salut = contact_salutation if contact_salutation else "Madame, Monsieur"
    desc_line = (
        f"Vos travaux dans le domaine de {company_short_desc.lower()} "
        "ont particulièrement retenu mon attention."
        if company_short_desc else
        f"Les activités de {company_name} ont particulièrement retenu mon attention."
    )
    return f"""\
Bonjour {salut},

Je me permets de vous contacter dans le cadre de ma recherche d'un stage d'été. \
Je suis étudiant en 1ère année du cycle ingénieur à l'ENSA Agadir, spécialité \
Data Science, Big Data et Intelligence Artificielle.

{desc_line} \
Je serais ravi de pouvoir contribuer à vos projets tout en développant mes \
compétences au sein de votre équipe.

Mon profil technique inclut : Python, C, R, Java, NumPy, OpenCV, scikit-learn, \
Arduino, ESP32, Raspberry Pi, et des notions de développement web (Node.js, HTML/JS). \
J'ai participé à plusieurs hackathons et compétitions de robotique, notamment en tant \
qu'organisateur et compétiteur au South Robotics Gathering 2025, et j'ai développé \
des projets intégrant des LLMs (Llama 3.2, Claude API) dans des systèmes embarqués.

Vous trouverez en pièce jointe mon CV ainsi que ma demande de stage officielle. \
Je reste disponible pour tout échange complémentaire.

Cordialement,
Mahdi Benhamadi
Étudiant Ingénieur — ENSA Agadir | SDBDIA
+212 625 321 585
notmahdi2@gmail.com
https://sunyata0-0.github.io/carte-personnelle/
"""

def body_english(contact_salutation: str, company_name: str, company_short_desc: str) -> str:
    salut = contact_salutation if contact_salutation else "Sir/Madam"
    desc_line = (
        f"Your work in {company_short_desc.lower()} particularly caught my attention."
        if company_short_desc else
        f"The work carried out at {company_name} particularly caught my attention."
    )
    return f"""\
Dear {salut},

I am reaching out regarding a summer internship opportunity. I am a 1st-year \
engineering student at ENSA Agadir, specializing in Data Science, Big Data, \
and Artificial Intelligence.

{desc_line} \
I would be glad to contribute to your projects while growing my skills within \
your team.

My technical background includes: Python, C, R, Java, NumPy, OpenCV, scikit-learn, \
Arduino, ESP32, Raspberry Pi, and web development (Node.js, HTML/JS). I have \
competed in and co-organized multiple hackathons and robotics events, and have \
built projects integrating LLMs (Llama 3.2, Claude API) into embedded systems.

Please find attached my CV and official internship request letter. \
I am available for any further discussion at your convenience.

Best regards,
Mahdi Benhamadi
Engineering Student — ENSA Agadir | SDBDIA
+212 625 321 585
notmahdi2@gmail.com
https://sunyata0-0.github.io/carte-personnelle/
"""

# ── EMAIL BUILDER ─────────────────────────────────────────────────
def create_email(target_email, company_name, contact_name_raw, activity_html, use_english):
    msg = EmailMessage()

    if use_english:
        msg['Subject'] = f"Internship Application — Data Science / AI — Mahdi Benhamadi"
    else:
        msg['Subject'] = f"Candidature Stage d'Été — Data Science / IA — Mahdi Benhamadi"

    msg['From'] = SENDER_EMAIL
    msg['To']   = target_email

    salutation     = format_contact_name(contact_name_raw)
    short_desc     = make_short_intro(activity_html)

    if use_english:
        body = body_english(salutation, company_name, short_desc)
    else:
        body = body_french(salutation, company_name, short_desc)

    msg.set_content(body)

    # attach CV
    if not os.path.exists(CV_FILE_PATH):
        print(f"  ⚠ CV file not found: {CV_FILE_PATH}")
        return None
    with open(CV_FILE_PATH, 'rb') as f:
        msg.add_attachment(f.read(), maintype='application', subtype='pdf',
                           filename=os.path.basename(CV_FILE_PATH))

    # attach demande de stage (optional)
    if DEMANDE_FILE_PATH and os.path.exists(DEMANDE_FILE_PATH):
        with open(DEMANDE_FILE_PATH, 'rb') as f:
            msg.add_attachment(f.read(), maintype='application', subtype='pdf',
                               filename=os.path.basename(DEMANDE_FILE_PATH))

    return msg

# ── MAIN ──────────────────────────────────────────────────────────
def main():
    # load excel
    try:
        df = pd.read_excel(EXCEL_FILE_PATH)
    except Exception as e:
        print(f"Error reading Excel: {e}")
        print("Run: pip install openpyxl")
        return

    col_tech    = 'EntrepriseTechnologie'
    col_email   = 'EntrepriseContactEmail'
    col_company = 'EntrepriseName'
    col_contact = 'EntrepriseContactName'
    col_activity= 'Activite'

    # filter by keywords
    pattern     = '|'.join([re.escape(k) for k in KEYWORDS])
    filtered_df = df[df[col_tech].fillna('').str.contains(pattern, case=False, regex=True)]

    print(f"Found {len(filtered_df)} matching companies.")
    if len(filtered_df) == 0:
        print("No matches. Check your column names and keywords.")
        return

    # preview before sending
    print("\nPreview (first 5):")
    for _, row in filtered_df.head(5).iterrows():
        sal = format_contact_name(row.get(col_contact, ''))
        eng = is_english_company(row[col_company], row.get(col_activity, ''))
        print(f"  {row[col_company]} | {row[col_email]} | salut: {sal} | lang: {'EN' if eng else 'FR'}")

    confirm = input(f"\nSend to all {len(filtered_df)} companies? (yes/no): ").strip().lower()
    if confirm != 'yes':
        print("Cancelled.")
        return

    # connect to SMTP
    try:
        server = smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT)
        server.login(SENDER_EMAIL, SENDER_PASSWORD)
        print("Connected to email server.\n")
    except Exception as e:
        print(f"SMTP connection failed: {e}")
        return

    sent = 0
    failed = 0

    for _, row in filtered_df.iterrows():
        target_email = row.get(col_email, '')
        company_name = row.get(col_company, 'votre entreprise')
        contact_name = row.get(col_contact, '')
        activity     = row.get(col_activity, '')

        # skip missing/invalid emails
        if pd.isna(target_email) or '@' not in str(target_email):
            print(f"  ↷ Skipping {company_name} — no valid email")
            continue

        use_english = is_english_company(company_name, activity)
        lang_tag    = "EN" if use_english else "FR"

        print(f"[{lang_tag}] Sending to {company_name} ({target_email})...")

        msg = create_email(target_email, company_name, contact_name, activity, use_english)
        if msg:
            try:
                server.send_message(msg)
                print(f"  ✓ Sent!")
                sent += 1
            except Exception as e:
                print(f"  ✗ Failed: {e}")
                failed += 1

        time.sleep(15)  # avoid spam flags on your (.edu) account

    server.quit()
    print(f"\nDone! Sent: {sent} | Failed: {failed}")
    print("Good luck Mahdi! 🐰")

if __name__ == "__main__":
    main()
