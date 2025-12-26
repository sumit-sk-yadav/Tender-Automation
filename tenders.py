import os
import time
import re
import smtplib
from datetime import datetime
from difflib import SequenceMatcher
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from dotenv import load_dotenv

# Load environment variables from .env
load_dotenv()

# ---------- Google Sheets client ----------
import gspread
from google.oauth2.service_account import Credentials

#SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive"
]
SERVICE_ACCOUNT_FILE = os.getenv("GOOGLE_SHEETS_CREDS_JSON")
SPREADSHEET_NAME = os.getenv("GOOGLE_SHEET_NAME") or "tender_db"

creds = Credentials.from_service_account_file(SERVICE_ACCOUNT_FILE, scopes=SCOPES)
gc = gspread.authorize(creds)

try:
    sh = gc.open(SPREADSHEET_NAME)
except gspread.SpreadsheetNotFound:
    sh = gc.create(SPREADSHEET_NAME)

worksheet = sh.sheet1
if not worksheet.get_all_values():
    worksheet.append_row([
        "id", "organisation", "e_published_date", "closing_date", "opening_date",
        "title", "tender_link", "organisation_chain", "inserted_at"
    ])

# ---------- Groq client ----------
try:
    from groq import Groq
    GROQ_API_KEY = os.getenv("GROQ_API_KEY")
    groq_client = Groq(api_key=GROQ_API_KEY) if GROQ_API_KEY else None
except ImportError:
    groq_client = None

# ---------- Config ----------
BASE_URL = "https://eprocure.gov.in/eprocure/app?page=FrontEndTendersByOrganisation&service=page"

# Email settings
SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 587
SENDER_EMAIL = os.getenv("SENDER_EMAIL")
SENDER_PASSWORD = os.getenv("SENDER_PASSWORD")
RECIPIENT_EMAILS = os.getenv("RECIPIENT_EMAILS").split(",")

# ---------- Selenium setup ----------
options = webdriver.ChromeOptions()
options.add_argument("--headless")
options.add_argument("--disable-gpu")
options.add_experimental_option("excludeSwitches", ["enable-logging"])
options.add_argument("--disable-logging")
options.add_argument("--log-level=3")
options.add_argument("--disable-background-networking")
driver = webdriver.Chrome(options=options)
wait = WebDriverWait(driver, 20)

# ---------- DB helper ----------
def init_db_sheet():
    """Fetch all existing tender links from Google Sheet for duplicate checking"""
    all_rows = worksheet.get_all_records()
    existing_links = {row['tender_link'] for row in all_rows if row.get('tender_link')}
    return existing_links

# ---------- Organisation filter (IIT/IIM) ----------
def is_iit_iim(org_name):
    org_name = org_name.strip()
    if org_name == "Director-Indian Institute of Technology(IIT Delhi)":
        return True
    patterns = [
        r'^indian institute of technology',
        r'^indian institute of management'
    ]
    for p in patterns:
        if re.match(p, org_name, re.IGNORECASE):
            return True
    return False

# ---------- Scraper helpers ----------
def get_iit_iim_orgs():
    driver.get(BASE_URL)
    wait.until(EC.presence_of_element_located((By.TAG_NAME, "table")))
    orgs = []
    table = driver.find_element(By.TAG_NAME, "table")
    rows = table.find_elements(By.TAG_NAME, "tr")
    for row in rows[1:]:
        cols = row.find_elements(By.TAG_NAME, "td")
        if len(cols) >= 3:
            org_name = cols[1].text.strip()
            if is_iit_iim(org_name):
                try:
                    link = cols[2].find_element(By.TAG_NAME, "a").get_attribute("href")
                except:
                    link = None
                orgs.append((org_name, link))
    return orgs

def scrape_tenders(org_link, org_name):
    driver.get(org_link)
    try:
        table = wait.until(EC.presence_of_element_located((By.CLASS_NAME, "list_table")))
    except:
        return []
    tenders = []
    rows = table.find_elements(By.TAG_NAME, "tr")[1:]
    for row in rows:
        cols = row.find_elements(By.TAG_NAME, "td")
        if len(cols) < 5:
            continue
        title_text = cols[4].text.strip()
        a_tag = cols[4].find_elements(By.TAG_NAME, "a")
        tender_link = a_tag[0].get_attribute("href") if a_tag else None
        tenders.append({
            "organisation": org_name,
            "e_published_date": cols[1].text.strip(),
            "closing_date": cols[2].text.strip(),
            "opening_date": cols[3].text.strip(),
            "title": title_text,
            "tender_link": tender_link,
            "organisation_chain": cols[5].text.strip() if len(cols) > 5 else ""
        })
    return tenders

# ---------- Keyword filters ----------
POSITIVE_KEYWORDS = [
    "empanelment", "education", "executive", "mba", "emba", "pgdm",
    "program", "programme", "course", "training", "learning",
    "edtech", "technology", "marketing", "blended", "online",
    "academic", "faculty", "student", "certification", "partner",
    "edu-tech", "ed-tech", "service provider", "curriculum",
    "executive education", "distance learning", "open education",
    "mdp", "management development programme", "online executive"
]

NEGATIVE_KEYWORDS = [
    "rental", "car", "bus", "hotel", "guest house", "accommodation",
    "court", "badminton", "basketball", "stadium", "gym", "sports",
    "led", "fixture", "light", "cctv", "camera", "pollution",
    "streetlight", "generator", "water", "sewage", "pipeline",
    "manpower", "catering", "cleaning", "canteen", "security",
    "furniture", "construction", "building", "painting", "hostel",
    "electrical works", "plumbing", "civil works", "roads", "bridges",
    "drainage", "sewer", "pump", "maintenance", "renovation", "cable",
    "lift", "door", "AC", "ceiling fan", "geyser", "toilet", "bathroom",
    "wi-fi", "fountain", "repair", "supply", "installation", "hardware"
]

def fuzzy_match(a, b, threshold=0.75):
    if not a or not b:
        return False
    return SequenceMatcher(None, a, b).ratio() >= threshold

def contains_word_boundary(text, word):
    return re.search(r"\b" + re.escape(word) + r"\b", text, flags=re.IGNORECASE) is not None

def is_relevant_tender(title):
    if not title:
        return False
    t = title.lower()
    for neg in NEGATIVE_KEYWORDS:
        if contains_word_boundary(t, neg):
            return False
    for pos in POSITIVE_KEYWORDS:
        if contains_word_boundary(t, pos):
            return True
    title_words = re.findall(r'\w+', t)
    for pos in POSITIVE_KEYWORDS:
        for w in title_words:
            if fuzzy_match(w, pos.lower(), threshold=0.85):
                return True
    ref_phrases = [
        "empanelment of service provider",
        "empanelment of edtech",
        "empanelment of edu-tech",
        "technology and marketing",
        "empanelment for executive education"
    ]
    for rp in ref_phrases:
        if fuzzy_match(t, rp.lower(), threshold=0.6):
            return True
    return False

# ---------- AI Agent ----------
def ai_filter_tender(title):
    if not groq_client:
        return True
    prompt = f"""
    You are an expert tender classifier.
    Task:
    Decide if the tender is RELEVANT to *education program delivery* or NOT RELEVANT.
    Strict Rules:
    - RELEVANT ("YES") ONLY if the tender is explicitly about:
        • Delivery of formal education/training programs (MBA, EMBA, PGDM, Executive Education, etc.)
        • Faculty empanelment or partnerships for teaching/academic program delivery
        • Technology/marketing support directly linked to running such programs
    - NOT RELEVANT ("NO") if the tender is about:
        • Infrastructure (construction, renovation, labs, libraries, classrooms, IT hardware, CCTV, furniture, equipment, sports, catering, cleaning, etc.)
        • Licenses, software subscriptions (e.g., Adobe, Microsoft, Zoom, LMS, IT services, etc.)
        • Legal, law firms, consultancy, audits, HR, recruitment, manpower supply
        • General procurement or admin services unrelated to program delivery
        • Anything mentioning "education" or "students" but NOT about actual course/program execution
    Important Instructions:
        - Default to "NO" unless the tender is **clearly and directly about delivering education or executive training programs**.
        - Ignore misleading keywords like "education", "academic", "student", "IIT", "IIM" unless the subject is course/program delivery.
        - Answer strictly with only one word: "YES" or "NO".
    Tender Title: "{title}"
    """
    try:
        response = groq_client.chat.completions.create(
            model="llama-3.1-8b-instant",
            messages=[{"role": "user", "content": prompt}],
            max_tokens=5,
            temperature=0
        )
        answer = response.choices[0].message.content.strip().upper()
        return "YES" in answer
    except Exception as e:
        print("Groq filter error:", e)
        return True

# ---------- Email builder ----------
def build_email_content(new_tenders):
    today = datetime.today().strftime("%d-%b-%Y")
    subject = f"Tender Update - IITs & IIMs | {today}"
    msg = MIMEMultipart("alternative")
    msg["Subject"] = subject
    msg["From"] = f"Tender Bot <{SENDER_EMAIL}>"
    msg["To"] = ", ".join(RECIPIENT_EMAILS)

    relevant_for_email = []
    for t in new_tenders:
        if is_relevant_tender(t[5]) and ai_filter_tender(t[5]):
            relevant_for_email.append(t)

    if relevant_for_email:
        #opening_line = "Please find below the list of new tenders published by IITs and IIMs.<br><br>"
        opening_line = (
            "Please find below the list of new relevant tenders published by IITs and IIMs on <a href='https://eprocure.gov.in/eprocure/app'>Government eProcurement Portal</a>.<br><br>"
            "<strong>Note:</strong> If clicking the 'View Tender' link shows <em>'Session Expired'</em>, "
            "first restart the session, then copy and paste the tender link into a new browser tab.<br><br>"
        )

        table_html = """
        <table border="1" cellpadding="5" cellspacing="0" style="border-collapse:collapse;">
            <tr style="background-color:#f2f2f2;">
                <th>S.No</th>
                <th>Organisation</th>
                <th>Title and Ref.No./Tender ID</th>
                <th>Published Date</th>
                <th>Closing Date</th>
                <th>Opening Date</th>
                <th>Organisation Chain</th>
                <th>Link</th>
            </tr>
        """
        for i, tender in enumerate(relevant_for_email, start=1):
            table_html += f"""
            <tr>
                <td>{i}</td>
                <td>{tender[1]}</td>
                <td>{tender[5]}</td>
                <td>{tender[2]}</td>
                <td>{tender[3]}</td>
                <td>{tender[4]}</td>
                <td>{tender[7]}</td>
                <td><a href="{tender[6]}">View Tender</a></td>
            </tr>
            """
        table_html += "</table>"
        body = opening_line + table_html
    else:
        #body = "No relevant new tenders found today.<br><br>"
        # body = (
        #     "There are no new relevant tenders published today from IITs and IIMs on <a href='https://eprocure.gov.in/eprocure/app'>Government eProcurement Portal</a>.<br><br>"
        # )
        body = (
            "No new relevant tenders have been published recently by IITs and IIMs on the "
            "<a href='https://eprocure.gov.in/eprocure/app'>Government eProcurement Portal</a> "
            "since the last update.<br><br>"
        )


    body += "<br>Regards,<br>Tender Monitoring System"
    msg.attach(MIMEText(body, "html"))
    return msg, relevant_for_email

# ## To improve the email content by auto-detecting date range from sheet
# # ---------- Email builder ----------
# def build_email_content(new_tenders, worksheet):
#     from datetime import datetime

#     # --- Auto-detect date range from sheet ---
#     try:
#         records = worksheet.get_all_records()
#         if records:
#             # get all inserted_at values
#             inserted_dates = [
#                 r.get("inserted_at") or r.get("Inserted_At") or r.get("Date Inserted")
#                 for r in records
#                 if r.get("inserted_at") or r.get("Inserted_At") or r.get("Date Inserted")
#             ]
#             parsed_dates = []
#             for d in inserted_dates:
#                 if not d:
#                     continue
#                 try:
#                     parsed_dates.append(datetime.strptime(d.split(" ")[0], "%Y-%m-%d"))
#                 except:
#                     try:
#                         parsed_dates.append(datetime.strptime(d, "%d-%b-%Y"))
#                     except:
#                         pass
#             last_insert_date = max(parsed_dates) if parsed_dates else datetime.today()
#         else:
#             last_insert_date = datetime.today()
#     except Exception as e:
#         print(" Error reading inserted_at:", e)
#         last_insert_date = datetime.today()

#     today = datetime.today()
#     date_range = f"{last_insert_date.strftime('%d-%b-%Y')} to {today.strftime('%d-%b-%Y')}"

#     # --- Build mail content ---
#     subject = f"Tender Update - IITs & IIMs | {today.strftime('%d-%b-%Y')}"
#     msg = MIMEMultipart("alternative")
#     msg["Subject"] = subject
#     msg["From"] = f"Tender Bot <{SENDER_EMAIL}>"
#     msg["To"] = ", ".join(RECIPIENT_EMAILS)

#     relevant_for_email = []
#     for t in new_tenders:
#         if is_relevant_tender(t[5]) and ai_filter_tender(t[5]):
#             relevant_for_email.append(t)

#     if relevant_for_email:
#         opening_line = (
#             f"Please find below the list of new relevant tenders published by IITs and IIMs "
#             f"between <strong>{date_range}</strong> on the "
#             f"<a href='https://eprocure.gov.in/eprocure/app'>Government eProcurement Portal</a>.<br><br>"
#             "<strong>Note:</strong> If clicking the 'View Tender' link shows <em>'Session Expired'</em>, "
#             "first restart the session, then copy and paste the tender link into a new browser tab.<br><br>"
#         )

#         table_html = """
#         <table border="1" cellpadding="5" cellspacing="0" style="border-collapse:collapse;">
#             <tr style="background-color:#f2f2f2;">
#                 <th>S.No</th>
#                 <th>Organisation</th>
#                 <th>Title and Ref.No./Tender ID</th>
#                 <th>Published Date</th>
#                 <th>Closing Date</th>
#                 <th>Opening Date</th>
#                 <th>Organisation Chain</th>
#                 <th>Link</th>
#             </tr>
#         """
#         for i, tender in enumerate(relevant_for_email, start=1):
#             table_html += f"""
#             <tr>
#                 <td>{i}</td>
#                 <td>{tender[1]}</td>
#                 <td>{tender[5]}</td>
#                 <td>{tender[2]}</td>
#                 <td>{tender[3]}</td>
#                 <td>{tender[4]}</td>
#                 <td>{tender[7]}</td>
#                 <td><a href="{tender[6]}">View Tender</a></td>
#             </tr>
#             """
#         table_html += "</table>"
#         body = opening_line + table_html
#     else:
#         body = (
#             f"There are no new relevant tenders published between <strong>{date_range}</strong> "
#             f"from IITs and IIMs on the "
#             f"<a href='https://eprocure.gov.in/eprocure/app'>Government eProcurement Portal</a>.<br><br>"
#         )

#     body += "<br>Regards,<br>Tender Monitoring System"
#     msg.attach(MIMEText(body, "html"))
#     return msg, relevant_for_email


# ---------- Email sender ----------
def send_email(msg):
    try:
        with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
            server.starttls()
            server.login(SENDER_EMAIL, SENDER_PASSWORD)
            server.sendmail(SENDER_EMAIL, RECIPIENT_EMAILS, msg.as_string())
        return True, None
    except Exception as e:
        return False, str(e)

# ---------- Main flow ----------
# def main():
#     existing_links = init_db_sheet()  # fetch existing tender links
#     orgs = get_iit_iim_orgs()
#     print(f"Total IIT/IIM organisations found: {len(orgs)}")
#     total_processed = 0
#     total_inserted_db = 0
#     new_tenders_current_run_all = []

#     for org_name, link in orgs:
#         tenders = scrape_tenders(link, org_name)
#         total_processed += len(tenders)
#         inserted_count_for_org = 0
#         for t in tenders:
#             if t['tender_link'] in existing_links:
#                 continue
#             # Insert into Google Sheet
#             worksheet.append_row([
#                 "", t['organisation'], t['e_published_date'], t['closing_date'], t['opening_date'],
#                 t['title'], t['tender_link'], t['organisation_chain'], datetime.now().strftime("%Y-%m-%d %H:%M:%S")
#             ])
#             existing_links.add(t['tender_link'])
#             row_id = len(existing_links)
#             inserted_count_for_org += 1
#             total_inserted_db += 1
#             new_tenders_current_run_all.append((
#                 row_id, t['organisation'], t['e_published_date'], t['closing_date'],
#                 t['opening_date'], t['title'], t['tender_link'], t['organisation_chain']
#             ))
#         print(f"{org_name}: {len(tenders)} tenders processed, {inserted_count_for_org} new inserted")
#         time.sleep(1)

#     print("\n=== Summary ===")
#     print(f"Total tenders processed: {total_processed}")
#     print(f"Total new tenders inserted into DB: {total_inserted_db}")
#     print("\nAI check in progress...\n")

#     msg, relevant_for_email = build_email_content(new_tenders_current_run_all)
#     success, err = send_email(msg)
#     if success:
#         print(f"Total tenders sent on mail: {len(relevant_for_email)}")
#     else:
#         print("Error sending email:", err)
#         print(f"Total tenders attempted to send: {len(relevant_for_email)}")

#     driver.quit()

# if __name__ == "__main__":
#     main()

# to handle write request quota exceeded error by doing batch insert instead of one by one insert
def main():
    existing_links = init_db_sheet()  # fetch existing tender links
    orgs = get_iit_iim_orgs()
    print(f"Total IIT/IIM organisations found: {len(orgs)}")
    total_processed = 0
    total_inserted_db = 0
    new_tenders_current_run_all = []
    new_rows_to_append = []  # <-- collect rows here for batch insert

    for org_name, link in orgs:
        tenders = scrape_tenders(link, org_name)
        total_processed += len(tenders)
        inserted_count_for_org = 0
        for t in tenders:
            if t['tender_link'] in existing_links:
                continue
            row = [
                "", t['organisation'], t['e_published_date'], t['closing_date'], t['opening_date'],
                t['title'], t['tender_link'], t['organisation_chain'], datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            ]
            new_rows_to_append.append(row)  # <-- add to batch
            existing_links.add(t['tender_link'])
            row_id = len(existing_links)
            inserted_count_for_org += 1
            total_inserted_db += 1
            new_tenders_current_run_all.append((
                row_id, t['organisation'], t['e_published_date'], t['closing_date'],
                t['opening_date'], t['title'], t['tender_link'], t['organisation_chain']
            ))
        print(f"{org_name}: {len(tenders)} tenders processed, {inserted_count_for_org} new inserted")
        time.sleep(1)

    # ---------- Batch insert all new rows to Google Sheet ----------
    if new_rows_to_append:
        worksheet.append_rows(new_rows_to_append, value_input_option='USER_ENTERED')

    print("\n=== Summary ===")
    print(f"Total tenders processed: {total_processed}")
    print(f"Total new tenders inserted into DB: {total_inserted_db}")
    print("\nAI check in progress...\n")

    msg, relevant_for_email = build_email_content(new_tenders_current_run_all)
    # msg, relevant_for_email = build_email_content(new_tenders_current_run_all, worksheet)

    success, err = send_email(msg)
    if success:
        print(f"Total tenders sent on mail: {len(relevant_for_email)}")
    else:
        print("Error sending email:", err)
        print(f"Total tenders attempted to send: {len(relevant_for_email)}")

    driver.quit()

if __name__ == "__main__":
    main()