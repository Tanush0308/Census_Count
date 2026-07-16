# WhatsApp Bulk Sender
# Reads contacts from Excel and sends a WhatsApp message to each number.

import re
import random
from urllib.parse import quote
from time import sleep
import pandas
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

# ═══════════════════════════════════════════════════════════
#  CONFIGURATION — Edit these before running
# ═══════════════════════════════════════════════════════════

EXCEL_FILE      = "Recipients data.xlsx"   # Excel file (must be in the same folder)
SHEET_NAME      = "Recipients"             # Sheet name inside the Excel file
CONTACT_COLUMNS = [5, 6]                   # Column indices to read: A=0,B=1,C=2,D=3,E=4,F=5,G=6
COUNTRY_CODE    = "91"                     # Country code for 10-digit numbers (91 = India)

MESSAGE = (
    "*🚨 महत्त्वाचे आवाहन – मतदार यादी विशेष पुनरिक्षण (SIR) अभियान 🇮🇳*\n"
    "प्रिय नागरिक,\n"
    "✅ आपले नाव मतदार यादीत आहे का, याची आजच खात्री करा!\n\n"
    "SIR (Special Intensive Revision) अंतर्गत आपल्या मतदार यादीतील नावाची पडताळणी करणे अत्यंत महत्त्वाचे आहे.\n\n"
    "*⚠️ कृपया या प्रक्रियेकडे दुर्लक्ष करू नका.*\n"
    "*नजरचुकीने नाव वगळले गेल्यास ते पुन्हा समाविष्ट करण्यासाठी अधिक वेळखाऊ प्रक्रिया करावी लागू शकते.*\n\n"
    "*📍 मतदार पडताळणी शिबिर*\n\n"
    "🗓️ शुक्रवार, 17 जुलै 2026\n"
    "🕘 सकाळी १0.00 ते दुपारी 4.00\n"
    "स्थळ:- शेवंता बाई दांगट शाळा वडगाव बुद्रुक\n"
    "▪️ सोबत येताना आधार कार्ड झेरॉक्स व आयकार्ड साइज फोटो घेऊन येणे.\n"
    "▪️ यादी भाग क्रमांक 281 \n"
    "▪️BLO ➖ सौ पाचपुते विजया\n"
    "मोबाईल क्रमांक 9011796621\n"
    "▪️ आपले नाव यादीभाग क्रमांक 281 मध्ये असल्याने मी आपल्याला हा मेसेज करत आहे. तरी ज्या मतदारांनी माझ्याकडील SIR फॉर्म भरून काम पूर्ण केलेले आहे त्यांनी येण्याची गरज नाही.\n"
    "▪️ मतदार स्वतः येऊ शकत नसले तरी घरातील कोणतीही व्यक्ती घरातील इतर लोकांचे काम करू शकते.\n"
    "🙏 कृपया माझ्याकडील चौदाशे लोकांना फोन करणे शक्य नसल्याने मी आपणास हा मेसेज करत आहे तरी मेसेज कडे दुर्लक्ष करू नये व लवकरात लवकर आपले SIR चे काम पूर्ण करून घ्यावे.🙏"
)

MIN_DELAY = 15   # Minimum seconds to wait between messages
MAX_DELAY = 45   # Maximum seconds to wait between messages

# ═══════════════════════════════════════════════════════════

SEND_BTN  = 'button[data-testid="send"], span[data-testid="send"], span[data-icon="send"], button[aria-label="Send"]'
INPUT_BOX = 'div[data-testid="conversation-compose-box-input"]'
POPUP     = 'div[data-testid="popup-contents"]'


def normalize(raw):
    """Convert a raw cell value to a WhatsApp-ready number (digits + country code)."""
    s = str(raw).strip()
    s = re.sub(r"\.0+$", "", s)
    s = re.sub(r"[^\d+]", "", s)
    digits = re.sub(r"\D", "", s)
    if not digits:
        return None
    if s.startswith("+"):
        return digits
    if s.startswith("00"):
        return digits[2:]
    if len(digits) == 10:
        return COUNTRY_CODE + digits
    if len(digits) == 11 and digits.startswith("0"):
        return COUNTRY_CODE + digits[1:]
    return digits


def send(driver, phone):
    """Open the WhatsApp Web chat for phone and send MESSAGE. Returns True on success."""
    url = f"https://web.whatsapp.com/send?phone={phone}&text={quote(MESSAGE)}"
    driver.get(url)
    sleep(3)  # let the page settle

    wait = WebDriverWait(driver, 40)

    # Wait for the chat input box — confirms the chat opened successfully
    try:
        wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, INPUT_BOX)))
        chat_loaded = True
    except Exception:
        chat_loaded = False

    if not chat_loaded:
        # If chat did not load, check if WhatsApp showed an invalid-number popup
        if driver.find_elements(By.CSS_SELECTOR, POPUP):
            print(f"  ✘  Not on WhatsApp   → {phone}")
            try:
                driver.find_element(By.CSS_SELECTOR, f"{POPUP} button").click()
            except Exception:
                pass
        else:
            print(f"  ✘  Timed out         → {phone}")
        return False

    # Dismiss any stray notification that appeared alongside the chat
    if driver.find_elements(By.CSS_SELECTOR, POPUP):
        try:
            driver.find_element(By.CSS_SELECTOR, f"{POPUP} button").click()
            sleep(1)
        except Exception:
            pass

    sleep(2)

    # Click the Send button; fall back to Enter key if the button is unavailable
    try:
        short_wait = WebDriverWait(driver, 3)
        btn = short_wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, SEND_BTN)))
        btn.click()
    except Exception:
        try:
            driver.find_element(By.CSS_SELECTOR, INPUT_BOX).send_keys(Keys.ENTER)
        except Exception:
            print(f"  ✘  Could not send    → {phone}")
            return False

    sleep(3)
    return True


# ───────────────────────────────────────────────────────────
#  MAIN
# ───────────────────────────────────────────────────────────
print("=" * 52)
print("   WhatsApp Bulk Sender")
print("=" * 52)

# Load contacts from Excel — reads columns F and G (CONTACT_COLUMNS), deduplicates
try:
    data  = pandas.read_excel(EXCEL_FILE, sheet_name=SHEET_NAME, header=None)
    seen, contacts = set(), []
    for col in CONTACT_COLUMNS:
        if col >= len(data.columns):
            continue
        for raw in data.iloc[:, col]:       # all rows — normalize() filters out text headers
            num = normalize(raw)
            if num and num not in seen:
                seen.add(num)
                contacts.append(raw)     # keep original value for display
except Exception as e:
    print(f"  ERROR reading Excel file: {e}")
    input("Press ENTER to exit ...")
    raise SystemExit(1)
total    = len(contacts)

print(f"\n  Contacts loaded : {total}")
print(f"  Message         : {MESSAGE[:60]}{'...' if len(MESSAGE) > 60 else ''}\n")

# Start Chrome (user scans QR code once)
driver = webdriver.Chrome()
driver.get("https://web.whatsapp.com")

input("  Scan the QR code, wait for your chats to load, then press ENTER: ")
print()

# Send messages
sent   = 0
failed = []

for i, contact in enumerate(contacts, start=1):
    phone = normalize(contact)

    if not phone:
        print(f"  –  Skipped (invalid number): {contact}")
        failed.append(str(contact))
        continue

    print(f"  [{i}/{total}] Sending to {contact} ({phone}) ...", end=" ", flush=True)

    if send(driver, phone):
        sent += 1
        print(f"✔  Sent   [{sent}/{total}]")
    else:
        failed.append(str(contact))

    # Wait between messages (skip delay after the last one)
    if i < total:
        delay = random.randint(MIN_DELAY, MAX_DELAY)
        for s in range(delay, 0, -1):
            print(f"\r  Next message in {s}s ...   ", end="", flush=True)
            sleep(1)
        print()

# Summary
print("\n" + "=" * 52)
print(f"  ✔  Sent    : {sent}")
print(f"  ✘  Failed  : {len(failed)}")
print(f"  Total      : {total}")
if failed:
    print(f"\n  Failed numbers:")
    for f in failed:
        print(f"    {f}")
        
    try:
        df_failed = pandas.DataFrame(failed, columns=["Invalid Numbers"])
        df_failed.to_excel("Invalid Numbers.xlsx", index=False)
        print("\n  [ℹ] Saved invalid numbers to 'Invalid Numbers.xlsx'")
    except Exception as e:
        print(f"\n  [!] Could not save Invalid Numbers.xlsx: {e}")
print("=" * 52)

input("\nPress ENTER to close Chrome and exit ...")
driver.quit()
