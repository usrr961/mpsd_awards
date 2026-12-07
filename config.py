"""Settings that should be reviewed before running the CSA application."""

import os
from pathlib import Path

BASE_DIRECTORY = Path(__file__).resolve().parent
DATABASE_URL = f"sqlite:///{BASE_DIRECTORY / 'csa_database.db'}"
JWT_SECRET_KEY = "ChrToqMftSAEdWuKeGo6ee4JLW8wUjOeK2NLTr2swRJ"
COUNSELOR_GOOGLE_FORM_URL = "https://docs.google.com/forms/d/e/1FAIpQLScxrnpZk4X0ttQQwpiubsPHrApCACXcL-oivvafYOvdz8mwow/viewform?usp=pp_url"
GOOGLE_SHEET_URL = "https://docs.google.com/spreadsheets/d/1QqvtbFZAvZf2HWrLOggJQt6xNI_hBJuO5mM6B8dEukQ/edit"
GOOGLE_STUDENT_HOURS_FORM_URL = "https://docs.google.com/forms/d/e/1FAIpQLSf-JrcwMXfD18MzPoMpum1yuOflc2dr4Kt30f7zj-_7fXHCpw/viewform?usp=dialog"
GOOGLE_STUDENT_DATA_SHEET_URL = "https://docs.google.com/spreadsheets/d/1QqvtbFZAvZf2HWrLOggJQt6xNI_hBJuO5mM6B8dEukQ/edit?gid=171911340#gid=171911340"
MICROSOFT_COUNSELOR_FORM_FILL_URL = "https://forms.cloud.microsoft/r/K7kZt8Mfqz"
MICROSOFT_COUNSELOR_FORM_PREFILL_URL = "https://forms.cloud.microsoft/Pages/ResponsePage.aspx?id=TuTy3WzU_E68zpGKrZSEYfI2kNW-E1VHnCgd-neKVDFURFRMSUxDQUJCTVBZRzVEMlZRTE5EMFlVNS4u"
MICROSOFT_COUNSELOR_STUDENT_ID_FIELD = "rb2a09526febc40f89e2a9068691f516a"
MICROSOFT_COUNSELOR_STUDENT_NAME_FIELD = "r209b538e4b1e4f88814c462e6ed47b4b"
MICROSOFT_COUNSELOR_BLURB_FIELD = "rab74af8846704f6fb413412abfcaca9f"
MICROSOFT_COUNSELOR_JWT_FIELD = "r94e6c201123e436e933de7c09f5335ec"
MICROSOFT_COUNSELOR_CONFIRM_FIELD = "r32dca5ab6baa4585b08174d5566e0094"
MICROSOFT_COUNSELOR_CONFIRMATION = '"Yes, I nominate this student for a Community Service Awards Owl pin."'
MICROSOFT_COUNSELOR_BLURB_PROMPT = "BLURB HERE for them to reply with"
STUDENT_HOURS_FORM_URL = "https://forms.cloud.microsoft/r/js7z00iabg"
STUDENT_HOURS_WORKBOOK_URL = "https://montclairk12njus-my.sharepoint.com/:x:/r/personal/rnasir27_montclairps_org/Documents/Community%20Service%20Hours%20Responses.xlsx?d=w5bb5cfbd752648de98f16b9bbc07dcca&csf=1&web=1&e=wABV4G"
COUNSELOR_FORM_STUDENT_ID_ENTRY = "2053230864"
COUNSELOR_FORM_STUDENT_NAME_ENTRY = "1912836676"
COUNSELOR_FORM_JWT_ENTRY = "1416663386"
COUNSELOR_FORM_CONFIRM_ENTRY = "882323090"
COUNSELOR_CONFIRMATION = "Yes, I nominate this student for an Community Service Awards Owl pin."
AWARD_MESSAGE_FILE = BASE_DIRECTORY / "data" / "award_message.txt"
WEB_RESOURCES_FILE = BASE_DIRECTORY / "data" / "web_resources.json"
OWL_TOP_PERCENTAGE = 20.0

# Award thresholds are cumulative hours across grades 9-12.
AWARD_THRESHOLDS = {
    "First Year": 10.0,
    "Bronze": 20.0,
    "Silver": 30.0,
    "Gold": 40.0,
}

# When true, each award requires the immediately preceding award in pin history.
# First Year is the entry award and can be earned without a prior pin.
AWARD_REQUIRES_PREVIOUS = {
    "First Year": False,
    "Bronze": True,
    "Silver": True,
    "Gold": True,
}

SMTP_SERVER = os.getenv("CSA_SMTP_SERVER", "smtp.ethereal.email")
SMTP_PORT = int(os.getenv("CSA_SMTP_PORT", "587"))
SMTP_USERNAME = os.getenv("CSA_SMTP_USERNAME", "")
SMTP_PASSWORD = os.getenv("CSA_SMTP_PASSWORD", "")
SENDER_EMAIL = os.getenv("CSA_SENDER_EMAIL", SMTP_USERNAME)
SMTP_USE_TLS = os.getenv("CSA_SMTP_USE_TLS", "true").lower() in {"1", "true", "yes", "on"}
SMTP_USE_SSL = os.getenv("CSA_SMTP_USE_SSL", "false").lower() in {"1", "true", "yes", "on"}
SMTP_TIMEOUT = int(os.getenv("CSA_SMTP_TIMEOUT", "30"))

EXPORT_DIRECTORY = BASE_DIRECTORY / "exports"
FILE_PRODUCER = os.getenv("CSA_FILE_PRODUCER", "Community Service Awards Manager")
FILE_PUBLISHER = os.getenv("CSA_FILE_PUBLISHER", "Montclair Public Schools")
DASHBOARD_DEFAULT_WIDTH = int(os.getenv("CSA_DASHBOARD_WIDTH", "1200"))
DASHBOARD_MINIMUM_WIDTH = int(os.getenv("CSA_DASHBOARD_MINIMUM_WIDTH", "1150"))
DASHBOARD_DEFAULT_HEIGHT = int(os.getenv("CSA_DASHBOARD_HEIGHT", "900"))
