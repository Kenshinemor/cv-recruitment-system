from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build

SCOPES = ["https://www.googleapis.com/auth/gmail.readonly"]


def connect_gmail():
    creds = None

    try:
        creds = Credentials.from_authorized_user_file(
            "token.json",
            SCOPES
        )
    except FileNotFoundError:
        pass

    if not creds or not creds.valid:
        flow = InstalledAppFlow.from_client_secrets_file(
            "credentials.json",
            SCOPES
        )

        creds = flow.run_local_server(port=0)

        with open("token.json", "w") as token:
            token.write(creds.to_json())

    service = build("gmail", "v1", credentials=creds)

    return service


gmail = connect_gmail()

print("Berhasil terhubung ke Gmail!")

def get_emails(service):
    
    results = service.users().messages().list(
        userId="me",
        q="has:attachment"
    ).execute()

    messages = results.get("messages", [])

    return messages

emails = get_emails(gmail)

print("Jumlah email:", len(emails))

position = "Programmer"

folder = f"CV/{position}"