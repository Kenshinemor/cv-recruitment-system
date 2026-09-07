import os
import base64
from datetime import datetime
from email.utils import parseaddr

from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build


SCOPES = [
    "https://www.googleapis.com/auth/gmail.readonly"
]


# ==========================================
# KONEKSI GMAIL
# ==========================================

def get_gmail_service():

    creds = None

    if os.path.exists("token.json"):

        creds = Credentials.from_authorized_user_file(
            "token.json",
            SCOPES
        )

    if not creds or not creds.valid:

        if creds and creds.expired and creds.refresh_token:

            creds.refresh(Request())

        else:

            flow = InstalledAppFlow.from_client_secrets_file(
                "credentials.json",
                SCOPES
            )

            creds = flow.run_local_server(
                port=0
            )

        with open("token.json", "w") as token:

            token.write(
                creds.to_json()
            )

    service = build(
        "gmail",
        "v1",
        credentials=creds
    )

    return service


# ==========================================
# AMBIL TEXT DARI EMAIL
# ==========================================

def get_email_body(payload):

    body = ""

    # --------------------------------------
    # EMAIL BIASA
    # --------------------------------------

    if payload.get("body", {}).get("data"):

        data = payload["body"]["data"]

        try:

            body = base64.urlsafe_b64decode(
                data
            ).decode(
                "utf-8",
                errors="ignore"
            )

        except Exception:

            body = ""

        return body


    # --------------------------------------
    # EMAIL MULTIPART
    # --------------------------------------

    parts = payload.get(
        "parts",
        []
    )


    # Cari text/plain

    for part in parts:

        mime_type = part.get(
            "mimeType",
            ""
        )

        if mime_type == "text/plain":

            data = part.get(
                "body",
                {}
            ).get(
                "data"
            )

            if data:

                try:

                    body = base64.urlsafe_b64decode(
                        data
                    ).decode(
                        "utf-8",
                        errors="ignore"
                    )

                except Exception:

                    body = ""

                if body:

                    return body


    # --------------------------------------
    # CARI DI DALAM MULTIPART
    # --------------------------------------

    for part in parts:

        if part.get("parts"):

            body = get_email_body(
                part
            )

            if body:

                return body


    return ""


# ==========================================
# AMBIL EMAIL BARU
# ==========================================

def get_new_emails():

    service = get_gmail_service()


    # --------------------------------------
    # AMBIL EMAIL INBOX
    # --------------------------------------

    results = service.users().messages().list(

        userId="me",

        labelIds=["INBOX"],

        maxResults=200

    ).execute()


    messages = results.get(
        "messages",
        []
    )


    emails = []


    # ==========================================
    # DAFTAR POSISI
    # ==========================================

    POSITIONS = {

        # QUALITY CONTROL
        "quality control staff": "quality_control",
        "quality control": "quality_control",
        "qc staff": "quality_control",
        "qc": "quality_control",

        # OPERATOR PRODUKSI
        "operator produksi": "operator_produksi",
        "operator production": "operator_produksi",
        "production operator": "operator_produksi",

        # PROGRAMMER
        "programmer": "programmer",

        # STAFF PRODUKSI
        "staff produksi": "staff_produksi",
        "staff production": "staff_produksi",

        # HR
        "human resources": "hr",
        "human resource": "hr",
        "hr staff": "hr",
        "hr": "hr"
    }


    # ==========================================
    # PROSES EMAIL
    # ==========================================

    for message in messages:

        message_id = message["id"]


        # --------------------------------------
        # DETAIL EMAIL
        # --------------------------------------

        try:

            msg = service.users().messages().get(

                userId="me",

                id=message_id,

                format="full"

            ).execute()

        except Exception as e:

            print(
                "Gagal mengambil email:",
                e
            )

            continue


        payload = msg.get(
            "payload",
            {}
        )


        headers = payload.get(
            "headers",
            []
        )


        # ======================================
        # DATA HEADER
        # ======================================

        sender = ""

        applicant_name = "Belum diketahui"

        subject = ""


        # ======================================
        # BACA HEADER EMAIL
        # ======================================

        for header in headers:

            header_name = header.get(
                "name",
                ""
            ).lower()

            value = header.get(
                "value",
                ""
            )


            # ----------------------------------
            # FROM
            # ----------------------------------

            if header_name == "from":

                applicant_name, sender = parseaddr(
                    value
                )


                # Jika nama kosong

                if not applicant_name:

                    applicant_name = "Belum diketahui"


                # Jika email kosong

                if not sender:

                    sender = value


            # ----------------------------------
            # SUBJECT
            # ----------------------------------

            elif header_name == "subject":

                subject = value


        # ======================================
        # WAKTU EMAIL
        # ======================================

        internal_date = msg.get(
            "internalDate"
        )


        if internal_date:

            timestamp = int(
                internal_date
            ) / 1000


            received_at = datetime.fromtimestamp(
                timestamp
            )

        else:

            received_at = None


        # ======================================
        # ISI EMAIL
        # ======================================

        body = get_email_body(
            payload
        )


        # ======================================
        # CARI ATTACHMENT
        # ======================================

        attachments = []


        def find_attachments(parts):

            for part in parts:

                filename = part.get(
                    "filename",
                    ""
                )


                body_data = part.get(
                    "body",
                    {}
                )


                attachment_id = body_data.get(
                    "attachmentId"
                )


                # ------------------------------
                # ATTACHMENT
                # ------------------------------

                if filename and attachment_id:

                    attachments.append({

                        "filename": filename,

                        "attachment_id": attachment_id

                    })


                # ------------------------------
                # MULTIPART
                # ------------------------------

                if part.get("parts"):

                    find_attachments(
                        part["parts"]
                    )


        find_attachments(
            payload.get(
                "parts",
                []
            )
        )


        # ======================================
        # FILTER FILE CV
        # ======================================

        cv_attachments = []


        for attachment in attachments:

            filename = attachment[
                "filename"
            ].lower()


            if filename.endswith(
                (
                    ".pdf",
                    ".doc",
                    ".docx"
                )
            ):

                cv_attachments.append(
                    attachment
                )


        # ======================================
        # HARUS ADA CV
        # ======================================

        if not cv_attachments:

            print(
                "Dilewati - tidak ada CV:",
                subject
            )

            continue


        # ======================================
        # FILTER EMAIL LAMARAN
        # ======================================

        text_to_check = (

            subject
            + " "
            + body

        ).lower()


        allowed_keywords = [

            "lamaran",

            "lamaran kerja",

            "cv",

            "curriculum vitae",

            "resume",

            "job application",

            "application",

            "apply",

            "melamar",

            "lowongan"

        ]


        has_keyword = any(

            keyword in text_to_check

            for keyword in allowed_keywords

        )


        # ======================================
        # BUKAN LAMARAN
        # ======================================

        if not has_keyword:

            print(
                "Dilewati - bukan email lamaran:",
                subject
            )

            continue


        # ======================================
        # DETEKSI POSISI
        # ======================================

        position = None


        # Urutkan keyword dari terpanjang
        # supaya lebih akurat

        sorted_positions = sorted(
            POSITIONS.items(),
            key=lambda x: len(x[0]),
            reverse=True
        )


        for keyword, folder in sorted_positions:

            if keyword in text_to_check:

                position = folder

                break


        # ======================================
        # POSISI TIDAK DIKENAL
        # ======================================

        if position is None:

            print(
                "Dilewati - posisi tidak diketahui:",
                subject
            )

            continue


        # ======================================
        # MASUKKAN DATA
        # ======================================

        emails.append({

            "id": message_id,

            "name": applicant_name,

            "sender": sender,

            "subject": subject,

            "body": body,

            "received_at": received_at,

            "position": position,

            "attachments": cv_attachments

        })


    # ==========================================
    # URUTKAN EMAIL TERBARU
    # ==========================================

    emails.sort(

        key=lambda x: (

            x["received_at"] is not None,

            x["received_at"]

        ),

        reverse=True

    )


    return emails


# ==========================================
# DOWNLOAD ATTACHMENT
# ==========================================

def download_attachment(

    service,

    message_id,

    attachment_id,

    filename,

    position="lainnya"

):

    try:

        attachment = service.users().messages().attachments().get(

            userId="me",

            messageId=message_id,

            id=attachment_id

        ).execute()

    except Exception as e:

        print(
            "Gagal download attachment:",
            e
        )

        return None


    data = attachment.get(
        "data"
    )


    if not data:

        return None


    try:

        file_data = base64.urlsafe_b64decode(
            data
        )

    except Exception:

        return None


    # ==========================================
    # FOLDER POSISI
    # ==========================================

    position_folder = position.lower()

    position_folder = (

        position_folder

        .replace(" ", "_")

        .replace("/", "_")

    )


    folder = os.path.join(

        "uploads",

        position_folder

    )


    os.makedirs(

        folder,

        exist_ok=True

    )


    # ==========================================
    # CEGAH NAMA FILE BERMASALAH
    # ==========================================

    filename = os.path.basename(
        filename
    )


    file_path = os.path.join(

        folder,

        filename

    )


    # ==========================================
    # SIMPAN FILE
    # ==========================================

    try:

        with open(

            file_path,

            "wb"

        ) as file:

            file.write(
                file_data
            )

    except Exception as e:

        print(
            "Gagal menyimpan CV:",
            e
        )

        return None


    # ==========================================
    # PATH UNTUK DATABASE
    # ==========================================

    return (

        position_folder
        + "/"
        + filename

    )


# ==========================================
# CEK AKUN GMAIL
# ==========================================

def get_gmail_account(service):

    profile = service.users().getProfile(

        userId="me"

    ).execute()


    return profile[
        "emailAddress"
    ]


# ==========================================
# TEST
# ==========================================

if __name__ == "__main__":

    service = get_gmail_service()


    account = get_gmail_account(
        service
    )


    print(
        "Akun Gmail:",
        account
    )


    emails = get_new_emails()


    print(
        "Jumlah email:",
        len(emails)
    )


    for email in emails:

        print(
            "--------------------------------"
        )

        print(
            "Nama:",
            email["name"]
        )

        print(
            "Email:",
            email["sender"]
        )

        print(
            "Subject:",
            email["subject"]
        )

        print(
            "Tanggal:",
            email["received_at"]
        )

        print(
            "Posisi:",
            email["position"]
        )

        print(
            "Attachment:",
            email["attachments"]
        )