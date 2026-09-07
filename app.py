import os

from flask import send_file
from openpyxl import Workbook
from io import BytesIO
from flask import (
    Flask,
    render_template,
    request,
    redirect,
    url_for,
    session,
    send_from_directory
)

from gmail import (
    get_new_emails,
    get_gmail_service,
    download_attachment
)

import mysql.connector


app = Flask(__name__)

# ==========================================
# SECRET KEY
# ==========================================

app.secret_key = "rahasia123"


# ==========================================
# KONEKSI DATABASE
# ==========================================

def get_db_connection():

    db = mysql.connector.connect(
        host="localhost",
        user="root",
        password="",
        database="database.db"
    )

    return db

# ==========================================
# HALAMAN PELAMAR
# ==========================================

@app.route("/pelamar")
def pelamar():

    if "user_id" not in session:
        return redirect(url_for("login"))

    search = request.args.get("search", "").strip()
    position = request.args.get("position", "").strip()
    date_from = request.args.get("date_from", "").strip()
    date_to = request.args.get("date_to", "").strip()

    db = get_db_connection()
    cursor = db.cursor(dictionary=True)

    # ==========================
    # QUERY DATA PELAMAR
    # ==========================

    query = """
        SELECT *
        FROM emails
        WHERE 1=1
    """

    params = []

    # ==========================
    # SEARCH
    # ==========================

    if search:

        query += """
            AND (
                LOWER(name) LIKE LOWER(%s)
                OR LOWER(sender) LIKE LOWER(%s)
                OR LOWER(position) LIKE LOWER(%s)
                OR LOWER(subject) LIKE LOWER(%s)
            )
        """

        keyword = f"%{search}%"

        params.extend([
            keyword,
            keyword,
            keyword,
            keyword
        ])

    # ==========================
    # FILTER POSISI
    # ==========================

    if position:

        query += """
            AND LOWER(position) = LOWER(%s)
        """

        params.append(position)

    # ==========================
    # FILTER TANGGAL MULAI
    # ==========================

    if date_from:

        query += """
            AND DATE(received_at) >= %s
        """

        params.append(date_from)

    # ==========================
    # FILTER TANGGAL AKHIR
    # ==========================

    if date_to:

        query += """
            AND DATE(received_at) <= %s
        """

        params.append(date_to)

    # ==========================
    # URUTKAN TERBARU
    # ==========================

    query += """
        ORDER BY received_at DESC
    """

    cursor.execute(query, params)

    applicants = cursor.fetchall()

    # ==========================
    # DAFTAR POSISI
    # ==========================

    cursor.execute("""
        SELECT DISTINCT position
        FROM emails
        WHERE position IS NOT NULL
        AND position != ''
        ORDER BY position ASC
    """)

    positions = cursor.fetchall()

    cursor.close()
    db.close()

    return render_template(
        "pelamar.html",
        username=session["username"],
        applicants=applicants,
        positions=positions,

        # kirim kembali filter ke HTML
        search=search,
        selected_position=position,
        date_from=date_from,
        date_to=date_to
    )
# ==========================================
# EXPORT EXCEL
# ==========================================

@app.route("/export-excel")
def export_excel():

    if "user_id" not in session:
        return redirect(url_for("login"))

    search = request.args.get("search", "").strip()
    position = request.args.get("position", "").strip()
    date_from = request.args.get("date_from", "").strip()
    date_to = request.args.get("date_to", "").strip()

    db = get_db_connection()
    cursor = db.cursor(dictionary=True)

    query = """
        SELECT
            name,
            sender,
            position,
            received_at,
            subject,
            cv_file
        FROM emails
        WHERE 1=1
    """

    params = []

    # ==========================
    # FILTER SEARCH
    # ==========================

    if search:

        query += """
            AND (
                LOWER(name) LIKE LOWER(%s)
                OR LOWER(sender) LIKE LOWER(%s)
                OR LOWER(position) LIKE LOWER(%s)
                OR LOWER(subject) LIKE LOWER(%s)
            )
        """

        keyword = f"%{search}%"

        params.extend([
            keyword,
            keyword,
            keyword,
            keyword
        ])

    # ==========================
    # FILTER POSISI
    # ==========================

    if position:

        query += """
            AND LOWER(position) = LOWER(%s)
        """

        params.append(position)

    # ==========================
    # FILTER TANGGAL MULAI
    # ==========================

    if date_from:

        query += """
            AND DATE(received_at) >= %s
        """

        params.append(date_from)

    # ==========================
    # FILTER TANGGAL AKHIR
    # ==========================

    if date_to:

        query += """
            AND DATE(received_at) <= %s
        """

        params.append(date_to)

    # ==========================
    # TERBARU
    # ==========================

    query += """
        ORDER BY received_at DESC
    """

    cursor.execute(query, params)

    applicants = cursor.fetchall()

    cursor.close()
    db.close()

    # ==========================
    # BUAT EXCEL
    # ==========================

    wb = Workbook()
    ws = wb.active
    ws.title = "Data Pelamar"

    ws.append([
        "No",
        "Nama Pelamar",
        "Email",
        "Posisi",
        "Tanggal Masuk",
        "Subject",
        "File CV"
    ])

    for no, applicant in enumerate(applicants, start=1):

        received_at = applicant["received_at"]

        if received_at:
            tanggal = received_at.strftime(
                "%d-%m-%Y %H:%M:%S"
            )
        else:
            tanggal = ""

        cv_file = applicant["cv_file"]

        if cv_file:

            cv_url = request.host_url.rstrip("/") + url_for(
                "uploaded_file",
                filename=cv_file
            )

            cv_text = "📄 Lihat CV"

        else:

            cv_url = ""
            cv_text = "Tidak ada CV"

        ws.append([
            no,
            applicant["name"] or "Belum diketahui",
            applicant["sender"],
            applicant["position"],
            tanggal,
            applicant["subject"],
            cv_text
        ])

        # ==========================
        # LINK CV
        # ==========================

        if cv_url:

            cell = ws.cell(
                row=ws.max_row,
                column=7
            )

            cell.hyperlink = cv_url
            cell.style = "Hyperlink"

    # ==========================
    # LEBAR KOLOM
    # ==========================

    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 35
    ws.column_dimensions["D"].width = 25
    ws.column_dimensions["E"].width = 22
    ws.column_dimensions["F"].width = 50
    ws.column_dimensions["G"].width = 20

    output = BytesIO()

    wb.save(output)
    output.seek(0)

    # ==========================
    # NAMA FILE
    # ==========================

    filename = "data_pelamar"

    if position:
        filename += f"_{position}"

    if date_from:
        filename += f"_dari_{date_from}"

    if date_to:
        filename += f"_sampai_{date_to}"

    filename += ".xlsx"

    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype=(
            "application/vnd.openxmlformats-"
            "officedocument.spreadsheetml.sheet"
        )
    )

    # ==========================================
    # BUAT FILE EXCEL
    # ==========================================

    wb = Workbook()

    ws = wb.active

    ws.title = "Data Pelamar"


    # ==========================================
    # HEADER
    # ==========================================

    ws.append([
        "No",
        "Nama Pelamar",
        "Email",
        "Posisi",
        "Tanggal Masuk",
        "Subject",
        "CV"
    ])


    # ==========================================
    # DATA PELAMAR
    # ==========================================

    for no, applicant in enumerate(applicants, start=1):

        received_at = applicant["received_at"]

        if received_at:

            tanggal = received_at.strftime(
                "%d-%m-%Y %H:%M:%S"
            )

        else:

            tanggal = "-"


        # ======================================
        # LINK CV
        # ======================================

        cv_file = applicant["cv_file"]

        if cv_file:

            # URL menuju file CV
            cv_url = request.host_url.rstrip("/") + url_for(
                "uploaded_file",
                filename=cv_file
            )

        else:

            cv_url = ""


        # ======================================
        # MASUKKAN DATA
        # ======================================

        ws.append([
            no,
            applicant["name"] or "Belum diketahui",
            applicant["sender"],
            applicant["position"],
            tanggal,
            applicant["subject"],
            "📄 Lihat CV" if cv_url else "Tidak ada CV"
        ])


        # ======================================
        # BUAT LINK PADA CELL CV
        # ======================================

        if cv_url:

            cell = ws.cell(
                row=ws.max_row,
                column=7
            )

            cell.hyperlink = cv_url

            cell.style = "Hyperlink"


    # ==========================================
    # LEBAR KOLOM
    # ==========================================

    ws.column_dimensions["A"].width = 8

    ws.column_dimensions["B"].width = 30

    ws.column_dimensions["C"].width = 35

    ws.column_dimensions["D"].width = 25

    ws.column_dimensions["E"].width = 22

    ws.column_dimensions["F"].width = 50

    ws.column_dimensions["G"].width = 20


    # ==========================================
    # FREEZE HEADER
    # ==========================================

    ws.freeze_panes = "A2"


    # ==========================================
    # SIMPAN KE MEMORY
    # ==========================================

    output = BytesIO()

    wb.save(output)

    output.seek(0)


    # ==========================================
    # NAMA FILE
    # ==========================================

    if position:

        filename = (
            f"data_pelamar_"
            f"{position.replace(' ', '_')}.xlsx"
        )

    else:

        filename = "data_semua_pelamar.xlsx"


    # ==========================================
    # DOWNLOAD EXCEL
    # ==========================================

    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype=(
            "application/vnd.openxmlformats-"
            "officedocument.spreadsheetml.sheet"
        )
    )
# ==========================================
# HALAMAN LOGIN
# ==========================================

@app.route("/", methods=["GET", "POST"])
def login():

    if request.method == "POST":

        username = request.form["username"]
        password = request.form["password"]

        db = get_db_connection()

        cursor = db.cursor(dictionary=True)

        cursor.execute(
            """
            SELECT *
            FROM users
            WHERE username = %s
            AND password = %s
            """,
            (username, password)
        )

        user = cursor.fetchone()

        cursor.close()
        db.close()

        if user:

            session["user_id"] = user["id"]
            session["username"] = user["username"]

            return redirect(
                url_for("dashboard")
            )

        else:

            return render_template(
                "login.html",
                error="Username atau password salah"
            )

    return render_template("login.html")


# ==========================================
# DASHBOARD
# ==========================================

@app.route("/dashboard")
def dashboard():

    if "user_id" not in session:

        return redirect(
            url_for("login")
        )

    db = get_db_connection()

    cursor = db.cursor(dictionary=True)


    # ======================================
    # TOTAL EMAIL / PELAMAR
    # ======================================

    cursor.execute("""
        SELECT COUNT(*) AS total
        FROM emails
    """)

    total_emails = cursor.fetchone()["total"]

    total_applicants = total_emails


    # ======================================
    # TOTAL QUALITY CONTROL
    # ======================================

    cursor.execute("""
        SELECT COUNT(*) AS total
        FROM emails
        WHERE LOWER(position) = 'quality control'
    """)

    total_quality_control = cursor.fetchone()["total"]


    # ======================================
    # TOTAL OPERATOR PRODUKSI
    # ======================================

    cursor.execute("""
        SELECT COUNT(*) AS total
        FROM emails
        WHERE LOWER(position) = 'operator produksi'
    """)

    total_operator_produksi = cursor.fetchone()["total"]


    # ======================================
    # TOTAL PROGRAMMER
    # ======================================

    cursor.execute("""
        SELECT COUNT(*) AS total
        FROM emails
        WHERE LOWER(position) = 'programmer'
    """)

    total_programmer = cursor.fetchone()["total"]


    # ======================================
    # TOTAL STAFF PRODUKSI
    # ======================================

    cursor.execute("""
        SELECT COUNT(*) AS total
        FROM emails
        WHERE LOWER(position) = 'staff produksi'
    """)

    total_produksi = cursor.fetchone()["total"]


    # ======================================
    # TOTAL HR
    # ======================================

    cursor.execute("""
        SELECT COUNT(*) AS total
        FROM emails
        WHERE LOWER(position) = 'hr'
    """)

    total_hr = cursor.fetchone()["total"]


    # ======================================
    # DATA PELAMAR
    # TERBARU DI ATAS
    # ======================================

    cursor.execute("""
        SELECT *
        FROM emails
        ORDER BY received_at DESC
    """)

    applicants = cursor.fetchall()


    cursor.close()
    db.close()


    return render_template(
        "dashboard.html",

        username=session["username"],

        total_emails=total_emails,

        total_applicants=total_applicants,

        total_quality_control=total_quality_control,

        total_operator_produksi=total_operator_produksi,

        total_programmer=total_programmer,

        total_produksi=total_produksi,

        total_hr=total_hr,

        applicants=applicants
    )
# ==========================================
# TANDAI CV SUDAH DIPERIKSA
# ==========================================

@app.route("/periksa-cv/<int:id>", methods=["POST"])
def periksa_cv(id):

    # ======================================
    # CEK LOGIN
    # ======================================

    if "user_id" not in session:
        return redirect(url_for("login"))

    # ======================================
    # UPDATE STATUS
    # ======================================

    db = get_db_connection()
    cursor = db.cursor()

    cursor.execute(
        """
        UPDATE emails
        SET status = 'Sudah diperiksa'
        WHERE id = %s
        """,
        (id,)
    )

    db.commit()

    cursor.close()
    db.close()

    # ======================================
    # KEMBALI KE HALAMAN PELAMAR
    # ======================================

    return redirect(url_for("pelamar"))

# ==========================================
# LOGOUT
# ==========================================

@app.route("/logout")
def logout():

    session.clear()

    return redirect(
        url_for("login")
    )


# ==========================================
# MELIHAT FILE CV
# ==========================================

@app.route("/uploads/<path:filename>")
def uploaded_file(filename):

    return send_from_directory(
        "uploads",
        filename
    )


# ==========================================
# SYNC EMAIL
# ==========================================

@app.route("/sync-email")
def sync_email():

    if "user_id" not in session:

        return redirect(
            url_for("login")
        )


    print("")
    print("================================")
    print("       SYNC EMAIL DIMULAI")
    print("================================")


    # ======================================
    # AMBIL EMAIL GMAIL
    # ======================================

    emails = get_new_emails()

    service = get_gmail_service()


    # ======================================
    # DATABASE
    # ======================================

    db = get_db_connection()

    cursor = db.cursor()


    jumlah_baru = 0

    jumlah_dilewati = 0


    # ======================================
    # LOOP EMAIL
    # ======================================

    for email in emails:
        
        name = email["name"]

        sender = email["sender"]

        subject = email["subject"]

        body = email["body"]

        received_at = email["received_at"]


        # ==================================
        # CEK ATTACHMENT CV
        # ==================================

        cv_attachment = None


        for attachment in email.get(
            "attachments",
            []
        ):

            filename = attachment["filename"]

            extension = os.path.splitext(
                filename
            )[1].lower()


            # HANYA PDF / DOC / DOCX

            if extension in [
                ".pdf",
                ".doc",
                ".docx"
            ]:

                cv_attachment = attachment

                break


        # ==================================
        # JIKA TIDAK ADA CV
        # JANGAN SIMPAN EMAIL
        # ==================================

        if cv_attachment is None:

            print(
                "DILEWATI - Tidak ada CV:",
                sender,
                subject
            )

            jumlah_dilewati += 1

            continue


        # ==================================
        # MENENTUKAN POSISI
        # ==================================

        text = (
            subject
            + " "
            + body
        ).lower()


        # ==================================
        # DAFTAR POSISI
        # ==================================

        if (
            "quality control" in text
            or "quality_control" in text
            or "qc" in text
        ):

            position = "Quality Control"


        elif (
            "operator produksi" in text
            or "operator production" in text
            or "production operator" in text
        ):

            position = "Operator Produksi"


        elif "programmer" in text:

            position = "Programmer"


        elif (
            "staff produksi" in text
            or "staff production" in text
            or "produksi" in text
            or "production" in text
        ):

            position = "Staff Produksi"


        elif (
            "hr" in text
            or "human resource" in text
            or "human resources" in text
        ):

            position = "HR"


        else:

            position = "Lainnya"


# ==================================
# CEK DUPLIKAT EMAIL + POSISI
# ==================================

        cursor.execute(
            """
            SELECT id
            FROM emails
            WHERE LOWER(sender) = LOWER(%s)
            AND LOWER(position) = LOWER(%s)
            LIMIT 1
            """,
            (
                sender,
                position
            )
        )

        existing = cursor.fetchone()


        if existing:

            print(
                "DILEWATI - Email dan posisi sudah terdaftar:",
                sender,
                position
            )

            jumlah_dilewati += 1

            continue
        # ==================================
        # DOWNLOAD CV
        # ==================================

        filename = cv_attachment["filename"]


        cv_file = download_attachment(

            service,

            email["id"],

            cv_attachment["attachment_id"],

            filename,

            position

        )


        # ==================================
        # JIKA DOWNLOAD CV GAGAL
        # ==================================

        if not cv_file:

            print(
                "GAGAL DOWNLOAD CV:",
                filename
            )

            jumlah_dilewati += 1

            continue


        # ==================================
        # SIMPAN EMAIL + CV KE DATABASE
        # ==================================

        cursor.execute(
            """
            INSERT INTO emails
            (
                name,
                sender,
                subject,
                body,
                received_at,
                cv_file,
                position
            )   

            VALUES
            (
                %s,
                %s,
                %s,
                %s,
                %s,
                %s,
                %s
            )
            """,
            (
                name,
                sender,
                subject,
                body,
                received_at,
                cv_file,
                position
            )
        )


        jumlah_baru += 1


        print(
            "CV berhasil disimpan:",
            filename
        )

        print(
            "Posisi:",
            position
        )


    # ======================================
    # COMMIT
    # ======================================

    db.commit()


    cursor.close()

    db.close()


    # ======================================
    # HASIL SYNC
    # ======================================

    print("")
    print("================================")
    print(
        "Email baru:",
        jumlah_baru
    )

    print(
        "Email dilewati:",
        jumlah_dilewati
    )

    print("================================")


    return redirect(
        url_for("dashboard")
    )


# ==========================================
# MENJALANKAN FLASK
# ==========================================

if __name__ == "__main__":

    app.run(
        debug=True
    )