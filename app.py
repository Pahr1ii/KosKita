
import os
import csv
import io
import secrets
import re
import calendar

from datetime import date, timedelta
from decimal import Decimal, InvalidOperation
from functools import wraps

from dotenv import load_dotenv

from flask import (
    Flask, render_template, request, redirect, url_for,
    session, flash, abort, make_response
)

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

import pymysql
from pymysql.cursors import DictCursor
from werkzeug.security import check_password_hash


load_dotenv()

app = Flask(__name__)

app.config["SECRET_KEY"] = os.getenv("SECRET_KEY")

if not app.config["SECRET_KEY"]:
    raise RuntimeError(
        "SECRET_KEY belum diatur. "
        "Pastikan file .env tersedia dan berisi SECRET_KEY."
    )

app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax"
)




DB_CONFIG = {
    "host": os.getenv("DB_HOST", "127.0.0.1"),
    "user": os.getenv("DB_USER", "root"),
    "password": os.getenv("DB_PASSWORD", ""),
    "database": os.getenv("DB_NAME", "kos_kosan"),
    "port": int(os.getenv("DB_PORT", "3306")),
    "cursorclass": DictCursor,
    "autocommit": True,
}


def db():
    return pymysql.connect(**DB_CONFIG)



TABLES = {
    "pemilik": {
        "title": "Pemilik", "pk": "id_pemilik",
        "fields": [
            ("nama_pemilik", "Nama pemilik", "text", True),
            ("no_telp", "Nomor telepon", "text", True),
        ],
    },

    "penghuni": {
        "title": "Penghuni", "pk": "id_penghuni",
        "fields": [
            ("nama_penghuni", "Nama penghuni", "text", True),
            ("no_telp", "Nomor telepon", "text", True),
            ("asal", "Asal", "text", True),
            ("pekerjaan", "Pekerjaan", "text", True),
        ],
    },

    "gedung_kos": {
        "title": "Gedung kos", "pk": "id_gedung",
        "fields": [
            ("id_pemilik", "Pemilik", "fk:pemilik:id_pemilik:nama_pemilik", True),
            ("nama_gedung", "Nama gedung", "text", True),
            ("total_kamar", "Total kamar", "number", True),
            ("jumlah_lantai", "Jumlah lantai", "number", True),
            ("alamat", "Alamat", "textarea", True),
        ],
    },

    "kamar": {
        "title": "Kamar", "pk": "id_kamar",
        "fields": [
            ("id_gedung", "Gedung", "fk:gedung_kos:id_gedung:nama_gedung", True),
            ("no_kamar", "Nomor kamar", "text", True),
            ("lantai", "Lantai", "number", True),
            ("harga_sewa", "Harga sewa", "number", True),
            ("status_kamar", "Status kamar", "select:tersedia|terisi|perbaikan", True),
        ],
    },

    "akun_pengguna": {
        "title": "Akun pengguna", "pk": "id_user",
        "fields": [
            ("id_penghuni", "Penghuni (opsional)", "fk_optional:penghuni:id_penghuni:nama_penghuni", False),
            ("id_pemilik", "Pemilik (opsional)", "fk_optional:pemilik:id_pemilik:nama_pemilik", False),
            ("username", "Username", "text", True),
            ("password", "Password baru (kosongkan saat edit)", "password", False),
            ("role", "Role", "select:admin|penghuni", True),
        ],
    },

    "fasilitas_kamar": {
        "title": "Fasilitas kamar", "pk": "id_fasilitas",
        "fields": [
            ("id_kamar", "Kamar", "fk:kamar:id_kamar:no_kamar", True),
            ("nama_fasilitas", "Nama fasilitas", "text", True),
            ("kondisi", "Kondisi", "text", True),
        ],
    },

    "kontrak_sewa": {
        "title": "Kontrak sewa", "pk": "id_kontrak",
        "fields": [
            ("id_penghuni", "Penghuni", "fk:penghuni:id_penghuni:nama_penghuni", True),
            ("id_kamar", "Kamar", "fk:kamar:id_kamar:no_kamar", True),
            ("tanggal_mulai", "Tanggal mulai", "date", True),
            ("tanggal_selesai", "Tanggal selesai", "date", True),
            ("status_kontrak", "Status kontrak", "select:aktif|selesai|dibatalkan", True),
        ],
    },

    "tagihan_bulanan": {
        "title": "Tagihan bulanan", "pk": "id_tagihan",
        "fields": [
            ("id_kontrak", "Kontrak", "fk:kontrak_sewa:id_kontrak:id_kontrak", True),
            ("bulan_tagihan", "Bulan tagihan", "date", True),
            ("jumlah_tagihan", "Jumlah tagihan", "number", True),
            ("tanggal_jatuh_tempo", "Jatuh tempo", "date", True),
            ("status_tagihan", "Status tagihan", "select:belum_bayar|sebagian|lunas", True),
        ],
    },

    "pembayaran": {
        "title": "Pembayaran", "pk": "id_pembayaran",
        "fields": [
            ("id_tagihan", "Tagihan", "fk:tagihan_bulanan:id_tagihan:id_tagihan", True),
            ("tanggal_pembayaran", "Tanggal pembayaran", "date", True),
            ("jumlah_pembayaran", "Jumlah pembayaran", "number", True),
            ("metode_pembayaran", "Metode pembayaran (simulasi)", "select:Tunai|Transfer Bank|QRIS (Simulasi)", True),
        ],
    },

    "keluhan": {
        "title": "Keluhan", "pk": "id_keluhan",
        "fields": [
            ("id_penghuni", "Penghuni", "fk:penghuni:id_penghuni:nama_penghuni", True),
            ("id_kamar", "Kamar", "fk:kamar:id_kamar:no_kamar", True),
            ("tanggal_keluhan", "Tanggal keluhan", "date", True),
            ("deskripsi_keluhan", "Deskripsi keluhan", "textarea", True),
            ("status_keluhan", "Status keluhan", "select:menunggu|diproses|selesai", True),
        ],
    },
}


# ============================================================
# CSRF PROTECTION
# ============================================================

def csrf_token():
    if "csrf_token" not in session:
        session["csrf_token"] = secrets.token_urlsafe(32)

    return session["csrf_token"]


app.jinja_env.globals["csrf_token"] = csrf_token


@app.before_request
def protect_post_requests():
    if request.method == "POST":
        sent = request.form.get("csrf_token", "")
        expected = session.get("csrf_token", "")

        if not sent or not expected or not secrets.compare_digest(sent, expected):
            abort(
                400,
                description="Sesi formulir tidak valid. Muat ulang halaman lalu coba lagi."
            )


# ============================================================
# AKTIVITAS
# ============================================================

def ensure_activity_table(cur):
    # Perubahan skema bersifat aditif:
    # hanya membuat tabel baru jika belum ada.
    cur.execute("""
        CREATE TABLE IF NOT EXISTS aktivitas_kos (
            id_aktivitas BIGINT NOT NULL AUTO_INCREMENT PRIMARY KEY,
            id_user INT NULL,
            username VARCHAR(50) NOT NULL,
            aktivitas VARCHAR(30) NOT NULL,
            tabel_data VARCHAR(64) NOT NULL,
            detail TEXT NULL,
            waktu TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
            INDEX idx_aktivitas_waktu (waktu),
            INDEX idx_aktivitas_user (id_user)
        ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
    """)


def log_activity(cur, action, table_name, detail=""):
    ensure_activity_table(cur)

    cur.execute(
        """
        INSERT INTO aktivitas_kos
            (id_user, username, aktivitas, tabel_data, detail)
        VALUES (%s, %s, %s, %s, %s)
        """,
        (
            session.get("user_id"),
            session.get("username", "sistem"),
            action,
            table_name,
            str(detail)[:1000]
        )
    )


# ============================================================
# IDENTITAS DAN AUTENTIKASI
# ============================================================

def refresh_session_identity():
    conn = db()

    try:
        with conn.cursor() as cur:
            cur.execute(
                """
                SELECT id_user, id_penghuni, username, role
                FROM akun_pengguna
                WHERE id_user=%s
                """,
                (session["user_id"],)
            )

            user = cur.fetchone()

    finally:
        conn.close()

    if not user or user["role"] not in ("admin", "penghuni"):
        session.clear()
        return False

    if user["role"] == "penghuni" and not user["id_penghuni"]:
        session.clear()
        return False

    session.update(
        username=user["username"],
        role=user["role"],
        id_penghuni=user["id_penghuni"],
    )

    session.pop("id_pemilik", None)

    return True


def login_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if "user_id" not in session:
            return redirect(url_for("login"))

        if not refresh_session_identity():
            return redirect(url_for("login"))

        return fn(*args, **kwargs)

    return wrapper


def admin_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if session.get("role") != "admin":
            abort(403)

        return fn(*args, **kwargs)

    return wrapper


def penghuni_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if session.get("role") != "penghuni" or not session.get("id_penghuni"):
            abort(403)

        return fn(*args, **kwargs)

    return wrapper


def current_penghuni_id():
    penghuni_id = session.get("id_penghuni")

    if not penghuni_id:
        abort(403)

    return penghuni_id


# ============================================================
# DATA PENGHUNI
# ============================================================

def current_tenant_contract(cur, penghuni_id):
    cur.execute("""
        SELECT
            ks.id_kontrak,
            ks.id_penghuni,
            ks.id_kamar,
            ks.tanggal_mulai,
            ks.tanggal_selesai,
            ks.status_kontrak,
            k.no_kamar,
            k.lantai,
            k.harga_sewa,
            k.status_kamar,
            g.id_gedung,
            g.nama_gedung,
            g.alamat,
            p.nama_pemilik,
            p.no_telp
        FROM kontrak_sewa ks
        JOIN kamar k ON k.id_kamar = ks.id_kamar
        JOIN gedung_kos g ON g.id_gedung = k.id_gedung
        JOIN pemilik p ON p.id_pemilik = g.id_pemilik
        WHERE ks.id_penghuni = %s
          AND ks.status_kontrak = 'aktif'
          AND CURDATE() BETWEEN ks.tanggal_mulai AND ks.tanggal_selesai
        ORDER BY ks.tanggal_mulai DESC, ks.id_kontrak DESC
        LIMIT 1
    """, (penghuni_id,))

    return cur.fetchone()


def tenant_whatsapp_url(phone):
    digits = re.sub(r"\D", "", phone or "")

    if len(digits) < 8:
        return None

    if digits.startswith("0"):
        digits = "62" + digits[1:]

    return "https://wa.me/" + digits


def tenant_dashboard_data(penghuni_id):
    conn = db()

    try:
        with conn.cursor() as cur:
            cur.execute(
                """
                SELECT nama_penghuni
                FROM penghuni
                WHERE id_penghuni=%s
                """,
                (penghuni_id,)
            )

            penghuni = cur.fetchone()

            if not penghuni:
                abort(403)

            room = current_tenant_contract(cur, penghuni_id)

            if room:
                room["whatsapp_url"] = tenant_whatsapp_url(room["no_telp"])

                cur.execute(
                    """
                    SELECT nama_fasilitas, kondisi
                    FROM fasilitas_kamar
                    WHERE id_kamar=%s
                    ORDER BY nama_fasilitas
                    """,
                    (room["id_kamar"],)
                )

                facilities = cur.fetchall()

            else:
                facilities = []

            cur.execute(
                """
                SELECT
                    t.id_tagihan,
                    t.bulan_tagihan,
                    t.jumlah_tagihan,
                    t.tanggal_jatuh_tempo,
                    t.status_tagihan
                FROM tagihan_bulanan t
                JOIN kontrak_sewa k ON k.id_kontrak=t.id_kontrak
                WHERE k.id_penghuni=%s
                ORDER BY t.bulan_tagihan DESC, t.id_tagihan DESC
                LIMIT 5
                """,
                (penghuni_id,)
            )

            invoices = cur.fetchall()

            cur.execute(
                """
                SELECT
                    id_keluhan,
                    tanggal_keluhan,
                    deskripsi_keluhan,
                    status_keluhan
                FROM keluhan
                WHERE id_penghuni=%s
                ORDER BY tanggal_keluhan DESC, id_keluhan DESC
                LIMIT 4
                """,
                (penghuni_id,)
            )

            complaints = cur.fetchall()

            cur.execute(
                """
                SELECT COUNT(*) AS total
                FROM tagihan_bulanan t
                JOIN kontrak_sewa k ON k.id_kontrak=t.id_kontrak
                WHERE k.id_penghuni=%s
                  AND t.status_tagihan <> 'lunas'
                """,
                (penghuni_id,)
            )

            unpaid_count = cur.fetchone()["total"]

        return penghuni, room, facilities, invoices, complaints, unpaid_count

    finally:
        conn.close()


# ============================================================
# HALAMAN UTAMA
# ============================================================

@app.route("/")
def index():
    if "user_id" not in session:
        return redirect(url_for("login"))

    return redirect(url_for("dashboard"))


# ============================================================
# LOGIN
# ============================================================

@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")

        conn = db()

        try:
            with conn.cursor() as cur:
                cur.execute(
                    """
                    SELECT
                        id_user,
                        id_penghuni,
                        username,
                        password,
                        role
                    FROM akun_pengguna
                    WHERE username=%s
                    """,
                    (username,)
                )

                user = cur.fetchone()

        finally:
            conn.close()

        if user and check_password_hash(user["password"], password):

            if user["role"] == "penghuni" and not user.get("id_penghuni"):
                flash(
                    "Akun penghuni belum terhubung ke data penghuni. Hubungi administrator.",
                    "error"
                )

                return render_template("login.html"), 403

            if user["role"] not in ("admin", "penghuni"):
                flash("Role akun tidak valid. Hubungi administrator.", "error")

                return render_template("login.html"), 403

            session.clear()

            session["user_id"] = user["id_user"]
            session["username"] = user["username"]
            session["role"] = user["role"]
            session["id_penghuni"] = user.get("id_penghuni")
            session["csrf_token"] = secrets.token_urlsafe(32)

            try:
                conn = db()

                with conn.cursor() as cur:
                    log_activity(
                        cur,
                        "login",
                        "akun_pengguna",
                        f"Login {username}"
                    )

            except Exception:
                app.logger.exception("Gagal mencatat aktivitas login")

            finally:
                if "conn" in locals():
                    conn.close()

            return redirect(url_for("dashboard"))

        flash("Username atau password salah.", "error")

    return render_template("login.html")


# ============================================================
# LOGOUT
# ============================================================

@app.route("/logout", methods=["POST"])
@login_required
def logout():
    try:
        conn = db()

        with conn.cursor() as cur:
            log_activity(
                cur,
                "logout",
                "akun_pengguna",
                "Logout"
            )

    except Exception:
        app.logger.exception("Gagal mencatat aktivitas logout")

    finally:
        if "conn" in locals():
            conn.close()

    session.clear()

    return redirect(url_for("login"))


# ============================================================
# DASHBOARD
# ============================================================

@app.route("/dashboard")
@login_required
def dashboard():

    if session.get("role") == "penghuni":
        (
            penghuni,
            room,
            facilities,
            invoices,
            complaints,
            unpaid_count
        ) = tenant_dashboard_data(current_penghuni_id())

        return render_template(
            "tenant_dashboard.html",
            penghuni=penghuni,
            room=room,
            facilities=facilities,
            invoices=invoices,
            complaints=complaints,
            unpaid_count=unpaid_count,
        )

    if session.get("role") != "admin":
        abort(403)

    counts, alerts, activities = {}, {}, []

    conn = db()

    try:
        with conn.cursor() as cur:

            for table, config in TABLES.items():
                cur.execute(f"SELECT COUNT(*) AS total FROM `{table}`")
                counts[config["title"]] = cur.fetchone()["total"]

            cur.execute("""
                SELECT COUNT(*) AS total
                FROM tagihan_bulanan
                WHERE status_tagihan <> 'lunas'
                  AND tanggal_jatuh_tempo < CURDATE()
            """)

            alerts["Tagihan terlambat"] = cur.fetchone()["total"]

            cur.execute("""
                SELECT COUNT(*) AS total
                FROM kontrak_sewa
                WHERE status_kontrak = 'aktif'
                  AND tanggal_selesai BETWEEN CURDATE()
                  AND DATE_ADD(CURDATE(), INTERVAL 30 DAY)
            """)

            alerts["Kontrak berakhir ≤ 30 hari"] = cur.fetchone()["total"]

            cur.execute("""
                SELECT COUNT(*) AS total
                FROM fasilitas_kamar
                WHERE LOWER(kondisi) NOT IN ('baik', 'bagus', 'normal')
            """)

            alerts["Fasilitas perlu diperiksa"] = cur.fetchone()["total"]

            cur.execute("""
                SELECT COUNT(*) AS total
                FROM keluhan
                WHERE LOWER(status_keluhan) <> 'selesai'
            """)

            alerts["Keluhan belum selesai"] = cur.fetchone()["total"]

            ensure_activity_table(cur)

            cur.execute("""
                SELECT username, aktivitas, tabel_data, detail, waktu
                FROM aktivitas_kos
                ORDER BY waktu DESC, id_aktivitas DESC
                LIMIT 8
            """)

            activities = cur.fetchall()

    finally:
        conn.close()

    cur_metrics = {}
    conn = db()
    try:
        with conn.cursor() as cur:
            cur.execute("""SELECT COUNT(*) AS total,
                SUM(status_kamar='terisi') AS occupied,
                SUM(status_kamar='tersedia') AS available,
                SUM(status_kamar='perbaikan') AS repair
                FROM kamar""")
            cur_metrics = cur.fetchone()
            cur.execute("""SELECT COALESCE(SUM(jumlah_pembayaran),0) AS total
                FROM pembayaran WHERE YEAR(tanggal_pembayaran)=YEAR(CURDATE())
                AND MONTH(tanggal_pembayaran)=MONTH(CURDATE())""")
            cur_metrics["income_month"] = cur.fetchone()["total"]
    finally:
        conn.close()

    cur_metrics["percent"] = round((cur_metrics.get("occupied") or 0) * 100 / cur_metrics.get("total")) if cur_metrics.get("total") else 0
    return render_template(
        "dashboard.html",
        counts=counts,
        alerts=alerts,
        activities=activities,
        metrics=cur_metrics,
        today_label=date.today().strftime("%d %B %Y")
    )


@app.route("/laporan")
@login_required
@admin_required
def reports():
    from datetime import datetime
    try:
        selected_year = int(request.args.get("tahun", date.today().year))
    except (TypeError, ValueError):
        selected_year = date.today().year
    selected_year = max(2000, min(selected_year, date.today().year + 2))

    conn = db()
    try:
        with conn.cursor() as cur:
            cur.execute("""SELECT COUNT(*) AS total,
                SUM(status_kamar='terisi') AS occupied,
                SUM(status_kamar='tersedia') AS available,
                SUM(status_kamar='perbaikan') AS repair FROM kamar""")
            occupancy = cur.fetchone()
            cur.execute("""SELECT COALESCE(SUM(jumlah_pembayaran),0) AS total,
                COUNT(*) AS transactions FROM pembayaran
                WHERE YEAR(tanggal_pembayaran)=%s""", (selected_year,))
            yearly = cur.fetchone()
            cur.execute("""SELECT MONTH(tanggal_pembayaran) AS month_no,
                COALESCE(SUM(jumlah_pembayaran),0) AS total,
                COUNT(*) AS transactions FROM pembayaran
                WHERE YEAR(tanggal_pembayaran)=%s
                GROUP BY MONTH(tanggal_pembayaran) ORDER BY month_no""", (selected_year,))
            month_rows = cur.fetchall()
            month_map = {r["month_no"]: r for r in month_rows}
            monthly = [{"month": name, "total": month_map.get(i, {}).get("total", 0),
                        "transactions": month_map.get(i, {}).get("transactions", 0)}
                       for i, name in enumerate(["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"], 1)]
            cur.execute("""SELECT g.nama_gedung, COUNT(k.id_kamar) AS total,
                SUM(k.status_kamar='terisi') AS occupied,
                SUM(k.status_kamar='tersedia') AS available
                FROM gedung_kos g LEFT JOIN kamar k ON k.id_gedung=g.id_gedung
                GROUP BY g.id_gedung,g.nama_gedung ORDER BY g.nama_gedung""")
            buildings = cur.fetchall()
            cur.execute("""SELECT p.id_pembayaran,p.tanggal_pembayaran,
                p.jumlah_pembayaran,p.metode_pembayaran,t.id_tagihan,
                h.nama_penghuni,g.nama_gedung,k.no_kamar
                FROM pembayaran p JOIN tagihan_bulanan t ON t.id_tagihan=p.id_tagihan
                JOIN kontrak_sewa c ON c.id_kontrak=t.id_kontrak
                JOIN penghuni h ON h.id_penghuni=c.id_penghuni
                JOIN kamar k ON k.id_kamar=c.id_kamar
                JOIN gedung_kos g ON g.id_gedung=k.id_gedung
                WHERE YEAR(p.tanggal_pembayaran)=%s
                ORDER BY p.tanggal_pembayaran DESC,p.id_pembayaran DESC LIMIT 10""", (selected_year,))
            payments = cur.fetchall()
    finally:
        conn.close()

    total_rooms = occupancy["total"] or 0
    occupied = occupancy["occupied"] or 0
    occupancy["percent"] = round(occupied * 100 / total_rooms) if total_rooms else 0
    return render_template("reports.html", occupancy=occupancy, yearly=yearly,
                           monthly=monthly, buildings=buildings, payments=payments,
                           selected_year=selected_year)


# ============================================================
# MENU PENGHUNI
# ============================================================

TENANT_SECTIONS = {
    "kamar": (
        "Kamar Saya",
        "Informasi kamar yang terkait dengan kontrak aktif."
    ),

    "fasilitas": (
        "Fasilitas Kamar",
        "Fasilitas kamar yang sedang kamu tempati."
    ),

    "kontrak": (
        "Kontrak Saya",
        "Riwayat kontrak yang terhubung ke akunmu."
    ),

    "tagihan": (
        "Tagihan Saya",
        "Tagihan dari kontrak milikmu."
    ),

    "pembayaran": (
        "Riwayat Pembayaran",
        "Pembayaran untuk tagihan dari kontrak milikmu."
    ),

    "keluhan": (
        "Keluhan Saya",
        "Keluhan yang kamu ajukan kepada pengelola."
    ),

    "profil": (
        "Profil Saya",
        "Informasi profil penghuni yang terhubung ke akunmu."
    ),
}


# ============================================================
# HALAMAN KHUSUS PENGHUNI
# ============================================================

@app.route("/penghuni/<section>", methods=["GET", "POST"])
@login_required
@penghuni_required
def tenant_section(section):

    if section not in TENANT_SECTIONS:
        abort(404)

    penghuni_id = current_penghuni_id()

    title, description = TENANT_SECTIONS[section]

    status_note = None

    conn = db()

    try:
        with conn.cursor() as cur:

            if section == "kamar":

                room = current_tenant_contract(cur, penghuni_id)

                if room:
                    room["whatsapp_url"] = tenant_whatsapp_url(room["no_telp"])

                rows = [room] if room else []

                columns = [
                    ("nama_gedung", "Gedung"),
                    ("alamat", "Alamat"),
                    ("no_kamar", "Nomor kamar"),
                    ("lantai", "Lantai"),
                    ("status_kamar", "Status kamar"),
                    ("harga_sewa", "Harga sewa"),
                    ("tanggal_mulai", "Mulai kontrak"),
                    ("tanggal_selesai", "Akhir kontrak"),
                ]

                note = (
                    "Belum ada kamar yang ditetapkan melalui kontrak aktif."
                    if not room else None
                )

            elif section == "fasilitas":

                contract = current_tenant_contract(cur, penghuni_id)

                if contract:
                    cur.execute("""
                        SELECT nama_fasilitas, kondisi
                        FROM fasilitas_kamar
                        WHERE id_kamar=%s
                        ORDER BY nama_fasilitas
                    """, (contract["id_kamar"],))

                    rows = cur.fetchall()

                else:
                    rows = []

                columns = [
                    ("nama_fasilitas", "Fasilitas"),
                    ("kondisi", "Kondisi")
                ]

                note = "Fasilitas kamar belum tersedia." if not rows else None

            elif section == "kontrak":

                cur.execute("""
                    SELECT
                        ks.id_kontrak,
                        ks.tanggal_mulai,
                        ks.tanggal_selesai,
                        k.harga_sewa,
                        ks.status_kontrak,
                        k.no_kamar,
                        g.nama_gedung
                    FROM kontrak_sewa ks
                    JOIN kamar k ON k.id_kamar=ks.id_kamar
                    JOIN gedung_kos g ON g.id_gedung=k.id_gedung
                    WHERE ks.id_penghuni=%s
                    ORDER BY ks.tanggal_mulai DESC, ks.id_kontrak DESC
                """, (penghuni_id,))

                rows = cur.fetchall()

                columns = [
                    ("id_kontrak", "ID kontrak"),
                    ("nama_gedung", "Gedung"),
                    ("no_kamar", "Kamar"),
                    ("tanggal_mulai", "Tanggal mulai"),
                    ("tanggal_selesai", "Tanggal berakhir"),
                    ("harga_sewa", "Harga sewa"),
                    ("status_kontrak", "Status"),
                ]

                note = "Belum ada kontrak yang terhubung ke akunmu." if not rows else None

            elif section == "tagihan":

                cur.execute("""
                    SELECT
                        t.id_tagihan,
                        t.bulan_tagihan,
                        t.jumlah_tagihan,
                        t.tanggal_jatuh_tempo,
                        t.status_tagihan
                    FROM tagihan_bulanan t
                    JOIN kontrak_sewa ks ON ks.id_kontrak=t.id_kontrak
                    WHERE ks.id_penghuni=%s
                    ORDER BY t.bulan_tagihan DESC, t.id_tagihan DESC
                """, (penghuni_id,))

                rows = cur.fetchall()

                columns = [
                    ("id_tagihan", "ID tagihan"),
                    ("bulan_tagihan", "Periode"),
                    ("jumlah_tagihan", "Nominal"),
                    ("tanggal_jatuh_tempo", "Jatuh tempo"),
                    ("status_tagihan", "Status pembayaran"),
                ]

                note = "Belum ada tagihan untuk akunmu." if not rows else None

            elif section == "pembayaran":

                cur.execute("""
                    SELECT
                        p.id_pembayaran,
                        p.tanggal_pembayaran,
                        p.jumlah_pembayaran,
                        p.metode_pembayaran,
                        t.id_tagihan,
                        t.bulan_tagihan,
                        t.status_tagihan
                    FROM pembayaran p
                    JOIN tagihan_bulanan t ON t.id_tagihan=p.id_tagihan
                    JOIN kontrak_sewa ks ON ks.id_kontrak=t.id_kontrak
                    WHERE ks.id_penghuni=%s
                    ORDER BY p.tanggal_pembayaran DESC, p.id_pembayaran DESC
                """, (penghuni_id,))

                rows = cur.fetchall()

                columns = [
                    ("id_pembayaran", "ID pembayaran"),
                    ("tanggal_pembayaran", "Tanggal"),
                    ("jumlah_pembayaran", "Nominal"),
                    ("metode_pembayaran", "Metode"),
                    ("id_tagihan", "ID tagihan"),
                    ("bulan_tagihan", "Periode tagihan"),
                    ("status_tagihan", "Status tagihan"),
                ]

                note = "Belum ada pembayaran yang tercatat." if not rows else None

            elif section == "keluhan":

                if request.method == "POST":

                    description_text = request.form.get(
                        "deskripsi_keluhan", ""
                    ).strip()

                    if not description_text:
                        flash("Tuliskan keluhan terlebih dahulu.", "error")

                    elif len(description_text) > 5000:
                        flash("Keluhan maksimal 5.000 karakter.", "error")

                    else:
                        contract = current_tenant_contract(cur, penghuni_id)

                        if not contract:
                            flash(
                                "Keluhan dapat dikirim setelah kamar ditetapkan melalui kontrak aktif.",
                                "error"
                            )

                        else:
                            cur.execute("""
                                INSERT INTO keluhan (
                                    id_penghuni,
                                    id_kamar,
                                    tanggal_keluhan,
                                    deskripsi_keluhan,
                                    status_keluhan
                                )
                                VALUES (%s, %s, CURDATE(), %s, 'menunggu')
                            """, (
                                penghuni_id,
                                contract["id_kamar"],
                                description_text
                            ))

                            flash(
                                "Keluhan berhasil dikirim kepada pengelola.",
                                "success"
                            )

                    return redirect(
                        url_for("tenant_section", section="keluhan")
                    )

                cur.execute("""
                    SELECT
                        id_keluhan,
                        tanggal_keluhan,
                        deskripsi_keluhan,
                        status_keluhan
                    FROM keluhan
                    WHERE id_penghuni=%s
                    ORDER BY tanggal_keluhan DESC, id_keluhan DESC
                """, (penghuni_id,))

                rows = cur.fetchall()

                columns = [
                    ("id_keluhan", "ID keluhan"),
                    ("tanggal_keluhan", "Tanggal pengajuan"),
                    ("deskripsi_keluhan", "Keluhan"),
                    ("status_keluhan", "Status penanganan"),
                ]

                note = (
                    "Kategori dan tanggapan belum tersedia pada struktur database saat ini."
                )

            else:

                cur.execute("""
                    SELECT nama_penghuni, no_telp, asal, pekerjaan
                    FROM penghuni
                    WHERE id_penghuni=%s
                """, (penghuni_id,))

                profile = cur.fetchone()

                if not profile:
                    abort(403)

                rows = [profile]

                columns = [
                    ("nama_penghuni", "Nama"),
                    ("no_telp", "Nomor telepon"),
                    ("asal", "Asal"),
                    ("pekerjaan", "Pekerjaan"),
                ]

                note = (
                    "Hubungi administrator untuk memperbarui informasi profil."
                )

    finally:
        conn.close()

    return render_template(
        "tenant_section.html",
        section=section,
        title=title,
        description=description,
        rows=rows,
        columns=columns,
        note=note,
        status_note=status_note,
    )


# ============================================================
# FUNGSI DATA MASTER
# ============================================================


def get_options(kind, owner_table=None, record=None):
    parts = kind.split(":")
    table, pk, label = parts[1], parts[2], parts[3]
    conn = db()

    try:
        with conn.cursor() as cur:
            if table == "kamar":
                sql = """
                    SELECT k.id_kamar AS id,
                           CONCAT(g.nama_gedung, ' - Kamar ', k.no_kamar) AS label,
                           k.harga_sewa AS price
                    FROM kamar k
                    JOIN gedung_kos g ON g.id_gedung=k.id_gedung
                    WHERE 1=1
                """
                params = []

                if owner_table == "kontrak_sewa":
                    sql += """ AND (
                        (k.status_kamar='tersedia' AND NOT EXISTS (
                            SELECT 1 FROM kontrak_sewa ks
                            WHERE ks.id_kamar=k.id_kamar
                            AND ks.status_kontrak='aktif'
                        ))
                        OR k.id_kamar=%s
                    )"""
                    params.append(record.get("id_kamar") if record else -1)

                sql += " ORDER BY g.nama_gedung, k.no_kamar"
                cur.execute(sql, params)
                return cur.fetchall()

            if owner_table == "akun_pengguna" and table in ("penghuni", "pemilik"):
                current_fk = record.get(
                    "id_penghuni" if table == "penghuni" else "id_pemilik"
                ) if record else None

                fk_col = "id_penghuni" if table == "penghuni" else "id_pemilik"

                cur.execute(
                    f"""SELECT t.`{pk}` AS id, t.`{label}` AS label
                        FROM `{table}` t
                        WHERE NOT EXISTS (
                            SELECT 1 FROM akun_pengguna a
                            WHERE a.`{fk_col}`=t.`{pk}`
                        ) OR t.`{pk}`=%s
                        ORDER BY t.`{pk}` DESC""",
                    (current_fk or -1,)
                )
                return cur.fetchall()

            if owner_table == "pembayaran" and table == "tagihan_bulanan":
                current_payment_id = (
                    record.get("id_pembayaran") if record else None
                )

                cur.execute("""
                    SELECT t.id_tagihan AS id,
                           CONCAT(
                               'Tagihan #', t.id_tagihan,
                               ' · ', p.nama_penghuni,
                               ' · ', DATE_FORMAT(t.bulan_tagihan, '%%b %%Y'),
                               ' · Sisa Rp ',
                               FORMAT(
                                   GREATEST(
                                       t.jumlah_tagihan
                                       - COALESCE(x.total_bayar, 0)
                                       + COALESCE(cp.jumlah_pembayaran, 0),
                                       0
                                   ), 0
                               )
                           ) AS label,
                           GREATEST(
                               t.jumlah_tagihan
                               - COALESCE(x.total_bayar, 0)
                               + COALESCE(cp.jumlah_pembayaran, 0),
                               0
                           ) AS remaining
                    FROM tagihan_bulanan t
                    JOIN kontrak_sewa ks
                        ON ks.id_kontrak = t.id_kontrak
                    JOIN penghuni p
                        ON p.id_penghuni = ks.id_penghuni
                    LEFT JOIN (
                        SELECT id_tagihan,
                               SUM(jumlah_pembayaran) AS total_bayar
                        FROM pembayaran
                        GROUP BY id_tagihan
                    ) x ON x.id_tagihan = t.id_tagihan
                    LEFT JOIN pembayaran cp
                        ON cp.id_pembayaran = %s
                        AND cp.id_tagihan = t.id_tagihan
                    WHERE GREATEST(
                        t.jumlah_tagihan - COALESCE(x.total_bayar, 0), 0
                    ) > 0
                    OR t.id_tagihan = (
                        SELECT id_tagihan
                        FROM pembayaran
                        WHERE id_pembayaran = %s
                    )
                    ORDER BY t.tanggal_jatuh_tempo, t.id_tagihan
                """, (current_payment_id, current_payment_id))

                return cur.fetchall()

            cur.execute(
                f"SELECT `{pk}` AS id, `{label}` AS label "
                f"FROM `{table}` ORDER BY `{pk}` DESC"
            )
            return cur.fetchall()

    finally:
        conn.close()



def attach_room_labels(table, rows):
    if not rows:
        return rows
    conn = db()
    try:
        with conn.cursor() as cur:
            if table == "kamar":
                ids = [r.get("id_gedung") for r in rows if r.get("id_gedung") is not None]
                buildings = {}
                if ids:
                    marks = ",".join(["%s"] * len(set(ids)))
                    cur.execute(f"SELECT id_gedung,nama_gedung FROM gedung_kos WHERE id_gedung IN ({marks})", list(dict.fromkeys(ids)))
                    buildings = {x["id_gedung"]: x["nama_gedung"] for x in cur.fetchall()}
                for r in rows:
                    r["nama_kamar"] = f"{buildings.get(r.get('id_gedung'), 'Gedung')} - Kamar {r.get('no_kamar', '')}"
                    r.pop("id_gedung", None)
                    r.pop("no_kamar", None)
            elif table in ("fasilitas_kamar", "kontrak_sewa", "keluhan"):
                ids = [r.get("id_kamar") for r in rows if r.get("id_kamar") is not None]
                if ids:
                    unique = list(dict.fromkeys(ids))
                    marks = ",".join(["%s"] * len(unique))
                    cur.execute(f"""SELECT k.id_kamar, CONCAT(g.nama_gedung, ' - Kamar ', k.no_kamar) AS nama_kamar
                                    FROM kamar k JOIN gedung_kos g ON g.id_gedung=k.id_gedung
                                    WHERE k.id_kamar IN ({marks})""", unique)
                    names = {x["id_kamar"]: x["nama_kamar"] for x in cur.fetchall()}
                else:
                    names = {}
                for r in rows:
                    r["nama_kamar"] = names.get(r.get("id_kamar"), "—")
                    r.pop("id_kamar", None)
        return rows
    finally:
        conn.close()


def add_months(base_date, months):
    """Tambah bulan kalender dengan menjaga tanggal tetap valid."""
    month_index = base_date.month - 1 + months
    year = base_date.year + month_index // 12
    month = month_index % 12 + 1
    day = min(base_date.day, calendar.monthrange(year, month)[1])
    return date(year, month, day)


def create_contract_invoices(cur, contract_id, room_id, start_date, duration_months):
    """Buat satu tagihan per bulan berdasarkan harga kamar."""
    cur.execute("SELECT harga_sewa FROM kamar WHERE id_kamar=%s", (room_id,))
    room = cur.fetchone()
    if not room:
        raise ValueError("Kamar tidak ditemukan.")
    monthly_price = Decimal(str(room["harga_sewa"]))
    if monthly_price <= 0:
        raise ValueError("Harga sewa kamar harus lebih dari nol.")

    for month_offset in range(duration_months):
        period_date = add_months(start_date, month_offset)
        cur.execute("""
            INSERT INTO tagihan_bulanan
                (id_kontrak, bulan_tagihan, jumlah_tagihan, tanggal_jatuh_tempo, status_tagihan)
            VALUES (%s, %s, %s, %s, 'belum_bayar')
        """, (contract_id, period_date, monthly_price, period_date))

    return monthly_price * duration_months


def parse_contract_dates(form):
    try:
        start_date = date.fromisoformat(form.get("tanggal_mulai", ""))
        duration = int(form.get("durasi_bulan", "1"))
    except (TypeError, ValueError):
        raise ValueError("Tanggal mulai atau durasi sewa tidak valid.")
    if duration < 1 or duration > 36:
        raise ValueError("Durasi sewa harus antara 1 sampai 36 bulan.")
    end_date = add_months(start_date, duration)
    return start_date, end_date, duration


def sync_room_status(cur, room_id):
    if not room_id:
        return
    cur.execute("SELECT status_kamar FROM kamar WHERE id_kamar=%s", (room_id,))
    room = cur.fetchone()
    if not room or room["status_kamar"] == "perbaikan":
        return
    cur.execute("SELECT COUNT(*) AS total FROM kontrak_sewa WHERE id_kamar=%s AND status_kontrak='aktif'", (room_id,))
    status = "terisi" if cur.fetchone()["total"] else "tersedia"
    cur.execute("UPDATE kamar SET status_kamar=%s WHERE id_kamar=%s", (status, room_id))


def validate_payment_amount(cur, invoice_id, amount, exclude_payment_id=None):
    try:
        amount = Decimal(str(amount))
    except (InvalidOperation, TypeError, ValueError):
        raise ValueError("Nominal pembayaran tidak valid.")
    cur.execute("SELECT jumlah_tagihan FROM tagihan_bulanan WHERE id_tagihan=%s", (invoice_id,))
    invoice = cur.fetchone()
    if not invoice:
        raise ValueError("Tagihan yang dipilih tidak ditemukan.")
    sql = "SELECT COALESCE(SUM(jumlah_pembayaran),0) AS paid FROM pembayaran WHERE id_tagihan=%s"
    params = [invoice_id]
    if exclude_payment_id:
        sql += " AND id_pembayaran<>%s"
        params.append(exclude_payment_id)
    cur.execute(sql, params)
    paid = cur.fetchone()["paid"] or 0
    if amount <= 0:
        raise ValueError("Nominal pembayaran harus lebih dari nol.")
    if paid + amount > invoice["jumlah_tagihan"]:
        raise ValueError("Total pembayaran melebihi nominal tagihan. Periksa kembali jumlahnya.")


def sync_invoice_status(cur, invoice_id):
    if not invoice_id:
        return
    cur.execute("SELECT jumlah_tagihan FROM tagihan_bulanan WHERE id_tagihan=%s", (invoice_id,))
    invoice = cur.fetchone()
    if not invoice:
        return
    cur.execute("SELECT COALESCE(SUM(jumlah_pembayaran),0) AS paid FROM pembayaran WHERE id_tagihan=%s", (invoice_id,))
    paid = cur.fetchone()["paid"] or 0
    if paid >= invoice["jumlah_tagihan"]:
        status = "lunas"
    elif paid > 0:
        status = "sebagian"
    else:
        status = "belum_bayar"
    cur.execute("UPDATE tagihan_bulanan SET status_tagihan=%s WHERE id_tagihan=%s", (status, invoice_id))


def get_owner_options():
    conn = db()

    try:
        with conn.cursor() as cur:
            cur.execute("""
                SELECT
                    id_pemilik AS id,
                    nama_pemilik AS nama,
                    no_telp
                FROM pemilik
                ORDER BY id_pemilik DESC
            """)

            return cur.fetchall()

    finally:
        conn.close()


def get_record(table, record_id):
    config = TABLES[table]

    columns = [config["pk"]] + [
        field[0] for field in config["fields"]
    ]

    selected = ", ".join(
        f"`{column}`" for column in columns
    )

    conn = db()

    try:
        with conn.cursor() as cur:
            cur.execute(
                f"""
                SELECT {selected}
                FROM `{table}`
                WHERE `{config['pk']}`=%s
                """,
                (record_id,)
            )

            return cur.fetchone()

    finally:
        conn.close()


def list_query_parts(table, q, filter_col, filter_value):
    config = TABLES[table]

    allowed = {
        f[0] for f in config["fields"]
    } | {config["pk"]}

    clauses, params = [], []

    if q:
        searchable = [
            name for name, *_ in config["fields"]
            if name != "password"
        ]

        searchable.append(config["pk"])

        clauses.append(
            "(" + " OR ".join(
                f"CAST(`{name}` AS CHAR) LIKE %s"
                for name in searchable
            ) + ")"
        )

        params.extend([f"%{q}%"] * len(searchable))

    if filter_col in allowed and filter_value:
        clauses.append(f"`{filter_col}`=%s")
        params.append(filter_value)

    where = (
        " WHERE " + " AND ".join(clauses)
        if clauses else ""
    )

    return where, params


def get_filter_choices(table, filter_col):
    allowed = {
        f[0] for f in TABLES[table]["fields"]
    }

    if filter_col not in allowed or not (
        filter_col.startswith("status_")
        or filter_col == "kondisi"
    ):
        return []

    conn = db()

    try:
        with conn.cursor() as cur:
            cur.execute(
                f"""
                SELECT DISTINCT `{filter_col}` AS value
                FROM `{table}`
                WHERE `{filter_col}` IS NOT NULL
                  AND `{filter_col}` <> ''
                ORDER BY `{filter_col}`
                """
            )

            return [
                r["value"] for r in cur.fetchall()
            ]

    finally:
        conn.close()


def fetch_filtered_rows(
    table,
    q="",
    filter_col="",
    filter_value="",
    limit=None,
    offset=0
):
    config = TABLES[table]

    where, params = list_query_parts(
        table, q, filter_col, filter_value
    )

    columns = [config["pk"]] + [
        field[0] for field in config["fields"]
    ]

    selected = ", ".join(
        f"`{column}`" for column in columns
    )

    conn = db()

    try:
        with conn.cursor() as cur:

            cur.execute(
                f"SELECT COUNT(*) AS total FROM `{table}`{where}",
                params
            )

            total = cur.fetchone()["total"]

            sql = (
                f"SELECT {selected} FROM `{table}`{where} "
                f"ORDER BY `{config['pk']}` DESC"
            )

            if limit is not None:
                sql += " LIMIT %s OFFSET %s"

                cur.execute(
                    sql,
                    params + [limit, offset]
                )

            else:
                cur.execute(sql, params)

            return cur.fetchall(), total

    finally:
        conn.close()


# ============================================================
# DAFTAR DATA
# ============================================================

@app.route("/data/<table>")
@login_required
@admin_required
def list_data(table):

    if table not in TABLES:
        abort(404)

    config = TABLES[table]

    q = request.args.get("q", "").strip()[:100]
    filter_col = request.args.get("filter_col", "")
    filter_value = request.args.get("filter_value", "")[:100]

    try:
        per_page = int(request.args.get("per_page", 9))
        page = int(request.args.get("page", 1))

    except ValueError:
        per_page, page = 9, 1

    if per_page not in (9, 18, 27):
        per_page = 9

    page = max(page, 1)

    _, total = fetch_filtered_rows(
        table,
        q,
        filter_col,
        filter_value,
        limit=1,
        offset=0
    )

    pages = max(
        1,
        (total + per_page - 1) // per_page
    )

    page = min(page, pages)

    rows, _ = fetch_filtered_rows(
        table,
        q,
        filter_col,
        filter_value,
        limit=per_page,
        offset=(page - 1) * per_page
    )
    rows = attach_room_labels(table, rows)

    filter_choices = get_filter_choices(
        table,
        filter_col
    )

    can_manage = True

    return render_template(
        "list.html",
        table=table,
        config=config,
        rows=rows,
        q=q,
        filter_col=filter_col,
        filter_value=filter_value,
        filter_choices=filter_choices,
        page=page,
        pages=pages,
        per_page=per_page,
        total=total,
        can_manage=can_manage
    )


# ============================================================
# EXPORT CSV
# ============================================================

@app.route("/data/<table>/export.csv")
@login_required
@admin_required
def export_csv(table):

    if table not in TABLES:
        abort(404)

    q = request.args.get("q", "").strip()[:100]
    filter_col = request.args.get("filter_col", "")
    filter_value = request.args.get("filter_value", "")[:100]

    rows, _ = fetch_filtered_rows(
        table,
        q,
        filter_col,
        filter_value
    )

    output = io.StringIO()

    writer = csv.writer(output)

    headers = [TABLES[table]["pk"]] + [
        f[0] for f in TABLES[table]["fields"]
    ]

    writer.writerow(headers)

    for row in rows:
        writer.writerow([
            "••••••••" if h == "password" else row.get(h)
            for h in headers
        ])

    response = make_response(
        "\ufeff" + output.getvalue()
    )

    response.headers["Content-Type"] = (
        "text/csv; charset=utf-8"
    )

    response.headers["Content-Disposition"] = (
        f"attachment; filename={table}.csv"
    )

    return response


# ============================================================
# EXPORT EXCEL
# ============================================================

@app.route("/data/<table>/export.xlsx")
@login_required
@admin_required
def export_xlsx(table):

    if table not in TABLES:
        abort(404)

    q = request.args.get("q", "").strip()[:100]
    filter_col = request.args.get("filter_col", "")
    filter_value = request.args.get("filter_value", "")[:100]

    rows, _ = fetch_filtered_rows(
        table,
        q,
        filter_col,
        filter_value
    )

    headers = [TABLES[table]["pk"]] + [
        f[0] for f in TABLES[table]["fields"]
    ]

    workbook = Workbook()

    sheet = workbook.active
    sheet.title = TABLES[table]["title"][:31]

    sheet.append(headers)

    for cell in sheet[1]:
        cell.font = Font(
            bold=True,
            color="FFFFFF"
        )

        cell.fill = PatternFill(
            "solid",
            fgColor="263D66"
        )

        cell.alignment = Alignment(
            horizontal="center"
        )

    for row in rows:
        sheet.append([
            "••••••••" if key == "password" else row.get(key)
            for key in headers
        ])

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    for column in sheet.columns:
        letter = column[0].column_letter

        width = min(
            max(
                max(
                    len(str(cell.value or ""))
                    for cell in column
                ) + 2,
                12
            ),
            32
        )

        sheet.column_dimensions[letter].width = width

    stream = io.BytesIO()

    workbook.save(stream)

    response = make_response(
        stream.getvalue()
    )

    response.headers["Content-Type"] = (
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    response.headers["Content-Disposition"] = (
        f"attachment; filename={table}.xlsx"
    )

    return response


# ============================================================
# RIWAYAT AKTIVITAS
# ============================================================

@app.route("/aktivitas")
@login_required
@admin_required
def activity_log():

    conn = db()

    try:
        with conn.cursor() as cur:

            ensure_activity_table(cur)

            cur.execute("""
                SELECT *
                FROM aktivitas_kos
                ORDER BY waktu DESC, id_aktivitas DESC
                LIMIT 200
            """)

            rows = cur.fetchall()

    finally:
        conn.close()

    return render_template(
        "activity.html",
        rows=rows
    )


# ============================================================
# VALIDASI ROLE AKUN
# ============================================================

def validate_account_role():

    role = request.form.get("role", "").strip()

    penghuni_id = request.form.get(
        "id_penghuni", ""
    ).strip()
    pemilik_id = request.form.get(
        "id_pemilik", ""
    ).strip()

    # Tepat satu relasi harus dipilih: pemilik ATAU penghuni.
    if bool(penghuni_id) == bool(pemilik_id):
        flash(
            "Pilih tepat satu: hubungkan ke Pemilik atau Penghuni, jangan keduanya.",
            "error"
        )
        return False

    if role not in ("admin", "penghuni"):
        flash(
            "Role akun harus Admin atau Penghuni.",
            "error"
        )

        return False

    if role == "penghuni" and not penghuni_id:
        flash(
            "Role Penghuni harus dihubungkan dengan satu data Penghuni.",
            "error"
        )
        return False

    if role == "admin" and not pemilik_id:
        flash(
            "Role Admin harus dihubungkan dengan satu data Pemilik.",
            "error"
        )
        return False

    return True


# ============================================================
# TAMBAH DATA
# ============================================================

@app.route("/data/<table>/tambah", methods=["GET", "POST"])
@login_required
@admin_required
def add_data(table):

    if table not in TABLES:
        abort(404)

    config = TABLES[table]

    if request.method == "POST":

        if table == "akun_pengguna":
            if not validate_account_role():
                return redirect(
                    url_for("add_data", table=table)
                )

        values, columns = [], []

        for name, label, kind, required in config["fields"]:

            value = request.form.get(name, "").strip()
            if table == "tagihan_bulanan" and name == "status_tagihan":
                value = "belum_bayar"

            if name == "password":

                if not value:
                    flash(
                        "Password wajib diisi untuk akun baru.",
                        "error"
                    )

                    return redirect(
                        url_for("add_data", table=table)
                    )

                from werkzeug.security import generate_password_hash

                value = generate_password_hash(value)

            if value == "" and (
                kind.startswith("fk_optional:")
                or not required
            ):
                value = None

            if value == "" and required:
                flash(
                    f"{label} wajib diisi.",
                    "error"
                )

                return redirect(
                    url_for("add_data", table=table)
                )

            if table == "akun_pengguna":
                selected_role = request.form.get("role", "")
                if name == "id_penghuni" and selected_role == "admin":
                    value = None
                if name == "id_pemilik" and selected_role == "penghuni":
                    value = None
            columns.append(name)
            values.append(value if value != "" else None)

        placeholders = ", ".join(
            ["%s"] * len(columns)
        )

        col_sql = ", ".join(
            [f"`{c}`" for c in columns]
        )

        conn = db()

        try:
            if table in ("kontrak_sewa", "pembayaran"):
                conn.autocommit(False)
            with conn.cursor() as cur:
                if table == "kontrak_sewa":
                    room_id = request.form.get("id_kamar", type=int)
                    start_date, end_date, duration_months = parse_contract_dates(request.form)
                    # tanggal selesai dihitung server, bukan dipercaya dari browser
                    values[columns.index("tanggal_mulai")] = start_date
                    values[columns.index("tanggal_selesai")] = end_date
                    cur.execute("SELECT status_kamar FROM kamar WHERE id_kamar=%s FOR UPDATE", (room_id,))
                    selected_room = cur.fetchone()
                    cur.execute("SELECT COUNT(*) AS total FROM kontrak_sewa WHERE id_kamar=%s AND status_kontrak='aktif'", (room_id,))
                    active_count = cur.fetchone()["total"]
                    if not selected_room or selected_room["status_kamar"] != "tersedia" or active_count:
                        raise ValueError("Kamar sudah tidak tersedia. Pilih kamar lain.")
                if table == "pembayaran":
                    invoice_id = request.form.get("id_tagihan", type=int)
                    if not invoice_id:
                        raise ValueError("Pilih tagihan yang akan dibayar.")
                    allowed_methods = {"Tunai", "Transfer Bank", "QRIS (Simulasi)"}
                    if request.form.get("metode_pembayaran") not in allowed_methods:
                        raise ValueError("Pilih metode pembayaran simulasi yang tersedia.")
                    validate_payment_amount(cur, invoice_id, request.form.get("jumlah_pembayaran", 0))

                cur.execute(
                    f"""
                    INSERT INTO `{table}` ({col_sql})
                    VALUES ({placeholders})
                    """,
                    values
                )
                if table == "kontrak_sewa":
                    contract_id = cur.lastrowid
                    total_contract = create_contract_invoices(
                        cur, contract_id, room_id, start_date, duration_months
                    )
                    sync_room_status(cur, room_id)
                    log_activity(cur, "otomatis", "tagihan_bulanan",
                                  f"Membuat {duration_months} tagihan untuk kontrak ID {contract_id}; total Rp {total_contract:,.0f}")
                if table == "pembayaran":
                    sync_invoice_status(cur, request.form.get("id_tagihan", type=int))

                log_activity(
                    cur,
                    "tambah",
                    table,
                    f"Tambah data ID {cur.lastrowid}"
                )

            if table in ("kontrak_sewa", "pembayaran"):
                conn.commit()
            flash(
                "Kontrak berhasil ditambahkan dan tagihan bulanan dibuat otomatis." if table == "kontrak_sewa" else "Data berhasil ditambahkan.",
                "success"
            )

        except ValueError as exc:
            if table in ("kontrak_sewa", "pembayaran"):
                conn.rollback()
            flash(str(exc), "error")
        except Exception:
            if table in ("kontrak_sewa", "pembayaran"):
                conn.rollback()
            app.logger.exception(
                "Gagal menambah data pada %s",
                table
            )
            flash(
                "Gagal menyimpan data. Periksa isian dan hubungan data yang dipilih.",
                "error"
            )

        finally:
            conn.close()

        return redirect(
            url_for("list_data", table=table)
        )

    options = {
        f[0]: get_options(f[2], table, None)
        for f in config["fields"]
        if f[2].startswith("fk")
    }

    return render_template(
        "form.html",
        table=table,
        config=config,
        record=None,
        options=options,
        mode="Tambah",
        can_manage=True
    )


# ============================================================
# DETAIL GEDUNG
# ============================================================

@app.route("/gedung/<int:record_id>")
@login_required
@admin_required
def building_detail(record_id):

    conn = db()

    try:
        with conn.cursor() as cur:

            cur.execute("""
                SELECT
                    g.id_gedung,
                    g.nama_gedung,
                    g.total_kamar,
                    g.jumlah_lantai,
                    g.alamat,
                    g.id_pemilik,
                    p.nama_pemilik,
                    p.no_telp
                FROM gedung_kos g
                JOIN pemilik p ON p.id_pemilik=g.id_pemilik
                WHERE g.id_gedung=%s
            """, (record_id,))

            building = cur.fetchone()

            if not building:
                abort(404)

            cur.execute(
                """
                SELECT COUNT(*) AS total
                FROM kamar
                WHERE id_gedung=%s
                """,
                (record_id,)
            )

            room_count = cur.fetchone()["total"]

    finally:
        conn.close()

    return render_template(
        "building_detail.html",
        building=building,
        room_count=room_count
    )


# ============================================================
# EDIT DATA
# ============================================================

@app.route("/data/<table>/edit/<int:record_id>", methods=["GET", "POST"])
@login_required
@admin_required
def edit_data(table, record_id):

    if table not in TABLES:
        abort(404)

    config = TABLES[table]

    record = get_record(table, record_id)

    if not record:
        abort(404)

    if request.method == "POST":

        if table == "gedung_kos":

            owner_id = request.form.get(
                "id_pemilik", ""
            ).strip()

            owner_name = request.form.get(
                "nama_pemilik", ""
            ).strip()

            owner_phone = request.form.get(
                "no_telp_pemilik", ""
            ).strip()

            building_name = request.form.get(
                "nama_gedung", ""
            ).strip()

            total_rooms = request.form.get(
                "total_kamar", ""
            ).strip()

            floors = request.form.get(
                "jumlah_lantai", ""
            ).strip()

            address = request.form.get(
                "alamat", ""
            ).strip()

            if not owner_id or not owner_name or not owner_phone:
                flash(
                    "Pemilik/penanggung jawab, nama, dan nomor kontak wajib diisi.",
                    "error"
                )

                return redirect(
                    url_for(
                        "edit_data",
                        table=table,
                        record_id=record_id
                    )
                )

            if not building_name or not total_rooms or not floors or not address:
                flash(
                    "Data gedung wajib diisi.",
                    "error"
                )

                return redirect(
                    url_for(
                        "edit_data",
                        table=table,
                        record_id=record_id
                    )
                )

            conn = db()

            try:
                conn.autocommit(False)

                with conn.cursor() as cur:

                    cur.execute(
                        """
                        SELECT id_pemilik, nama_pemilik, no_telp
                        FROM pemilik
                        WHERE id_pemilik=%s
                        """,
                        (int(owner_id),)
                    )

                    selected_owner = cur.fetchone()

                    if not selected_owner:
                        raise ValueError(
                            "Pemilik tidak ditemukan"
                        )

                    final_owner_id = int(owner_id)

                    owner_changed = (
                        owner_name != (
                            selected_owner["nama_pemilik"] or ""
                        )
                        or owner_phone != (
                            selected_owner["no_telp"] or ""
                        )
                    )

                    if owner_changed:

                        cur.execute(
                            """
                            SELECT COUNT(*) AS total
                            FROM gedung_kos
                            WHERE id_pemilik=%s
                            """,
                            (int(owner_id),)
                        )

                        owner_use_count = cur.fetchone()["total"]

                        if owner_use_count <= 1:

                            cur.execute(
                                """
                                UPDATE pemilik
                                SET nama_pemilik=%s, no_telp=%s
                                WHERE id_pemilik=%s
                                """,
                                (
                                    owner_name,
                                    owner_phone,
                                    int(owner_id)
                                )
                            )

                        else:

                            cur.execute(
                                """
                                INSERT INTO pemilik
                                    (nama_pemilik, no_telp)
                                VALUES (%s, %s)
                                """,
                                (
                                    owner_name,
                                    owner_phone
                                )
                            )

                            final_owner_id = cur.lastrowid

                    cur.execute(
                        """
                        UPDATE gedung_kos
                        SET
                            id_pemilik=%s,
                            nama_gedung=%s,
                            total_kamar=%s,
                            jumlah_lantai=%s,
                            alamat=%s
                        WHERE id_gedung=%s
                        """,
                        (
                            final_owner_id,
                            building_name,
                            int(total_rooms),
                            int(floors),
                            address,
                            record_id
                        )
                    )

                    log_activity(
                        cur,
                        "edit",
                        "gedung_kos",
                        f"Edit data gedung dan pemilik ID {record_id}"
                    )

                conn.commit()

                flash(
                    "Data gedung dan pemilik berhasil diperbarui.",
                    "success"
                )

            except Exception:
                conn.rollback()

                app.logger.exception(
                    "Gagal mengedit gedung dan pemilik"
                )

                flash(
                    "Gagal memperbarui data gedung atau pemilik.",
                    "error"
                )

            finally:
                conn.close()

            return redirect(
                url_for(
                    "building_detail",
                    record_id=record_id
                )
            )

        if table == "akun_pengguna":
            if not validate_account_role():
                return redirect(
                    url_for(
                        "edit_data",
                        table=table,
                        record_id=record_id
                    )
                )

        sets, values = [], []

        for name, label, kind, required in config["fields"]:

            if table == "tagihan_bulanan" and name == "status_tagihan":
                continue

            value = request.form.get(name, "").strip()

            if name == "password":

                if value:
                    from werkzeug.security import generate_password_hash

                    value = generate_password_hash(value)

                else:
                    continue

            if value == "" and (
                kind.startswith("fk_optional:")
                or not required
            ):
                value = None

            if value == "" and required:
                flash(
                    f"{label} wajib diisi.",
                    "error"
                )

                return redirect(
                    url_for(
                        "edit_data",
                        table=table,
                        record_id=record_id
                    )
                )

            if table == "akun_pengguna":
                selected_role = request.form.get("role", "")
                if name == "id_penghuni" and selected_role == "admin":
                    value = None
                if name == "id_pemilik" and selected_role == "penghuni":
                    value = None
            sets.append(f"`{name}`=%s")
            values.append(value if value != "" else None)

        values.append(record_id)

        conn = db()

        try:
            if table == "pembayaran":
                conn.autocommit(False)
            with conn.cursor() as cur:
                old_invoice_id = record.get("id_tagihan") if table == "pembayaran" else None
                new_invoice_id = request.form.get("id_tagihan", type=int) if table == "pembayaran" else None
                if table == "pembayaran":
                    allowed_methods = {"Tunai", "Transfer Bank", "QRIS (Simulasi)"}
                    if not new_invoice_id:
                        raise ValueError("Pilih tagihan yang akan dibayar.")
                    if request.form.get("metode_pembayaran") not in allowed_methods:
                        raise ValueError("Pilih metode pembayaran simulasi yang tersedia.")
                    validate_payment_amount(cur, new_invoice_id, request.form.get("jumlah_pembayaran", 0), record_id)

                if table == "kamar":
                    cur.execute("SELECT COUNT(*) AS total FROM kontrak_sewa WHERE id_kamar=%s AND status_kontrak='aktif'", (record_id,))
                    if cur.fetchone()["total"] and request.form.get("status_kamar") != "terisi":
                        raise ValueError("Status kamar tidak dapat diubah karena masih memiliki kontrak aktif.")

                old_room_id = record.get("id_kamar") if table == "kontrak_sewa" else None
                new_room_id = request.form.get("id_kamar", type=int) if table == "kontrak_sewa" else None
                if table == "kontrak_sewa":
                    cur.execute("SELECT COUNT(*) AS total FROM tagihan_bulanan WHERE id_kontrak=%s", (record_id,))
                    if cur.fetchone()["total"]:
                        submitted_start, submitted_end, _ = parse_contract_dates(request.form)
                        if str(record.get("tanggal_mulai")) != submitted_start.isoformat() or str(record.get("tanggal_selesai")) != submitted_end.isoformat():
                            raise ValueError("Tanggal kontrak yang sudah memiliki tagihan tidak dapat diubah agar riwayat tagihan tetap konsisten.")
                if table == "kontrak_sewa" and new_room_id != old_room_id:
                    cur.execute("SELECT status_kamar FROM kamar WHERE id_kamar=%s FOR UPDATE", (new_room_id,))
                    selected_room = cur.fetchone()
                    cur.execute("SELECT COUNT(*) AS total FROM kontrak_sewa WHERE id_kamar=%s AND status_kontrak='aktif' AND id_kontrak<>%s", (new_room_id, record_id))
                    active_count = cur.fetchone()["total"]
                    if not selected_room or selected_room["status_kamar"] != "tersedia" or active_count:
                        raise ValueError("Kamar tujuan sudah tidak tersedia. Pilih kamar lain.")

                cur.execute(
                    f"""
                    UPDATE `{table}`
                    SET {', '.join(sets)}
                    WHERE `{config['pk']}`=%s
                    """,
                    values
                )
                if table == "kontrak_sewa":
                    sync_room_status(cur, old_room_id)
                    sync_room_status(cur, new_room_id)
                if table == "pembayaran":
                    sync_invoice_status(cur, old_invoice_id)
                    sync_invoice_status(cur, new_invoice_id)

                log_activity(
                    cur,
                    "edit",
                    table,
                    f"Edit data ID {record_id}"
                )

            if table == "pembayaran":
                conn.commit()
            flash(
                "Data berhasil diperbarui.",
                "success"
            )

        except ValueError as exc:
            if table == "pembayaran":
                conn.rollback()
            flash(str(exc), "error")
        except Exception:
            if table == "pembayaran":
                conn.rollback()
            app.logger.exception(
                "Gagal mengedit data pada %s",
                table
            )
            flash(
                "Gagal memperbarui data. Periksa isian dan hubungan data yang dipilih.",
                "error"
            )

        finally:
            conn.close()

        return redirect(
            url_for("list_data", table=table)
        )

    options = {
        f[0]: get_options(f[2], table, record)
        for f in config["fields"]
        if f[2].startswith("fk")
    }

    owner = None
    owner_options = []

    if table == "gedung_kos":

        owner_options = get_owner_options()

        conn = db()

        try:
            with conn.cursor() as cur:

                cur.execute(
                    """
                    SELECT id_pemilik, nama_pemilik, no_telp
                    FROM pemilik
                    WHERE id_pemilik=%s
                    """,
                    (record["id_pemilik"],)
                )

                owner = cur.fetchone()

        finally:
            conn.close()

    return render_template(
        "form.html",
        table=table,
        config=config,
        record=record,
        options=options,
        mode="Edit",
        can_manage=True,
        owner=owner,
        owner_options=owner_options
    )


# ============================================================
# HAPUS DATA
# ============================================================

@app.route("/data/<table>/hapus/<int:record_id>", methods=["POST"])
@login_required
@admin_required
def delete_data(table, record_id):

    if table not in TABLES:
        abort(404)

    config = TABLES[table]

    conn = db()

    try:
        with conn.cursor() as cur:

            room_id = None
            invoice_id = None
            if table == "kontrak_sewa":
                cur.execute("SELECT id_kamar FROM kontrak_sewa WHERE id_kontrak=%s", (record_id,))
                old_contract = cur.fetchone()
                room_id = old_contract["id_kamar"] if old_contract else None
            if table == "pembayaran":
                cur.execute("SELECT id_tagihan FROM pembayaran WHERE id_pembayaran=%s", (record_id,))
                old_payment = cur.fetchone()
                invoice_id = old_payment["id_tagihan"] if old_payment else None

            cur.execute(
                f"""
                DELETE FROM `{table}`
                WHERE `{config['pk']}`=%s
                """,
                (record_id,)
            )
            if table == "kontrak_sewa" and room_id:
                sync_room_status(cur, room_id)
            if table == "pembayaran" and invoice_id:
                sync_invoice_status(cur, invoice_id)

            if cur.rowcount:

                log_activity(
                    cur,
                    "hapus",
                    table,
                    f"Hapus data ID {record_id}"
                )

                flash(
                    "Data berhasil dihapus.",
                    "success"
                )

            else:
                flash(
                    "Data tidak ditemukan.",
                    "error"
                )

    except Exception:
        app.logger.exception(
            "Gagal menghapus data pada %s",
            table
        )

        flash(
            "Data tidak bisa dihapus karena mungkin masih digunakan oleh data lain.",
            "error"
        )

    finally:
        conn.close()

    return redirect(
        url_for("list_data", table=table)
    )


# ============================================================
# ERROR HANDLER
# ============================================================

@app.errorhandler(400)
def bad_request(error):

    return render_template(
        "error.html",
        code=400,
        message=getattr(
            error,
            "description",
            "Permintaan tidak valid."
        )
    ), 400


@app.errorhandler(403)
def forbidden(_):

    return render_template(
        "error.html",
        code=403,
        message=(
            "Akses ditolak. Kamu tidak memiliki izin "
            "untuk membuka halaman ini."
        )
    ), 403


@app.errorhandler(404)
def not_found(_):

    return render_template(
        "error.html",
        code=404,
        message=(
            "Halaman atau data yang kamu cari "
            "tidak ditemukan."
        )
    ), 404


# ============================================================
# MENJALANKAN APLIKASI
# ============================================================

if __name__ == "__main__":
    app.run(
        host="127.0.0.1",
        port=int(os.getenv("PORT", "5000")),
        debug=os.getenv("FLASK_DEBUG", "0") == "1"
    )
