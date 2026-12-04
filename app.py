import os
from datetime import datetime, timezone, timedelta
import psycopg2
from flask import Flask, redirect, url_for, session, render_template, flash, request, send_file, jsonify
from authlib.integrations.flask_client import OAuth
from dotenv import load_dotenv
from werkzeug.middleware.proxy_fix import ProxyFix

from drive_service import upload_file_to_drive
from pph21_service import get_ptkp_dict, hitung_pph21_bulanan_ter, hitung_pph21_tahunan_pasal17
from services.bank_converter import parse_statement_pdf, build_buku_bank_excel
from services.jfs_ledger import (
    append_jfs_transaction_to_gdrive,
    get_gdrive_month_overview,
    upload_attachment_to_drive,
)
from services.project_explorer import project_bp

load_dotenv()

app = Flask(__name__)
app.wsgi_app = ProxyFix(app.wsgi_app, x_proto=1, x_host=1)
app.secret_key = os.getenv("SECRET_KEY", "rahasia")

# Daftarkan Blueprint Folder Project Explorer
app.register_blueprint(project_bp)


@app.template_filter('rupiah')
def format_rupiah(value):
    try:
        return f"{int(value):,}".replace(",", ".")
    except (ValueError, TypeError):
        return "0"


oauth = OAuth(app)
google = oauth.register(
    name='google',
    client_id=os.getenv("GOOGLE_CLIENT_ID"),
    client_secret=os.getenv("GOOGLE_CLIENT_SECRET"),
    server_metadata_url='https://accounts.google.com/.well-known/openid-configuration',
    client_kwargs={'scope': 'openid email profile'}
)


def get_db_connection():
    return psycopg2.connect(os.getenv("DATABASE_URL"))


def is_admin():
    user = session.get('user') or {}
    return str(user.get('role') or '').strip().lower() == 'admin'


def _today_wib():
    return datetime.now(timezone(timedelta(hours=7))).date()


def _is_contract_expired(berakhir_str):
    if not berakhir_str:
        return False
    try:
        end_date = datetime.strptime(berakhir_str, "%Y-%m-%d").date()
        return end_date < _today_wib()
    except ValueError:
        return False


def _sync_expired_perusahaan(cur):
    cur.execute("""
        UPDATE master_perusahaan
        SET is_aktif = FALSE,
            updated_at = NOW()
        WHERE is_aktif = TRUE
          AND kontrak_berakhir IS NOT NULL
          AND kontrak_berakhir < %s
    """, (_today_wib(),))


def get_user_from_db(email):
    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute(
            "SELECT user_id, nama_lengkap, user_role, is_active FROM master_user WHERE email = %s",
            (email,)
        )
        row = cur.fetchone()
        cur.close()
        return row
    finally:
        if conn:
            conn.close()


@app.route('/')
def index():
    if 'user' in session:
        return redirect(url_for('dashboard'))
    return render_template('login.html')


@app.route('/login')
def login():
    redirect_uri = url_for('authorize', _external=True)
    return google.authorize_redirect(redirect_uri)


@app.route('/authorize')
def authorize():
    token = google.authorize_access_token()
    user_info = token.get('userinfo')
    email = user_info.get('email')

    db_user = get_user_from_db(email)

    if not db_user:
        flash(f"Akses Ditolak: Email {email} belum terdaftar di sistem internal.", "error")
        return redirect(url_for('index'))

    user_id, nama_lengkap, user_role, is_active = db_user

    if not is_active:
        flash("Akun lo dinonaktifkan oleh Admin.", "error")
        return redirect(url_for('index'))

    session['user'] = {
        'id': user_id,
        'email': email,
        'nama': nama_lengkap,
        'role': user_role
    }
    return redirect(url_for('dashboard'))


# ==========================================
# DASHBOARD UTAMA = WINDOWS FILE EXPLORER
# ==========================================
@app.route('/dashboard')
def dashboard():
    if 'user' not in session:
        return redirect(url_for('index'))
    return render_template('dashboard.html', user=session['user'])


# ==========================================
# ARSIP DOKUMEN DRIVE (DASHBOARD LAMA)
# ==========================================
@app.route('/arsip-drive')
def arsip_drive():
    if 'user' not in session:
        return redirect(url_for('index'))

    conn = None
    documents = []
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute("""
            SELECT doc_id, nama_klien, npwp, jenis_dokumen, masa_pajak, 
                   nama_file, gdrive_link, uploaded_by, tanggal_upload
            FROM dokumen_pajak
            ORDER BY tanggal_upload DESC
            LIMIT 50
        """)
        documents = cur.fetchall()
        cur.close()
    except Exception as e:
        flash(f"Gagal memuat riwayat dokumen: {str(e)}", "error")
    finally:
        if conn:
            conn.close()

    return render_template('arsip_drive.html', user=session['user'], documents=documents)


@app.route('/upload', methods=['POST'])
def upload_dokumen():
    if 'user' not in session:
        return redirect(url_for('index'))

    nama_klien = request.form.get('nama_klien', '').strip()
    npwp = request.form.get('npwp', '').strip()
    jenis_dokumen = request.form.get('jenis_dokumen', '').strip()
    masa_pajak = request.form.get('masa_pajak', '').strip()
    file = request.files.get('dokumen')

    if not nama_klien or not jenis_dokumen or not masa_pajak or not file or file.filename == '':
        flash("Semua kolom wajib (kecuali NPWP) dan file dokumen harus diisi!", "error")
        return redirect(url_for('arsip_drive'))

    parent_folder_id = os.getenv("GDRIVE_PARENT_FOLDER_ID")
    if not parent_folder_id:
        flash("Konfigurasi GDRIVE_PARENT_FOLDER_ID di .env belum diisi!", "error")
        return redirect(url_for('arsip_drive'))

    conn = None
    try:
        drive_result = upload_file_to_drive(
            file_storage=file,
            filename=file.filename,
            client_name=nama_klien,
            parent_folder_id=parent_folder_id
        )

        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO dokumen_pajak 
            (nama_klien, npwp, jenis_dokumen, masa_pajak, nama_file, gdrive_file_id, gdrive_link, uploaded_by)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
        """, (
            nama_klien,
            npwp if npwp else '-',
            jenis_dokumen,
            masa_pajak,
            file.filename,
            drive_result['file_id'],
            drive_result['web_link'],
            session['user']['nama']
        ))
        conn.commit()
        cur.close()

        flash(f"Sukses! Dokumen '{file.filename}' berhasil masuk ke folder '{nama_klien}' di Google Drive.", "success")

    except Exception as e:
        if conn:
            conn.rollback()
        flash(f"Terjadi kesalahan saat upload: {str(e)}", "error")
    finally:
        if conn:
            conn.close()

    return redirect(url_for('arsip_drive'))


@app.route('/kalkulator-pph21', methods=['GET', 'POST'])
def kalkulator_pph21():
    if 'user' not in session:
        return redirect(url_for('index'))

    hasil = None
    active_tab = 'bulanan'
    ptkp_list = get_ptkp_dict()

    if request.method == 'POST':
        mode = request.form.get('mode', 'bulanan')
        active_tab = mode
        status_ptkp = request.form.get('status_ptkp', 'TK/0')

        def parse_angka(field_name):
            val = request.form.get(field_name, '0').replace('.', '').replace(',', '').strip()
            return int(val) if val.isdigit() else 0

        if mode == 'bulanan':
            gaji_pokok = parse_angka('gaji_pokok')
            tunjangan = parse_angka('tunjangan')
            bonus_thr = parse_angka('bonus_thr')
            premi_pemberi_kerja = parse_angka('premi_pemberi_kerja')
            hasil = hitung_pph21_bulanan_ter(status_ptkp, gaji_pokok, tunjangan, bonus_thr, premi_pemberi_kerja)

        elif mode == 'tahunan':
            bruto_setahun = parse_angka('bruto_setahun')
            iuran_pensiun = parse_angka('iuran_pensiun')
            zakat = parse_angka('zakat')
            jumlah_bulan = int(request.form.get('jumlah_bulan', 12) or 12)
            pph21_dipotong = parse_angka('pph21_dipotong')
            hasil = hitung_pph21_tahunan_pasal17(
                status_ptkp, bruto_setahun, iuran_pensiun, zakat, jumlah_bulan, pph21_dipotong
            )

    return render_template(
        'kalkulator_pph21.html',
        user=session['user'],
        ptkp_list=ptkp_list,
        hasil=hasil,
        active_tab=active_tab
    )


@app.route('/admin/tarif-pajak', methods=['GET', 'POST'])
def admin_tarif_pajak():
    if 'user' not in session:
        return redirect(url_for('index'))
    if not is_admin():
        flash("Halaman ini hanya dapat diakses oleh Admin.", "error")
        return redirect(url_for('dashboard'))

    kategori_ter = request.args.get('kategori', 'A')
    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor()

        if request.method == 'POST':
            action = request.form.get('action')
            try:
                if action == 'update_param':
                    param_key = request.form.get('param_key')
                    param_value = float(request.form.get('param_value'))
                    cur.execute("UPDATE ref_parameter_pajak SET param_value = %s WHERE param_key = %s", (param_value, param_key))
                    conn.commit()
                    flash(f"Parameter {param_key} berhasil diperbarui!", "success")

                elif action == 'update_ptkp':
                    kode_ptkp = request.form.get('kode_ptkp')
                    nilai_ptkp = int((request.form.get('nilai_ptkp') or '0').replace('.', '').strip())
                    kat_ter = request.form.get('kategori_ter')
                    cur.execute(
                        "UPDATE ref_ptkp SET nilai_ptkp = %s, kategori_ter = %s WHERE kode_ptkp = %s",
                        (nilai_ptkp, kat_ter, kode_ptkp)
                    )
                    conn.commit()
                    flash(f"Data PTKP {kode_ptkp} berhasil diperbarui!", "success")

                elif action == 'update_pasal17':
                    lapisan_id = int(request.form.get('lapisan_id'))
                    kap_raw = request.form.get('kapasitas_lapisan', '').replace('.', '').strip()
                    kapasitas = int(kap_raw) if kap_raw else None
                    tarif = float(request.form.get('tarif_persen'))
                    cur.execute(
                        "UPDATE ref_tarif_pasal17 SET kapasitas_lapisan = %s, tarif_persen = %s WHERE lapisan_id = %s",
                        (kapasitas, tarif, lapisan_id)
                    )
                    conn.commit()
                    flash("Lapisan tarif Pasal 17 berhasil diperbarui!", "success")

                elif action == 'update_ter':
                    ter_id = int(request.form.get('ter_id'))
                    batas_raw = request.form.get('batas_atas', '').replace('.', '').strip()
                    batas_atas = int(batas_raw) if batas_raw else None
                    tarif = float(request.form.get('tarif_persen'))
                    kategori_ter = request.form.get('kategori_aktif', 'A')
                    cur.execute(
                        "UPDATE ref_ter_tarif SET batas_atas = %s, tarif_persen = %s WHERE ter_id = %s",
                        (batas_atas, tarif, ter_id)
                    )
                    conn.commit()
                    flash("Tarif TER berhasil diperbarui!", "success")
                    return redirect(url_for('admin_tarif_pajak', kategori=kategori_ter))

            except ValueError:
                conn.rollback()
                flash("Format angka tidak valid, silakan periksa kembali input Anda.", "error")
            except Exception as e:
                conn.rollback()
                flash(f"Gagal memperbarui data tarif: {str(e)}", "error")

        cur.execute("SELECT param_key, param_value, deskripsi FROM ref_parameter_pajak ORDER BY param_key")
        params = cur.fetchall()

        cur.execute("SELECT kode_ptkp, nilai_ptkp, kategori_ter, deskripsi FROM ref_ptkp ORDER BY nilai_ptkp, kode_ptkp")
        ptkp_rows = cur.fetchall()

        cur.execute("SELECT lapisan_id, urutan, kapasitas_lapisan, tarif_persen, label FROM ref_tarif_pasal17 ORDER BY urutan")
        pasal17_rows = cur.fetchall()

        cur.execute("""
            SELECT ter_id, kategori, batas_atas, tarif_persen
            FROM ref_ter_tarif
            WHERE kategori = %s
            ORDER BY batas_atas ASC NULLS LAST
        """, (kategori_ter,))
        ter_rows = cur.fetchall()

        cur.close()
        return render_template(
            'admin_tarif.html',
            user=session['user'],
            params=params,
            ptkp_rows=ptkp_rows,
            pasal17_rows=pasal17_rows,
            ter_rows=ter_rows,
            kategori_ter=kategori_ter
        )
    finally:
        if conn:
            conn.close()


# ==========================================
# KONVERTER BUKU BANK
# ==========================================
@app.route("/buku-bank")
def buku_bank_page():
    if 'user' not in session:
        return redirect(url_for('index'))
    return render_template("buku_bank.html", user=session['user'])


@app.route("/api/buku-bank/preview", methods=["POST"])
def api_buku_bank_preview():
    if 'user' not in session:
        return jsonify({"error": "Unauthorized"}), 401

    if "file" not in request.files:
        return jsonify({"error": "File PDF rekening koran belum dipilih."}), 400

    file = request.files["file"]
    if not file.filename.lower().endswith(".pdf"):
        return jsonify({"error": "Format file harus berupa PDF e-Statement."}), 400

    try:
        result = parse_statement_pdf(file.read())
        return jsonify(result)
    except Exception as e:
        return jsonify({"error": str(e)}), 400


@app.route("/api/buku-bank/export", methods=["POST"])
def api_buku_bank_export():
    if 'user' not in session:
        return jsonify({"error": "Unauthorized"}), 401

    payload = request.get_json(silent=True)
    if not payload or "meta" not in payload or "transactions" not in payload:
        return jsonify({"error": "Data transaksi tidak valid untuk diekspor."}), 400

    excel_stream = build_buku_bank_excel(payload["meta"], payload["transactions"])
    safe_rek = str(payload["meta"].get("no_rekening", "Rekening")).replace(" ", "_")
    return send_file(
        excel_stream,
        as_attachment=True,
        download_name=f"Buku_Bank_{safe_rek}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


# ==========================================
# OPERASIONAL J&T (JFS TRANSAKSI)
# ==========================================
@app.route("/jfs-transaksi")
def jfs_transaksi_page():
    if 'user' not in session:
        return redirect(url_for('index'))
    return render_template("jfs_transaksi.html", user=session['user'])


@app.route("/api/jfs/list", methods=["GET"])
def api_jfs_list():
    if 'user' not in session:
        return jsonify({"error": "Unauthorized"}), 401

    try:
        month = int(request.args.get("month", datetime.now().month))
        year = int(request.args.get("year", datetime.now().year))
        return jsonify(get_gdrive_month_overview(month, year))
    except Exception as e:
        return jsonify({"error": str(e)}), 400


@app.route("/api/jfs/save", methods=["POST"])
def api_jfs_save():
    if 'user' not in session:
        return jsonify({"error": "Unauthorized"}), 401

    try:
        tanggal = request.form.get("tanggal") or datetime.now().strftime("%Y-%m-%d")

        bukti_url = upload_attachment_to_drive(request.files.get("bukti_transaksi"), "BUKTI", tanggal)
        foto_url = upload_attachment_to_drive(request.files.get("foto_barang"), "FOTO_BARANG", tanggal)

        payload = {
            "tanggal": tanggal,
            "jenis_transaksi": request.form.get("jenis_transaksi", "PENJUALAN"),
            "nama_pengirim": request.form.get("nama_pengirim", ""),
            "no_resi": request.form.get("no_resi", ""),
            "nominal_jfs": request.form.get("nominal_jfs", 0),
            "asuransi": request.form.get("asuransi", 0),
            "packing": request.form.get("packing", 0),
            "jumlah_resi": request.form.get("jumlah_resi", 0),
            "status_bayar": request.form.get("status_bayar", "LUNAS"),
            "metode_bayar": request.form.get("metode_bayar", "BCA MULYATI"),
            "nominal_paid": request.form.get("nominal_paid", 0),
            "tanggal_paid": request.form.get("tanggal_paid", tanggal),
            "biaya_admin": request.form.get("biaya_admin", 0),
            "kategori_pengeluaran": request.form.get("kategori_pengeluaran", ""),
            "arah_mutasi": request.form.get("arah_mutasi", "KREDIT"),
            "catatan": request.form.get("catatan", ""),
            "bukti_url": bukti_url,
            "foto_url": foto_url,
        }
        overview = append_jfs_transaction_to_gdrive(payload)
        return jsonify(overview)
    except Exception as e:
        return jsonify({"error": str(e)}), 400


@app.route('/logout')
def logout():
    session.pop('user', None)
    return redirect(url_for('index'))


# ==========================================
# MASTER DATA: PERUSAHAAN & PENGGUNA
# ==========================================
MASTER_MENU_DEFS = [
    {"key": "BOARD_PEKERJAAN", "label": "BOARD PEKERJAAN"},
    {"key": "KONVERTER_BUKU_BANK", "label": "KONVERTER BUKU BANK"},
    {"key": "KALKULATOR_PPH21", "label": "KALKULATOR PPH 21"},
    {"key": "OPERASIONAL_JNT", "label": "OPERASIONAL J&T"},
    {"key": "MASTER_DATA", "label": "MASTER DATA"},
]


def _default_user_permissions(role_name):
    is_adm = str(role_name or "").strip().lower() == "admin"
    result = []
    for m in MASTER_MENU_DEFS:
        is_master = m["key"] == "MASTER_DATA"
        result.append({
            "menu_key": m["key"],
            "menu_label": m["label"],
            "can_view": True if is_adm else (not is_master),
            "can_edit": True if is_adm else (not is_master),
            "can_create": True if is_adm else (not is_master),
            "can_delete": True if is_adm else False,
            "can_download": True if is_adm else (not is_master),
        })
    return result


def _save_user_permissions(cur, user_id, permissions_list):
    for p in permissions_list:
        mkey = p.get("menu_key")
        if not mkey:
            continue
        cur.execute("""
            INSERT INTO user_menu_permissions
                (user_id, menu_key, can_view, can_edit, can_create, can_delete, can_download)
            VALUES (%s, %s, %s, %s, %s, %s, %s)
            ON CONFLICT (user_id, menu_key) DO UPDATE SET
                can_view = EXCLUDED.can_view,
                can_edit = EXCLUDED.can_edit,
                can_create = EXCLUDED.can_create,
                can_delete = EXCLUDED.can_delete,
                can_download = EXCLUDED.can_download
        """, (
            user_id,
            mkey,
            bool(p.get("can_view")),
            bool(p.get("can_edit")),
            bool(p.get("can_create")),
            bool(p.get("can_delete")),
            bool(p.get("can_download")),
        ))


# --- HALAMAN HTML ---

@app.route('/master-data/perusahaan')
def master_perusahaan_page():
    if 'user' not in session:
        return redirect(url_for('index'))
    return render_template('master_perusahaan.html', user=session['user'])


@app.route('/master-data/pengguna')
def master_pengguna_page():
    if 'user' not in session:
        return redirect(url_for('index'))
    if not is_admin():
        flash("Akses ditolak: Halaman Pengguna hanya dapat diakses oleh Admin.", "error")
        return redirect(url_for('dashboard'))
    return render_template('master_pengguna.html', user=session['user'])


# --- API MASTER PERUSAHAAN ---

@app.route('/api/master/perusahaan', methods=['GET'])
def api_master_perusahaan_list():
    if 'user' not in session:
        return jsonify({"status": "error", "message": "Unauthorized"}), 401

    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        _sync_expired_perusahaan(cur)
        conn.commit()

        cur.execute("""
            SELECT
                perusahaan_id,
                nama_perusahaan,
                npwp,
                penanggung_jawab,
                no_telp_pj,
                is_aktif,
                TO_CHAR(kontrak_dimulai, 'YYYY-MM-DD'),
                TO_CHAR(kontrak_berakhir, 'YYYY-MM-DD')
            FROM master_perusahaan
            ORDER BY perusahaan_id ASC
        """)
        rows = cur.fetchall()
        cur.close()
        items = [
            {
                "perusahaan_id": r[0],
                "nama_perusahaan": r[1],
                "npwp": r[2],
                "penanggung_jawab": r[3],
                "no_telp_pj": r[4],
                "is_aktif": bool(r[5]),
                "kontrak_dimulai": r[6] or "",
                "kontrak_berakhir": r[7] or "",
            }
            for r in rows
        ]
        return jsonify({"status": "ok", "items": items})
    except Exception as e:
        if conn:
            conn.rollback()
        return jsonify({"status": "error", "message": str(e)}), 500
    finally:
        if conn:
            conn.close()


@app.route('/api/master/perusahaan', methods=['POST'])
def api_master_perusahaan_create():
    if 'user' not in session:
        return jsonify({"status": "error", "message": "Unauthorized"}), 401

    data = request.get_json(silent=True) or {}
    nama = (data.get("nama_perusahaan") or "").strip()
    npwp = (data.get("npwp") or "").strip()
    pj = (data.get("penanggung_jawab") or "").strip()
    telp = (data.get("no_telp_pj") or "").strip()
    is_aktif = bool(data.get("is_aktif", True))
    mulai = (data.get("kontrak_dimulai") or "").strip() or None
    berakhir = (data.get("kontrak_berakhir") or "").strip() or None

    if _is_contract_expired(berakhir):
        is_aktif = False

    if not nama or not npwp or not pj or not telp:
        return jsonify({"status": "error", "message": "Semua kolom bertanda * wajib diisi."}), 400

    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO master_perusahaan
                (nama_perusahaan, npwp, penanggung_jawab, no_telp_pj, is_aktif, kontrak_dimulai, kontrak_berakhir, created_by)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
            RETURNING perusahaan_id
        """, (nama, npwp, pj, telp, is_aktif, mulai, berakhir, session['user'].get('id')))
        new_id = cur.fetchone()[0]
        conn.commit()
        cur.close()
        return jsonify({"status": "ok", "perusahaan_id": new_id, "is_aktif": is_aktif})
    except Exception as e:
        if conn:
            conn.rollback()
        return jsonify({"status": "error", "message": str(e)}), 500
    finally:
        if conn:
            conn.close()


@app.route('/api/master/perusahaan/<int:perusahaan_id>', methods=['PUT'])
def api_master_perusahaan_update(perusahaan_id):
    if 'user' not in session:
        return jsonify({"status": "error", "message": "Unauthorized"}), 401

    data = request.get_json(silent=True) or {}
    nama = (data.get("nama_perusahaan") or "").strip()
    npwp = (data.get("npwp") or "").strip()
    pj = (data.get("penanggung_jawab") or "").strip()
    telp = (data.get("no_telp_pj") or "").strip()
    is_aktif = bool(data.get("is_aktif", True))
    mulai = (data.get("kontrak_dimulai") or "").strip() or None
    berakhir = (data.get("kontrak_berakhir") or "").strip() or None

    if _is_contract_expired(berakhir):
        is_aktif = False

    if not nama or not npwp or not pj or not telp:
        return jsonify({"status": "error", "message": "Semua kolom bertanda * wajib diisi."}), 400

    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute("""
            UPDATE master_perusahaan
            SET nama_perusahaan = %s,
                npwp = %s,
                penanggung_jawab = %s,
                no_telp_pj = %s,
                is_aktif = %s,
                kontrak_dimulai = %s,
                kontrak_berakhir = %s,
                updated_at = NOW()
            WHERE perusahaan_id = %s
        """, (nama, npwp, pj, telp, is_aktif, mulai, berakhir, perusahaan_id))
        conn.commit()
        cur.close()
        return jsonify({"status": "ok", "is_aktif": is_aktif})
    except Exception as e:
        if conn:
            conn.rollback()
        return jsonify({"status": "error", "message": str(e)}), 500
    finally:
        if conn:
            conn.close()


@app.route('/api/master/perusahaan/<int:perusahaan_id>', methods=['DELETE'])
def api_master_perusahaan_delete(perusahaan_id):
    if 'user' not in session:
        return jsonify({"status": "error", "message": "Unauthorized"}), 401

    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute("DELETE FROM master_perusahaan WHERE perusahaan_id = %s", (perusahaan_id,))
        conn.commit()
        cur.close()
        return jsonify({"status": "ok"})
    except Exception as e:
        if conn:
            conn.rollback()
        return jsonify({"status": "error", "message": str(e)}), 500
    finally:
        if conn:
            conn.close()


# --- API MASTER PENGGUNA (KHUSUS ADMIN) ---

@app.route('/api/master/pengguna', methods=['GET'])
def api_master_pengguna_list():
    if 'user' not in session:
        return jsonify({"status": "error", "message": "Unauthorized"}), 401
    if not is_admin():
        return jsonify({"status": "error", "message": "Forbidden: Khusus Admin"}), 403

    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute("""
            SELECT user_id, nama_lengkap, COALESCE(email, ''), COALESCE(user_role, 'Pengguna Umum'), COALESCE(is_active, TRUE)
            FROM master_user
            ORDER BY user_id ASC
        """)
        user_rows = cur.fetchall()

        cur.execute("""
            SELECT user_id, menu_key, can_view, can_edit, can_create, can_delete, can_download
            FROM user_menu_permissions
        """)
        perm_rows = cur.fetchall()
        cur.close()

        perm_map = {}
        for uid, mkey, c_view, c_edit, c_create, c_del, c_dl in perm_rows:
            perm_map.setdefault(uid, {})[mkey] = {
                "can_view": bool(c_view),
                "can_edit": bool(c_edit),
                "can_create": bool(c_create),
                "can_delete": bool(c_del),
                "can_download": bool(c_dl),
            }

        items = []
        for uid, nama, email, role, is_active in user_rows:
            if uid in perm_map:
                perms = []
                for m in MASTER_MENU_DEFS:
                    ex = perm_map[uid].get(m["key"], {})
                    perms.append({
                        "menu_key": m["key"],
                        "menu_label": m["label"],
                        "can_view": bool(ex.get("can_view", False)),
                        "can_edit": bool(ex.get("can_edit", False)),
                        "can_create": bool(ex.get("can_create", False)),
                        "can_delete": bool(ex.get("can_delete", False)),
                        "can_download": bool(ex.get("can_download", False)),
                    })
            else:
                perms = _default_user_permissions(role)

            items.append({
                "user_id": uid,
                "nama_lengkap": nama,
                "email": email,
                "role": role,
                "is_active": bool(is_active),
                "permissions": perms,
            })

        return jsonify({"status": "ok", "items": items, "menus": MASTER_MENU_DEFS})
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500
    finally:
        if conn:
            conn.close()


@app.route('/api/master/pengguna', methods=['POST'])
def api_master_pengguna_create():
    if 'user' not in session:
        return jsonify({"status": "error", "message": "Unauthorized"}), 401
    if not is_admin():
        return jsonify({"status": "error", "message": "Forbidden: Khusus Admin"}), 403

    data = request.get_json(silent=True) or {}
    nama = (data.get("nama_lengkap") or "").strip()
    email = (data.get("email") or "").strip().lower()
    role = (data.get("role") or "Pengguna Umum").strip()
    permissions = data.get("permissions") or _default_user_permissions(role)

    if not nama or not email:
        return jsonify({"status": "error", "message": "Nama Pengguna dan Email wajib diisi."}), 400

    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute("SELECT user_id FROM master_user WHERE LOWER(email) = %s", (email,))
        if cur.fetchone():
            cur.close()
            return jsonify({"status": "error", "message": f"Email {email} sudah terdaftar."}), 400

        cur.execute("""
            INSERT INTO master_user (nama_lengkap, email, user_role, is_active)
            VALUES (%s, %s, %s, TRUE)
            RETURNING user_id
        """, (nama, email, role))
        new_uid = cur.fetchone()[0]
        _save_user_permissions(cur, new_uid, permissions)
        conn.commit()
        cur.close()
        return jsonify({"status": "ok", "user_id": new_uid})
    except Exception as e:
        if conn:
            conn.rollback()
        return jsonify({"status": "error", "message": str(e)}), 500
    finally:
        if conn:
            conn.close()


@app.route('/api/master/pengguna/<int:target_user_id>', methods=['PUT'])
def api_master_pengguna_update(target_user_id):
    if 'user' not in session:
        return jsonify({"status": "error", "message": "Unauthorized"}), 401
    if not is_admin():
        return jsonify({"status": "error", "message": "Forbidden: Khusus Admin"}), 403

    data = request.get_json(silent=True) or {}
    nama = (data.get("nama_lengkap") or "").strip()
    email = (data.get("email") or "").strip().lower()
    role = (data.get("role") or "Pengguna Umum").strip()
    permissions = data.get("permissions") or []

    if not nama or not email:
        return jsonify({"status": "error", "message": "Nama Pengguna dan Email wajib diisi."}), 400

    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute(
            "SELECT user_id FROM master_user WHERE LOWER(email) = %s AND user_id <> %s",
            (email, target_user_id)
        )
        if cur.fetchone():
            cur.close()
            return jsonify({"status": "error", "message": f"Email {email} sudah dipakai pengguna lain."}), 400

        cur.execute("""
            UPDATE master_user
            SET nama_lengkap = %s, email = %s, user_role = %s
            WHERE user_id = %s
        """, (nama, email, role, target_user_id))
        if permissions:
            _save_user_permissions(cur, target_user_id, permissions)
        conn.commit()
        cur.close()

        # Sinkronkan session jika admin mengedit profilnya sendiri
        if session['user'].get('id') == target_user_id:
            session['user']['nama'] = nama
            session['user']['email'] = email
            session['user']['role'] = role
            session.modified = True

        return jsonify({"status": "ok"})
    except Exception as e:
        if conn:
            conn.rollback()
        return jsonify({"status": "error", "message": str(e)}), 500
    finally:
        if conn:
            conn.close()


@app.route('/api/master/pengguna/<int:target_user_id>', methods=['DELETE'])
def api_master_pengguna_delete(target_user_id):
    if 'user' not in session:
        return jsonify({"status": "error", "message": "Unauthorized"}), 401
    if not is_admin():
        return jsonify({"status": "error", "message": "Forbidden: Khusus Admin"}), 403
    if session['user'].get('id') == target_user_id:
        return jsonify({"status": "error", "message": "Tidak dapat menghapus akun Anda sendiri."}), 400

    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute("DELETE FROM master_user WHERE user_id = %s", (target_user_id,))
        conn.commit()
        cur.close()
        return jsonify({"status": "ok"})
    except Exception as e:
        if conn:
            conn.rollback()
        return jsonify({"status": "error", "message": str(e)}), 500
    finally:
        if conn:
            conn.close()


if __name__ == '__main__':
    app.run(debug=os.getenv("FLASK_DEBUG", "false").lower() == "true")