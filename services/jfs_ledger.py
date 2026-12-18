import datetime
import io
import json
import os
import re
import uuid
from typing import Any, Dict, List, Optional, Tuple

from google.oauth2.credentials import Credentials as UserCredentials
from google.oauth2.service_account import Credentials as ServiceAccountCredentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

MONTH_TABS = {
    1: "JAN",
    2: "FEB",
    3: "MAR",
    4: "APR",
    5: "MEI",
    6: "JUN",
    7: "JUL",
    8: "AGU",
    9: "SEP",
    10: "OKT",
    11: "NOV",
    12: "DES",
}

MONTH_NAMES_ID = {
    1: "Januari",
    2: "Februari",
    3: "Maret",
    4: "April",
    5: "Mei",
    6: "Juni",
    7: "Juli",
    8: "Agustus",
    9: "September",
    10: "Oktober",
    11: "November",
    12: "Desember",
}

TRANSACTION_TYPES = {
    "PENJUALAN": {"label": "Penjualan", "side": "SALES"},
    "FEE_INCOMING": {"label": "Fee Incoming", "side": "DEBIT"},
    "KOREKSI_FEE_INCOMING": {"label": "Koreksi Fee Incoming", "side": "KREDIT"},
    "CASHBACK_LEVEL_A": {"label": "Cashback Level A", "side": "DEBIT"},
    "COD_FEE": {"label": "COD Fee", "side": "DEBIT"},
    "DEBET_JFS_COD": {"label": "Debet JFS Payment COD", "side": "KREDIT"},
    "BONUS_COD": {"label": "Bonus / Koreksi COD", "side": "DEBIT"},
    "DFOD_INCOMING": {"label": "DFOD Incoming", "side": "KREDIT"},
    "EWAYBILL_UTAMA": {"label": "E-Waybill Utama", "side": "KREDIT"},
    "SUB_EWAYBILL": {"label": "Sub E-Waybill", "side": "KREDIT"},
    "SUBSIDI": {"label": "Subsidi", "side": "DEBIT"},
    "NETWORK_INCENTIVE": {"label": "Network Incentive", "side": "DEBIT"},
    "DENDA": {"label": "Denda", "side": "KREDIT"},
    "KOREKSI_DENDA": {"label": "Koreksi Denda", "side": "DEBIT"},
    "BIAYA_ADMIN_TOPUP": {"label": "Biaya Admin (Top Up)", "side": "KREDIT"},
    "MATERIAL_FEE": {"label": "Pembelian Material", "side": "KREDIT"},
    "TOP_UP": {"label": "Top Up Saldo JFS", "side": "DEBIT"},
    "LAINNYA_DEBIT": {"label": "Lainnya (Debit / Masuk)", "side": "DEBIT"},
    "LAINNYA_KREDIT": {"label": "Lainnya (Kredit / Keluar)", "side": "KREDIT"},
}

DATA_START_ROW = 8
DRIVE_ROOT_FOLDER_NAME = os.getenv("JFS_DRIVE_FOLDER_NAME", "Arthayando_JFS_Ledger")
DRIVE_ATTACHMENT_SUBFOLDER = "Lampiran_JFS"


# ==============================================================================
# AUTHENTICATION & GOOGLE DRIVE / SHEETS HELPERS
# ==============================================================================

def _get_google_services():
    """Inisialisasi Google Sheets & Drive API client dari Service Account atau token OAuth."""
    creds = None

    sa_json_env = os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()
    if sa_json_env:
        if sa_json_env.startswith("{"):
            info = json.loads(sa_json_env)
            creds = ServiceAccountCredentials.from_service_account_info(info, scopes=SCOPES)
        elif os.path.exists(sa_json_env):
            creds = ServiceAccountCredentials.from_service_account_file(sa_json_env, scopes=SCOPES)

    if creds is None:
        candidate_paths = [
            os.getenv("GOOGLE_APPLICATION_CREDENTIALS", "").strip(),
            "service_account.json",
            "credentials.json",
            os.path.join("instance", "service_account.json"),
            os.path.join("instance", "credentials.json"),
        ]
        for path in candidate_paths:
            if path and os.path.exists(path):
                with open(path, "r", encoding="utf-8") as f:
                    raw = json.load(f)
                if raw.get("type") == "service_account":
                    creds = ServiceAccountCredentials.from_service_account_file(path, scopes=SCOPES)
                    break

    if creds is None:
        token_paths = ["token.json", os.path.join("instance", "token.json")]
        for tpath in token_paths:
            if os.path.exists(tpath):
                creds = UserCredentials.from_authorized_user_file(tpath, scopes=SCOPES)
                break

    if creds is None:
        raise RuntimeError(
            "Kredensial Google API tidak ditemukan. Set env GOOGLE_SERVICE_ACCOUNT_JSON "
            "atau letakkan service_account.json / token.json di root project."
        )

    sheets_service = build("sheets", "v4", credentials=creds, cache_discovery=False)
    drive_service = build("drive", "v3", credentials=creds, cache_discovery=False)
    return sheets_service, drive_service


def _get_or_create_folder(drive_service, folder_name: str, parent_id: Optional[str] = None) -> str:
    q_parts = [
        f"name = '{folder_name}'",
        "mimeType = 'application/vnd.google-apps.folder'",
        "trashed = false",
    ]
    if parent_id:
        q_parts.append(f"'{parent_id}' in parents")

    res = drive_service.files().list(
        q=" and ".join(q_parts),
        spaces="drive",
        fields="files(id, name)",
        pageSize=5,
    ).execute()
    files = res.get("files", [])
    if files:
        return files[0]["id"]

    meta: Dict[str, Any] = {
        "name": folder_name,
        "mimeType": "application/vnd.google-apps.folder",
    }
    if parent_id:
        meta["parents"] = [parent_id]

    created = drive_service.files().create(body=meta, fields="id").execute()
    return created["id"]


def _upload_file_to_drive(drive_service, file_storage, prefix: str = "JFS") -> Tuple[str, str]:
    """Upload Flask FileStorage ke Google Drive dan kembalikan (webViewLink, filename)."""
    if not file_storage or not getattr(file_storage, "filename", ""):
        return "", ""

    orig_name = file_storage.filename.strip()
    if not orig_name:
        return "", ""

    root_folder_id = os.getenv("JFS_DRIVE_FOLDER_ID", "").strip()
    if not root_folder_id:
        root_folder_id = _get_or_create_folder(drive_service, DRIVE_ROOT_FOLDER_NAME)
    att_folder_id = _get_or_create_folder(drive_service, DRIVE_ATTACHMENT_SUBFOLDER, root_folder_id)

    safe_name = f"{prefix}_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}_{orig_name}"
    mimetype = getattr(file_storage, "mimetype", None) or "application/octet-stream"

    file_storage.stream.seek(0)
    media = MediaIoBaseUpload(io.BytesIO(file_storage.stream.read()), mimetype=mimetype, resumable=False)

    created = drive_service.files().create(
        body={"name": safe_name, "parents": [att_folder_id]},
        media_body=media,
        fields="id, webViewLink",
    ).execute()

    file_id = created["id"]
    try:
        drive_service.permissions().create(
            fileId=file_id,
            body={"type": "anyone", "role": "reader"},
        ).execute()
    except Exception:
        pass

    return created.get("webViewLink", f"https://drive.google.com/file/d/{file_id}/view"), orig_name


def _get_or_create_spreadsheet(drive_service, sheets_service, year: int) -> Tuple[str, str, str]:
    """Cari atau buat file spreadsheet JFS_LEDGER_{year} di Google Drive."""
    title = f"JFS_LEDGER_{year}"
    root_folder_id = os.getenv("JFS_DRIVE_FOLDER_ID", "").strip()
    if not root_folder_id:
        root_folder_id = _get_or_create_folder(drive_service, DRIVE_ROOT_FOLDER_NAME)

    q = (
        f"name = '{title}' and "
        "mimeType = 'application/vnd.google-apps.spreadsheet' and "
        "trashed = false"
    )
    res = drive_service.files().list(
        q=q,
        spaces="drive",
        fields="files(id, name, webViewLink)",
        pageSize=5,
    ).execute()
    files = res.get("files", [])
    if files:
        f = files[0]
        return f["id"], f["name"], f.get("webViewLink", f"https://docs.google.com/spreadsheets/d/{f['id']}")

    created_sheet = sheets_service.spreadsheets().create(
        body={
            "properties": {"title": title, "locale": "id_ID", "timeZone": "Asia/Jakarta"},
            "sheets": [{"properties": {"title": "JAN"}}],
        },
        fields="spreadsheetId,spreadsheetUrl",
    ).execute()

    ss_id = created_sheet["spreadsheetId"]
    ss_url = created_sheet.get("spreadsheetUrl", f"https://docs.google.com/spreadsheets/d/{ss_id}")

    try:
        file_meta = drive_service.files().get(fileId=ss_id, fields="parents").execute()
        prev_parents = ",".join(file_meta.get("parents", []))
        drive_service.files().update(
            fileId=ss_id,
            addParents=root_folder_id,
            removeParents=prev_parents,
            fields="id, parents",
        ).execute()
    except Exception:
        pass

    return ss_id, title, ss_url


def _ensure_month_sheet(sheets_service, spreadsheet_id: str, month: int, year: int) -> str:
    """Pastikan tab bulan (JAN..DES) tersedia dengan header 16 kolom (A1:P7)."""
    tab_name = MONTH_TABS[int(month)]
    meta = sheets_service.spreadsheets().get(
        spreadsheetId=spreadsheet_id,
        fields="sheets(properties(sheetId,title))",
    ).execute()

    existing_tabs = {s["properties"]["title"]: s["properties"]["sheetId"] for s in meta.get("sheets", [])}
    if tab_name in existing_tabs:
        new_sheet_id = existing_tabs[tab_name]
        check = sheets_service.spreadsheets().values().get(
            spreadsheetId=spreadsheet_id,
            range=f"{tab_name}!A7:A7",
        ).execute()
        if check.get("values"):
            return tab_name
    else:
        add_res = sheets_service.spreadsheets().batchUpdate(
            spreadsheetId=spreadsheet_id,
            body={
                "requests": [
                    {
                        "addSheet": {
                            "properties": {
                                "title": tab_name,
                                "gridProperties": {"rowCount": 1000, "columnCount": 16, "frozenRowCount": 7},
                            }
                        }
                    }
                ]
            },
        ).execute()
        new_sheet_id = add_res["replies"][0]["addSheet"]["properties"]["sheetId"]

    month_label = f"{MONTH_NAMES_ID[int(month)].upper()} {year}"
    header_rows = [
        [f"BUKU KAS & MUTASI DOMPET JFS — {month_label}", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        ["Saldo Awal JFS", 0, "Total Debit", 0, "Total Kredit", 0, "Saldo Akhir JFS", 0, "", "", "", "", "", "", "", ""],
        ["Total Tagihan", 0, "Total Piutang", 0, "Pembayaran Masuk", 0, "Pendapatan Riil", 0, "Pendapatan Pengemasan", 0, "", "", "", "", "", ""],
        ["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        ["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        ["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        [
            "NO",
            "TANGGAL",
            "JENIS TRANSAKSI",
            "KETERANGAN TRANSAKSI",
            "DEBIT",
            "KREDIT",
            "SALDO",
            "PERKIRAAN OMZET",
            "PERKIRAAN PENDAPATAN",
            "JUMLAH TAGIHAN",
            "STATUS BAYAR",
            "NOMINAL DIBAYAR",
            "KET. PEMBAYARAN",
            "FOTO BARANG URL",
            "BUKTI BAYAR URL",
            "DETAIL JSON",
        ],
    ]

    sheets_service.spreadsheets().values().update(
        spreadsheetId=spreadsheet_id,
        range=f"{tab_name}!A1:P7",
        valueInputOption="USER_ENTERED",
        body={"values": header_rows},
    ).execute()

    try:
        sheets_service.spreadsheets().batchUpdate(
            spreadsheetId=spreadsheet_id,
            body={
                "requests": [
                    {
                        "repeatCell": {
                            "range": {
                                "sheetId": new_sheet_id,
                                "startRowIndex": 6,
                                "endRowIndex": 7,
                                "startColumnIndex": 0,
                                "endColumnIndex": 16,
                            },
                            "cell": {
                                "userEnteredFormat": {
                                    "backgroundColor": {"red": 0.23, "green": 0.38, "blue": 0.82},
                                    "textFormat": {
                                        "bold": True,
                                        "foregroundColor": {"red": 1.0, "green": 1.0, "blue": 1.0},
                                    },
                                }
                            },
                            "fields": "userEnteredFormat(backgroundColor,textFormat)",
                        }
                    }
                ]
            },
        ).execute()
    except Exception:
        pass

    return tab_name


# ==============================================================================
# PARSING, FORMULAS & RECALCULATION ENGINE
# ==============================================================================

def _parse_num(val: Any) -> float:
    if val is None or val == "":
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s:
        return 0.0
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    elif re.match(r"^\d{1,3}(\.\d{3})+$", s):
        s = s.replace(".", "")
    else:
        s = re.sub(r"[^\d.-]", "", s)
    try:
        return float(s) if s else 0.0
    except ValueError:
        return 0.0


def _normalize_date_str(val: Any) -> str:
    """Pastikan format tanggal selalu YYYY-MM-DD meskipun di Sheets diformat lain."""
    if val is None or val == "":
        return ""
    if isinstance(val, (int, float)):
        base = datetime.date(1899, 12, 30)
        return (base + datetime.timedelta(days=int(val))).isoformat()
    s = str(val).strip().lstrip("'")
    if re.match(r"^\d{4}-\d{2}-\d{2}$", s):
        return s
    m = re.match(r"^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$", s)
    if m:
        d, mo, y = m.groups()
        return f"{int(y):04d}-{int(mo):02d}-{int(d):02d}"
    return s


def _build_display_title(jenis: str, detail: Dict[str, Any]) -> str:
    label = TRANSACTION_TYPES.get(jenis, {}).get("label", jenis)
    ket = str(detail.get("keterangan", "")).strip()
    if jenis == "PENJUALAN":
        pengirim = str(detail.get("nama_pengirim", "")).strip()
        resi = str(detail.get("no_resi", "")).strip()
        if pengirim and resi:
            return f"Penjualan - {pengirim} ({resi})"
        if pengirim:
            return f"Penjualan - {pengirim}"
        if resi:
            return f"Penjualan ({resi})"
    if ket:
        return f"{label} - {ket}"
    return label


def _compute_sales_metrics(jenis: str, detail: Dict[str, Any], kredit: float) -> Tuple[float, float, float, float]:
    """Hitung (jumlah_resi, omzet, komisi, jumlah_tagihan) identik dengan kalkulasi frontend."""
    if jenis != "PENJUALAN":
        return 0.0, 0.0, 0.0, 0.0

    ongkir = _parse_num(detail.get("ongkos_kirim"))
    tambah_ongkir = _parse_num(detail.get("penambahan_ongkir"))
    asuransi = _parse_num(detail.get("asuransi"))
    packing = _parse_num(detail.get("biaya_pengemasan"))
    diskon_raw = str(detail.get("diskon_ongkir", "")).strip()

    jumlah_resi = round(ongkir + asuransi, 2)
    omzet = float(round((kredit * 5.0) / 3.0)) if kredit > 0 else 0.0
    komisi = round(omzet - kredit, 2) if kredit > 0 else 0.0

    total_ongkir_before_disc = ongkir + tambah_ongkir
    diskon_rp = 0.0
    if diskon_raw:
        if "%" in diskon_raw:
            pct = _parse_num(diskon_raw.replace("%", ""))
            diskon_rp = total_ongkir_before_disc * (pct / 100.0)
        else:
            diskon_rp = _parse_num(diskon_raw)

    jumlah_tagihan = float(max(0, round(total_ongkir_before_disc - diskon_rp + asuransi + packing)))
    return jumlah_resi, omzet, komisi, jumlah_tagihan


def _get_previous_month_ending_balance(drive_service, sheets_service, month: int, year: int) -> float:
    """Ambil Saldo Akhir JFS dari bulan sebelumnya sebagai Saldo Awal bulan ini."""
    prev_month = 12 if month == 1 else month - 1
    prev_year = year - 1 if month == 1 else year

    try:
        ss_id, _, _ = _get_or_create_spreadsheet(drive_service, sheets_service, prev_year)
        tab_name = MONTH_TABS[prev_month]
        meta = sheets_service.spreadsheets().get(
            spreadsheetId=ss_id,
            fields="sheets(properties(title))",
        ).execute()
        tabs = {s["properties"]["title"] for s in meta.get("sheets", [])}
        if tab_name not in tabs:
            return 0.0

        res = sheets_service.spreadsheets().values().get(
            spreadsheetId=ss_id,
            range=f"{tab_name}!A2:P",
            valueRenderOption="UNFORMATTED_VALUE",
        ).execute()
        rows = res.get("values", [])
        if not rows:
            return 0.0

        data_rows = rows[6:] if len(rows) > 6 else []
        for r in reversed(data_rows):
            if len(r) >= 7 and r[6] != "" and r[6] is not None:
                return round(_parse_num(r[6]), 2)

        if len(rows[0]) >= 8 and rows[0][7] != "":
            return round(_parse_num(rows[0][7]), 2)
    except Exception:
        return 0.0

    return 0.0


def _read_raw_data_rows(sheets_service, spreadsheet_id: str, tab_name: str) -> List[List[Any]]:
    res = sheets_service.spreadsheets().values().get(
        spreadsheetId=spreadsheet_id,
        range=f"{tab_name}!A{DATA_START_ROW}:P",
        valueRenderOption="UNFORMATTED_VALUE",
    ).execute()
    raw_rows = res.get("values", [])
    cleaned = []
    for r in raw_rows:
        if not r or all(cell == "" or cell is None for cell in r):
            continue
        padded = list(r) + [""] * (16 - len(r))
        cleaned.append(padded[:16])
    return cleaned


def _rebuild_and_sync_sheet(
    sheets_service,
    spreadsheet_id: str,
    spreadsheet_title: str,
    spreadsheet_url: str,
    tab_name: str,
    month: int,
    year: int,
    saldo_awal: float,
    raw_rows: Optional[List[List[Any]]] = None,
) -> Dict[str, Any]:
    """Hitung ulang saldo berjalan, nomor urut, dan ringkasan KPI lalu tulis balik ke Sheets."""
    if raw_rows is None:
        raw_rows = _read_raw_data_rows(sheets_service, spreadsheet_id, tab_name)

    running_saldo = round(float(saldo_awal), 2)
    total_debet = 0.0
    total_kredit = 0.0
    total_tagihan = 0.0
    total_piutang = 0.0
    total_pembayaran_masuk = 0.0
    total_pendapatan_riil = 0.0
    total_pengemasan = 0.0
    category_summary: Dict[str, float] = {
        "cashback_level_a": 0.0,
        "cod_fee": 0.0,
        "debet_jfs_cod": 0.0,
        "bonus_cod": 0.0,
        "dfod_incoming": 0.0,
        "fee_incoming": 0.0,
        "koreksi_fee_incoming": 0.0,
        "ewaybill_utama": 0.0,
        "sub_ewaybill": 0.0,
        "subsidi": 0.0,
        "network_incentive": 0.0,
        "denda": 0.0,
        "koreksi_denda": 0.0,
        "biaya_admin": 0.0,
        "pembelian_material": 0.0,
        "penjualan_bayar_masuk": 0.0,
        "penjualan_kredit": 0.0,
        "asuransi": 0.0,
        "pendapatan_pengemasan": 0.0,
        "lainnya_debit": 0.0,
        "lainnya_kredit": 0.0,
    }

    updated_sheet_rows: List[List[Any]] = []
    transactions_out: List[Dict[str, Any]] = []

    for idx, r in enumerate(raw_rows):
        row_num = DATA_START_ROW + idx
        no_urut = idx + 1
        tanggal = _normalize_date_str(r[1])
        jenis = str(r[2] or "").strip().upper()
        debet = round(_parse_num(r[4]), 2)
        kredit = round(_parse_num(r[5]), 2)

        detail: Dict[str, Any] = {}
        if r[15]:
            try:
                detail = json.loads(str(r[15]))
            except Exception:
                detail = {}

        jumlah_resi, omzet, komisi, jml_tagihan = _compute_sales_metrics(jenis, detail, kredit)
        if jenis == "PENJUALAN":
            detail["jumlah_resi"] = jumlah_resi

        display_title = _build_display_title(jenis, detail) if jenis else str(r[3] or "-")
        running_saldo = round(running_saldo + debet - kredit, 2)

        status_bayar = str(r[10] or "-").strip().upper()
        paid = round(_parse_num(r[11]), 2)
        ket_bayar = str(r[12] or "").strip()
        foto_url = str(r[13] or "").strip()
        bukti_url = str(r[14] or "").strip()

        if jenis == "PENJUALAN":
            if status_bayar not in ("LUNAS", "TEMPO"):
                status_bayar = "LUNAS" if paid > 0 else "TEMPO"
            total_tagihan += jml_tagihan
            total_pembayaran_masuk += paid
            total_piutang += max(0.0, round(jml_tagihan - paid, 2))
            total_pendapatan_riil += komisi
            total_pengemasan += _parse_num(detail.get("biaya_pengemasan"))
        else:
            status_bayar = "-"
            paid = 0.0

        total_debet += debet
        total_kredit += kredit

        if jenis == "CASHBACK_LEVEL_A":
            category_summary["cashback_level_a"] += debet
        elif jenis == "COD_FEE":
            category_summary["cod_fee"] += debet
        elif jenis == "DEBET_JFS_COD":
            category_summary["debet_jfs_cod"] += kredit
        elif jenis == "BONUS_COD":
            category_summary["bonus_cod"] += debet
        elif jenis == "DFOD_INCOMING":
            category_summary["dfod_incoming"] += kredit
        elif jenis == "FEE_INCOMING":
            category_summary["fee_incoming"] += debet
        elif jenis == "KOREKSI_FEE_INCOMING":
            category_summary["koreksi_fee_incoming"] += kredit
        elif jenis == "EWAYBILL_UTAMA":
            category_summary["ewaybill_utama"] += kredit
        elif jenis == "SUB_EWAYBILL":
            category_summary["sub_ewaybill"] += kredit
        elif jenis == "SUBSIDI":
            category_summary["subsidi"] += debet
        elif jenis == "NETWORK_INCENTIVE":
            category_summary["network_incentive"] += debet
        elif jenis == "DENDA":
            category_summary["denda"] += kredit
        elif jenis == "KOREKSI_DENDA":
            category_summary["koreksi_denda"] += debet
        elif jenis == "BIAYA_ADMIN_TOPUP":
            category_summary["biaya_admin"] += kredit
        elif jenis == "MATERIAL_FEE":
            category_summary["pembelian_material"] += kredit
        elif jenis == "PENJUALAN":
            category_summary["penjualan_bayar_masuk"] += paid
            category_summary["penjualan_kredit"] += kredit
            category_summary["asuransi"] += _parse_num(detail.get("asuransi"))
            category_summary["pendapatan_pengemasan"] += _parse_num(detail.get("biaya_pengemasan"))
        elif jenis in ("TOP_UP", "LAINNYA_DEBIT"):
            category_summary["lainnya_debit"] += debet
        elif jenis == "LAINNYA_KREDIT":
            category_summary["lainnya_kredit"] += kredit
        else:
            category_summary["lainnya_debit"] += debet
            category_summary["lainnya_kredit"] += kredit

        detail_json_str = json.dumps(detail, ensure_ascii=False)
        sheet_row = [
            no_urut,
            f"'{tanggal}" if tanggal else "",
            jenis,
            display_title,
            debet,
            kredit,
            running_saldo,
            omzet,
            komisi,
            jml_tagihan,
            status_bayar,
            paid,
            ket_bayar,
            foto_url,
            bukti_url,
            detail_json_str,
        ]
        updated_sheet_rows.append(sheet_row)

        transactions_out.append(
            {
                "row": row_num,
                "no": no_urut,
                "tanggal": tanggal,
                "jenis_transaksi": jenis,
                "display_title": display_title,
                "keterangan": display_title,
                "debet": debet,
                "kredit": kredit,
                "saldo": running_saldo,
                "omzet": omzet,
                "komisi": komisi,
                "jumlah_tagihan": jml_tagihan,
                "status_bayar": status_bayar,
                "paid": paid,
                "ket_bayar": ket_bayar,
                "foto_url": foto_url,
                "bukti_url": bukti_url,
                "detail": detail,
            }
        )

    saldo_akhir = round(running_saldo, 2)

    summary_values = [
        [
            "Saldo Awal JFS",
            round(saldo_awal, 2),
            "Total Debit",
            round(total_debet, 2),
            "Total Kredit",
            round(total_kredit, 2),
            "Saldo Akhir JFS",
            saldo_akhir,
            "",
            "",
            "",
            "",
            "",
            "",
            "",
            "",
        ],
        [
            "Total Tagihan",
            round(total_tagihan, 2),
            "Total Piutang",
            round(total_piutang, 2),
            "Pembayaran Masuk",
            round(total_pembayaran_masuk, 2),
            "Pendapatan Riil",
            round(total_pendapatan_riil, 2),
            "Pendapatan Pengemasan",
            round(total_pengemasan, 2),
            "",
            "",
            "",
            "",
            "",
            "",
        ],
    ]

    sheets_service.spreadsheets().values().update(
        spreadsheetId=spreadsheet_id,
        range=f"{tab_name}!A2:P3",
        valueInputOption="USER_ENTERED",
        body={"values": summary_values},
    ).execute()

    sheets_service.spreadsheets().values().clear(
        spreadsheetId=spreadsheet_id,
        range=f"{tab_name}!A{DATA_START_ROW}:P",
    ).execute()

    if updated_sheet_rows:
        sheets_service.spreadsheets().values().update(
            spreadsheetId=spreadsheet_id,
            range=f"{tab_name}!A{DATA_START_ROW}:P{DATA_START_ROW + len(updated_sheet_rows) - 1}",
            valueInputOption="USER_ENTERED",
            body={"values": updated_sheet_rows},
        ).execute()

    return {
        "spreadsheet_id": spreadsheet_id,
        "spreadsheet_title": spreadsheet_title,
        "spreadsheet_url": spreadsheet_url,
        "sheet": tab_name,
        "month": int(month),
        "year": int(year),
        "saldo_awal": round(saldo_awal, 2),
        "total_debet": round(total_debet, 2),
        "total_kredit": round(total_kredit, 2),
        "saldo_akhir": saldo_akhir,
        "total_tagihan": round(total_tagihan, 2),
        "total_piutang": round(total_piutang, 2),
        "total_pembayaran_masuk": round(total_pembayaran_masuk, 2),
        "total_pendapatan_riil": round(total_pendapatan_riil, 2),
        "total_komisi": round(total_pendapatan_riil, 2),
        "total_pengemasan": round(total_pengemasan, 2),
        "category_summary": {k: round(v, 2) for k, v in category_summary.items()},
        "transactions": transactions_out,
    }


def _extract_payload_from_form(form_data: Any, files: Any, drive_service) -> Tuple[Dict[str, Any], int, int]:
    """Konversi FormData / dict dari request Flask menjadi struktur standar transaksi JFS."""
    get_val = form_data.get if hasattr(form_data, "get") else lambda k, d="": d

    tanggal = _normalize_date_str(get_val("tanggal", ""))
    if not tanggal:
        tanggal = datetime.date.today().isoformat()

    parts = tanggal.split("-")
    year = int(parts[0])
    month = int(parts[1])

    jenis = str(get_val("jenis_transaksi", "")).strip().upper()
    if jenis not in TRANSACTION_TYPES:
        raise ValueError(f"Jenis transaksi tidak valid: {jenis}")

    meta = TRANSACTION_TYPES[jenis]
    debit_val = round(_parse_num(get_val("debit_nominal", 0)), 2)
    kredit_val = round(_parse_num(get_val("kredit_nominal", 0)), 2)

    if meta["side"] == "DEBIT":
        if debit_val <= 0:
            debit_val = round(_parse_num(get_val("nominal_jfs", 0)), 2)
        kredit_val = 0.0
    else:
        if kredit_val <= 0:
            kredit_val = round(_parse_num(get_val("nominal_jfs", 0)), 2)
        debit_val = 0.0

    is_sales = jenis == "PENJUALAN"
    is_lunas = is_sales and str(get_val("is_lunas", "0")).strip() in ("1", "true", "True", "LUNAS")

    foto_url = str(get_val("existing_foto_url", "")).strip()
    foto_name = str(get_val("existing_foto_name", "")).strip()
    if files and "foto_barang" in files and getattr(files["foto_barang"], "filename", ""):
        foto_url, foto_name = _upload_file_to_drive(drive_service, files["foto_barang"], prefix="BARANG")

    bukti_url = str(get_val("existing_bukti_url", "")).strip()
    bukti_name = str(get_val("existing_bukti_name", "")).strip()
    if is_lunas and files and "bukti_transaksi" in files and getattr(files["bukti_transaksi"], "filename", ""):
        bukti_url, bukti_name = _upload_file_to_drive(drive_service, files["bukti_transaksi"], prefix="BUKTI")
    elif not is_lunas:
        bukti_url = ""
        bukti_name = ""

    tgl_bayar = _normalize_date_str(get_val("tanggal_pembayaran", "") or get_val("tanggal_paid", "")) if is_lunas else ""
    metode_bayar = str(get_val("metode_pembayaran", "") or get_val("metode_bayar", "")).strip() if is_lunas else ""
    jml_bayar = round(_parse_num(get_val("jumlah_pembayaran", 0) or get_val("nominal_paid", 0)), 2) if is_lunas else 0.0
    catatan_bayar = str(get_val("catatan_pembayaran", "") or get_val("catatan", "")).strip() if is_lunas else ""
    keterangan = str(get_val("keterangan", "")).strip()

    detail = {
        "nama_pengirim": str(get_val("nama_pengirim", "")).strip() if is_sales else "",
        "no_resi": str(get_val("no_resi", "")).strip() if is_sales else "",
        "ongkos_kirim": round(_parse_num(get_val("ongkos_kirim", 0)), 2) if is_sales else 0.0,
        "penambahan_ongkir": round(_parse_num(get_val("penambahan_ongkir", 0)), 2) if is_sales else 0.0,
        "diskon_ongkir": str(get_val("diskon_ongkir", "")).strip() if is_sales else "",
        "asuransi": round(_parse_num(get_val("asuransi", 0)), 2) if is_sales else 0.0,
        "biaya_pengemasan": round(_parse_num(get_val("biaya_pengemasan", 0)), 2) if is_sales else 0.0,
        "keterangan": keterangan,
        "lunas": is_lunas,
        "tanggal_pembayaran": tgl_bayar,
        "metode_pembayaran": metode_bayar,
        "jumlah_pembayaran": jml_bayar,
        "catatan_pembayaran": catatan_bayar,
        "gambar_barang_name": foto_name,
        "bukti_pembayaran_name": bukti_name,
    }

    jumlah_resi, omzet, komisi, jml_tagihan = _compute_sales_metrics(jenis, detail, kredit_val)
    detail["jumlah_resi"] = jumlah_resi

    status_bayar = ("LUNAS" if is_lunas else "TEMPO") if is_sales else "-"
    ket_bayar = f"{tgl_bayar} | {metode_bayar} | {catatan_bayar}" if is_lunas else ""
    display_title = _build_display_title(jenis, detail)

    row_cells = [
        0,
        f"'{tanggal}",
        jenis,
        display_title,
        debit_val,
        kredit_val,
        0,
        omzet,
        komisi,
        jml_tagihan,
        status_bayar,
        jml_bayar if is_lunas else 0.0,
        ket_bayar,
        foto_url,
        bukti_url,
        json.dumps(detail, ensure_ascii=False),
    ]

    return {"row_cells": row_cells, "tanggal": tanggal}, month, year


# ==============================================================================
# PUBLIC API FUNCTIONS (DIPANGGIL OLEH ROUTE FLASK DI app.py)
# ==============================================================================

def get_gdrive_month_overview(month: int, year: int) -> Dict[str, Any]:
    """Ambil ringkasan 10 KPI dan seluruh daftar transaksi JFS pada bulan & tahun tertentu."""
    month = int(month)
    year = int(year)
    sheets_service, drive_service = _get_google_services()
    ss_id, ss_title, ss_url = _get_or_create_spreadsheet(drive_service, sheets_service, year)
    tab_name = _ensure_month_sheet(sheets_service, ss_id, month, year)
    saldo_awal = _get_previous_month_ending_balance(drive_service, sheets_service, month, year)

    return _rebuild_and_sync_sheet(
        sheets_service=sheets_service,
        spreadsheet_id=ss_id,
        spreadsheet_title=ss_title,
        spreadsheet_url=ss_url,
        tab_name=tab_name,
        month=month,
        year=year,
        saldo_awal=saldo_awal,
    )


def append_jfs_transaction_to_gdrive(form_data: Any, files: Any = None) -> Dict[str, Any]:
    """Tambah transaksi JFS baru ke Google Sheets dan hitung ulang saldo."""
    sheets_service, drive_service = _get_google_services()
    parsed, month, year = _extract_payload_from_form(form_data, files, drive_service)

    ss_id, ss_title, ss_url = _get_or_create_spreadsheet(drive_service, sheets_service, year)
    tab_name = _ensure_month_sheet(sheets_service, ss_id, month, year)
    saldo_awal = _get_previous_month_ending_balance(drive_service, sheets_service, month, year)

    raw_rows = _read_raw_data_rows(sheets_service, ss_id, tab_name)
    raw_rows.append(parsed["row_cells"])
    raw_rows.sort(key=lambda r: _normalize_date_str(r[1]))

    return _rebuild_and_sync_sheet(
        sheets_service=sheets_service,
        spreadsheet_id=ss_id,
        spreadsheet_title=ss_title,
        spreadsheet_url=ss_url,
        tab_name=tab_name,
        month=month,
        year=year,
        saldo_awal=saldo_awal,
        raw_rows=raw_rows,
    )


def update_jfs_transaction_in_gdrive(form_data: Any, files: Any = None) -> Dict[str, Any]:
    """Edit transaksi JFS pada baris tertentu dan sinkronkan ulang saldo berjalan."""
    get_val = form_data.get if hasattr(form_data, "get") else lambda k, d="": d
    target_row = int(_parse_num(get_val("row", 0)))
    if target_row < DATA_START_ROW:
        raise ValueError("Nomor baris transaksi tidak valid untuk diedit.")

    sheets_service, drive_service = _get_google_services()
    parsed, month, year = _extract_payload_from_form(form_data, files, drive_service)

    ss_id, ss_title, ss_url = _get_or_create_spreadsheet(drive_service, sheets_service, year)
    tab_name = _ensure_month_sheet(sheets_service, ss_id, month, year)
    saldo_awal = _get_previous_month_ending_balance(drive_service, sheets_service, month, year)

    raw_rows = _read_raw_data_rows(sheets_service, ss_id, tab_name)
    idx = target_row - DATA_START_ROW
    if idx < 0 or idx >= len(raw_rows):
        raise ValueError(f"Baris transaksi #{target_row} tidak ditemukan di sheet {tab_name}.")

    try:
        old_detail = json.loads(str(raw_rows[idx][15] or "{}"))
        new_detail = json.loads(str(parsed["row_cells"][15] or "{}"))
        if old_detail.get("kolektif_id") and new_detail.get("lunas"):
            new_detail["kolektif_id"] = old_detail["kolektif_id"]
            parsed["row_cells"][15] = json.dumps(new_detail, ensure_ascii=False)
    except Exception:
        pass

    raw_rows[idx] = parsed["row_cells"]
    raw_rows.sort(key=lambda r: _normalize_date_str(r[1]))

    return _rebuild_and_sync_sheet(
        sheets_service=sheets_service,
        spreadsheet_id=ss_id,
        spreadsheet_title=ss_title,
        spreadsheet_url=ss_url,
        tab_name=tab_name,
        month=month,
        year=year,
        saldo_awal=saldo_awal,
        raw_rows=raw_rows,
    )


def delete_jfs_transaction_in_gdrive(row: int, month: int, year: int) -> Dict[str, Any]:
    """Hapus baris transaksi JFS dan hitung ulang saldo berjalan."""
    target_row = int(row)
    month = int(month)
    year = int(year)
    if target_row < DATA_START_ROW:
        raise ValueError("Nomor baris transaksi tidak valid untuk dihapus.")

    sheets_service, drive_service = _get_google_services()
    ss_id, ss_title, ss_url = _get_or_create_spreadsheet(drive_service, sheets_service, year)
    tab_name = _ensure_month_sheet(sheets_service, ss_id, month, year)
    saldo_awal = _get_previous_month_ending_balance(drive_service, sheets_service, month, year)

    raw_rows = _read_raw_data_rows(sheets_service, ss_id, tab_name)
    idx = target_row - DATA_START_ROW
    if idx < 0 or idx >= len(raw_rows):
        raise ValueError(f"Baris transaksi #{target_row} tidak ditemukan.")

    raw_rows.pop(idx)

    return _rebuild_and_sync_sheet(
        sheets_service=sheets_service,
        spreadsheet_id=ss_id,
        spreadsheet_title=ss_title,
        spreadsheet_url=ss_url,
        tab_name=tab_name,
        month=month,
        year=year,
        saldo_awal=saldo_awal,
        raw_rows=raw_rows,
    )


def confirm_collective_payment_in_gdrive(form_data: Any, files: Any = None) -> Dict[str, Any]:
    """Lunasi beberapa transaksi penjualan sekaligus dalam satu pembayaran kolektif."""
    get_val = form_data.get if hasattr(form_data, "get") else lambda k, d="": d

    rows_raw = get_val("rows", "[]")
    if isinstance(rows_raw, str):
        selected_rows = [int(x) for x in json.loads(rows_raw)]
    else:
        selected_rows = [int(x) for x in rows_raw]

    if not selected_rows:
        raise ValueError("Pilih minimal 1 transaksi penjualan untuk pembayaran kolektif.")

    month = int(_parse_num(get_val("month", datetime.date.today().month)))
    year = int(_parse_num(get_val("year", datetime.date.today().year)))
    tgl_bayar = _normalize_date_str(get_val("tanggal_pembayaran", "")) or datetime.date.today().isoformat()
    metode_bayar = str(get_val("metode_pembayaran", "")).strip()
    total_bayar_kolektif = round(_parse_num(get_val("jumlah_pembayaran", 0)), 2)
    catatan_bayar = str(get_val("catatan_pembayaran", "")).strip()

    if not metode_bayar or total_bayar_kolektif <= 0:
        raise ValueError("Metode pembayaran dan jumlah pembayaran kolektif wajib diisi.")

    sheets_service, drive_service = _get_google_services()
    ss_id, ss_title, ss_url = _get_or_create_spreadsheet(drive_service, sheets_service, year)
    tab_name = _ensure_month_sheet(sheets_service, ss_id, month, year)
    saldo_awal = _get_previous_month_ending_balance(drive_service, sheets_service, month, year)

    bukti_url = ""
    bukti_name = ""
    if files and "bukti_transaksi" in files and getattr(files["bukti_transaksi"], "filename", ""):
        bukti_url, bukti_name = _upload_file_to_drive(drive_service, files["bukti_transaksi"], prefix="KOLEKTIF")

    raw_rows = _read_raw_data_rows(sheets_service, ss_id, tab_name)
    kolektif_id = f"KOL-{datetime.datetime.now().strftime('%Y%m%d-%H%M%S')}-{uuid.uuid4().hex[:4].upper()}"
    sisa_alokasi = total_bayar_kolektif
    target_indices = [r - DATA_START_ROW for r in selected_rows if 0 <= (r - DATA_START_ROW) < len(raw_rows)]

    for pos, idx in enumerate(target_indices):
        row = raw_rows[idx]
        jenis = str(row[2] or "").strip().upper()
        if jenis != "PENJUALAN":
            continue

        kredit = round(_parse_num(row[5]), 2)
        try:
            detail = json.loads(str(row[15] or "{}"))
        except Exception:
            detail = {}

        _, _, _, jml_tagihan = _compute_sales_metrics(jenis, detail, kredit)

        if pos == len(target_indices) - 1:
            alokasi_row = round(max(0.0, sisa_alokasi), 2)
        else:
            alokasi_row = round(min(jml_tagihan, max(0.0, sisa_alokasi)), 2)
            sisa_alokasi = round(sisa_alokasi - alokasi_row, 2)

        detail["lunas"] = True
        detail["kolektif_id"] = kolektif_id
        detail["kolektif_total_bayar"] = total_bayar_kolektif
        detail["tanggal_pembayaran"] = tgl_bayar
        detail["metode_pembayaran"] = metode_bayar
        detail["jumlah_pembayaran"] = alokasi_row
        detail["catatan_pembayaran"] = catatan_bayar
        if bukti_name:
            detail["bukti_pembayaran_name"] = bukti_name

        row[10] = "LUNAS"
        row[11] = alokasi_row
        row[12] = f"{tgl_bayar} | {metode_bayar} | [Kolektif] {catatan_bayar}"
        if bukti_url:
            row[14] = bukti_url
        row[15] = json.dumps(detail, ensure_ascii=False)
        raw_rows[idx] = row

    return _rebuild_and_sync_sheet(
        sheets_service=sheets_service,
        spreadsheet_id=ss_id,
        spreadsheet_title=ss_title,
        spreadsheet_url=ss_url,
        tab_name=tab_name,
        month=month,
        year=year,
        saldo_awal=saldo_awal,
        raw_rows=raw_rows,
    )