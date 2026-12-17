import io
import re
from datetime import datetime, date
import pdfplumber
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BANK_SIGNATURES = [
    ("BCA", ["GRUP BCA", "REKENING TAHAPAN", "KLIKBCA", "MYBCA", "BANK CENTRAL ASIA", "BCA BERHAK"]),
    ("BRI", ["LAPORAN TRANSAKSI FINANSIAL", "BRIMO", "BRITAMA", "BANK RAKYAT INDONESIA", "QLOLA"]),
    ("MANDIRI", ["PT BANK MANDIRI", "MANDIRI CALL 14000", "MENARA MANDIRI", "PLAZA MANDIRI", "BANK MANDIRI", "LIVIN", "KOPRA", "MANDIRI ONLINE"]),
    ("BNI", ["BANK NEGARA INDONESIA", "BNI MOBILE", "BNI DIRECT", "WONDERS"]),
    ("BSI", ["BANK SYARIAH INDONESIA", "BYOND", "BSI NET"]),
    ("CIMB", ["CIMB NIAGA", "OCTO MOBILE", "OCTO CLICKS"]),
    ("PERMATA", ["BANK PERMATA", "PERMATAMOBILE", "PERMATANET"]),
    ("JAGO", ["BANK JAGO", "JAGO SYARIAH"]),
    ("SEABANK", ["SEABANK INDONESIA", "PT BANK SEABANK"]),
    ("OCBC", ["BANK OCBC", "OCBC NISP", "ONE MOBILE"]),
    ("DANAMON", ["BANK DANAMON", "D-BANK PRO"]),
    ("BTPN", ["BANK BTPN", "JENIUS", "SMBC INDONESIA"]),
    ("BTN", ["BANK TABUNGAN NEGARA", "BTN MOBILE"]),
    ("MAYBANK", ["MAYBANK INDONESIA", "M2U ID"]),
    ("MEGA", ["BANK MEGA", "M-SMILE"]),
    ("PANIN", ["BANK PANIN", "MOBILE PANIN"]),
    ("SINARMAS", ["BANK SINARMAS", "SIMOBI"]),
]

MONTH_NAMES = {
    "JAN": "01", "JANUARI": "01", "JANUARY": "01",
    "FEB": "02", "FEBRUARI": "02", "FEBRUARY": "02",
    "MAR": "03", "MARET": "03", "MARCH": "03",
    "APR": "04", "APRIL": "04",
    "MEI": "05", "MAY": "05",
    "JUN": "06", "JUNI": "06", "JUNE": "06",
    "JUL": "07", "JULI": "07", "JULY": "07",
    "AGU": "08", "AGUSTUS": "08", "AUG": "08", "AUGUST": "08",
    "SEP": "09", "SEPTEMBER": "09",
    "OKT": "10", "OKTOBER": "10", "OCT": "10", "OCTOBER": "10",
    "NOV": "11", "NOVEMBER": "11",
    "DES": "12", "DESEMBER": "12", "DEC": "12", "DECEMBER": "12",
}

CURRENCY_TOKEN_RE = re.compile(
    r"^(?:\(\s*)?[+\-]?\d[\d.,]*[.,]\d{2}[+\-]?(?:\s*\))?$"
)
CURRENCY_FIND_RE = re.compile(
    r"(?:\(\s*\d[\d.,]*[.,]\d{2}\s*\)|[+\-]?\s*\d[\d.,]*[.,]\d{2}\s*[+\-]?)"
)
MANDIRI_DATE_RE = re.compile(
    r"\b(\d{1,2}\s+[A-Za-z]{3,9}\s+\d{4}|\d{2}/\d{2}/\d{4})\b"
)


def normalize_upper(text: str) -> str:
    return (text or "").replace("\u0131", "i").replace("ı", "i").upper()


def cluster_words_by_y(words: list[dict], y_tol: float = 2.8) -> list[list[dict]]:
    """Kelompokkan kata ke baris visual berdasarkan koordinat top tanpa efek drift."""
    if not words:
        return []
    sorted_w = sorted(words, key=lambda w: (w["top"], w["x0"]))
    rows = [[sorted_w[0]]]
    anchor_top = sorted_w[0]["top"]
    for w in sorted_w[1:]:
        if abs(w["top"] - anchor_top) <= y_tol:
            rows[-1].append(w)
        else:
            rows.append([w])
            anchor_top = w["top"]
    for r in rows:
        r.sort(key=lambda w: w["x0"])
    return rows


def detect_bank_code(full_text_upper: str) -> str:
    text_u = normalize_upper(full_text_upper)
    head_u = text_u[:700]
    tail_u = text_u[-600:]
    frame_u = f"{head_u}\n{tail_u}"

    # 1. Cek signature khusus Mandiri di header/footer dulu (aman dari "Ke BCA" di keterangan)
    if any(kw in frame_u for kw in [
        "PT BANK MANDIRI", "MANDIRI CALL 14000", "MENARA MANDIRI",
        "PLAZA MANDIRI", "SYARAT DAN KETENTUAN LIVIN", "TABUNGAN BISNIS IDR",
    ]):
        return "MANDIRI"

    # 2. Cek signature khusus BCA (termasuk Rekening Giro) di header/footer
    if any(kw in frame_u for kw in [
        "GRUP BCA", "REKENING TAHAPAN", "KLIKBCA", "MYBCA",
        "BANK CENTRAL ASIA", "BCA BERHAK", "LAPORAN MUTASI REKENING",
    ]):
        return "BCA"
    if "REKENING GIRO" in head_u and "CBG" in text_u and "MUTASI" in text_u and re.search(r"\bBCA\b", head_u):
        return "BCA"

    # 3. Cek bank lain berdasarkan header/footer lalu seluruh teks
    for scope in (frame_u, text_u):
        for code, keywords in BANK_SIGNATURES:
            if any(kw in scope for kw in keywords):
                return code

    bpd_match = re.search(
        r"\b(BANK\s+(?:DKI|BJB|JATENG|JATIM|SUMUT|NAGARI|RIAU|SUMSEL|KALTIM|SULSELBAR|BALI|NTB|NTT|PAPUA))\b",
        text_u,
    )
    if bpd_match:
        return bpd_match.group(1)
    return "UNIVERSAL"


def parse_id_amount(raw_str: str) -> float:
    """Normalisasi semua format nominal unsigned: 1.500.000,00 | 1,500,000.00 | 1.816.501.00"""
    if not raw_str:
        return 0.0
    cleaned = re.sub(r"[^0-9.,]", "", str(raw_str).strip())
    if not cleaned:
        return 0.0
    if len(cleaned) >= 4 and cleaned[-3] in [".", ","]:
        dec_part = cleaned[-2:]
        int_part = re.sub(r"[.,]", "", cleaned[:-3])
        return float(f"{int_part or '0'}.{dec_part}")
    return float(re.sub(r"[.,]", "", cleaned))


def parse_signed_amount(raw_str: str) -> float:
    """Normalisasi nominal bertanda: -441,234,233.19 | 164.013.157,76- | +9.236.125,00 | (500.000,00) | 100.00 DB"""
    if not raw_str:
        return 0.0
    s = str(raw_str).strip()
    if not re.search(r"\d", s):
        return 0.0
    u = s.upper()
    is_neg = (
        s.startswith("-")
        or s.endswith("-")
        or (s.startswith("(") and s.endswith(")"))
        or bool(re.search(r"\b(DB|DEBIT|DEBET)\b", u))
        or bool(re.search(r"-\s*\d", s))
        or bool(re.search(r"\d\s*-\s*$", s))
    )
    val = parse_id_amount(s)
    return -val if (is_neg and val > 0) else val


def normalize_date_str(raw_date: str, default_year: int) -> str | None:
    """Konversi berbagai format tanggal bank Indonesia ke ISO YYYY-MM-DD."""
    s = raw_date.strip().upper()
    m = re.search(r"\b(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{4})\b", s)
    if m:
        dd, mm, yyyy = m.groups()
        return f"{yyyy}-{mm.zfill(2)}-{dd.zfill(2)}"

    m = re.search(r"\b(\d{4})[/\-](\d{1,2})[/\-](\d{1,2})\b", s)
    if m:
        yyyy, mm, dd = m.groups()
        return f"{yyyy}-{mm.zfill(2)}-{dd.zfill(2)}"

    m = re.search(r"\b(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2})\b", s)
    if m:
        dd, mm, yy = m.groups()
        return f"20{yy}-{mm.zfill(2)}-{dd.zfill(2)}"

    m = re.search(r"\b(\d{1,2})[\s\-/]([A-Z]{3,9})[\s\-/](\d{2,4})\b", s)
    if m and m.group(2) in MONTH_NAMES:
        dd, mon_str, yr = m.groups()
        yyyy = yr if len(yr) == 4 else f"20{yr}"
        return f"{yyyy}-{MONTH_NAMES[mon_str]}-{dd.zfill(2)}"

    m = re.match(r"^(\d{2})/(\d{2})$", s)
    if m:
        dd, mm = m.groups()
        return f"{default_year}-{mm}-{dd}"

    return None


def to_excel_date(iso_str: str):
    """Konversi YYYY-MM-DD ke objek datetime.date agar format dd/mm di Excel aktif."""
    try:
        parts = [int(p) for p in str(iso_str).split("-")]
        if len(parts) == 3:
            return date(parts[0], parts[1], parts[2])
    except Exception:
        pass
    return iso_str


def format_remark_and_note(ket_lines: list[str], masuk: float, keluar: float) -> tuple[str, str]:
    raw = [ln.strip() for ln in ket_lines if ln and ln.strip()]
    if not raw:
        return "-", ""

    first = raw[0].upper()
    is_db = keluar > 0 and masuk == 0

    # 1. Pola khusus BCA
    if first.startswith("BIAYA ADM"):
        return "BIAYA ADMIN", ""
    if first == "BUNGA":
        return "BUNGA", ""
    if first.startswith("PAJAK BUNGA"):
        return "PAJAK BUNGA", ""
    if first.startswith("DB OTOMATIS"):
        joined = " ".join(raw[1:]).upper()
        if "ADMIN FEE" in joined:
            return "DB OTOMATIS AUTO DEBIT", "ADMIN FEE"
        if "PROVKOM" in joined:
            return "DB OTOMATIS AUTO DEBIT", "PROVKOM"
        return "DB OTOMATIS AUTO DEBIT", ""
    if first.startswith("SETORAN TUNAI"):
        depositor = " ".join(ln for ln in raw[1:] if not re.match(r"^\d+$", ln))
        return "SETORAN TUNAI", depositor

    if first.startswith("SWITCHING"):
        prefix = "SWITCHING KE" if is_db else "SWITCHING"
        names = [
            ln for ln in raw[1:]
            if not re.match(r"^(DR|CR)\s*\d+$", ln, re.I)
            and not ln.startswith("/")
        ]
        return f"{prefix} {' '.join(names).strip()}".strip(), ""

    if first.startswith("BI-FAST"):
        prefix = "BI-FAST KE" if is_db else "BI-FAST"
        filtered = [
            ln for ln in raw[1:]
            if not re.match(r"^BIF TRANSFER\s+(DR|KE)$", ln, re.I)
            and not re.match(r"^\d{3}$", ln)
            and not re.match(r"^TANGGAL\s*:", ln, re.I)
        ]
        joined_u = " ".join(filtered).upper()
        if "DOMPET ANAK BANGSA" in joined_u:
            return f"{prefix} GOPAY DOMPET ANAK BANGSA", ""
        if "AIRPAY INTERNATION" in joined_u:
            return f"{prefix} SHOPEEPAY", ""
        if len(filtered) >= 2:
            counterparty = filtered[-1]
            note = " ".join(filtered[:-1]).strip()
            if note and len(note) > 2:
                note = note[0].upper() + note[1:]
            return f"{prefix} {counterparty}".strip(), note
        elif len(filtered) == 1:
            return f"{prefix} {filtered[0]}".strip(), ""
        return prefix, ""

    if first.startswith("TRSF E-BANKING"):
        prefix = "TRANSFER E-BANKING KE" if is_db else "TRANSFER E-BANKING"
        filtered = []
        for ln in raw[1:]:
            if re.match(r"^\d{4}/[A-Z0-9]+/[A-Z0-9]+$", ln, re.I):
                continue
            if re.match(r"^[\d.,]+\.\d{2}$", ln):
                continue
            if re.match(r"^TANGGAL\s*:", ln, re.I):
                continue
            if re.match(
                r"^(RW\s*\d+|RT\s*\d+|V\s+NO\s+\d+A|JL\s+KEBON|TAMAN\s+SARI|MAPHAR|JAKARTA\s+\d+|INDONESIA)$",
                ln,
                re.I,
            ):
                continue
            filtered.append(ln)

        joined_u = " ".join(filtered).upper()
        if "AIRPAY INTERNATION" in joined_u:
            return f"{prefix} SHOPEEPAY", ""
        if "DOMPET ANAK BANGSA" in joined_u:
            return f"{prefix} GOPAY DOMPET ANAK BANGSA", ""
        if len(filtered) >= 2:
            counterparty = filtered[-1]
            note = " ".join(filtered[:-1]).strip()
            if note and len(note) > 2:
                note = note[0].upper() + note[1:]
            return f"{prefix} {counterparty}".strip(), note
        elif len(filtered) == 1:
            return f"{prefix} {filtered[0]}".strip(), ""
        return prefix, ""

    # 2. Pola bank umum (BRI, Mandiri, BNI, dll.)
    single_line = re.sub(r"\s+", " ", " ".join(raw)).strip()
    return single_line, ""


def auto_categorize(desc: str, masuk: float, keluar: float) -> tuple[str, str]:
    upper = desc.upper()
    lines = [ln.strip() for ln in desc.split("\n") if ln.strip()]
    counterparty = lines[-1] if lines else "-"

    if " - " in desc and ("BI-FAST" in upper or "TRANSFER" in upper):
        parts = [p.strip() for p in desc.split(" - ") if p.strip()]
        if len(parts) >= 2:
            counterparty = parts[-1]

    if any(k in upper for k in ["BIAYA ADM", "ADMIN FEE", "MONTHLY FEE", "BIF BIAYA", "BIAYA TRANSFER", "BIAYA TRANSAKSI", "MATERAI", "BIAYA SALDO MINIMUM", "BIAYA PENGGANTIAN", "PROVKOM"]):
        return "Biaya Administrasi Bank", "Bank"
    if any(k in upper for k in ["BUNGA", "JASA GIRO", "BAGI HASIL", "INTEREST"]):
        return "Pendapatan Bunga / Bagi Hasil", "Bank"
    if any(k in upper for k in ["PAJAK BUNGA", "PAJAK REKENING", "PPH BUNGA", "TAX"]):
        return "Pajak Bunga Bank (PPh Final)", "Negara / Bank"
    if "SETORAN VIA CDM" in upper or "SETOR TUNAI" in upper or "SETORAN TUNAI" in upper or "CASH DEPOSIT" in upper:
        return "Setoran Tunai", counterparty
    if any(k in upper for k in ["TARIKAN ATM", "PENARIKAN TUNAI", "CASH WITHDRAWAL"]):
        return "Tarik Tunai ATM", "Kas Tunai"
    if any(k in upper for k in ["QR ", "QRC", "QRIS", "PRCH ", "EDC", "DEBIT CARD", "MERCHANT PAYMT"]):
        return "Pembayaran QRIS / EDC", counterparty
    if any(k in upper for k in ["FTFVA", "BRIVA", "VIRTUAL ACCOUNT", "VA ", "PEMBAYARAN", "PENDEBITAN TAGIHAN"]):
        return "Pembayaran Virtual Account / Tagihan", counterparty
    if any(k in upper for k in ["SALARY", "GAJIH", "GAJI", "PAYROLL", "UPAH"]):
        return "Beban Gaji / Payroll", counterparty
    if masuk > 0:
        return "Penerimaan Transfer / Usaha", counterparty
    return "Pengeluaran Transfer / Operasional", counterparty


def extract_generic_metadata(first_text: str, bank_label: str) -> dict:
    meta = {
        "bank": bank_label,
        "no_rekening": "-",
        "nama_pemilik": "-",
        "periode": "-",
        "mata_uang": "IDR",
        "saldo_awal": 0.0,
        "saldo_akhir_pdf": 0.0,
        "_has_saldo_akhir_pdf": False,
    }
    rek_m = re.search(
        r"(?:NO\.?[ \t]*REKENING|ACCOUNT[ \t]*NO\.?|NOMOR[ \t]*REKENING(?:[ \t]*/[ \t]*ACCOUNT[ \t]*NUMBER)?)[ \t]*[:\-]?[ \t]*([\d \t]{10,22})",
        first_text,
        re.IGNORECASE,
    )
    if rek_m:
        digits = re.sub(r"\s+", "", rek_m.group(1))
        if len(digits) >= 10:
            meta["no_rekening"] = digits

    per_m = re.search(
        r"(?:PERIODE(?:\s*/\s*PERIOD)?|PERIOD)[ \t]*[:\-]?[ \t]*([A-Z0-9 \t/\-\.]{6,35})",
        first_text,
        re.IGNORECASE,
    )
    if per_m:
        cand = per_m.group(1).splitlines()[0].strip()
        if cand and not cand.upper().startswith("/PERIOD"):
            meta["periode"] = cand

    name_m = re.search(
        r"(?:NAMA\s*PEMILIK|NAMA\s*NASABAH|NAMA\s*/\s*NAME|ACCOUNT\s*NAME|KEPADA\s*YTH\.?(?:\s*/\s*TO)?)[ \t]*[:\-]?[ \t]*\n?[ \t]*([A-Z][A-Z \t.,']{2,45})",
        first_text,
        re.IGNORECASE,
    )
    if name_m:
        candidate = name_m.group(1).splitlines()[0].strip()
        candidate = re.split(r"\s+(?:PERIODE|PERIOD|CABANG|BRANCH)\b", candidate, flags=re.IGNORECASE)[0].strip()
        if candidate and not any(noise in candidate.upper() for noise in ["REKENING", "HALAMAN", "PERIODE", "TANGGAL"]):
            meta["nama_pemilik"] = candidate

    return meta


def _find_horizontal_cuts(page, y_min: float, y_max: float) -> list[float]:
    """Deteksi garis horizontal pemisah baris tabel di PDF."""
    min_width = page.width * 0.55
    ys = []
    for edge in (page.horizontal_edges or []):
        if (edge["x1"] - edge["x0"]) >= min_width and y_min <= edge["top"] <= y_max:
            ys.append(float(edge["top"]))
    if not ys:
        return []
    ys.sort()
    merged = [ys[0]]
    for y in ys[1:]:
        if y - merged[-1] > 4.0:
            merged.append(y)
        else:
            merged[-1] = (merged[-1] + y) / 2.0
    return merged


def _split_band_by_dates(
    band_words: list[dict],
    tgl_start: float,
    tgl_end: float,
    y_min: float,
    y_max: float,
) -> list[list[dict]]:
    """Pisahkan band jika ada >1 transaksi tanpa garis pemisah, pakai celah vertikal terbesar."""
    rows = cluster_words_by_y(band_words, y_tol=2.5)
    date_y_indices = []
    for i, r in enumerate(rows):
        tgl_line = " ".join(w["text"] for w in r if tgl_start <= w["x0"] < tgl_end)
        if MANDIRI_DATE_RE.search(tgl_line):
            date_y_indices.append(i)

    if len(date_y_indices) <= 1:
        return [band_words] if date_y_indices else []

    cuts = [y_min]
    for idx in range(len(date_y_indices) - 1):
        i_a = date_y_indices[idx]
        i_b = date_y_indices[idx + 1]
        if i_b <= i_a + 1:
            bot_a = max(w["bottom"] for w in rows[i_a])
            top_b = min(w["top"] for w in rows[i_b])
            cuts.append((bot_a + top_b) / 2.0)
        else:
            best_gap = -999.0
            best_y = (rows[i_a][0]["top"] + rows[i_b][0]["top"]) / 2.0
            for j in range(i_a, i_b):
                bot_curr = max(w["bottom"] for w in rows[j])
                top_next = min(w["top"] for w in rows[j + 1])
                gap = top_next - bot_curr
                if gap > best_gap:
                    best_gap = gap
                    best_y = (bot_curr + top_next) / 2.0
            cuts.append(best_y)
    cuts.append(y_max)

    sub_bands = []
    for c_idx in range(len(cuts) - 1):
        part = [
            w for w in band_words
            if cuts[c_idx] <= (w["top"] + w["bottom"]) / 2.0 < cuts[c_idx + 1]
        ]
        if part:
            sub_bands.append(part)
    return sub_bands


def parse_mandiri_pdf(pdf_bytes: bytes) -> dict:
    """
    Parser khusus e-Statement Bank Mandiri Livin' / Tabungan Bisnis (bilingual header,
    1 kolom Nominal bertanda +/- di depan atau belakang, dan checkpoint Saldo per baris).
    """
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        first_page = pdf.pages[0]
        first_text = first_page.extract_text() or ""
        meta = extract_generic_metadata(first_text, "Bank Mandiri")

        # 1. Ekstrak metadata bilingual berbasis baris visual pada halaman 1
        p1_rows = cluster_words_by_y(
            first_page.extract_words(keep_blank_chars=False, y_tolerance=2.5),
            y_tol=3.0,
        )
        for rw in p1_rows:
            line = " ".join(w["text"] for w in rw)
            line_u = normalize_upper(line)

            if ("NAMA" in line_u and "NAME" in line_u) or re.match(r"^NAMA\s*:", line_u):
                left_side = re.split(r"\b(?:PERIODE|PERIOD)\b", line, flags=re.IGNORECASE)[0]
                cleaned_name = re.sub(
                    r"^.*?NAMA(?:\s*/\s*NAME)?\s*[:\-]?\s*", "", left_side, flags=re.IGNORECASE
                ).strip(" :|-")
                if cleaned_name:
                    meta["nama_pemilik"] = cleaned_name

            if "PERIODE" in line_u or "PERIOD" in line_u:
                pm = re.search(
                    r"(\d{1,2}\s+[A-Za-z]{3,9}\s+\d{4}\s*-\s*\d{1,2}\s+[A-Za-z]{3,9}\s+\d{4})",
                    line,
                )
                if pm:
                    meta["periode"] = re.sub(r"\s*-\s*", " - ", pm.group(1).strip())

            if "NOMOR REKENING" in line_u or "ACCOUNT NUMBER" in line_u:
                rm = re.search(r"\b(\d{10,20})\b", line)
                if rm:
                    meta["no_rekening"] = rm.group(1)

            if "SALDO AWAL" in line_u or "INITIAL BALANCE" in line_u or "OPENING BALANCE" in line_u:
                cm = CURRENCY_FIND_RE.search(line)
                if cm:
                    meta["saldo_awal"] = parse_signed_amount(cm.group(0))

            if "SALDO AKHIR" in line_u or "CLOSING BALANCE" in line_u or "ENDING BALANCE" in line_u:
                cm = CURRENCY_FIND_RE.search(line)
                if cm:
                    meta["saldo_akhir_pdf"] = parse_signed_amount(cm.group(0))
                    meta["_has_saldo_akhir_pdf"] = True

        # Fallback regex metadata jika baris terpisah aneh
        if meta["periode"] == "-":
            pm = re.search(
                r"(\d{1,2}\s+[A-Za-z]{3,9}\s+\d{4}\s*-\s*\d{1,2}\s+[A-Za-z]{3,9}\s+\d{4})",
                first_text,
            )
            if pm:
                meta["periode"] = re.sub(r"\s*-\s*", " - ", pm.group(1).strip())

        if not meta["_has_saldo_akhir_pdf"]:
            sak_m = re.search(
                r"(?:SALDO\s*AKHIR|CLOSING\s*BALANCE|ENDING\s*BALANCE)[^\d+\-(]{0,15}((?:\(\s*)?[+\-]?\s*\d[\d.,]*[.,]\d{2}\s*[+\-]?(?:\s*\))?)",
                first_text,
                re.IGNORECASE,
            )
            if sak_m:
                meta["saldo_akhir_pdf"] = parse_signed_amount(sak_m.group(1))
                meta["_has_saldo_akhir_pdf"] = True

        year_m = re.search(r"\b(20\d{2})\b", meta["periode"] if meta["periode"] != "-" else first_text)
        default_year = int(year_m.group(1)) if year_m else datetime.now().year

        transactions = []

        # 2. Loop setiap halaman transaksi
        for page in pdf.pages:
            words = page.extract_words(keep_blank_chars=False, y_tolerance=2.5)
            if not words:
                continue

            rows = cluster_words_by_y(words, y_tol=2.5)
            y_header = 0.0
            y_footer = page.height
            col_x = {}

            for rw in rows:
                line_u = normalize_upper(" ".join(w["text"] for w in rw))
                row_top = min(w["top"] for w in rw)

                # Tangkap kedua baris header bilingual Mandiri ("No Tanggal Keterangan..." & "No Date Remarks...")
                is_hdr = (
                    row_top < 380
                    and ("TANGGAL" in line_u or "DATE" in line_u)
                    and ("KETERANGAN" in line_u or "REMARKS" in line_u or "REMARK" in line_u)
                    and any(k in line_u for k in ["NOMINAL", "AMOUNT", "SALDO", "BALANCE"])
                )
                if is_hdr:
                    y_header = max(y_header, max(w["bottom"] for w in rw) + 1.0)
                    for w in rw:
                        wt = normalize_upper(w["text"])
                        if wt == "NO" and "no" not in col_x:
                            col_x["no"] = (w["x0"], w["x1"])
                        elif wt in ("TANGGAL", "DATE") and "tgl" not in col_x:
                            col_x["tgl"] = (w["x0"], w["x1"])
                        elif wt in ("KETERANGAN", "REMARKS", "REMARK") and "ket" not in col_x:
                            col_x["ket"] = (w["x0"], w["x1"])
                        elif wt in ("NOMINAL", "AMOUNT") and "nom" not in col_x:
                            col_x["nom"] = (w["x0"], w["x1"])
                        elif wt in ("SALDO", "BALANCE") and "sal" not in col_x:
                            col_x["sal"] = (w["x0"], w["x1"])
                    continue

                if y_header > 0 and any(k in line_u for k in [
                    "PT BANK MANDIRI", "MANDIRI CALL", "BATAS AKHIR TRANSAKSI", "DISCLAIMER",
                ]):
                    y_footer = min(y_footer, row_top - 1.0)

            if y_header == 0.0:
                continue

            # Hitung batas kolom dinamis
            if "no" in col_x and "tgl" in col_x:
                tgl_start = (col_x["no"][1] + col_x["tgl"][0]) / 2.0
            elif "tgl" in col_x:
                tgl_start = col_x["tgl"][0] - 10.0
            else:
                tgl_start = 48.0

            tgl_end = (col_x["ket"][0] - 8.0) if "ket" in col_x else 145.0
            nom_start = (col_x["nom"][0] - 42.0) if "nom" in col_x else 375.0
            if "nom" in col_x and "sal" in col_x:
                sal_split = (col_x["nom"][1] + col_x["sal"][1]) / 2.0
            else:
                sal_split = 475.0

            body_words = [
                w for w in words
                if y_header <= (w["top"] + w["bottom"]) / 2.0 < y_footer
            ]
            if not body_words:
                continue

            # Potong baris memakai garis horizontal PDF terlebih dahulu
            h_cuts = _find_horizontal_cuts(page, y_header - 3.0, y_footer + 3.0)
            raw_bands = []
            if len(h_cuts) >= 3:
                for i in range(len(h_cuts) - 1):
                    bw = [
                        w for w in body_words
                        if h_cuts[i] <= (w["top"] + w["bottom"]) / 2.0 < h_cuts[i + 1]
                    ]
                    if bw:
                        raw_bands.append((bw, h_cuts[i], h_cuts[i + 1]))
            else:
                raw_bands.append((body_words, y_header, y_footer))

            # Pastikan setiap band berisi tepat 1 transaksi
            tx_bands = []
            for bw, y_lo, y_hi in raw_bands:
                tx_bands.extend(_split_band_by_dates(bw, tgl_start, tgl_end, y_lo, y_hi))

            for tx_words in tx_bands:
                tgl_words = sorted(
                    [w for w in tx_words if tgl_start <= w["x0"] < tgl_end],
                    key=lambda w: (w["top"], w["x0"]),
                )
                tgl_joined = " ".join(w["text"] for w in tgl_words)
                dm = MANDIRI_DATE_RE.search(tgl_joined)
                if not dm:
                    continue
                tgl_iso = normalize_date_str(dm.group(1), default_year)
                if not tgl_iso:
                    continue

                nom_tokens = []
                sal_tokens = []
                ket_words = []
                used_ids = set()

                for w in sorted(tx_words, key=lambda item: (item["top"], item["x0"])):
                    txt = w["text"].strip()
                    if not txt:
                        continue
                    # Kolom No dan kolom Tanggal tidak ikut masuk remark
                    if w["x0"] < tgl_end:
                        continue
                    # Cek kolom Saldo & Nominal berdasarkan x1 (aman untuk angka right-aligned)
                    if w["x0"] >= nom_start and (
                        CURRENCY_TOKEN_RE.match(txt)
                        or txt in ("+", "-", "DB", "CR")
                    ):
                        if w["x1"] >= sal_split:
                            sal_tokens.append(txt)
                        else:
                            nom_tokens.append(txt)
                        used_ids.add(id(w))
                    elif id(w) not in used_ids:
                        ket_words.append(w)

                # Pengaman jika kedua angka nominal + saldo sempat masuk ke nom_tokens
                nom_currency_list = [t for t in nom_tokens if CURRENCY_TOKEN_RE.match(t)]
                sal_currency_list = [t for t in sal_tokens if CURRENCY_TOKEN_RE.match(t)]
                if not sal_currency_list and len(nom_currency_list) >= 2:
                    last_tok = nom_tokens.pop()
                    sal_tokens.append(last_tok)
                    nom_str = "".join(nom_tokens)
                    sal_str = "".join(sal_tokens)
                else:
                    nom_str = "".join(nom_tokens)
                    sal_str = "".join(sal_tokens)

                nom_has_sign = bool(re.search(r"[+\-()]|\b(DB|CR|DEBIT|CREDIT|DEBET|KREDIT)\b", nom_str.upper()))
                nom_val = parse_signed_amount(nom_str) if nom_str else 0.0
                saldo_cp = parse_signed_amount(sal_str) if sal_str else None

                ket_lines = []
                for kr in cluster_words_by_y(ket_words, y_tol=2.5):
                    ln_txt = " ".join(w["text"] for w in kr).strip()
                    ln_txt = re.sub(r"\b\d{2}:\d{2}:\d{2}\s*WIB\b", "", ln_txt, flags=re.I).strip()
                    if ln_txt:
                        ket_lines.append(ln_txt)

                transactions.append({
                    "tanggal": tgl_iso,
                    "keterangan_lines": ket_lines,
                    "masuk": nom_val if nom_val > 0 else 0.0,
                    "keluar": abs(nom_val) if nom_val < 0 else 0.0,
                    "saldo_cp": saldo_cp,
                    "ambiguous_sign": (not nom_has_sign) or (nom_val == 0.0 and saldo_cp is not None),
                })

        # 3. Verifikasi dan koreksi memakai checkpoint Saldo (IDR) di setiap baris Mandiri
        prev_bal = meta["saldo_awal"]
        for tx in transactions:
            cp = tx.get("saldo_cp")
            if cp is not None:
                delta = round(cp - prev_bal, 2)
                if tx["masuk"] == 0.0 and tx["keluar"] == 0.0 and abs(delta) >= 0.01:
                    if delta > 0:
                        tx["masuk"] = delta
                    else:
                        tx["keluar"] = abs(delta)
                elif tx.get("ambiguous_sign"):
                    amt = tx["masuk"] or tx["keluar"]
                    if abs(round(prev_bal - amt, 2) - cp) < 1.0:
                        tx["keluar"] = amt
                        tx["masuk"] = 0.0
                    elif abs(round(prev_bal + amt, 2) - cp) < 1.0:
                        tx["masuk"] = amt
                        tx["keluar"] = 0.0
                prev_bal = cp

    return finalize_rows(meta, transactions)


def parse_bca_pdf(pdf_bytes: bytes) -> dict:
    """
    Parser BCA Tahapan & BCA Rekening Giro (mendukung saldo minus/kredit lokal,
    label DB terpisah baris, format angka titik/koma campur, dan baris tanpa saldo berjalan).
    """
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        first_text = pdf.pages[0].extract_text() or ""
        meta = extract_generic_metadata(first_text, "Bank Central Asia (BCA)")
        year = datetime.now().year

        per_m = re.search(r"PERIODE\s*:?\s*([A-Z]+)\s+(\d{4})", first_text, re.IGNORECASE)
        if per_m:
            meta["periode"] = f"{per_m.group(1).upper()} {per_m.group(2)}"
            year = int(per_m.group(2))

        lines_p1 = first_text.splitlines()
        for idx, line in enumerate(lines_p1):
            compact_l = re.sub(r"\s+", "", line).upper()
            if ("KCP" in compact_l or "KCU" in compact_l) and idx + 1 < len(lines_p1):
                cand = lines_p1[idx + 1].strip()
                if cand:
                    meta["nama_pemilik"] = cand
                break

        transactions = []
        current_tx = None

        for page in pdf.pages:
            words = page.extract_words(keep_blank_chars=False, y_tolerance=2.5)
            rows = cluster_words_by_y(words, y_tol=2.8)

            in_table = False
            in_summary = False
            tgl_end = 85.0
            ket_end = 310.0
            sal_split = 505.0

            for row_words in rows:
                line_text = " ".join(w["text"] for w in row_words)
                compact = re.sub(r"\s+", "", line_text).upper()

                # Header tabel: TANGGAL KETERANGAN (CBG) MUTASI SALDO
                if "TANGGAL" in compact and "KETERANGAN" in compact and "SALDO" in compact:
                    in_table = True
                    in_summary = False
                    for w in row_words:
                        wt = w["text"].upper()
                        if wt == "KETERANGAN":
                            tgl_end = min(tgl_end, w["x0"] - 8.0) if w["x0"] > 80 else 85.0
                        elif wt == "CBG":
                            ket_end = min(315.0, w["x0"] - 5.0)
                    continue

                if not in_table:
                    continue

                if "BERSAMBUNGKEHALAMAN" in compact:
                    break

                # Blok ringkasan akhir rekening koran (pakai continue, BUKAN break, agar SALDO AKHIR ikut terbaca!)
                if compact.startswith(("SALDOAWAL:", "MUTASICR:", "MUTASIDB:", "SALDOAKHIR:")):
                    in_summary = True
                    if compact.startswith("SALDOAWAL:"):
                        cm = CURRENCY_FIND_RE.search(line_text)
                        if cm:
                            meta["saldo_awal"] = parse_signed_amount(cm.group(0))
                    elif compact.startswith("SALDOAKHIR:"):
                        cm = CURRENCY_FIND_RE.search(line_text)
                        if cm:
                            meta["saldo_akhir_pdf"] = parse_signed_amount(cm.group(0))
                            meta["_has_saldo_akhir_pdf"] = True
                    continue

                if in_summary:
                    continue

                tgl_parts = []
                ket_parts = []
                mut_parts = []
                sal_parts = []

                for w in row_words:
                    txt = w["text"].strip()
                    if not txt:
                        continue
                    if w["x0"] < tgl_end:
                        tgl_parts.append(txt)
                    elif w["x0"] < ket_end:
                        ket_parts.append(txt)
                    elif w["x1"] >= sal_split:
                        sal_parts.append(txt)
                    else:
                        # Pisahkan CBG (integer pendek tanpa desimal di kiri kolom mutasi)
                        if w["x1"] < 350.0 and re.match(r"^\d{3,5}$", txt):
                            continue
                        # Jika tanda "-" nempel tepat sebelum kolom saldo, masukkan ke saldo
                        if txt in ("-", "+") and w["x0"] >= 460.0:
                            if any(rw["x1"] >= sal_split for rw in row_words):
                                sal_parts.insert(0, txt)
                                continue
                        mut_parts.append(txt)

                col_tgl = " ".join(tgl_parts).strip()
                col_ket = " ".join(ket_parts).strip()
                col_sal = "".join(sal_parts).strip()

                if re.match(r"^\d{2}/\d{2}$", col_tgl):
                    if "SALDO AWAL" in col_ket.upper():
                        if col_sal:
                            meta["saldo_awal"] = parse_signed_amount(col_sal)
                        continue
                    if current_tx:
                        transactions.append(current_tx)

                    tgl_iso = normalize_date_str(col_tgl, year)
                    current_tx = {
                        "tanggal": tgl_iso,
                        "keterangan_lines": [col_ket] if col_ket else [],
                        "mutasi_tokens": list(mut_parts),
                        "saldo_cp": parse_signed_amount(col_sal) if col_sal else None,
                    }
                elif current_tx:
                    if col_ket:
                        current_tx["keterangan_lines"].append(col_ket)
                    if mut_parts:
                        current_tx["mutasi_tokens"].extend(mut_parts)
                    if col_sal and current_tx["saldo_cp"] is None:
                        current_tx["saldo_cp"] = parse_signed_amount(col_sal)

        if current_tx:
            transactions.append(current_tx)

        # Resolusi nominal + arah DB/CR setelah semua baris lanjutan transaksi terkumpul
        prev_bal = meta["saldo_awal"]
        parsed_txs = []
        for tx in transactions:
            mut_str = " ".join(tx["mutasi_tokens"]).strip()
            mut_u = mut_str.upper()

            cm = CURRENCY_FIND_RE.search(mut_str)
            amt = abs(parse_signed_amount(cm.group(0))) if cm else parse_id_amount(mut_str)

            has_db = bool(re.search(r"\b(DB|DEBIT|DEBET)\b", mut_u))
            has_cr = bool(re.search(r"\b(CR|CREDIT|KREDIT)\b", mut_u))
            cp = tx.get("saldo_cp")

            if has_db and not has_cr:
                masuk, keluar = 0.0, amt
            elif has_cr and not has_db:
                masuk, keluar = amt, 0.0
            elif amt > 0 and cp is not None:
                if abs(round(prev_bal - amt, 2) - cp) < 1.0:
                    masuk, keluar = 0.0, amt
                else:
                    masuk, keluar = amt, 0.0
            else:
                masuk, keluar = amt, 0.0

            if cp is not None:
                prev_bal = cp

            parsed_txs.append({
                "tanggal": tx["tanggal"],
                "keterangan_lines": tx["keterangan_lines"],
                "masuk": masuk,
                "keluar": keluar,
            })

    return finalize_rows(meta, parsed_txs)


def parse_bri_pdf(pdf_bytes: bytes) -> dict:
    watermark_tokens = re.compile(
        r"\b(BRI|RIBRI|BRIBRI|KBRI|BIBRI|BRIB|ARIBRI|KARL|BRL|RBR|ARI|IBR|BS|R|B)\b"
    )
    glued_noise = re.compile(r"^[A-Z]+(?=[\d,]+\.\d{2}$)")

    def clean_bri_text(txt: str) -> str:
        txt = watermark_tokens.sub(" ", txt)
        return re.sub(r"\s+", " ", txt).strip()

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        first_text = clean_bri_text(pdf.pages[0].extract_text() or "")
        meta = extract_generic_metadata(first_text, "Bank Rakyat Indonesia (BRI)")

        rek_m = re.search(r"\b(\d{15})\b", first_text)
        if rek_m:
            meta["no_rekening"] = rek_m.group(1)

        per_m = re.search(r"(\d{2}/\d{2}/\d{2})\s*-\s*(\d{2}/\d{2}/\d{2})", first_text)
        if per_m:
            meta["periode"] = f"{per_m.group(1)} s.d. {per_m.group(2)}"

        name_m = re.search(r"Kepada Yth\.?\s*/?\s*To\s*:?\s*([A-Z][A-Z\s.,']{3,45})", first_text)
        if name_m:
            meta["nama_pemilik"] = clean_bri_text(name_m.group(1))

        last_words = [
            w for w in pdf.pages[-1].extract_words(keep_blank_chars=False, y_tolerance=3)
            if w.get("upright", True)
        ]
        last_text = clean_bri_text(
            " ".join(w["text"] for w in sorted(last_words, key=lambda x: (round(x["top"] / 4), x["x0"])))
        )
        sum_m = re.search(
            r"([\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s+Terbilang",
            last_text,
        )
        if sum_m:
            meta["saldo_awal"] = parse_id_amount(sum_m.group(1))
            meta["saldo_akhir_pdf"] = parse_id_amount(sum_m.group(4))
            meta["_has_saldo_akhir_pdf"] = True

        transactions = []

        for page in pdf.pages:
            words = [
                w for w in page.extract_words(keep_blank_chars=False, y_tolerance=3)
                if w.get("upright", True)
            ]
            if not words:
                continue

            y_header = 0.0
            y_footer = page.height
            col_x = {"uraian": 105.0, "teller": 315.0, "debet": 365.0, "kredit": 445.0, "saldo": 515.0}

            rows_by_y = {}
            for w in words:
                y_key = round(w["top"] / 4) * 4
                rows_by_y.setdefault(y_key, []).append(w)

            for y_key in sorted(rows_by_y.keys()):
                rw = sorted(rows_by_y[y_key], key=lambda x: x["x0"])
                line_u = " ".join(w["text"].upper() for w in rw)

                if ("URAIAN" in line_u or "DESCRIPTION" in line_u) and ("DEBET" in line_u or "DEBIT" in line_u):
                    y_header = max(w["bottom"] for w in rw)
                    for w in rw:
                        wt = w["text"].upper()
                        if wt in ("URAIAN", "TRANSACTION") and w["x0"] > 80:
                            col_x["uraian"] = min(col_x["uraian"], w["x0"] - 5)
                        elif wt in ("TELLER", "USER"):
                            col_x["teller"] = w["x0"] - 8
                        elif wt in ("DEBET", "DEBIT"):
                            col_x["debet"] = w["x0"] - 18
                        elif wt in ("KREDIT", "CREDIT"):
                            col_x["kredit"] = w["x0"] - 18
                        elif wt in ("SALDO", "BALANCE"):
                            col_x["saldo"] = w["x0"] - 18

                if y_header > 0 and any(k in line_u for k in ["UNIT KERJA", "BUSINESS UNIT", "SALDO AWAL", "OPENING BALANCE"]):
                    y_footer = min(y_footer, min(w["top"] for w in rw) - 2)

            body_words = [w for w in words if y_header < w["top"] < y_footer]
            date_anchors = sorted(
                [
                    w for w in body_words
                    if w["x0"] < col_x["uraian"] and re.match(r"^\d{2}/\d{2}/\d{2}$", w["text"].strip())
                ],
                key=lambda x: x["top"],
            )

            if not date_anchors:
                continue

            for idx, d_word in enumerate(date_anchors):
                y_start = y_header if idx == 0 else (date_anchors[idx - 1]["top"] + d_word["top"]) / 2.0
                y_end = y_footer if idx == len(date_anchors) - 1 else (d_word["top"] + date_anchors[idx + 1]["top"]) / 2.0

                band_words = [w for w in body_words if y_start <= w["top"] < y_end]
                band_words.sort(key=lambda x: (round(x["top"] / 4), x["x0"]))

                tgl_parts, desc_parts, deb_parts, kred_parts = [], [], [], []
                for w in band_words:
                    x0 = w["x0"]
                    txt = glued_noise.sub("", w["text"].strip())
                    if not txt:
                        continue
                    if x0 < col_x["uraian"]:
                        tgl_parts.append(txt)
                    elif x0 < col_x["teller"]:
                        desc_parts.append(txt)
                    elif col_x["debet"] <= x0 < col_x["kredit"]:
                        deb_parts.append(txt)
                    elif col_x["kredit"] <= x0 < col_x["saldo"]:
                        kred_parts.append(txt)

                tgl_iso = normalize_date_str(d_word["text"].strip(), datetime.now().year)
                if not tgl_iso:
                    continue

                jam_m = re.search(r"\b(\d{2}:\d{2}:\d{2})\b", " ".join(tgl_parts))
                jam_str = f" [{jam_m.group(1)}]" if jam_m else ""

                desc_clean = clean_bri_text(" ".join(desc_parts))
                debet = parse_id_amount(" ".join(deb_parts))
                kredit = parse_id_amount(" ".join(kred_parts))

                if debet == 0.0 and kredit == 0.0 and not desc_clean:
                    continue

                transactions.append({
                    "tanggal": tgl_iso,
                    "keterangan_lines": [f"{desc_clean}{jam_str}".strip()],
                    "masuk": kredit,
                    "keluar": debet,
                })

    return finalize_rows(meta, transactions)


def parse_universal_bank_pdf(pdf_bytes: bytes, bank_code: str) -> dict:
    """
    Universal Adaptive Parser untuk BNI, BSI, CIMB, Permata, Jago, SeaBank,
    OCBC, Danamon, BTN, Jenius, dan seluruh BPD di Indonesia.
    """
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        first_text = pdf.pages[0].extract_text() or ""
        bank_label = f"Bank {bank_code}" if bank_code != "UNIVERSAL" else "Rekening Koran Bank"
        meta = extract_generic_metadata(first_text, bank_label)

        year_m = re.search(r"\b(20\d{2})\b", first_text)
        default_year = int(year_m.group(1)) if year_m else datetime.now().year

        sa_m = re.search(
            r"(?:SALDO\s*AWAL|INITIAL\s*BALANCE|OPENING\s*BALANCE|BEGINNING\s*BALANCE)[^\d+\-(]{0,15}((?:\(\s*)?[+\-]?\s*\d[\d.,]*[.,]\d{2}\s*[+\-]?(?:\s*\))?)",
            first_text,
            re.IGNORECASE,
        )
        if sa_m:
            meta["saldo_awal"] = parse_signed_amount(sa_m.group(1))

        transactions = []
        col_bounds = None

        for page in pdf.pages:
            words = page.extract_words(keep_blank_chars=False, y_tolerance=2.5)
            rows = cluster_words_by_y(words, y_tol=2.8)

            for row_words in rows:
                row_upper = normalize_upper(" ".join(w["text"] for w in row_words))

                has_date_hdr = any(k in row_upper for k in ["TANGGAL", "TGL", "DATE"])
                has_amt_hdr = any(
                    k in row_upper
                    for k in ["DEBET", "DEBIT", "KREDIT", "CREDIT", "MUTASI", "NOMINAL", "AMOUNT", "SALDO", "BALANCE"]
                )
                if has_date_hdr and has_amt_hdr:
                    detected = {}
                    for w in row_words:
                        wt = normalize_upper(w["text"])
                        if wt in ["TANGGAL", "TGL", "DATE"] and "tgl" not in detected:
                            detected["tgl"] = w["x0"]
                        elif wt in ["KETERANGAN", "URAIAN", "DESKRIPSI", "TRANSAKSI", "DESCRIPTION", "REMARK", "REMARKS"] and "ket" not in detected:
                            detected["ket"] = w["x0"]
                        elif wt in ["DEBET", "DEBIT", "KELUAR", "PENARIKAN"] and "deb" not in detected:
                            detected["deb"] = w["x0"]
                        elif wt in ["KREDIT", "CREDIT", "MASUK", "SETORAN"] and "kred" not in detected:
                            detected["kred"] = w["x0"]
                        elif wt in ["MUTASI", "NOMINAL", "JUMLAH", "AMOUNT"] and "mut" not in detected:
                            detected["mut"] = w["x0"]
                        elif wt in ["SALDO", "BALANCE"] and "sal" not in detected:
                            detected["sal"] = w["x0"]

                    if "tgl" in detected:
                        if col_bounds and "ket" not in detected and "ket" in col_bounds:
                            detected["ket"] = col_bounds["ket"]
                        col_bounds = detected
                    continue

                sak_m = re.search(
                    r"(?:SALDO\s*AKHIR|CLOSING\s*BALANCE|ENDING\s*BALANCE)[^\d+\-(]{0,15}((?:\(\s*)?[+\-]?\s*\d[\d.,]*[.,]\d{2}\s*[+\-]?(?:\s*\))?)",
                    row_upper,
                )
                if sak_m:
                    meta["saldo_akhir_pdf"] = parse_signed_amount(sak_m.group(1))
                    meta["_has_saldo_akhir_pdf"] = True
                    continue

                if not col_bounds:
                    continue

                buckets = {"tgl": [], "ket": [], "deb": [], "kred": [], "mut": [], "sal": []}
                sorted_cols = sorted(col_bounds.items(), key=lambda kv: kv[1])

                for w in row_words:
                    chosen_col = sorted_cols[0][0]
                    for col_name, col_x in sorted_cols:
                        if w["x0"] >= col_x - 18:
                            chosen_col = col_name
                    buckets[chosen_col].append(w["text"])

                tgl_text = " ".join(buckets["tgl"]).strip()
                tgl_iso = normalize_date_str(tgl_text, default_year)

                if tgl_iso:
                    ket_text = " ".join(buckets["ket"]).strip()
                    if "SALDO AWAL" in ket_text.upper() or "OPENING BALANCE" in ket_text.upper():
                        sal_raw = " ".join(buckets["sal"]).strip()
                        if sal_raw:
                            meta["saldo_awal"] = parse_signed_amount(sal_raw)
                        continue

                    deb_str = " ".join(buckets["deb"]).strip()
                    kred_str = " ".join(buckets["kred"]).strip()
                    mut_str = " ".join(buckets["mut"]).strip()
                    sal_str = " ".join(buckets["sal"]).strip()

                    masuk = 0.0
                    keluar = 0.0

                    if deb_str or kred_str:
                        keluar = abs(parse_signed_amount(deb_str))
                        masuk = abs(parse_signed_amount(kred_str))
                    elif mut_str:
                        signed_m = parse_signed_amount(mut_str)
                        if signed_m < 0:
                            keluar = abs(signed_m)
                        elif signed_m > 0:
                            masuk = signed_m

                    saldo_cp = parse_signed_amount(sal_str) if sal_str else None
                    transactions.append({
                        "tanggal": tgl_iso,
                        "keterangan_lines": [ket_text] if ket_text else [],
                        "masuk": masuk,
                        "keluar": keluar,
                        "saldo_cp": saldo_cp,
                        "ambiguous_sign": bool(
                            mut_str and not re.search(r"[+\-()]|\b(DB|CR|DEBIT|CREDIT|DEBET|KREDIT)\b", mut_str.upper())
                        ),
                    })
                elif transactions:
                    extra_ket = " ".join(buckets["ket"]).strip()
                    if extra_ket and not any(skip in extra_ket.upper() for skip in ["HALAMAN", "PAGE ", "BERSAMBUNG"]):
                        transactions[-1]["keterangan_lines"].append(extra_ket)
                    if transactions[-1]["masuk"] == 0.0 and transactions[-1]["keluar"] == 0.0:
                        extra_deb = " ".join(buckets["deb"]).strip()
                        extra_kred = " ".join(buckets["kred"]).strip()
                        extra_mut = " ".join(buckets["mut"]).strip()
                        if extra_deb or extra_kred:
                            transactions[-1]["keluar"] = abs(parse_signed_amount(extra_deb))
                            transactions[-1]["masuk"] = abs(parse_signed_amount(extra_kred))
                        elif extra_mut:
                            signed_m = parse_signed_amount(extra_mut)
                            if signed_m < 0:
                                transactions[-1]["keluar"] = abs(signed_m)
                            elif signed_m > 0:
                                transactions[-1]["masuk"] = signed_m
                    if transactions[-1].get("saldo_cp") is None:
                        extra_sal = " ".join(buckets["sal"]).strip()
                        if extra_sal:
                            transactions[-1]["saldo_cp"] = parse_signed_amount(extra_sal)

        prev_bal = meta["saldo_awal"]
        for tx in transactions:
            cp = tx.get("saldo_cp")
            if cp is not None:
                if tx.get("ambiguous_sign"):
                    amt = tx["masuk"] or tx["keluar"]
                    if abs(round(prev_bal - amt, 2) - cp) < 1.0:
                        tx["keluar"] = amt
                        tx["masuk"] = 0.0
                    elif abs(round(prev_bal + amt, 2) - cp) < 1.0:
                        tx["masuk"] = amt
                        tx["keluar"] = 0.0
                elif tx["masuk"] == 0.0 and tx["keluar"] == 0.0:
                    delta = round(cp - prev_bal, 2)
                    if delta > 0:
                        tx["masuk"] = delta
                    elif delta < 0:
                        tx["keluar"] = abs(delta)
                prev_bal = cp

    return finalize_rows(meta, transactions)


def finalize_rows(meta: dict, raw_transactions: list[dict]) -> dict:
    has_saldo_akhir_pdf = meta.pop("_has_saldo_akhir_pdf", False)
    running_balance = meta["saldo_awal"]
    cleaned_rows = []

    for idx, tx in enumerate(raw_transactions, start=1):
        desc = "\n".join(tx["keterangan_lines"]).strip() or "-"
        remark, catatan = format_remark_and_note(tx["keterangan_lines"], tx["masuk"], tx["keluar"])
        running_balance = round(running_balance + tx["masuk"] - tx["keluar"], 2)
        kategori, lawan = auto_categorize(desc, tx["masuk"], tx["keluar"])
        cleaned_rows.append({
            "no": idx,
            "tanggal": tx["tanggal"],
            "remark": remark,
            "acc_no": "",
            "catatan": catatan,
            "keterangan": desc,
            "lawan_transaksi": lawan,
            "kategori": kategori,
            "masuk": round(tx["masuk"], 2),
            "keluar": round(tx["keluar"], 2),
            "saldo": running_balance,
        })

    if not has_saldo_akhir_pdf and meta["saldo_akhir_pdf"] == 0.0 and cleaned_rows:
        meta["saldo_akhir_pdf"] = cleaned_rows[-1]["saldo"]

    total_masuk = round(sum(r["masuk"] for r in cleaned_rows), 2)
    total_keluar = round(sum(r["keluar"] for r in cleaned_rows), 2)
    saldo_akhir_hitung = cleaned_rows[-1]["saldo"] if cleaned_rows else meta["saldo_awal"]
    selisih = round(saldo_akhir_hitung - meta["saldo_akhir_pdf"], 2)

    meta["total_transaksi"] = len(cleaned_rows)
    meta["total_masuk"] = total_masuk
    meta["total_keluar"] = total_keluar
    meta["saldo_akhir_hitung"] = saldo_akhir_hitung
    meta["is_reconciled"] = abs(selisih) < 1.0
    meta["selisih"] = selisih

    return {"meta": meta, "transactions": cleaned_rows}


def parse_statement_pdf(pdf_bytes: bytes) -> dict:
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        if not pdf.pages:
            raise ValueError("File PDF kosong atau tidak memiliki halaman.")
        sample_text = normalize_upper(pdf.pages[0].extract_text() or "")

    if len(sample_text.strip()) < 30:
        raise ValueError(
            "PDF ini merupakan hasil scan gambar (tanpa layer teks). Gunakan e-Statement PDF asli dari internet/mobile banking."
        )

    bank_code = detect_bank_code(sample_text)
    if bank_code == "BCA":
        result = parse_bca_pdf(pdf_bytes)
    elif bank_code == "MANDIRI":
        result = parse_mandiri_pdf(pdf_bytes)
    elif bank_code == "BRI":
        result = parse_bri_pdf(pdf_bytes)
    else:
        result = parse_universal_bank_pdf(pdf_bytes, bank_code)

    if not result["transactions"]:
        raise ValueError("Tidak ada baris transaksi yang terbaca. Pastikan file adalah e-Statement rekening koran resmi.")

    return result


def build_buku_bank_excel(meta: dict, rows: list[dict]) -> io.BytesIO:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Buku Bank"

    thin = Side(style="thin", color="000000")
    med = Side(style="medium", color="000000")
    num_fmt = "#,##0.00"
    date_fmt = "dd/mm"

    owner_name = str(meta.get("nama_pemilik") or "BUKU BANK").strip().upper()
    periode_str = str(meta.get("periode") or "").strip().upper()

    ws.merge_cells("B1:H1")
    ws["B1"] = owner_name
    ws["B1"].font = Font(name="Calibri", size=24, bold=True)
    ws["B1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 42
    for col_idx in range(2, 9):
        c = ws.cell(row=1, column=col_idx)
        c.border = Border(
            top=med,
            bottom=thin,
            left=med if col_idx == 2 else None,
            right=med if col_idx == 8 else None,
        )

    ws.merge_cells("B2:H2")
    ws["B2"] = f"BUKU BANK PERIODE {periode_str}".strip()
    ws["B2"].font = Font(name="Calibri", size=16, bold=True)
    ws["B2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 24
    for col_idx in range(2, 9):
        c = ws.cell(row=2, column=col_idx)
        c.border = Border(
            top=thin,
            bottom=thin,
            left=med if col_idx == 2 else None,
            right=med if col_idx == 8 else None,
        )

    headers = ["TGL", "REMARK", "ACC NO.", "DEBIT", "KREDIT", "SALDO", "KETERANGAN"]
    ws.row_dimensions[3].height = 19
    for offset, h_text in enumerate(headers):
        col_idx = 2 + offset
        cell = ws.cell(row=3, column=col_idx, value=h_text)
        cell.font = Font(name="Calibri", size=11, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(
            top=thin,
            bottom=med,
            left=med if col_idx == 2 else thin,
            right=med if col_idx == 8 else thin,
        )

    first_date = to_excel_date(rows[0]["tanggal"]) if rows else ""
    ws.cell(row=4, column=2, value=first_date)
    ws["B4"].font = Font(name="Calibri", size=11)
    ws["B4"].alignment = Alignment(horizontal="center", vertical="center")
    ws["B4"].number_format = date_fmt

    ws.merge_cells("C4:F4")
    ws["C4"] = "SALDO AWAL"
    ws["C4"].font = Font(name="Calibri", size=11, bold=True)
    ws["C4"].alignment = Alignment(horizontal="center", vertical="center")

    ws["G4"] = float(meta.get("saldo_awal", 0.0))
    ws["G4"].font = Font(name="Calibri", size=11, bold=True)
    ws["G4"].number_format = num_fmt
    ws["G4"].alignment = Alignment(horizontal="right", vertical="center")

    for col_idx in range(2, 9):
        ws.cell(row=4, column=col_idx).border = Border(
            top=thin,
            bottom=thin,
            left=med if col_idx == 2 else thin,
            right=med if col_idx == 8 else thin,
        )

    reg_font = Font(name="Calibri", size=11)
    for i, tx in enumerate(rows):
        r_idx = 5 + i
        tgl_val = to_excel_date(tx.get("tanggal", ""))
        remark_val = tx.get("remark") or tx.get("keterangan", "-")
        acc_val = tx.get("acc_no") or None
        masuk_val = float(tx.get("masuk", 0.0))
        keluar_val = float(tx.get("keluar", 0.0))
        catatan_val = tx.get("catatan") or None

        c_tgl = ws.cell(row=r_idx, column=2, value=tgl_val)
        c_tgl.alignment = Alignment(horizontal="center", vertical="center")
        c_tgl.number_format = date_fmt

        c_rem = ws.cell(row=r_idx, column=3, value=remark_val)
        c_rem.alignment = Alignment(horizontal="left", vertical="center")

        c_acc = ws.cell(row=r_idx, column=4, value=acc_val)
        c_acc.alignment = Alignment(horizontal="center", vertical="center")

        c_deb = ws.cell(row=r_idx, column=5, value=masuk_val if masuk_val > 0 else None)
        c_deb.number_format = num_fmt
        c_deb.alignment = Alignment(horizontal="right", vertical="center")

        c_kre = ws.cell(row=r_idx, column=6, value=keluar_val if keluar_val > 0 else None)
        c_kre.number_format = num_fmt
        c_kre.alignment = Alignment(horizontal="right", vertical="center")

        c_sal = ws.cell(row=r_idx, column=7, value=f"=G{r_idx - 1}+E{r_idx}-F{r_idx}")
        c_sal.number_format = num_fmt
        c_sal.alignment = Alignment(horizontal="right", vertical="center")

        c_ket = ws.cell(row=r_idx, column=8, value=catatan_val)
        c_ket.alignment = Alignment(horizontal="left", vertical="center")

        for col_idx in range(2, 9):
            cell = ws.cell(row=r_idx, column=col_idx)
            cell.font = reg_font
            cell.border = Border(
                top=thin,
                bottom=thin,
                left=med if col_idx == 2 else thin,
                right=med if col_idx == 8 else thin,
            )

    col_widths = {
        "A": 4,
        "B": 11,
        "C": 52,
        "D": 12,
        "E": 17,
        "F": 17,
        "G": 18,
        "H": 38,
    }
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width

    ws.freeze_panes = "B5"

    ws_cat = wb.create_sheet(title="Rekap Kategori")
    navy_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    white_bold = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    title_font = Font(name="Calibri", size=14, bold=True, color="1E3A8A")
    border_cat = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws_cat["A1"] = "REKAPITULASI MUTASI PER KATEGORI AKUN"
    ws_cat["A1"].font = title_font
    cat_headers = ["Kategori Akun", "Jumlah Transaksi", "Total Debit / Masuk (Rp)", "Total Kredit / Keluar (Rp)"]
    for col_idx, h_text in enumerate(cat_headers, start=1):
        c = ws_cat.cell(row=3, column=col_idx, value=h_text)
        c.fill = navy_fill
        c.font = white_bold
        c.border = border_cat

    cat_summary = {}
    for tx in rows:
        cat = tx.get("kategori", "Lain-lain")
        if cat not in cat_summary:
            cat_summary[cat] = [0, 0.0, 0.0]
        cat_summary[cat][0] += 1
        cat_summary[cat][1] += float(tx.get("masuk", 0.0))
        cat_summary[cat][2] += float(tx.get("keluar", 0.0))

    for idx, (cat, vals) in enumerate(sorted(cat_summary.items()), start=4):
        ws_cat.cell(row=idx, column=1, value=cat).border = border_cat
        c_cnt = ws_cat.cell(row=idx, column=2, value=vals[0])
        c_in = ws_cat.cell(row=idx, column=3, value=round(vals[1], 2))
        c_out = ws_cat.cell(row=idx, column=4, value=round(vals[2], 2))
        for c in (c_cnt, c_in, c_out):
            c.border = border_cat
        c_in.number_format = num_fmt
        c_out.number_format = num_fmt

    for col_idx, width in {1: 34, 2: 18, 3: 24, 4: 24}.items():
        ws_cat.column_dimensions[get_column_letter(col_idx)].width = width

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output
