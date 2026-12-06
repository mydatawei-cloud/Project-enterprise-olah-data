"""
IMPORT SC_GMV -> Raw Data SC / SC Cussons / RAW DATA SC  [UNIFIED: Ellips, Cussons & NPURE]
================================================================================
Satu script, brand dideteksi otomatis dari NAMA FILE SOURCE_XLSX_PATH (harus
mengandung kata "ellips", "cussons", atau "npure", case-insensitive). Struktur kolom &
formula tujuan beda antar brand -- semuanya di-drive dari PROFILES di bawah,
bukan hardcode di logic.

- ELLIPS -> tab "Raw Data SC (20 April-31 July)", 26 kolom + field komisi
  lengkap (commission model, Shop Ads commission, co-funded creator bonus, dll)
- CUSSONS -> tab "SC Cussons (1-31 October)" dst (per bulan, lihat FILTER_MONTH), 19 kolom (A-S), lebih sederhana, gak ada
  field komisi selengkap Ellips. (Formatnya diasumsikan sama kayak SC_GMV
  Ellips karena belum ada contoh file SC_GMV Cussons asli saat script ini
  dibuat -- validasi ulang begitu file beneran ada.)

- NPURE -> tab "RAW DATA SC", header baris 2 (data mulai baris 3), kolom A-T.
  Creator di A, cek roster di B (VLOOKUP ke "Creator Performance-<Bulan>" sesuai
  bulan Time Created), Item Sold = Payment Amount / Harga, Channel, Date, Week
  (Kamis-Rabu, lihat npure_rules.py). Format tanggal kolom O/P/R/S/T ikut diset.
  Header sumber boleh Inggris (Order ID) atau Indonesia (ID Pesanan).

- BLOOD -> tab "RAW SC", layout sama kayak Cussons (A-S) tapi 1 tab untuk semua bulan (header
  baris 1). Week (Selasa-Senin) & roster lihat blood_rules.py. Nama file harus ada kata "blood".

- OUJI -> tab "RAW SC", layout & roster sama kayak Blood, minggu 1-7, 8-14, ... (ouji_rules.py).
  Nama file harus ada kata "ouji".

TIDAK ADA CEK DUPLIKAT: semua baris valid langsung ditambah di bawah data yang ada.
Jangan import file yang rentang tanggalnya tumpang tindih sama yang udah masuk.

CARA PAKAI:
1. Isi SOURCE_XLSX_PATH -- nama filenya HARUS ada kata "ellips", "cussons", atau "npure".
2. python import_raw_data_sc_unified.py
"""

import csv
import datetime
import zipfile
from pathlib import Path

from google.oauth2 import service_account
from googleapiclient.discovery import build

import blood_rules
import cussons_month
import cutoff
import ouji_rules
import tango_rules
from openpyxl.utils import get_column_letter
import npure_rules
from cussons_month import week_formula
from import_live_streaming_unified import to_number
from xlsx_rows import read_rows

# ============== KONFIGURASI -- ISI INI ==============
CREDENTIALS_FILE = 'credentials.json'
SOURCE_XLSX_PATH = r'C:\Users\Subhan\OneDrive\Documents\Automasi\SC_GMV ellips (20-26 August) (1).csv'
SOURCE_SHEET_NAME = 'affiliate_orders_76702350440273'  # CEK & GANTI sesuai file kamu (diabaikan kalau sumbernya .csv)

# Filter bulan: cuma order yang Time Created-nya jatuh di bulan/tahun ini
# yang akan dimasukin. Set FILTER_MONTH = None kalau mau semua bulan.
FILTER_YEAR = 2026
FILTER_MONTH = None  # laporan SC_GMV gak selalu align ke Time Created -- default ambil semua
# True = tetap import walau tanggal file tumpang tindih sama data di sheet (koreksi/backfill).
ALLOW_OVERLAP = False
# Cussons: tab, roster & rumus WEEK ikut bulan ini. FILTER_MONTH = None -> otomatis pakai
# bulan terbanyak di file (dan baris di luar bulan itu dilewati).
# ======================================================

SCOPES = ['https://www.googleapis.com/auth/spreadsheets']


def col_map_ellips():
    return [
        ('A', 'Order ID'), ('B', 'Product ID'), ('C', 'Product Name'), ('D', 'SKU ID'),
        ('E', 'Price'), ('F', 'Payment Amount'), ('G', 'Currency'), ('H', 'Quantity'),
        ('I', 'Fully returned or refunded'), ('J', 'Payment method'), ('K', 'Order Status'),
        ('L', 'Creator Username'), ('N', 'Content Type'), ('P', 'Content ID'),
        ('Q', 'commission model'), ('R', 'Standard commission rate'), ('S', 'Est. Commission Base'),
        ('T', 'Est. standard commission payment'), ('U', 'Actual Commission Base'),
        ('V', 'Actual Commission Payment'), ('W', 'Shop Ads commission rate'),
        ('X', 'Est. Shop Ads commission payment'), ('Y', 'Actual Shop Ads commission payment'),
        ('Z', 'Est. co-funded creator bonus'), ('AA', 'Actual co-funded creator bonus'),
        ('AB', 'Time Created'),
    ]


def col_map_cussons():
    return [
        ('A', 'Order ID'), ('B', 'Product ID'), ('C', 'Product Name'), ('D', 'SKU ID'),
        ('E', 'Price'), ('F', 'Payment Amount'), ('G', 'Quantity'),
        ('H', 'Fully returned or refunded'), ('I', 'Payment method'), ('J', 'Order Status'),
        ('K', 'Creator Username'), ('M', 'Content Type'), ('O', 'Content ID'),
        ('P', 'Est. Commission Base'), ('Q', 'Time Created'),
    ]


def col_map_npure():
    # Nama header sumber: Inggris (export TikTok biasa) atau Indonesia (header tab RAW DATA SC).
    return [
        ('A', 'Creator Username'), ('C', ('Order ID', 'ID Pesanan')), ('D', ('Product ID', 'ID Produk')),
        ('E', ('Product Name', 'Produk')), ('F', ('SKU ID', 'ID SKU')), ('G', ('Price', 'Harga')),
        ('H', 'Payment Amount'), ('J', ('Payment method', 'Metode Pembayaran')),
        ('K', ('Order Status', 'Status Pesanan')), ('L', ('Content Type', 'Jenis Konten')),
        ('N', ('Content ID', 'ID Konten')), ('O', ('Time Created', 'Waktu Dibuat')),
        ('R', ('Payment time', 'Waktu Pembayaran')), ('S', 'Order Delivery Time'),
        ('T', ('Time Commission Paid', 'Waktu Komisi Dibayar')),
    ]


def write_formulas_ellips(sheet_ref, r, roster_sheet):
    """Ellips: M=Cek Name, O=Channel, AB=Time Created(udah ditulis via COLUMN_MAP),
    AC=Date(TEXT), AD=WEEK."""
    return [
        {'range': f'{sheet_ref}M{r}', 'values': [[f"=VLOOKUP(L{r};'{roster_sheet}'!$B:$B;1;0)"]]},
        {'range': f'{sheet_ref}O{r}', 'values': [[
            f'=IF(ISNUMBER(SEARCH("livestream";N{r}));"LIVE STREAMING";'
            f'IF(ISNUMBER(SEARCH("video";N{r}));"SHORT VIDEO";"SHARE LINK"))'
        ]]},
        {'range': f'{sheet_ref}AC{r}', 'values': [[f'=TEXT(AB{r};"yyyy/mm/dd")']]},
        {'range': f'{sheet_ref}AD{r}', 'values': [[
            f'=UPPER(TEXT(DATEVALUE(AC{r});"mmm"))&" W"&IF(DAY(DATEVALUE(AC{r}))<=8;1;'
            f'IF(DAY(DATEVALUE(AC{r}))<=15;2;IF(DAY(DATEVALUE(AC{r}))<=22;3;'
            f'IF(DAY(DATEVALUE(AC{r}))<=29;4;5))))&" ("&IF(DAY(DATEVALUE(AC{r}))<=8;"1-8";'
            f'IF(DAY(DATEVALUE(AC{r}))<=15;"9-15";IF(DAY(DATEVALUE(AC{r}))<=22;"16-22";'
            f'IF(DAY(DATEVALUE(AC{r}))<=29;"23-29";"30-"&DAY(EOMONTH(DATEVALUE(AC{r});0))))))&")"'
        ]]},
    ]


# Susunan dasar tab SC Cussons/Blood. Tab asli sering disisipi kolom (Product Fokus, Date Post,
# Est. standard commission payment, ...), jadi letak aslinya dicari dari nama header (fit_layout).
BASE_SC_HEADER = {
    'A': 'Order ID', 'B': 'Product ID', 'C': 'Product Name', 'D': 'SKU ID', 'E': 'Price', 'F': 'Payment Amount',
    'G': 'Quantity', 'H': 'Fully returned or refunded', 'I': 'Payment method', 'J': 'Order Status',
    'K': 'Creator Username', 'L': 'Cek Creator', 'M': 'Content Type', 'N': 'Channels', 'O': 'Content ID',
    'P': 'Est. Commission Base', 'Q': 'Time Created', 'R': 'Date', 'S': 'WEEK',
}


def write_formulas_cussons(sheet_ref, r, roster_sheet, row=None, src_col_index=None, idx_time_created=None, month=None,
                           ends=None, cols=None):
    """Cussons: L=Cek Creator, N=Channels, R=Date(nilai polos, bukan formula), S=WEEK.
    `cols` = {huruf susunan dasar: huruf di tab asli} dari fit_layout."""
    roster_sheet_escaped = roster_sheet.replace("'", "''")
    dt = parse_datetime_flexible(row[idx_time_created])
    creator, cek, ctype, channel, date, week = ((cols or {}).get(c, c) for c in 'KLMNRS')
    entries = [
        {'range': f'{sheet_ref}{date}{r}', 'values': [[to_serial_date_only(dt)]]},
        {'range': f'{sheet_ref}{cek}{r}', 'values': [[f"=VLOOKUP({creator}{r};'{roster_sheet_escaped}'!$B:$B;1;0)"]]},
        {'range': f'{sheet_ref}{channel}{r}', 'values': [[
            f'=IF(ISNUMBER(SEARCH("Livestream";{ctype}{r}));"LIVE STREAMING";'
            f'IF(ISNUMBER(SEARCH("Video";{ctype}{r}));"SHORT VIDEO";"SHARELINK"))'
        ]]},
        {'range': f'{sheet_ref}{week}{r}', 'values': [[week_formula(f'{date}{r}', month, ends)]]},
    ]
    return entries


def fit_layout(profile, header):
    """Cussons & Blood: cari letak tiap kolom susunan dasar di tab asli lewat nama header-nya (kolom sisipan
    dilewati), lalu sesuaikan profile. Return pesan error (ada kolom yang tidak ketemu) atau None."""
    where = {}
    for letter, name in header.items():
        where.setdefault(name.lower(), letter)
    missing = [n for n in BASE_SC_HEADER.values() if n.lower() not in where]
    if missing:
        return (f'Susunan kolom tab {profile["sheet"]} tidak dikenal, import dibatalkan: header '
                + ', '.join(f'"{n}"' for n in missing) + ' tidak ketemu di baris header.')
    m = {c: where[n.lower()] for c, n in BASE_SC_HEADER.items()}
    profile['column_map'] = [(m[d], nm) for d, nm in profile['column_map']]
    profile['key_cols'] = tuple(m[c] for c in profile['key_cols'])
    profile['time_cols'] = {m[c] for c in profile['time_cols']}
    profile['formats'] = {m[c]: f for c, f in profile['formats'].items()}
    profile['cols'] = m
    return None


def write_formulas_blood(sheet_ref, r, row, idx_time_created, cols=None, rules=blood_rules):
    """Blood & OUJI = layout Cussons, 1 tab semua bulan: roster & week ikut bulan Time Created baris itu."""
    dt = parse_datetime_flexible(row[idx_time_created])
    today = datetime.date.today()
    ym = (dt.year, dt.month) if dt else (today.year, today.month)
    return write_formulas_cussons(sheet_ref, r, rules.roster_name(*ym), row=row,
                                  idx_time_created=idx_time_created, month=ym[1],
                                  ends=rules.week_ends(*ym), cols=cols)


def write_formulas_npure(sheet_ref, r, row, idx_time_created):
    """NPURE: B=Cek creator, I=Item Sold (=Payment/Harga), M=Channel, P=Date (nilai polos),
    Q=Week. Roster + week ikut bulan Time Created baris itu."""
    dt = parse_datetime_flexible(row[idx_time_created])
    today = datetime.date.today()
    ym = (dt.year, dt.month) if dt else (today.year, today.month)
    roster = npure_rules.roster_name(*ym).replace("'", "''")
    return [
        {'range': f'{sheet_ref}B{r}', 'values': [[f"=VLOOKUP(A{r};'{roster}'!B:B;1;0)"]]},
        {'range': f'{sheet_ref}I{r}', 'values': [[f'=H{r}/G{r}']]},
        {'range': f'{sheet_ref}M{r}', 'values': [[
            f'=IF(ISNUMBER(SEARCH("livestream";L{r}));"LIVE STREAMING";'
            f'IF(ISNUMBER(SEARCH("video";L{r}));"SHORT VIDEO";"SHARE LINK"))'
        ]]},
        {'range': f'{sheet_ref}P{r}', 'values': [[to_serial_date_only(dt)]]},
        {'range': f'{sheet_ref}Q{r}', 'values': [[npure_rules.week(f'P{r}', *ym)]]},
    ]


PROFILES = {
    'ELLIPS': {
        'spreadsheet_id': '1tIG9FhUogXwBJK6YuzpT19nFlJs5EDfXA6EYQ493paE',
        'sheet': 'Raw Data SC (20 April-30 September)',
        'roster_sheet': 'GMV Creator [SEPT]',
        'column_map': col_map_ellips(),
        'extra_fields_per_row': 4,  # M, O, AC, AD
        'needs_row_data_for_formula': False,
        # kolom tujuan buat Order ID / Product ID / SKU ID / Time Created (dedup & bulan)
        'key_cols': ('A', 'B', 'D', 'AB'),
        'dedup_header': 'Order ID',
        'time_cols': {'AB'},
        'formats': {},
    },
    'CUSSONS': {
        'spreadsheet_id': '1ZBOvn5fReBECSzgXrAS6SNuq7tWDaem9Cf_QhQN4b_8',
        'sheet': None,  # diisi main() sesuai bulan: tab_name('SC', ...)
        'roster_sheet': None,  # diisi main() sesuai bulan
        'column_map': col_map_cussons(),
        'extra_fields_per_row': 4,  # R, L, N, S
        'needs_row_data_for_formula': True,
        'key_cols': ('A', 'B', 'D', 'Q'),
        'dedup_header': 'Order ID',
        'time_cols': {'Q'},
        'formats': {},
    },
    'NPURE': {
        'spreadsheet_id': npure_rules.SPREADSHEET_ID,
        'sheet': 'RAW DATA SC',
        'roster_sheet': None,  # ikut bulan tiap baris
        'column_map': col_map_npure(),
        'extra_fields_per_row': 5,  # B, I, M, P, Q
        'needs_row_data_for_formula': True,
        'key_cols': ('C', 'D', 'F', 'O'),
        'dedup_header': 'ID Pesanan',
        'time_cols': {'O', 'R', 'S', 'T'},
        # baris baru di bawah data belum ke-format -- set biar gak muncul angka mentah
        'formats': {'P': ('DATE', 'dd"-"mm"-"yyyy'),
                    'O': ('DATE_TIME', 'dd/mm/yyyy h:mm:ss'), 'R': ('DATE_TIME', 'dd/mm/yyyy h:mm:ss'),
                    'S': ('DATE_TIME', 'dd/mm/yyyy h:mm:ss'), 'T': ('DATE_TIME', 'dd/mm/yyyy h:mm:ss')},
    },
    'BLOOD': {
        'spreadsheet_id': blood_rules.SPREADSHEET_ID,
        'sheet': 'RAW SC',
        'roster_sheet': None,  # ikut bulan tiap baris
        'column_map': col_map_cussons(),
        'extra_fields_per_row': 4,  # R, L, N, S
        'needs_row_data_for_formula': True,
        'key_cols': ('A', 'B', 'D', 'Q'),
        'dedup_header': 'Order ID',
        'time_cols': {'Q'},
        # baris baru di bawah data belum ke-format -- set biar gak muncul angka mentah
        'formats': {'Q': ('DATE_TIME', 'dd/mm/yyyy h:mm:ss'), 'R': ('DATE', 'dd"-"mm"-"yyyy')},
    },
}
PROFILES['OUJI'] = dict(PROFILES['BLOOD'], spreadsheet_id=ouji_rules.SPREADSHEET_ID)  # header RAW SC sama persis
PROFILES['TANGO'] = dict(PROFILES['BLOOD'], spreadsheet_id=tango_rules.SPREADSHEET_ID)  # header RAW SC sama persis


def detect_brand_from_filename(path):
    name = Path(path).name.lower()
    for brand in ('ellips', 'cussons', 'npure', 'blood', 'ouji', 'tango'):
        if brand in name:
            return brand.upper()
    raise ValueError(
        f'Gak bisa deteksi brand dari nama file "{Path(path).name}" -- '
        'pastikan nama filenya mengandung kata "ellips", "cussons", "npure", "blood", "ouji", atau "tango".'
    )


def get_sheets_service():
    creds = service_account.Credentials.from_service_account_file(CREDENTIALS_FILE, scopes=SCOPES)
    return build('sheets', 'v4', credentials=creds)


def parse_datetime_flexible(value):
    if value is None:
        return None
    if isinstance(value, datetime.datetime):
        return value
    if isinstance(value, datetime.date):
        return datetime.datetime(value.year, value.month, value.day)
    if isinstance(value, str):
        s = value.strip()
        for fmt in ('%d/%m/%Y %H:%M:%S', '%d/%m/%Y', '%Y-%m-%d %H:%M:%S', '%Y-%m-%d'):
            try:
                return datetime.datetime.strptime(s, fmt)
            except ValueError:
                continue
    return None


def to_serial_datetime(dt):
    if dt is None:
        return ''
    base = datetime.date(1899, 12, 30)
    days = (dt.date() - base).days
    frac = (dt.hour * 3600 + dt.minute * 60 + dt.second) / 86400
    return days + frac


def to_serial_date_only(dt):
    if dt is None:
        return ''
    base = datetime.date(1899, 12, 30)
    return (dt.date() - base).days


def read_rows_from_csv(path):
    with open(path, 'r', encoding='utf-8-sig', newline='') as f:
        rows = list(csv.reader(f))
    return rows


def read_rows_from_xlsx(path):
    # nama tab export SC beda-beda tiap file (affiliate_orders_<id>) -> kalau gak ketemu, pakai tab pertama
    return read_rows(path, SOURCE_SHEET_NAME)  # streaming, hemat RAM (lihat xlsx_rows.py)


def read_source_file(path, column_map, key_cols):
    # dicek dari isi, bukan ekstensi: export kadang kesimpen tanpa ".csv" di nama
    # filenya. File .xlsx selalu arsip zip, selain itu dibaca sebagai CSV.
    rows = read_rows_from_xlsx(path) if zipfile.is_zipfile(path) else read_rows_from_csv(path)
    if not rows:
        raise ValueError('Sheet sumber kosong.')
    header = [str(h).strip() if h is not None else '' for h in rows[0]]

    src_col_index = {}
    missing = []
    for dest_col, names in column_map:
        names = (names,) if isinstance(names, str) else names
        idx = next((header.index(n) for n in names if n in header), -1)
        if idx == -1:
            missing.append(' / '.join(names))
        else:
            src_col_index[dest_col] = idx
    if missing:
        raise ValueError(f'Kolom berikut tidak ketemu di header: {", ".join(missing)}')

    idx_order_id, idx_product_id, idx_sku_id, idx_time_created = (src_col_index[c] for c in key_cols)

    data_rows = rows[1:]
    if len(data_rows) < 4:
        print(f'PERINGATAN: sheet sumber cuma ada {len(data_rows)} baris data. '
              f'Kalau harusnya data 1 periode penuh, kemungkinan datanya kurang lengkap.')

    valid_rows = []
    filtered_out_month = 0
    for row in data_rows:
        if not row[idx_order_id]:
            continue
        if FILTER_MONTH is not None:
            dt = parse_datetime_flexible(row[idx_time_created])
            if dt is None or (dt.year, dt.month) != (FILTER_YEAR, FILTER_MONTH):
                filtered_out_month += 1
                continue
        valid_rows.append(row)

    return valid_rows, src_col_index, idx_order_id, idx_product_id, idx_sku_id, idx_time_created, filtered_out_month


def get_sheet_id_and_row_count(service, spreadsheet_id, sheet_name):
    meta = service.spreadsheets().get(
        spreadsheetId=spreadsheet_id, fields='sheets(properties(sheetId,title,gridProperties))'
    ).execute()
    for sh in meta['sheets']:
        if sh['properties']['title'] == sheet_name:
            return sh['properties']['sheetId'], sh['properties']['gridProperties']['rowCount']
    raise ValueError(f'Sheet "{sheet_name}" tidak ketemu di file master. Cek lagi nama tabnya persis.')


def ensure_rows(service, spreadsheet_id, sheet_name, rows_needed):
    sheet_id, current_rows = get_sheet_id_and_row_count(service, spreadsheet_id, sheet_name)
    if rows_needed <= 0:
        return current_rows
    service.spreadsheets().batchUpdate(
        spreadsheetId=spreadsheet_id,
        body={'requests': [{
            'appendDimension': {'sheetId': sheet_id, 'dimension': 'ROWS', 'length': rows_needed}
        }]}
    ).execute()
    return current_rows + rows_needed


def get_existing_keys(service, spreadsheet_id, sheet_name, key_cols=('A', 'B', 'D'), header_label='Order ID'):
    """Baca kolom Order ID / Product ID / SKU ID (posisi beda per brand), chunk per 30rb baris."""
    _, target_max_row = get_sheet_id_and_row_count(service, spreadsheet_id, sheet_name)
    c_order, c_product, c_sku = key_cols

    chunk_size = 30000
    col_a, col_b, col_d = [], [], []
    for start in range(1, target_max_row + 1, chunk_size):
        end = min(start + chunk_size - 1, target_max_row)
        resp = service.spreadsheets().values().batchGet(
            spreadsheetId=spreadsheet_id,
            ranges=[f"'{sheet_name}'!{c_order}{start}:{c_order}{end}",
                    f"'{sheet_name}'!{c_product}{start}:{c_product}{end}",
                    f"'{sheet_name}'!{c_sku}{start}:{c_sku}{end}"]
        ).execute()
        vr = resp.get('valueRanges', [])
        a_vals = vr[0].get('values', []) if len(vr) > 0 else []
        b_vals = vr[1].get('values', []) if len(vr) > 1 else []
        d_vals = vr[2].get('values', []) if len(vr) > 2 else []
        col_a.extend(a_vals)
        col_b.extend(b_vals)
        col_d.extend(d_vals)
        if not a_vals and not b_vals and not d_vals:
            break

    header_row = None
    for i, row in enumerate(col_a):
        if row and row[0] == header_label:
            header_row = i
            break
    if header_row is None:
        raise ValueError(f'Header "{header_label}" tidak ketemu di kolom {c_order} sheet {sheet_name}.')

    data_start = header_row + 1
    existing_keys = set()
    last_filled = data_start - 1
    last_row = max(len(col_a), len(col_b), len(col_d))
    for i in range(data_start, last_row):
        o = col_a[i][0] if i < len(col_a) and col_a[i] else ''
        p = col_b[i][0] if i < len(col_b) and col_b[i] else ''
        s = col_d[i][0] if i < len(col_d) and col_d[i] else ''
        if o or p or s:
            last_filled = i
        if o and p:
            existing_keys.add(f'{str(o).strip()}|{str(p).strip()}|{str(s).strip()}')

    return existing_keys, data_start + 1, last_filled + 2, target_max_row


def force_text_if_long_id(val):
    """ID kayak Order ID/Product ID/SKU ID/Content ID itu 16+ digit -- kalau dikirim
    apa adanya ke Sheets pakai USER_ENTERED, Sheets nganggep itu ANGKA dan digit
    belakangnya kepotong (presisi float cuma akurat ~15-16 digit). Kasih awalan
    petik satu (') biar Sheets simpen persis sebagai teks.
    'Rp55.584' diubah jadi angka di sini: sheet locale en_US (OUJI) nyimpen teks itu apa adanya."""
    if isinstance(val, str) and val.strip().startswith('Rp'):
        return to_number(val)
    s = str(val) if val is not None else ''
    if s.isdigit() and len(s) >= 16:
        return "'" + s
    return val


def write_new_rows(service, brand, profile, to_insert, src_col_index, idx_time_created, next_row):
    spreadsheet_id = profile['spreadsheet_id']
    sheet_ref = f"'{profile['sheet']}'!"
    column_map = profile['column_map']
    value_ranges = []

    for idx, row in enumerate(to_insert):
        r = next_row + idx
        for dest_col, _ in column_map:
            val = row[src_col_index[dest_col]]
            if dest_col in profile['time_cols']:  # kolom Time Created (& waktu lain di NPURE)
                dt = parse_datetime_flexible(val)
                val = to_serial_datetime(dt)
            else:
                val = force_text_if_long_id(val)
            value_ranges.append({'range': f'{sheet_ref}{dest_col}{r}', 'values': [[val if val is not None else '']]})

        if brand == 'ELLIPS':
            value_ranges.extend(write_formulas_ellips(sheet_ref, r, profile['roster_sheet']))
        elif brand == 'NPURE':
            value_ranges.extend(write_formulas_npure(sheet_ref, r, row, idx_time_created))
        elif brand in cutoff.BLOOD_LIKE:
            value_ranges.extend(write_formulas_blood(sheet_ref, r, row, idx_time_created, profile['cols'],
                                                     cutoff.ROSTER_RULES[brand]))
        else:
            value_ranges.extend(write_formulas_cussons(
                sheet_ref, r, profile['roster_sheet'],
                row=row, src_col_index=src_col_index, idx_time_created=idx_time_created,
                month=profile['month'], ends=profile['ends'], cols=profile['cols']
            ))

    entries_per_row = len(column_map) + profile['extra_fields_per_row']
    chunk_rows = 700
    for start in range(0, len(to_insert), chunk_rows):
        n = min(chunk_rows, len(to_insert) - start)
        chunk = value_ranges[start * entries_per_row: (start + n) * entries_per_row]
        service.spreadsheets().values().batchUpdate(
            spreadsheetId=spreadsheet_id,
            body={'valueInputOption': 'USER_ENTERED', 'data': chunk}
        ).execute()
        print(f'Tertulis {start + n}/{len(to_insert)} baris baru '
              f'(baris {next_row + start}-{next_row + start + n - 1}).')


def col_letter_to_index(letters):
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def apply_formats(service, spreadsheet_id, sheet_name, formats, first_row, last_row):
    """Set number format kolom tanggal/waktu di baris baru (profile['formats'] = {kolom: (type, pattern)})."""
    if not formats:
        return
    sheet_id, _ = get_sheet_id_and_row_count(service, spreadsheet_id, sheet_name)
    requests = []
    for col, (fmt_type, pattern) in formats.items():
        c = col_letter_to_index(col)
        requests.append({'repeatCell': {
            'range': {'sheetId': sheet_id, 'startRowIndex': first_row - 1, 'endRowIndex': last_row,
                      'startColumnIndex': c, 'endColumnIndex': c + 1},
            'cell': {'userEnteredFormat': {'numberFormat': {'type': fmt_type, 'pattern': pattern}}},
            'fields': 'userEnteredFormat.numberFormat'}})
    service.spreadsheets().batchUpdate(spreadsheetId=spreadsheet_id, body={'requests': requests}).execute()


def main():
    if not Path(SOURCE_XLSX_PATH).exists():
        print(f'ERROR: file tidak ketemu di path: {SOURCE_XLSX_PATH}')
        return

    brand = detect_brand_from_filename(SOURCE_XLSX_PATH)
    profile = dict(PROFILES[brand])
    if brand != 'CUSSONS':  # Cussons: tab_name() sudah membaca Setting
        profile['sheet'] = cussons_month.setting(brand, 'Tab RAW SC', FILTER_YEAR, FILTER_MONTH) or profile['sheet']

    service = None
    if brand == 'CUSSONS':
        year, month = cussons_month.target_month(FILTER_YEAR, FILTER_MONTH)
        service = get_sheets_service()
        sheet, err = cutoff.check_month_tabs(service, profile['spreadsheet_id'], brand, {(year, month)},
                                             cussons_month.tab_name('SC', year, month))
        if err:
            print('ERROR: ' + err)
            return
        profile.update(sheet=sheet, roster_sheet=cussons_month.roster_name(year, month), month=month,
                       ends=cussons_month.week_ends(year, month))
    if brand in ('CUSSONS',) + cutoff.BLOOD_LIKE:  # letak kolom dibutuhkan sebelum baca file
        service = service or get_sheets_service()
        err = fit_layout(profile, cutoff.header_row(service, profile['spreadsheet_id'], profile['sheet'], 'Order ID'))
        if err:
            print('ERROR: ' + err)
            return

    print('Membaca file sumber...')
    valid_rows, src_col_index, idx_order_id, idx_product_id, idx_sku_id, idx_time_created, filtered_out_month = \
        read_source_file(SOURCE_XLSX_PATH, profile['column_map'], profile['key_cols'])
    print(f'Ketemu {len(valid_rows)} baris data valid.')

    if brand == 'CUSSONS':
        def month_of(row):
            dt = parse_datetime_flexible(row[idx_time_created])
            return (dt.year, dt.month) if dt else None
        before = len(valid_rows)
        valid_rows = [row for row in valid_rows if month_of(row) == (year, month)]
        filtered_out_month += before - len(valid_rows)
    print(f'Brand terdeteksi dari nama file: {brand}  ->  target tab "{profile["sheet"]}"')
    if FILTER_MONTH is not None:
        print(f'Filter bulan aktif ({FILTER_MONTH}/{FILTER_YEAR}): {filtered_out_month} order di luar bulan itu dilewati.')
    if not valid_rows:
        print('Tidak ada baris data valid, berhenti.')
        return

    print('Connect ke Google Sheets, cari baris kosong pertama...')
    service = service or get_sheets_service()
    if brand != 'CUSSONS':  # Cussons sudah dicek di atas (layout tabnya dibutuhkan buat baca file)
        months = {(dt.year, dt.month) for row in valid_rows if (dt := parse_datetime_flexible(row[idx_time_created]))}
        profile['sheet'], err = cutoff.check_month_tabs(service, profile['spreadsheet_id'], brand, months, profile['sheet'])
        if err:
            print('ERROR: ' + err)
            return
    time_header = dict(profile['column_map'])[profile['key_cols'][3]]
    if not cutoff.guard(service, profile['spreadsheet_id'], profile['sheet'],
                        [cutoff.parse_day(row[idx_time_created]) for row in valid_rows],
                        ALLOW_OVERLAP, header_names=('Date',) + ((time_header,) if isinstance(time_header, str) else time_header)):
        return
    _, data_start_sheet_row, next_row, target_max_row = get_existing_keys(
        service, profile['spreadsheet_id'], profile['sheet'], profile['key_cols'][:3], profile['dedup_header']
    )

    # Tanpa cek duplikat: semua baris valid ditambahkan ke bawah data yang ada.
    to_insert = valid_rows

    needed_last_row = next_row + len(to_insert) - 1
    if needed_last_row > target_max_row:
        rows_short = needed_last_row - target_max_row
        print(f'\nGrid sheet {profile["sheet"]} kurang {rows_short} baris (butuh sampai baris {needed_last_row}, '
              f'tersedia sampai {target_max_row}). Nambah otomatis...')
        target_max_row = ensure_rows(service, profile['spreadsheet_id'], profile['sheet'], rows_short)
        print(f'Baris ditambah, grid sekarang sampai baris {target_max_row}.')

    print(f'\n{len(to_insert)} baris baru akan ditambahkan ke baris {next_row}-{next_row + len(to_insert) - 1}.')
    print('Menulis ke Google Sheets...')
    write_new_rows(service, brand, profile, to_insert, src_col_index, idx_time_created, next_row)
    apply_formats(service, profile['spreadsheet_id'], profile['sheet'], profile['formats'],
                  next_row, next_row + len(to_insert) - 1)

    print(f'\nSELESAI. {len(to_insert)} baris baru ditambahkan.')


if __name__ == '__main__':
    main()
