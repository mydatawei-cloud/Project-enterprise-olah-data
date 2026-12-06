"""
IMPORT VIDEO BANK - UNIFIED (Ellips, Cussons & NPURE, TAP_SV & SC_SV)
================================================================================
Satu script buat semua kombinasi:
  - Target: ELLIPS, CUSSONS, atau NPURE (dideteksi dari TARGET_SPREADSHEET_ID)
  - Sumber: TAP (TAP_SV) atau SC (SC_SV) (dideteksi dari nama file / isinya)

CARA PAKAI:
1. Isi TARGET_SPREADSHEET_ID (pilih salah satu dari daftar di TARGET_PROFILES)
   dan SOURCE_XLSX_PATH di bawah.
2. python import_video_bank_unified.py
"""

import re
import csv
import datetime
from pathlib import Path

import blood_rules
import cussons_month
import cutoff
import npure_rules
import ouji_rules
import tango_rules
from gmv_update import update_existing_gmv
from xlsx_rows import read_rows
from import_live_streaming_unified import to_number
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
from openpyxl.utils import get_column_letter

# ============== KONFIGURASI -- ISI INI ==============
CREDENTIALS_FILE = 'credentials.json'

# TARGET_SPREADSHEET_ID = '1ZBOvn5fReBECSzgXrAS6SNuq7tWDaem9Cf_QhQN4b_8'  # Cussons
# TARGET_SPREADSHEET_ID = '1DDTEyL4L1Pyn72PejKN0_rZauyYz9Tjf1-XCD77QE_Q'  # NPURE
TARGET_SPREADSHEET_ID = '1tIG9FhUogXwBJK6YuzpT19nFlJs5EDfXA6EYQ493paE'  # Ellips

SOURCE_XLSX_PATH = r'C:\Users\Subhan\OneDrive\Documents\Automasi\TAP_SV Ellips (1-23 September).xlsx'
SOURCE_SHEET_NAME = 'Custom report'

FILTER_YEAR = 2026
FILTER_MONTH = 9  # 9 = September. Set None kalau mau semua bulan.

# Khusus sumber SC: video yang produk PERTAMA-nya (nama / ID) mengandung salah satu kata kunci ini dilewati.
# Diisi dari kotak "Exclude produk" di app (huruf besar/kecil diabaikan).
EXCLUDE_KEYWORDS = ()
# ======================================================

SCOPES = ['https://www.googleapis.com/auth/spreadsheets']

def cussons_cek_formula(cols, r, rec):
    return f"=COUNTIF({cols['videoid']}:{cols['videoid']};{cols['videoid']}{r})"


def roster_cek_formula(rules):
    def formula(cols, r, rec):
        """Cek Database: VLOOKUP creator ke roster bulan video diupload."""
        today = datetime.date.today()
        ym = extract_year_month(rec['post_time']) or (today.year, today.month)
        roster = rules.roster_name(*ym).replace("'", "''")
        return f"=VLOOKUP({cols['creator']}{r};'{roster}'!$B:$B;1;0)"
    return formula


def roster_registered_formula(rules):
    """Cek ala OUJI: nama creator kalau ada di roster bulan upload, selain itu "Belum terdaftar"."""
    def formula(cols, r, rec):
        today = datetime.date.today()
        ym = extract_year_month(rec['post_time']) or (today.year, today.month)
        roster = rules.roster_name(*ym).replace("'", "''")
        b = f"{cols['creator']}{r}"
        first = getattr(rules, 'ROSTER_FIRST_ROW', 1)
        return (f'=IF(TRIM({b})="";"";IF(COUNTIF(\'{roster}\'!$B${first}:$B;TRIM({b}))>0;'
                f'TRIM({b});"Belum terdaftar"))')
    return formula


# ---------- PROFIL TARGET (Ellips, Cussons, NPURE) ----------
# Kolom VIDEO BANK beda antar client -- ELLIPS gak punya kolom "Cek"/"Product ID"
# terpisah, CUSSONS punya. Semua ini di-drive dari profil, bukan hardcode di logic.
TARGET_PROFILES = {
    '1tIG9FhUogXwBJK6YuzpT19nFlJs5EDfXA6EYQ493paE': {
        'name': 'ELLIPS',
        'video_bank_sheet': 'VIDEO BANK',
        'cols': {
            'creator': 'B', 'videoid': 'E', 'link': 'F', 'count': 'G',
            'uploaddate': 'H', 'day': 'I', 'month': 'J', 'year': 'K', 'product': 'L',
        },
        'has_cek_col': False,
        'has_product_id_col': False,
        'sc_roster_filter': False,  # sumber SC diambil semua, tanpa filter roster
        'sync_roster': True,
    },
    '1ZBOvn5fReBECSzgXrAS6SNuq7tWDaem9Cf_QhQN4b_8': {
        'name': 'CUSSONS',
        'video_bank_sheet': ' VIDEO BANK',  # PERHATIAN: ada spasi di depan nama tab
        'cols': {
            'creator': 'B', 'videoid': 'E', 'cek': 'F', 'link': 'G', 'count': 'H',
            'uploaddate': 'I', 'day': 'J', 'month': 'K', 'year': 'L',
            'gmv': 'M', 'product': 'N', 'productid': 'O',  # kolom GMV disisipin di M (TAP & SC, video lama naik kalau raw lebih besar)
        },
        'has_cek_col': True,
        'has_product_id_col': True,
        # sumber SC cuma ambil creator yang ada di roster bulan video itu diupload
        # (tab dari roster_sheet_name, mis. "Creator Performance PZ Cussons September'26")
        'sc_roster_filter': True,
        'product_filter': True,  # SC: produk pertama "TIDAK BISA DIAMBIL" (tab Product Bank Status) dilewati
        'sync_roster': True,
        'cek_formula': cussons_cek_formula,
    },
    npure_rules.SPREADSHEET_ID: {
        'name': 'NPURE',
        'video_bank_sheet': 'VIDEO BANK',
        # D = Cek Database (VLOOKUP roster bulan upload), L = PID, M = Product, N = GMV.
        # GMV (TAP & SC) diisi buat video baru; video lama diupdate kalau raw terbaru lebih besar.
        'cols': {
            'creator': 'B', 'cek': 'D', 'videoid': 'E', 'link': 'F', 'count': 'G',
            'uploaddate': 'H', 'day': 'I', 'month': 'J', 'year': 'K',
            'productid': 'L', 'product': 'M', 'gmv': 'N',
        },
        'has_cek_col': True,
        'has_product_id_col': True,
        'product_with_id': False,  # kolom Product = nama polos, ID-nya di kolom PID
        'sc_roster_filter': True,  # sumber SC cuma creator WEI (ada di roster bulan upload)
        'sync_roster': True,
        'cek_formula': roster_cek_formula(npure_rules),
    },
    # Blood: layout VIDEO BANK sama persis kayak NPURE (header baris 77), roster/week beda (blood_rules.py)
    blood_rules.SPREADSHEET_ID: {
        'name': 'BLOOD',
        'video_bank_sheet': 'VIDEO BANK',
        'cols': {
            'creator': 'B', 'cek': 'D', 'videoid': 'E', 'link': 'F', 'count': 'G',
            'uploaddate': 'H', 'day': 'I', 'month': 'J', 'year': 'K',
            'productid': 'L', 'product': 'M', 'gmv': 'N',
        },
        'has_cek_col': True,
        'has_product_id_col': True,
        'product_with_id': False,
        'sc_roster_filter': True,
        'sync_roster': True,
        'cek_formula': roster_cek_formula(blood_rules),
    },
    # OUJI: header baris 91. A = No urut (angka), gak ada kolom Product ID (Product = nama polos),
    # N/O/P = Views / Likes / Jumlah Engagement. Roster "Performa Creator (<Bulan>)" (ouji_rules.py).
    ouji_rules.SPREADSHEET_ID: {
        'name': 'OUJI',
        'video_bank_sheet': 'VIDEO BANK',
        'cols': {
            'no': 'A', 'creator': 'B', 'cek': 'C', 'videoid': 'E', 'link': 'F', 'count': 'G',
            'uploaddate': 'H', 'day': 'I', 'month': 'J', 'year': 'K', 'product': 'L', 'gmv': 'M',
        },
        'has_cek_col': True,
        'has_product_id_col': False,
        'sc_roster_filter': True,
        'sync_roster': True,
        'cek_formula': roster_registered_formula(ouji_rules),
    },
}

# TANGO: VIDEO BANK sama persis kayak Blood (header baris 77), roster/minggu lihat tango_rules.py
TARGET_PROFILES[tango_rules.SPREADSHEET_ID] = dict(TARGET_PROFILES[blood_rules.SPREADSHEET_ID], name='TANGO',
                                                   cek_formula=roster_cek_formula(tango_rules))

# Nama header (huruf kecil) tiap kunci kolom; nama pertama yang ada di baris header tab dipakai.
# Letak kolom dicari dari sini tiap import (fit_columns), jadi kolom yang digeser/disisipi tetap ketulis benar.
HEADER_NAMES = {
    'no': ('no',), 'creator': ('creator username',), 'cek': ('cek', 'cek database'), 'videoid': ('video id',),
    'link': ('video link',), 'count': ('count',), 'uploaddate': ('upload date',), 'day': ('date',),
    'month': ('month',), 'year': ('year',), 'gmv': ('gmv',), 'product': ('product',),
    'productid': ('product id', 'pid'), 'views': ('views',), 'likes': ('likes',),
    'engagement': ('jumlah engagement',),
}
OPTIONAL_COLS = ('views', 'likes', 'engagement')  # diisi kalau tabnya punya kolom ini

_PRODUCT_ID_RE = re.compile(r'\((\d{5,})\)\s*$')
# 'Products' SC = "Nama(ID),Nama(ID)" dan nama bisa ada komanya -> produk pertama = teks sampai "(ID)" pertama
_FIRST_PRODUCT_RE = re.compile(r'^\s*(.*?)\((\d{5,})\)')


def get_target_profile():
    profile = TARGET_PROFILES.get(TARGET_SPREADSHEET_ID)
    if profile is None:
        raise ValueError(
            f'TARGET_SPREADSHEET_ID "{TARGET_SPREADSHEET_ID}" belum ada di TARGET_PROFILES. '
            'Tambahin dulu profilnya (nama tab VIDEO BANK, kolom-kolomnya) sebelum run.'
        )
    return profile


def load_source_rows(path):
    """Baca semua baris dari file sumber, support .xlsx maupun .csv.
    Export dari TikTok kadang nyampe sebagai .csv (bukan .xlsx) walau nama
    filenya masih dianggap 'sumber xlsx' -- baca dua-duanya lewat jalur sama
    biar detect_source_type/read_tap_sv/read_sc_sv gak perlu peduli formatnya."""
    ext = Path(path).suffix.lower()
    if ext == '.csv':
        with open(path, newline='', encoding='utf-8-sig') as f:
            return [tuple(row) for row in csv.reader(f)]
    return read_rows(path, SOURCE_SHEET_NAME)  # streaming: file 57 MB 4 GB -> 0,4 GB RAM (lihat xlsx_rows.py)


def detect_source_type(path):
    """TAP_SV: nama file mengandung 'TAP_SV' / header row-0 langsung punya 'Video ID'.
       SC_SV: nama file mengandung 'SC_SV' / row-0 cuma metadata (tanggal), header di row index 2."""
    fname = Path(path).name.lower()
    if 'tap_sv' in fname or 'tap sv' in fname:
        return 'TAP'
    if 'sc_sv' in fname or 'sc sv' in fname:
        return 'SC'
    # fallback: intip isi file
    rows = load_source_rows(path)
    first_row = rows[0] if rows else None
    if first_row and 'Video ID' in first_row:
        return 'TAP'
    return 'SC'


def get_sheets_service():
    creds = service_account.Credentials.from_service_account_file(CREDENTIALS_FILE, scopes=SCOPES)
    return build('sheets', 'v4', credentials=creds)


def extract_year_month(value):
    if value is None:
        return None
    if isinstance(value, (datetime.datetime, datetime.date)):
        return value.year, value.month
    if isinstance(value, str):
        s = value.strip()
        for fmt in ('%Y-%m-%d %H:%M:%S', '%Y-%m-%d', '%Y/%m/%d %H:%M:%S', '%Y/%m/%d',
                    '%d/%m/%Y %H:%M:%S', '%d/%m/%Y', '%m/%d/%Y %H:%M:%S', '%m/%d/%Y %H:%M', '%m/%d/%Y'):
            try:
                dt = datetime.datetime.strptime(s[:19] if ' ' in s else s, fmt)
                return dt.year, dt.month
            except ValueError:
                continue
    return None


def to_serial_date(dt):
    if dt is None:
        return ''
    if isinstance(dt, str):
        s = dt.strip()
        for fmt in ('%Y-%m-%d %H:%M:%S', '%Y-%m-%d', '%Y/%m/%d %H:%M:%S', '%Y/%m/%d',
                    '%d/%m/%Y %H:%M:%S', '%d/%m/%Y', '%m/%d/%Y %H:%M:%S', '%m/%d/%Y %H:%M', '%m/%d/%Y'):
            try:
                dt = datetime.datetime.strptime(s, fmt)
                break
            except ValueError:
                continue
        else:
            return dt
    base = datetime.date(1899, 12, 30)
    d = dt.date() if isinstance(dt, datetime.datetime) else dt
    return (d - base).days


def extract_product_id_from_text(text):
    """Kalo nama produk udah ada '(ID)' di belakangnya (format gabungan), ambil ID-nya."""
    if not text:
        return ''
    m = _PRODUCT_ID_RE.search(str(text))
    return m.group(1) if m else ''


def get_creator_roster(service, sheet_name):
    """Cuma dipakai kalo source_type == SC dan profile.sc_roster_filter aktif."""
    try:
        result = service.spreadsheets().values().get(
            spreadsheetId=TARGET_SPREADSHEET_ID,
            range=f"'{sheet_name}'!B1:B5000"
        ).execute()
    except HttpError as e:
        raise ValueError(f'Tab roster "{sheet_name}" tidak ketemu / gagal dibaca: {e}')
    values = result.get('values', [])
    roster = set()
    for row in values:
        if row and row[0] and row[0].strip():
            v = row[0].strip().lower()
            if v not in ('creatorusername', 'username'):
                roster.add(v)
    return roster


MONTH_ABBR_ID = {
    1: 'JAN', 2: 'FEB', 3: 'MAR', 4: 'APR', 5: 'MEI', 6: 'JUN',
    7: 'JUL', 8: 'AGUS', 9: 'SEPT', 10: 'OKT', 11: 'NOV', 12: 'DES',
}


def roster_sheet_name(brand, year, month):
    """Nama tab roster creator per bulan -- beda pattern per brand.
    ELLIPS: 'GMV Creator [AGUS]' / CUSSONS: "Creator Performance PZ Cussons August'26"
    / NPURE: 'Creator Performance-August'."""
    if brand == 'ELLIPS':
        return f'GMV Creator [{MONTH_ABBR_ID[month]}]'
    if brand == 'NPURE':
        return npure_rules.roster_name(year, month)
    if brand in cutoff.BLOOD_LIKE:
        return cutoff.ROSTER_RULES[brand].roster_name(year, month)
    return cussons_month.roster_name(year, month)


def sync_creator_roster(service, spreadsheet_id, sheet_name, creator_names, first_row=1):
    """TAP-only: creator di TAP itu cuma creator yang kita handle sendiri (beda dari
    SC yang gabungan sama creator luar), jadi kalau ada creator baru yang belum
    tercatat di roster bulan itu berarti roster-nya belum di-update -- tambahin
    otomatis ke kolom B baris kosong paling bawah."""
    col = 'B'
    try:
        result = service.spreadsheets().values().get(
            spreadsheetId=spreadsheet_id, range=f"'{sheet_name}'!{col}:{col}"
        ).execute(num_retries=5)  # error 500/429 sementara dari Google diulang otomatis
    except HttpError as e:
        raise ValueError(f'Tab roster "{sheet_name}" tidak ketemu / gagal dibaca: {e}')
    values = result.get('values', [])

    existing = set()
    last_filled = first_row - 1
    for i, row in enumerate(values):
        v = row[0].strip() if row and row[0] else ''
        if i + 1 < first_row or not v or v.lower() == 'creatorusername':
            continue
        existing.add(v.lower())
        last_filled = i + 1

    seen = set()
    missing = []
    for name in creator_names:
        name = (name or '').strip()
        if not name or name.lower() in seen:
            continue
        seen.add(name.lower())
        if name.lower() not in existing:
            missing.append(name)

    if not missing:
        print(f'  Semua creator sudah ada di roster "{sheet_name}".')
        return

    start_row = last_filled + 1
    ensure_enough_rows(service, spreadsheet_id, sheet_name, start_row + len(missing) - 1)
    data = [{'range': f"'{sheet_name}'!{col}{start_row + i}", 'values': [[name]]}
            for i, name in enumerate(missing)]
    service.spreadsheets().values().batchUpdate(
        spreadsheetId=spreadsheet_id, body={'valueInputOption': 'USER_ENTERED', 'data': data}
    ).execute()
    print(f'  {len(missing)} creator baru ditambahin ke roster "{sheet_name}" '
          f'(baris {start_row}-{start_row + len(missing) - 1}): {", ".join(missing)}')


def sync_roster_from_records(service, spreadsheet_id, brand, records_with_date):
    """records_with_date: list of (creator_name, date_value). Dikelompokin per bulan,
    lalu di-sync ke tab roster masing-masing bulan."""
    groups = {}
    for creator, date_val in records_with_date:
        ym = extract_year_month(date_val)
        if ym is None:
            continue
        groups.setdefault(ym, []).append(creator)

    for (year, month), creators in groups.items():
        sheet_name = roster_sheet_name(brand, year, month)
        print(f'Cek roster creator TAP di "{sheet_name}"...')
        sync_creator_roster(service, spreadsheet_id, sheet_name, creators,
                            getattr(cutoff.ROSTER_RULES.get(brand), 'ROSTER_FIRST_ROW', 1))


def read_tap_sv(path):
    """Format TAP_SV: header di row 0, ada 'Video ID'/'Post time' langsung."""
    rows = load_source_rows(path)
    if not rows:
        raise ValueError('Sheet sumber kosong.')
    header = [str(h).strip() if h is not None else '' for h in rows[0]]

    def col_idx(name):
        return header.index(name) if name in header else -1

    i_creator = col_idx('Creator name')
    i_videoid = col_idx('Video ID')
    i_posttime = col_idx('Post time')
    i_product = col_idx('Product name')
    i_productid = col_idx('Product ID')
    i_gmv = col_idx('Affiliate video-attributed GMV')
    i_date = col_idx('Date')
    i_views, i_likes = col_idx('Video views'), col_idx('Video likes')

    missing = [n for n, i in [('Creator name', i_creator), ('Video ID', i_videoid),
                               ('Post time', i_posttime), ('Product name', i_product)] if i == -1]
    if missing:
        raise ValueError(f'Kolom berikut tidak ketemu di header: {", ".join(missing)}')

    data_rows = rows[1:]
    by_id = {}
    records = []
    dup_in_source = 0
    filtered_out_month = 0
    for row in data_rows:
        video_id_raw = row[i_videoid]
        if not video_id_raw or video_id_raw == '-':
            continue
        video_id = clean_id(video_id_raw)
        rec = by_id.get(video_id)
        if rec is not None:
            dup_in_source += 1
        else:
            post_time = row[i_posttime]
            # video di luar bulan filter tetap dibawa (buat update GMV), tapi gak boleh di-insert
            in_month = FILTER_MONTH is None or extract_year_month(post_time) == (FILTER_YEAR, FILTER_MONTH)
            filtered_out_month += not in_month
            rec = by_id[video_id] = {
                'in_month': in_month,
                'creator': str(row[i_creator] or '').strip(),
                'video_id': video_id,
                'post_time': post_time,
                'product': row[i_product] or '',
                'product_id': str(row[i_productid]).strip() if i_productid != -1 and row[i_productid] else '',
                '_gmv_lines': {},
                '_daily': {},
            }
            records.append(rec)
        # 1 video bisa banyak baris (1 per produk) -> GMV video = jumlah per baris unik (Date+Product)
        if i_gmv != -1:
            line_key = (row[i_date] if i_date != -1 else None, row[i_productid] if i_productid != -1 else row[i_product])
            rec['_gmv_lines'][line_key] = row[i_gmv]
        # Views/Likes per HARI, keulang sama di tiap produk tanggal itu -> per tanggal dihitung sekali, lalu dijumlah
        if i_views != -1 and i_likes != -1:
            day = row[i_date] if i_date != -1 else None
            old = rec['_daily'].get(day, (0.0, 0.0))
            rec['_daily'][day] = (max(old[0], to_number(row[i_views])), max(old[1], to_number(row[i_likes])))

    for rec in records:
        lines = rec.pop('_gmv_lines')
        rec['gmv'] = sum(to_number(v) for v in lines.values()) if lines else None
        daily = rec.pop('_daily')
        rec['views'] = sum(v for v, _ in daily.values()) if daily else None
        rec['likes'] = sum(lk for _, lk in daily.values()) if daily else None

    return records, dup_in_source, filtered_out_month


def read_sc_sv(path):
    """Format SC_SV beda template per brand -- header row-nya dicari otomatis
    (baris pertama di antara 5 baris awal yang punya kolom 'Video ID'):
      - Ellips: row0 = metadata (tanggal range), row1 kosong, header di row2.
        Kolom 'Products' bisa gabungan banyak produk -> ambil yg pertama, ID
        produk diekstrak dari teks "(angka)" di belakang nama produk.
      - Cussons: header langsung di row0, row1 = deskripsi tiap kolom (bukan
        data, dilewat otomatis krn Video ID-nya kosong). Kolom tanggalnya
        'Post date' (bukan 'Time'), dan produk udah 'Product ID' langsung
        tanpa nama produk."""
    rows = load_source_rows(path)
    if len(rows) < 2:
        raise ValueError('Sheet sumber kosong/kurang baris.')

    header = None
    for row in rows[:5]:
        cells = [str(c).strip() if c is not None else '' for c in row]
        if 'Video ID' in cells:
            header = cells
            header_row_idx = rows.index(row)
            break
    if header is None:
        raise ValueError('Baris header (yang punya kolom "Video ID") tidak ketemu di 5 baris pertama.')

    def col_idx(name):
        return header.index(name) if name in header else -1

    i_creator = col_idx('Creator name')
    i_videoid = col_idx('Video ID')
    i_time = col_idx('Time')
    if i_time == -1:
        i_time = col_idx('Post date')
    i_products = col_idx('Products')
    i_productid = col_idx('Product ID')
    i_gmv = col_idx('Video-attributed GMV (Rp)')
    i_views, i_likes = col_idx('Video views'), col_idx('Likes')  # SC: 1 baris = 1 video, total periode file

    missing = [n for n, i in [('Creator name', i_creator), ('Video ID', i_videoid)] if i == -1]
    if i_time == -1:
        missing.append('Time / Post date')
    if i_products == -1 and i_productid == -1:
        missing.append('Products / Product ID')
    if missing:
        raise ValueError(f'Kolom berikut tidak ketemu di header: {", ".join(missing)}')

    data_rows = rows[header_row_idx + 1:]
    seen = set()
    records = []
    dup_in_source = 0
    filtered_out_month = 0
    for row in data_rows:
        video_id_raw = row[i_videoid]
        if not video_id_raw or video_id_raw == '-':
            continue
        video_id = clean_id(video_id_raw)
        if video_id in seen:
            dup_in_source += 1
            continue
        seen.add(video_id)
        post_time = row[i_time]
        # video di luar bulan filter tetap dibawa (buat update GMV), tapi gak boleh di-insert
        in_month = FILTER_MONTH is None or extract_year_month(post_time) == (FILTER_YEAR, FILTER_MONTH)
        filtered_out_month += not in_month

        if i_products != -1:
            raw_products = str(row[i_products] or '')
            m = _FIRST_PRODUCT_RE.match(raw_products)
            if m:
                product_name, product_id = m.group(1).strip(), m.group(2)
            else:  # tanpa "(ID)": anggap dipisah koma
                product_name, product_id = raw_products.split(',')[0].strip(), ''
        else:
            raw_productid = row[i_productid] or ''
            product_id = str(raw_productid).split(',')[0].strip()
            product_name = ''
        if not product_id and i_productid != -1:
            # "Video Performance List": nama di 'Products' tanpa "(ID)", ID-nya di kolom 'Product ID' (urutan sama)
            product_id = str(row[i_productid] or '').split(',')[0].strip()

        records.append({
            'in_month': in_month,
            'creator': str(row[i_creator] or '').strip(),
            'video_id': video_id,
            'post_time': post_time,
            'product': product_name,
            'product_id': product_id,
            'gmv': to_number(row[i_gmv]) if i_gmv != -1 else None,
            'views': to_number(row[i_views]) if i_views != -1 else None,
            'likes': to_number(row[i_likes]) if i_likes != -1 else None,
        })

    return records, dup_in_source, filtered_out_month


def drop_keyword_products(records, keywords):
    """Buang video yang nama / ID produk pertamanya mengandung salah satu kata kunci (huruf besar/kecil diabaikan)."""
    kws = [k.strip().lower() for k in keywords if k.strip()]
    if not any(r['product'] for r in records):
        print('  PERHATIAN: file ini gak punya nama produk -- kata kunci cuma dicocokkan ke Product ID.')
    kept, hits = [], {}
    for r in records:
        text = f"{r['product']} {r['product_id']}".lower()
        k = next((k for k in kws if k in text), None)
        if k is None:
            kept.append(r)
        else:
            hits[k] = hits.get(k, 0) + 1
    print(f'{len(records) - len(kept)} video dilewati karena produk pertamanya kena kata kunci exclude'
          + (': ' + ', '.join(f'"{k}" {n}' for k, n in hits.items()) if hits else '.'))
    return kept


def clean_id(v):
    """Video ID dari file sumber -> string digit. int dari xlsx aman di-str();
    string dibersihin dari spasi & prefix '."""
    if isinstance(v, int):
        return str(v)
    return str(v).strip().lstrip("'").strip()


def id_exact(v):
    """Video ID sebagai string digit utuh, atau None kalau udah jadi angka (presisi hilang)."""
    if isinstance(v, str):
        s = v.strip().lstrip("'").strip()
        return s if s.isdigit() else None
    return None


def id_approx(v):
    """Kunci 15 digit signifikan. Video ID 19 digit yang dulu ketulis sebagai ANGKA di
    Sheets cuma nyisa ~15 digit depan (sisanya jadi 0), jadi exact match pasti gagal.
    Dua video beda yang 15 digit depannya sama praktis gak mungkin (beda < 10.000)."""
    try:
        if isinstance(v, str):
            s = v.strip().lstrip("'").strip()
            if not s.isdigit():
                return None
            v = s
        return f'{float(v):.14e}'
    except (TypeError, ValueError):
        return None


class ExistingIds:
    """Video ID yang udah ada di sheet: cocok exact (ID teks) atau lewat 15 digit
    depan (ID lama yang udah kesimpen jadi angka)."""

    def __init__(self):
        self.exact = set()
        self.approx = set()
        self.numeric_count = 0  # berapa ID di sheet yang kesimpen sebagai angka
        self.rows = {}  # kunci exact / approx -> nomor baris sheet (yang pertama)

    def add(self, v, row=None):
        ex = id_exact(v)
        if ex:
            self.exact.add(ex)
            self.rows.setdefault(ex, row)
        else:
            self.numeric_count += 1
        ap = id_approx(v)
        if ap:
            self.approx.add(ap)
            self.rows.setdefault(ap, row)

    def row_for(self, vid):
        return self.rows.get(vid) or self.rows.get(id_approx(vid))

    def match(self, vid):
        """'exact' / 'approx' / None."""
        if vid in self.exact:
            return 'exact'
        if id_approx(vid) in self.approx:
            return 'approx'
        return None

    def __len__(self):
        return len(self.exact) + self.numeric_count


def get_existing_video_ids(service, profile):
    col = profile['cols']['videoid']
    sheet = profile['video_bank_sheet']
    # UNFORMATTED biar ID yang kesimpen sebagai angka kebaca angka mentahnya,
    # bukan teks tampilan kayak "7.68056E+18".
    result = service.spreadsheets().values().get(
        spreadsheetId=TARGET_SPREADSHEET_ID,
        range=f"'{sheet}'!{col}:{col}",
        valueRenderOption='UNFORMATTED_VALUE'
    ).execute()
    values = result.get('values', [])

    # kalau ada beberapa baris berlabel "Video ID" berurutan, ambil yang paling bawah
    header_row = None
    for i, row in enumerate(values):
        v = row[0] if row else None
        if v == 'Video ID':
            header_row = i
        elif header_row is not None and v not in (None, ''):
            break
    if header_row is None:
        raise ValueError(f'Header "Video ID" tidak ketemu di kolom {col} sheet "{sheet}".')

    data_start = header_row + 1
    existing = ExistingIds()
    last_filled = data_start - 1
    for i in range(data_start, len(values)):
        vid = values[i][0] if values[i] else None
        if vid not in (None, ''):
            existing.add(vid, i + 1)
            last_filled = i

    return existing, data_start + 1, last_filled + 2


def fit_columns(profile, header_cells):
    """Ganti huruf di profile['cols'] dengan letak asli dari nama header tab (baris "Video ID"), dan tambah
    Views / Likes / Jumlah Engagement kalau kolomnya ada. Return pesan error kalau kolom wajib gak ketemu."""
    where = {}
    for j, name in enumerate(header_cells):
        where.setdefault(str(name).strip().lower(), get_column_letter(j + 1))
    cols, missing = {}, []
    for key in list(profile['cols']) + [k for k in OPTIONAL_COLS if k not in profile['cols']]:
        letter = next((where[n] for n in HEADER_NAMES[key] if n in where), None)
        if letter:
            cols[key] = letter
        elif key not in OPTIONAL_COLS:
            missing.append(HEADER_NAMES[key][0])
    if missing:
        return (f'Kolom berikut tidak ketemu di baris header tab "{profile["video_bank_sheet"]}": '
                + ', '.join(f'"{n}"' for n in missing) + '. Belum ada data yang ditulis.')
    if 'views' not in cols or 'likes' not in cols:
        cols.pop('engagement', None)  # rumusnya butuh dua-duanya
    profile['cols'] = cols
    return None


def ensure_enough_rows(service, spreadsheet_id, sheet_name, needed_last_row):
    """Grid sheet punya batas rowCount tetap -- kalau baris yang mau ditulis
    lewat batas itu, batchUpdate values bakal error 'exceeds grid limits'.
    Perbesar grid-nya dulu kalau perlu."""
    meta = service.spreadsheets().get(
        spreadsheetId=spreadsheet_id,
        fields='sheets(properties(sheetId,title,gridProperties(rowCount)))'
    ).execute()
    target = next((sh['properties'] for sh in meta.get('sheets', [])
                    if sh['properties']['title'] == sheet_name), None)
    if target is None:
        raise ValueError(f'Sheet "{sheet_name}" tidak ketemu waktu cek ukuran grid.')

    current_rows = target['gridProperties']['rowCount']
    if needed_last_row > current_rows:
        add_rows = needed_last_row - current_rows + 500
        service.spreadsheets().batchUpdate(
            spreadsheetId=spreadsheet_id,
            body={'requests': [{
                'appendDimension': {
                    'sheetId': target['sheetId'],
                    'dimension': 'ROWS',
                    'length': add_rows,
                }
            }]}
        ).execute()
        print(f'  Grid sheet "{sheet_name}" cuma {current_rows} baris, ditambah {add_rows} baris jadi {current_rows + add_rows}.')


def write_new_records(service, profile, to_insert, next_row, with_gmv=False):
    cols = profile['cols']
    sheet_ref = f"'{profile['video_bank_sheet']}'!"
    value_ranges = []

    for idx, rec in enumerate(to_insert):
        r = next_row + idx
        value_ranges.append({'range': f"{sheet_ref}{cols['creator']}{r}", 'values': [[rec['creator']]]})
        # prefix ' biar Sheets nyimpen sebagai TEKS -- kalau jadi angka, ID 19 digit
        # kepotong presisinya dan pengecekan duplikat berikutnya gagal
        value_ranges.append({'range': f"{sheet_ref}{cols['videoid']}{r}", 'values': [["'" + rec['video_id']]]})
        value_ranges.append({'range': f"{sheet_ref}{cols['uploaddate']}{r}", 'values': [[to_serial_date(rec['post_time'])]]})

        if profile['has_product_id_col']:
            pid = rec['product_id'] or extract_product_id_from_text(rec['product'])
            if rec['product']:
                product_text = f"{rec['product']}({pid})" if pid and profile.get('product_with_id', True) else rec['product']
            else:
                product_text = ''
            value_ranges.append({'range': f"{sheet_ref}{cols['product']}{r}", 'values': [[product_text]]})
            value_ranges.append({'range': f"{sheet_ref}{cols['productid']}{r}", 'values': [[f"'{pid}" if pid else '']]})
        else:
            value_ranges.append({'range': f"{sheet_ref}{cols['product']}{r}", 'values': [[rec['product']]]})

        value_ranges.append({
            'range': f"{sheet_ref}{cols['link']}{r}",
            'values': [[f"=CONCATENATE(\"https://www.tiktok.com/\";\"@\";{cols['creator']}{r};\"/\";\"video\";\"/\";{cols['videoid']}{r})"]]
        })
        value_ranges.append({'range': f"{sheet_ref}{cols['count']}{r}", 'values': [[f"=IF(ISBLANK({cols['videoid']}{r});0;1)"]]})
        value_ranges.append({'range': f"{sheet_ref}{cols['day']}{r}", 'values': [[f"=IF(${cols['uploaddate']}{r}=\"\";\"\";DAY(${cols['uploaddate']}{r}))"]]})
        value_ranges.append({'range': f"{sheet_ref}{cols['month']}{r}", 'values': [[f"=IF(${cols['uploaddate']}{r}=\"\";\"\";MONTH(${cols['uploaddate']}{r}))"]]})
        value_ranges.append({'range': f"{sheet_ref}{cols['year']}{r}", 'values': [[f"=IF(${cols['uploaddate']}{r}=\"\";\"\";YEAR(${cols['uploaddate']}{r}))"]]})

        if profile['has_cek_col']:
            value_ranges.append({'range': f"{sheet_ref}{cols['cek']}{r}", 'values': [[profile['cek_formula'](cols, r, rec)]]})
        if 'no' in cols:  # nomor urut lanjut dari baris data pertama (OUJI)
            value_ranges.append({'range': f"{sheet_ref}{cols['no']}{r}", 'values': [[r - profile['first_row'] + 1]]})
        for key in ('views', 'likes'):
            if key in cols:
                v = rec.get(key)
                value_ranges.append({'range': f"{sheet_ref}{cols[key]}{r}", 'values': [[v if v is not None else '']]})
        if 'engagement' in cols:
            v, lk = f"{cols['views']}{r}", f"{cols['likes']}{r}"
            value_ranges.append({'range': f"{sheet_ref}{cols['engagement']}{r}",
                                 'values': [[f'=IF({v}="";"";{v}+{lk})']]})

        if with_gmv:
            value_ranges.append({'range': f"{sheet_ref}{cols['gmv']}{r}", 'values': [[rec['gmv'] if rec['gmv'] is not None else '']]})

    entries_per_row = len(value_ranges) // len(to_insert) if to_insert else 0
    chunk_rows = 700
    for start in range(0, len(to_insert), chunk_rows):
        n = min(chunk_rows, len(to_insert) - start)
        chunk = value_ranges[start * entries_per_row: (start + n) * entries_per_row]
        service.spreadsheets().values().batchUpdate(
            spreadsheetId=TARGET_SPREADSHEET_ID,
            body={'valueInputOption': 'USER_ENTERED', 'data': chunk}
        ).execute()
        print(f'Tertulis {start + n}/{len(to_insert)} baris baru '
              f'(baris {next_row + start}-{next_row + start + n - 1}).')


def main():
    if not Path(SOURCE_XLSX_PATH).exists():
        print(f'ERROR: file tidak ketemu di path: {SOURCE_XLSX_PATH}')
        return

    profile = dict(get_target_profile())  # salinan: nama tab dari Setting / tab asli jangan nempel ke run berikutnya
    profile['video_bank_sheet'] = (cussons_month.setting(profile['name'], 'Tab Video Bank', FILTER_YEAR, FILTER_MONTH)
                                   or profile['video_bank_sheet'])
    source_type = detect_source_type(SOURCE_XLSX_PATH)
    print(f'Target terdeteksi: {profile["name"]}  |  Sumber terdeteksi: {source_type}')

    print('Membaca file sumber...')
    if source_type == 'TAP':
        records, dup_in_source, filtered_out_month = read_tap_sv(SOURCE_XLSX_PATH)
    else:
        records, dup_in_source, filtered_out_month = read_sc_sv(SOURCE_XLSX_PATH)
    all_records = records  # termasuk video di luar bulan filter -- cuma buat update GMV
    records = [r for r in all_records if r.get('in_month', True)]
    print(f'Ketemu {len(records)} video unik ({dup_in_source} duplikat dalam file sumber dibuang).')
    if FILTER_MONTH is not None:
        print(f'Filter bulan aktif ({FILTER_MONTH}/{FILTER_YEAR}): {filtered_out_month} video di luar bulan itu '
              'gak di-insert (GMV-nya tetap dicek kalau udah ada di sheet).')

    service = get_sheets_service()
    months = {ym for r in records if (ym := extract_year_month(r['post_time']))}
    profile['video_bank_sheet'], err = cutoff.check_month_tabs(service, TARGET_SPREADSHEET_ID, profile['name'], months,
                                                               profile['video_bank_sheet'])
    if err:
        print('ERROR: ' + err)
        return
    if source_type == 'SC' and profile.get('product_filter'):
        records = cussons_month.drop_blocked_products(service, TARGET_SPREADSHEET_ID, records, 'video')
    if source_type == 'SC' and EXCLUDE_KEYWORDS:
        records = drop_keyword_products(records, EXCLUDE_KEYWORDS)

    # {(tahun, bulan): set creator} -- roster diambil per bulan upload video
    rosters = None
    if source_type == 'SC':
        if not profile['sc_roster_filter']:
            print('PERINGATAN: sumber SC tapi filter roster target ini nonaktif, semua video diambil tanpa filter roster.')
        else:
            rosters = {}
            months = {ym for r in records if (ym := extract_year_month(r['post_time']))}
            for year, month in sorted(months):
                sheet_name = roster_sheet_name(profile['name'], year, month)
                rosters[(year, month)] = get_creator_roster(service, sheet_name)
                print(f'Ada {len(rosters[(year, month)])} creator di roster "{sheet_name}".')

    if source_type == 'TAP' and profile['sync_roster']:
        # Roster dulu, sebelum nulis data: kalau tab roster bulan itu belum ada, script
        # berhenti di sini. Dicek dari SEMUA creator di file (bukan cuma video baru)
        # biar creator dari baris yang udah pernah diinput tetap masuk roster pas re-run.
        print('Sinkronisasi roster creator (khusus sumber TAP)...')
        sync_roster_from_records(
            service, TARGET_SPREADSHEET_ID, profile['name'],
            [(r['creator'], r['post_time']) for r in records]
        )

    print('Ambil Video ID yang udah ada di VIDEO BANK...')
    existing_ids, data_start_sheet_row, next_row = get_existing_video_ids(service, profile)
    profile['first_row'] = data_start_sheet_row
    if profile['name'] != 'ELLIPS':  # header Ellips asli belum pernah dicek, jangan sampai salah blokir
        header_row = data_start_sheet_row - 1
        header = service.spreadsheets().values().get(
            spreadsheetId=TARGET_SPREADSHEET_ID, range=f"'{profile['video_bank_sheet']}'!{header_row}:{header_row}"
        ).execute().get('values', [[]])[0]
        err = fit_columns(profile, header)
        if err:
            print('ERROR: ' + err)
            return
        print('Kolom tujuan: ' + ', '.join(f'{k}={c}' for k, c in profile['cols'].items()))
    print(f'Ada {len(existing_ids)} Video ID yang udah ada di sheet.')
    if existing_ids.numeric_count:
        print(f'  PERHATIAN: {existing_ids.numeric_count} di antaranya kesimpen sebagai ANGKA '
              '(digit belakang udah hilang) -- dicocokkan lewat 15 digit depan.')

    not_in_roster = 0
    approx_matched = 0
    to_insert = []
    # (baris sheet, GMV raw terbaru) buat video yang udah ada -- dari SEMUA bulan di file
    gmv_items = [(existing_ids.row_for(r['video_id']), r['gmv']) for r in all_records
                 if r['gmv'] is not None and existing_ids.match(r['video_id'])]
    for r in records:
        m = existing_ids.match(r['video_id'])
        if m is not None:
            approx_matched += m == 'approx'
            continue
        if rosters is not None:
            roster = rosters.get(extract_year_month(r['post_time']), set())
            if r['creator'].strip().lower() not in roster:
                not_in_roster += 1
                continue
        to_insert.append(r)

    already_exists = len(records) - len(to_insert) - not_in_roster
    if approx_matched:
        print(f'{approx_matched} video dianggap sudah ada lewat cocok 15 digit depan (ID lama berbentuk angka).')

    # GMV video lama: ambil yang paling besar antara isi sheet vs raw terbaru, TAP maupun SC (khusus profil
    # yang punya kolom GMV). Filter creator/produk SC cuma buat video baru; yang udah ada di sheet tetap diupdate.
    with_gmv = False
    if 'gmv' in profile['cols']:
        print('\nCek GMV video yang sudah ada...')
        with_gmv = update_existing_gmv(service, TARGET_SPREADSHEET_ID, profile['video_bank_sheet'],
                                       profile['cols']['gmv'], data_start_sheet_row, gmv_items)
    # Views/Likes video lama: sama kayak GMV, angka yang lebih besar menang
    for key, label in (('views', 'Views'), ('likes', 'Likes')):
        if key in profile['cols']:
            items = [(existing_ids.row_for(r['video_id']), r[key]) for r in all_records
                     if r.get(key) is not None and existing_ids.match(r['video_id'])]
            update_existing_gmv(service, TARGET_SPREADSHEET_ID, profile['video_bank_sheet'],
                                profile['cols'][key], data_start_sheet_row, items, label)

    if not to_insert:
        msg = f'\nTidak ada video baru. ({already_exists} sudah ada di sheet'
        if rosters is not None:
            msg += f', {not_in_roster} creator-nya bukan roster'
        msg += ')'
        print(msg)
        return

    print(f'\n{len(to_insert)} video baru akan ditambahkan ke baris {next_row}-{next_row + len(to_insert) - 1}.')
    extra = f', {not_in_roster} dilewati karena bukan roster' if rosters is not None else ''
    print(f'{already_exists} dilewati karena sudah ada di sheet{extra}.')
    ensure_enough_rows(service, TARGET_SPREADSHEET_ID, profile['video_bank_sheet'], next_row + len(to_insert) - 1)
    print('Menulis ke Google Sheets...')
    write_new_records(service, profile, to_insert, next_row, with_gmv)

    print(f'\nSELESAI. {len(to_insert)} video baru ditambahkan.')


if __name__ == '__main__':
    main()
