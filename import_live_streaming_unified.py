"""
IMPORT LIVE STREAMING - UNIFIED (Ellips, Cussons & NPURE)
================================================================================
Satu script buat kedua client. Mapping kolom LIVE STREAMING-nya SAMA PERSIS
antara Ellips & Cussons (B=Creator, D=Room ID, E=Count formula, F=Live Date,
J/K/L=Date/Month/Year formula) -- bedanya cuma nama tab & Cussons punya kolom
"Cek" (C) tambahan yang VLOOKUP ke roster creator, TAPI itu formula otomatis,
script gak perlu nulis situ.

NPURE: tab "Live Streaming" (header baris 76), kolom sama + C "cek" (VLOOKUP ke
"Creator Performance-<Bulan>", ditulis script karena baris baru kosong) + M "GMV"
(cuma GMV yang diisi, Views/Like/dst gak ada di tab itu). Creator baru otomatis
ditambah ke roster kayak brand lain; tab roster bulan Live Date-nya harus udah ada.

ELLIPS juga diisi kolom Views / Like / Comment / GMV / Product (lihat METRICS)
-- posisi kolomnya dicari dari nama header di tab, bukan huruf yang di-hardcode.
Kalau header di sheet / file sumber gak ketemu, script berhenti sebelum nulis.

CARA PAKAI:
1. Isi TARGET_SPREADSHEET_ID (pilih salah satu dari TARGET_PROFILES) dan
   SOURCE_XLSX_PATH di bawah.
2. python import_live_streaming_unified.py
"""

import datetime
from pathlib import Path

import blood_rules
import cussons_month
import cutoff
import npure_rules
import tango_rules
from gmv_update import update_existing_gmv
from xlsx_rows import read_rows
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError

# ============== KONFIGURASI -- ISI INI ==============
CREDENTIALS_FILE = 'credentials.json'

# TARGET_SPREADSHEET_ID = '1ZBOvn5fReBECSzgXrAS6SNuq7tWDaem9Cf_QhQN4b_8'  # Cussons
# TARGET_SPREADSHEET_ID = '1DDTEyL4L1Pyn72PejKN0_rZauyYz9Tjf1-XCD77QE_Q'  # NPURE
TARGET_SPREADSHEET_ID = '1tIG9FhUogXwBJK6YuzpT19nFlJs5EDfXA6EYQ493paE'  # Ellips

SOURCE_XLSX_PATH = r'C:\Users\Subhan\OneDrive\Documents\Automasi\TAP_LS Ellips (1-23 September).xlsx'
SOURCE_SHEET_NAME = 'Custom report'

FILTER_YEAR = 2026
FILTER_MONTH = 9  # 9 = September. Set None kalau mau semua bulan.
# ======================================================

SCOPES = ['https://www.googleapis.com/auth/spreadsheets']

TARGET_PROFILES = {
    '1tIG9FhUogXwBJK6YuzpT19nFlJs5EDfXA6EYQ493paE': {
        'name': 'ELLIPS',
        'sheet': 'Live Streaming',
        'has_live_start_end': True,  # G=Live Start, H=End, I=Duration
        'extra_metrics': True,  # Views/Like/Comment/GMV/Product (lihat METRICS)
    },
    '1ZBOvn5fReBECSzgXrAS6SNuq7tWDaem9Cf_QhQN4b_8': {
        'name': 'CUSSONS',
        'sheet': 'LIVE STREAMING',
        'has_live_start_end': True,  # G=Live Start, H=End, I=Duration
        'extra_metrics': True,
        'metrics': ('gmv',),  # tab Cussons cuma punya kolom GMV (M)
        'update_gmv': True,  # room lama: GMV diupdate kalau raw terbaru lebih besar
    },
    npure_rules.SPREADSHEET_ID: {
        'name': 'NPURE',
        'sheet': 'Live Streaming',
        'has_live_start_end': True,
        'extra_metrics': True,
        'metrics': ('gmv',),  # tab NPURE cuma punya kolom GMV (Views/Like/dst gak ada)
        'update_gmv': True,  # room lama: GMV diupdate kalau raw terbaru lebih besar
        'cek_col': 'C',  # VLOOKUP creator ke roster bulan Live Date (baris baru kosong, jadi ditulis di sini)
        'date_pattern': 'dd"-"mm"-"yyyy',
    },
    # Blood: layout Live Streaming sama persis kayak NPURE (header baris 76, kolom A-M)
    blood_rules.SPREADSHEET_ID: {
        'name': 'BLOOD',
        'sheet': 'Live Streaming',
        'has_live_start_end': True,
        'extra_metrics': True,
        'metrics': ('gmv',),
        'update_gmv': True,
        'cek_col': 'C',  # VLOOKUP creator ke roster bulan Live Date (baris baru kosong, jadi ditulis di sini)
        'date_pattern': 'dd"-"mm"-"yyyy',
    },
}
# TANGO: Live Streaming sama persis kayak Blood (header baris 76), roster/minggu lihat tango_rules.py
TARGET_PROFILES[tango_rules.SPREADSHEET_ID] = dict(TARGET_PROFILES[blood_rules.SPREADSHEET_ID], name='TANGO')

# Kolom metrik tambahan. Posisi kolom tujuan DICARI dari nama header di baris
# header tab Live Streaming (baris yang sama dengan "Live Room ID"), jadi gak
# tergantung huruf kolom. Nama dicocokkan case-insensitive.
#   key: (kandidat header di sheet tujuan, kandidat header di file TAP_LS, agregasi)
# Agregasi kalau 1 room muncul di beberapa baris file sumber:
#   'max' = metrik level room yang keulang tiap baris (views/like/comment)
#   'sum' = dijumlah per baris unik (Date+Product) -> GMV
#   'list' = gabung nama produk unik, dipisah koma (angka -> ambil max)
METRICS = {
    'views': (['views', 'view', 'live views', 'viewers'],
              ['LIVE views', 'Views', 'Viewers'], 'max'),
    'likes': (['like', 'likes', 'live likes'],
              ['LIVE likes', 'Likes'], 'max'),
    'comments': (['comment', 'comments', 'live comments'],
                 ['LIVE comments', 'Comments'], 'max'),
    'gmv': (['gmv', 'live gmv'],
            ['Creator LIVE-attributed GMV', 'Affiliate LIVE GMV', 'LIVE GMV', 'GMV'], 'sum'),
    'product': (['product', 'products', 'produk', 'product name'],
                ['Product name', 'Products', 'Product'], 'list'),
}
# Metrik yang boleh gak ada di file sumber (export TikTok kadang gak nyertain) --
# kalau gak ketemu, kolomnya dikosongin aja, script gak berhenti.
OPTIONAL_METRICS = {'comments'}

# Mapping kolom -- sama untuk semua target (kalau ada client baru dgn mapping
# beda, tinggal tambah override per-profile di sini).
COLS = {'creator': 'B', 'roomid': 'D', 'count': 'E', 'livedate': 'F',
        'livestart': 'G', 'liveend': 'H', 'duration': 'I',
        'day': 'J', 'month': 'K', 'year': 'L'}


def get_target_profile():
    profile = TARGET_PROFILES.get(TARGET_SPREADSHEET_ID)
    if profile is None:
        raise ValueError(
            f'TARGET_SPREADSHEET_ID "{TARGET_SPREADSHEET_ID}" belum ada di TARGET_PROFILES. '
            'Tambahin dulu profilnya (nama tab Live Streaming) sebelum run.'
        )
    return profile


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
        for fmt in ('%Y-%m-%d %H:%M:%S', '%Y-%m-%d', '%d/%m/%Y %H:%M:%S', '%d/%m/%Y'):
            try:
                dt = datetime.datetime.strptime(s[:19] if ' ' in s else s, fmt)
                return dt.year, dt.month
            except ValueError:
                continue
    return None


def parse_live_time_info(s):
    """'LIVE time info' formatnya 2 datetime nempel jadi satu string, dipisah 1 strip,
    masing-masing PERSIS 19 karakter ('YYYY-MM-DD HH:MM:SS'), misal:
    '2026-08-19 11:06:52-2026-08-19 14:02:18' -> (start, end)."""
    if not s or not isinstance(s, str):
        return None, None
    s = s.strip()
    if len(s) < 39:
        return None, None
    start_str, end_str = s[:19], s[20:39]
    try:
        start_dt = datetime.datetime.strptime(start_str, '%Y-%m-%d %H:%M:%S')
        end_dt = datetime.datetime.strptime(end_str, '%Y-%m-%d %H:%M:%S')
        return start_dt, end_dt
    except ValueError:
        return None, None


def time_fraction(dt):
    """Konversi jam:menit:detik jadi pecahan hari (format TIME asli Google Sheets)."""
    if dt is None:
        return ''
    return (dt.hour * 3600 + dt.minute * 60 + dt.second) / 86400


def duration_fraction(start_dt, end_dt):
    if start_dt is None or end_dt is None:
        return ''
    delta = end_dt - start_dt
    return delta.total_seconds() / 86400


def to_number(v):
    """Angka dari export TikTok: bisa int/float, 'Rp1.234.567', '1,234', '12.5'."""
    if v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace('Rp', '').replace(' ', '')
    if s in ('', '-', '--'):
        return 0.0
    if ',' in s and '.' in s:
        if s.rfind(',') > s.rfind('.'):
            s = s.replace('.', '').replace(',', '.')
        else:
            s = s.replace(',', '')
    elif s.count('.') > 1 or (s.count('.') == 1 and len(s.split('.')[1]) == 3):
        s = s.replace('.', '')
    elif ',' in s and len(s.split(',')[-1]) == 3:
        s = s.replace(',', '')
    else:
        s = s.replace(',', '.')
    try:
        return float(s)
    except ValueError:
        return 0.0


def is_number_like(v):
    if isinstance(v, (int, float)):
        return True
    s = str(v).strip().replace('Rp', '').replace('.', '').replace(',', '')
    return s.isdigit()


def normalize_header(name):
    return ' '.join(str(name or '').split()).lower()


def resolve_source_metric_cols(header):
    """Return {metric_key: index kolom di file sumber}. Error kalau ada yang gak ketemu."""
    by_norm = {}
    for i, h in enumerate(header):
        by_norm.setdefault(normalize_header(h), i)
    cols, missing = {}, []
    for key, (_, src_names, _) in METRICS.items():
        idx = next((by_norm[normalize_header(n)] for n in src_names if normalize_header(n) in by_norm), None)
        if idx is not None:
            cols[key] = idx
        elif key in OPTIONAL_METRICS:
            print(f'  Catatan: kolom "{" / ".join(src_names)}" gak ada di file sumber -- {key} dikosongin.')
        else:
            missing.append(' / '.join(src_names))
    if missing:
        raise ValueError(
            f'Kolom metrik berikut tidak ketemu di file sumber: {"; ".join(missing)}.\n'
            f'Header yang ada: {header}\n'
            'Tambahin nama header yang bener ke METRICS di script ini.'
        )
    return cols


def finalize_metrics(acc):
    out = {}
    for key, (_, _, agg) in METRICS.items():
        vals = acc.get(key, [])
        if agg == 'max':
            out[key] = max((to_number(v) for v in vals), default='')
        elif agg == 'sum':
            # dijumlah per baris unik (Date+Product) biar baris dobel persis gak kehitung 2x
            lines = acc.get(f'{key}__lines', {})
            out[key] = sum(to_number(v) for v in lines.values()) if lines else ''
        else:
            vals = [v for v in vals if v not in (None, '', '-')]
            if vals and all(is_number_like(v) for v in vals):
                out[key] = max(to_number(v) for v in vals)
            else:
                uniq = list(dict.fromkeys(str(v).strip() for v in vals))
                out[key] = ', '.join(uniq)
    return out


def parse_sc_time(v):
    """'LIVE start/end time' export SC: '10/26/2026 17:27' (bulan/tanggal/tahun) atau datetime."""
    if isinstance(v, datetime.datetime):
        return v
    s = str(v or '').strip()
    for fmt in ('%m/%d/%Y %H:%M', '%m/%d/%Y %H:%M:%S', '%Y-%m-%d %H:%M:%S', '%Y-%m-%d %H:%M'):
        try:
            return datetime.datetime.strptime(s, fmt)
        except ValueError:
            continue
    return None


def read_sc_rows(rows, header_idx):
    """Export SC LS (bukan TAP): header 'LIVE ID' / 'LIVE start time' / 'LIVE end time',
    baris di bawahnya deskripsi kolom (LIVE ID kosong, dilewati). Isinya campur creator
    luar, jadi main() nyaring lewat roster. GMV = 'Creator LIVE-attributed GMV' ("Rp13.899.595"), 1 baris per room."""
    header = [str(h).strip() if h is not None else '' for h in rows[header_idx]]
    names = ('Creator name', 'LIVE ID', 'LIVE start time', 'LIVE end time')
    missing = [n for n in names if n not in header]
    if missing:
        raise ValueError(f'Kolom berikut tidak ketemu di header SC: {", ".join(missing)}')
    i_creator, i_id, i_start, i_end = (header.index(n) for n in names)
    i_gmv = header.index('Creator LIVE-attributed GMV') if 'Creator LIVE-attributed GMV' in header else -1

    seen, records, dup_in_source, filtered_out_month = set(), [], 0, 0
    for row in rows[header_idx + 1:]:
        room_id = str(row[i_id] or '').strip().lstrip("'")
        if not room_id or room_id == '-':
            continue
        if room_id in seen:
            dup_in_source += 1
            continue
        seen.add(room_id)
        start, end = parse_sc_time(row[i_start]), parse_sc_time(row[i_end])
        in_month = FILTER_MONTH is None or (start is not None and (start.year, start.month) == (FILTER_YEAR, FILTER_MONTH))
        filtered_out_month += not in_month
        records.append({'in_month': in_month, 'creator': str(row[i_creator] or '').strip(), 'room_id': room_id,
                        'live_date': start, 'live_start_dt': start, 'live_end_dt': end,
                        'metrics': {'gmv': to_number(row[i_gmv])} if i_gmv != -1 else {}})
    return records, dup_in_source, filtered_out_month


def read_roster(service, sheet_name):
    """Creator WEI bulan itu = isi kolom B tab roster (huruf kecil). Baris judul ikut kebaca, gak masalah."""
    try:
        values = service.spreadsheets().values().get(
            spreadsheetId=TARGET_SPREADSHEET_ID, range=f"'{sheet_name}'!B:B"
        ).execute(num_retries=5).get('values', [])
    except HttpError as e:
        raise ValueError(f'Tab roster "{sheet_name}" tidak ketemu / gagal dibaca: {e}')
    return {str(row[0]).strip().lower() for row in values if row and str(row[0]).strip()}


def read_source_file(path, profile):
    """Return (records, dup, di luar bulan, 'TAP'/'SC'). Jenis sumber dari header: SC punya 'LIVE ID'."""
    rows = read_rows(path, SOURCE_SHEET_NAME)  # streaming, hemat RAM (lihat xlsx_rows.py); tab gak ada -> tab pertama
    if not rows:
        raise ValueError('Sheet sumber kosong.')
    for i, row in enumerate(rows[:5]):
        cells = {str(c).strip() for c in row if c is not None}
        if 'LIVE ID' in cells and 'Livestream room ID' not in cells:
            return read_sc_rows(rows, i) + ('SC',)
    header = [str(h).strip() if h is not None else '' for h in rows[0]]

    def col_idx(name):
        return header.index(name) if name in header else -1

    i_creator = col_idx('Creator name')
    i_roomid = col_idx('Livestream room ID')
    i_livedate = col_idx('LIVE time info')

    missing = [n for n, i in [('Creator name', i_creator), ('Livestream room ID', i_roomid),
                               ('LIVE time info', i_livedate)] if i == -1]
    if missing:
        raise ValueError(f'Kolom berikut tidak ketemu di header: {", ".join(missing)}')

    metric_cols = resolve_source_metric_cols(header) if profile['extra_metrics'] else {}
    i_product = metric_cols.get('product')

    def cell(row, i):
        return row[i] if i is not None and i < len(row) else None

    data_rows = rows[1:]
    by_room = {}
    records = []
    dup_in_source = 0
    filtered_out_month = 0
    for row in data_rows:
        room_id_raw = row[i_roomid]
        date_cell = row[0]
        if not room_id_raw or room_id_raw == '-' or date_cell == 'Summary':
            continue
        room_id = str(room_id_raw).strip()
        rec = by_room.get(room_id)
        if rec is not None:
            dup_in_source += 1
        else:
            live_date = row[i_livedate]
            # room di luar bulan filter tetap dibawa (buat update GMV), tapi gak boleh di-insert
            in_month = FILTER_MONTH is None or extract_year_month(live_date) == (FILTER_YEAR, FILTER_MONTH)
            filtered_out_month += not in_month
            live_start_dt, live_end_dt = parse_live_time_info(live_date)
            rec = {
                'in_month': in_month,
                'creator': str(row[i_creator] or '').strip(),
                'room_id': room_id,
                'live_date': live_date,
                'live_start_dt': live_start_dt,
                'live_end_dt': live_end_dt,
                '_acc': {},
            }
            by_room[room_id] = rec
            records.append(rec)

        # kumpulin metrik dari SEMUA baris room ini (1 room bisa beberapa baris produk)
        acc = rec['_acc']
        line_key = (str(date_cell), str(cell(row, i_product)))
        for key, i in metric_cols.items():
            val = cell(row, i)
            acc.setdefault(key, []).append(val)
            if METRICS[key][2] == 'sum':
                acc.setdefault(f'{key}__lines', {})[line_key] = val

    for rec in records:
        rec['metrics'] = finalize_metrics(rec.pop('_acc')) if metric_cols else {}

    return records, dup_in_source, filtered_out_month, 'TAP'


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


def room_id_exact(v):
    """Room ID sebagai string digit utuh, atau None kalau udah jadi angka (presisi hilang)."""
    if isinstance(v, str):
        s = v.strip().lstrip("'").strip()
        return s if s.isdigit() else None
    return None


def room_id_approx(v):
    """Kunci 15 digit signifikan. Room ID 19 digit yang dulu ketulis sebagai ANGKA di
    Sheets cuma nyisa ~15 digit depan (sisanya jadi 0), jadi exact match pasti gagal.
    Dua room beda yang 15 digit depannya sama praktis gak mungkin (beda < 10.000)."""
    try:
        if isinstance(v, str):
            s = v.strip().lstrip("'").strip()
            if not s.isdigit():
                return None
            v = s
        return f'{float(v):.14e}'
    except (TypeError, ValueError):
        return None


class ExistingRoomIds:
    """Room ID yang udah ada di sheet: cocok exact (ID teks) atau lewat 15 digit
    depan (ID lama yang udah kesimpen jadi angka)."""

    def __init__(self):
        self.exact = set()
        self.approx = set()
        self.numeric_count = 0  # berapa ID di sheet yang kesimpen sebagai angka
        self.rows = {}  # kunci exact / approx -> nomor baris sheet (yang pertama)

    def add(self, v, row=None):
        ex = room_id_exact(v)
        if ex:
            self.exact.add(ex)
            self.rows.setdefault(ex, row)
        else:
            self.numeric_count += 1
        ap = room_id_approx(v)
        if ap:
            self.approx.add(ap)
            self.rows.setdefault(ap, row)

    def row_for(self, room_id):
        return self.rows.get(room_id) or self.rows.get(room_id_approx(room_id))

    def match(self, room_id):
        """'exact' / 'approx' / None."""
        if room_id in self.exact:
            return 'exact'
        if room_id_approx(room_id) in self.approx:
            return 'approx'
        return None

    def __len__(self):
        return len(self.exact) + self.numeric_count


def get_existing_room_ids(service, profile):
    sheet = profile['sheet']
    # UNFORMATTED biar ID yang kesimpen sebagai angka kebaca angka mentahnya,
    # bukan teks tampilan kayak "7.68056E+18".
    result = service.spreadsheets().values().get(
        spreadsheetId=TARGET_SPREADSHEET_ID,
        range=f"'{sheet}'!{COLS['roomid']}:{COLS['roomid']}",
        valueRenderOption='UNFORMATTED_VALUE'
    ).execute()
    values = result.get('values', [])

    # Tab bisa punya lebih dari 1 baris berlabel "Live Room ID" berurutan (mis. baris
    # ringkasan di atas header asli, kayak Ellips baris 75 & 76) -- ambil yang PALING
    # BAWAH sebelum data mulai, karena header metrik (views/GMV/...) ada di situ.
    header_row = None
    for i, row in enumerate(values):
        v = row[0] if row else None
        if v == 'Live Room ID':
            header_row = i
        elif header_row is not None and v not in (None, ''):
            break
    if header_row is None:
        raise ValueError(f'Header "Live Room ID" tidak ketemu di kolom {COLS["roomid"]} sheet "{sheet}".')

    data_start = header_row + 1
    existing = ExistingRoomIds()
    last_filled = data_start - 1
    for i in range(data_start, len(values)):
        rid = values[i][0] if values[i] else None
        if rid not in (None, ''):
            existing.add(rid, i + 1)
            last_filled = i

    return existing, data_start + 1, last_filled + 2


def num_to_col_letter(n):
    s = ''
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def get_metric_target_cols(service, profile, header_row_num):
    """Cari huruf kolom Views/Like/Comment/GMV/Product dari baris header tab tujuan."""
    sheet = profile['sheet']
    result = service.spreadsheets().values().get(
        spreadsheetId=TARGET_SPREADSHEET_ID, range=f"'{sheet}'!{header_row_num}:{header_row_num}"
    ).execute()
    header = (result.get('values') or [[]])[0]
    by_norm = {}
    for i, h in enumerate(header):
        by_norm.setdefault(normalize_header(h), i)

    cols, missing = {}, []
    for key, (target_names, _, _) in METRICS.items():
        if key not in profile.get('metrics', METRICS):
            continue
        idx = next((by_norm[n] for n in target_names if n in by_norm), None)
        if idx is not None:
            cols[key] = num_to_col_letter(idx + 1)
        elif key not in OPTIONAL_METRICS:
            missing.append(' / '.join(target_names))
    if missing:
        raise ValueError(
            f'Header kolom berikut tidak ketemu di baris {header_row_num} tab "{sheet}": {"; ".join(missing)}.\n'
            f'Header yang ada: {header}'
        )
    return cols


def to_serial_date(dt):
    if dt is None:
        return ''
    if isinstance(dt, str):
        for fmt in ('%Y-%m-%d %H:%M:%S', '%Y-%m-%d'):
            try:
                dt = datetime.datetime.strptime(dt[:19], fmt)
                break
            except ValueError:
                continue
        else:
            return dt
    base = datetime.date(1899, 12, 30)
    d = dt.date() if isinstance(dt, datetime.datetime) else dt
    return (d - base).days


def get_sheet_id(service, sheet_name):
    meta = service.spreadsheets().get(spreadsheetId=TARGET_SPREADSHEET_ID, fields='sheets.properties').execute()
    for sh in meta['sheets']:
        if sh['properties']['title'] == sheet_name:
            return sh['properties']['sheetId']
    raise ValueError(f'Sheet "{sheet_name}" tidak ketemu.')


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


def col_letter_to_num(letters):
    n = 0
    for c in letters:
        n = n * 26 + (ord(c) - 64)
    return n


def ensure_date_time_formats(service, profile, next_row, last_row):
    """Pastiin kolom Live Date ke-format DATE, dan Live Start/End/Duration (kalau ada)
    ke-format TIME -- biar gak ke-render angka mentah kayak '46182'."""
    sheet_id = get_sheet_id(service, profile['sheet'])
    requests = []

    def fmt_request(col_letter, fmt_type, pattern):
        c = col_letter_to_num(col_letter) - 1
        requests.append({
            'repeatCell': {
                'range': {'sheetId': sheet_id, 'startRowIndex': next_row - 1, 'endRowIndex': last_row,
                          'startColumnIndex': c, 'endColumnIndex': c + 1},
                'cell': {'userEnteredFormat': {'numberFormat': {'type': fmt_type, 'pattern': pattern}}},
                'fields': 'userEnteredFormat.numberFormat'
            }
        })

    fmt_request(COLS['livedate'], 'DATE', profile.get('date_pattern', 'yyyy-mm-dd'))
    if profile['has_live_start_end']:
        fmt_request(COLS['livestart'], 'TIME', 'hh:mm:ss')
        fmt_request(COLS['liveend'], 'TIME', 'hh:mm:ss')
        fmt_request(COLS['duration'], 'TIME', '[h]:mm:ss')

    service.spreadsheets().batchUpdate(spreadsheetId=TARGET_SPREADSHEET_ID, body={'requests': requests}).execute()


def write_new_records(service, profile, to_insert, next_row, metric_target_cols):
    sheet_ref = f"'{profile['sheet']}'!"
    value_ranges = []

    for idx, rec in enumerate(to_insert):
        r = next_row + idx
        for key, col in metric_target_cols.items():
            value_ranges.append({'range': f"{sheet_ref}{col}{r}", 'values': [[rec['metrics'].get(key, '')]]})
        value_ranges.append({'range': f"{sheet_ref}{COLS['creator']}{r}", 'values': [[rec['creator']]]})
        # prefix ' biar Sheets nyimpen sebagai TEKS -- kalau jadi angka, ID 19 digit
        # kepotong presisinya dan pengecekan duplikat berikutnya gagal
        value_ranges.append({'range': f"{sheet_ref}{COLS['roomid']}{r}", 'values': [["'" + rec['room_id']]]})
        value_ranges.append({'range': f"{sheet_ref}{COLS['livedate']}{r}", 'values': [[to_serial_date(rec['live_date'])]]})
        value_ranges.append({'range': f"{sheet_ref}{COLS['count']}{r}", 'values': [[f"=IF({COLS['roomid']}{r}=\"\";0;1)"]]})
        value_ranges.append({'range': f"{sheet_ref}{COLS['day']}{r}", 'values': [[f"=IF(${COLS['livedate']}{r}=\"\";\"\";DAY(${COLS['livedate']}{r}))"]]})
        value_ranges.append({'range': f"{sheet_ref}{COLS['month']}{r}", 'values': [[f"=IF(${COLS['livedate']}{r}=\"\";\"\";MONTH(${COLS['livedate']}{r}))"]]})
        value_ranges.append({'range': f"{sheet_ref}{COLS['year']}{r}", 'values': [[f"=IF(${COLS['livedate']}{r}=\"\";\"\";YEAR(${COLS['livedate']}{r}))"]]})
        if profile.get('cek_col'):
            today = datetime.date.today()
            ym = extract_year_month(rec['live_date']) or (today.year, today.month)
            roster = roster_sheet_name(profile['name'], *ym).replace("'", "''")
            value_ranges.append({'range': f"{sheet_ref}{profile['cek_col']}{r}",
                                 'values': [[f"=VLOOKUP({COLS['creator']}{r};'{roster}'!$B:$B;1;0)"]]})

        if profile['has_live_start_end']:
            value_ranges.append({'range': f"{sheet_ref}{COLS['livestart']}{r}", 'values': [[time_fraction(rec.get('live_start_dt'))]]})
            value_ranges.append({'range': f"{sheet_ref}{COLS['liveend']}{r}", 'values': [[time_fraction(rec.get('live_end_dt'))]]})
            value_ranges.append({'range': f"{sheet_ref}{COLS['duration']}{r}", 'values': [[duration_fraction(rec.get('live_start_dt'), rec.get('live_end_dt'))]]})

    entries_per_row = len(value_ranges) // len(to_insert)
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

    ensure_date_time_formats(service, profile, next_row, next_row + len(to_insert) - 1)


def main():
    if not Path(SOURCE_XLSX_PATH).exists():
        print(f'ERROR: file tidak ketemu di path: {SOURCE_XLSX_PATH}')
        return

    profile = dict(get_target_profile())  # salinan: nama tab dari Setting / tab asli jangan nempel ke run berikutnya
    profile['sheet'] = cussons_month.setting(profile['name'], 'Tab Live Streaming', FILTER_YEAR, FILTER_MONTH) or profile['sheet']
    print(f'Target terdeteksi: {profile["name"]} (tab "{profile["sheet"]}")')

    print('Membaca file sumber...')
    all_records, dup_in_source, filtered_out_month, source_type = read_source_file(SOURCE_XLSX_PATH, profile)
    print(f'Sumber terdeteksi: {source_type}')
    # all_records termasuk room di luar bulan filter -- cuma dipakai buat update GMV
    records = [r for r in all_records if r['in_month']]
    print(f'Ketemu {len(records)} livestream unik ({dup_in_source} baris tambahan per room digabung).')
    if FILTER_MONTH is not None:
        print(f'Filter bulan aktif ({FILTER_MONTH}/{FILTER_YEAR}): {filtered_out_month} livestream di luar bulan itu '
              'gak di-insert (GMV-nya tetap dicek kalau udah ada di sheet).')

    print('Connect ke Google Sheets...')
    service = get_sheets_service()
    months = {ym for r in records if (ym := extract_year_month(r['live_date']))}
    profile['sheet'], err = cutoff.check_month_tabs(service, TARGET_SPREADSHEET_ID, profile['name'], months, profile['sheet'])
    if err:
        print('ERROR: ' + err)
        return

    # Roster dulu, sebelum nulis data: kalau tab roster bulan itu belum ada, script
    # berhenti di sini. Dicek dari SEMUA creator di file (bukan cuma livestream baru)
    # biar creator dari baris yang udah pernah diinput tetap masuk roster pas re-run.
    # SC campur creator luar: JANGAN masuk roster; malah disaring pakai roster bulan Live Date
    rosters = None
    if source_type == 'SC':
        rosters = {}
        for year, month in sorted(months):
            sheet_name = roster_sheet_name(profile['name'], year, month)
            rosters[(year, month)] = read_roster(service, sheet_name)
            print(f'Ada {len(rosters[(year, month)])} creator WEI di roster "{sheet_name}".')
    elif profile.get('sync_roster', True):
        print('\nSinkronisasi roster creator (khusus sumber TAP)...')
        sync_roster_from_records(
            service, TARGET_SPREADSHEET_ID, profile['name'],
            [(r['creator'], r['live_date']) for r in records]
        )

    print('\nAmbil Live Room ID yang udah ada...')
    existing_ids, data_start_sheet_row, next_row = get_existing_room_ids(service, profile)
    print(f'Ada {len(existing_ids)} Live Room ID yang udah ada di sheet.')
    if existing_ids.numeric_count:
        print(f'  PERHATIAN: {existing_ids.numeric_count} di antaranya kesimpen sebagai ANGKA '
              '(digit belakang udah hilang) -- dicocokkan lewat 15 digit depan.')

    metric_target_cols = {}
    if profile['extra_metrics']:
        metric_target_cols = get_metric_target_cols(service, profile, data_start_sheet_row - 1)
        print('Kolom metrik: ' + ', '.join(f'{k}={c}' for k, c in metric_target_cols.items()))

    to_insert = []
    # (baris sheet, GMV raw terbaru) buat room yang udah ada -- dari SEMUA bulan di file
    gmv_items = [(existing_ids.row_for(r['room_id']), r['metrics'].get('gmv')) for r in all_records
                 if existing_ids.match(r['room_id'])]
    approx_matched = 0
    not_in_roster = 0
    for r in records:
        m = existing_ids.match(r['room_id'])
        if m is None:
            if rosters is not None and r['creator'].lower() not in rosters.get(extract_year_month(r['live_date']), set()):
                not_in_roster += 1
                continue
            to_insert.append(r)
        elif m == 'approx':
            approx_matched += 1
    skipped = len(records) - len(to_insert) - not_in_roster
    if rosters is not None:
        print(f'{not_in_roster} livestream dilewati karena creator-nya bukan creator WEI (gak ada di roster).')
    if approx_matched:
        print(f'{approx_matched} livestream dianggap sudah ada lewat cocok 15 digit depan (ID lama berbentuk angka).')

    # GMV room lama: ambil yang paling besar antara isi sheet vs raw terbaru (TAP maupun SC). Room yang
    # udah ada di sheet pasti creator WEI, jadi gak perlu disaring roster lagi.
    if profile.get('update_gmv') and 'gmv' in metric_target_cols:
        print('\nCek GMV livestream yang sudah ada...')
        update_existing_gmv(service, TARGET_SPREADSHEET_ID, profile['sheet'],
                            metric_target_cols['gmv'], data_start_sheet_row, gmv_items)

    if not to_insert:
        print(f'\nTidak ada livestream baru. ({skipped} sudah ada di sheet, {not_in_roster} bukan creator WEI)')
        return

    print(f'\n{len(to_insert)} livestream baru akan ditambahkan ke baris {next_row}-{next_row + len(to_insert) - 1}.')
    print(f'{skipped} dilewati karena sudah ada di sheet.')
    ensure_enough_rows(service, TARGET_SPREADSHEET_ID, profile['sheet'], next_row + len(to_insert) - 1)
    print('Menulis ke Google Sheets...')
    write_new_records(service, profile, to_insert, next_row, metric_target_cols)

    print(f'\nSELESAI. {len(to_insert)} livestream baru ditambahkan, {skipped} dilewati (duplikat).')


if __name__ == '__main__':
    main()
