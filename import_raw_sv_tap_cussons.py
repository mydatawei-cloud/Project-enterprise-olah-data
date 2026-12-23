"""Import file TAP_GMV SV Cussons (CSV / xlsx, level produk per creator per hari) ke tab "Raw SV TAP".

Kolom tujuan A-T diisi dari file; kolom U (Kategori Hair Care) = ARRAYFORMULA di sheet, tidak disentuh.
Sumber: Custom Report TikTok (Campaign/Creator/Product/Shop/Video), satu baris per tanggal-creator-produk-video.
Hanya baris yang punya GMV / order video (Affiliate video-attributed GMV atau Affiliate video orders > 0).
Baris yang kuncinya (Date, Creator name, Product ID, Video ID) sudah ada di tab dilewati, jadi aman di-import ulang.
"""

import csv
import datetime
import zipfile

from google.oauth2 import service_account
from googleapiclient.discovery import build

import xlsx_rows

CREDENTIALS_FILE = 'credentials.json'
SOURCE_XLSX_PATH = ''
SOURCE_SHEET_NAME = 'Custom report'
TARGET_SPREADSHEET_ID = '1ZBOvn5fReBECSzgXrAS6SNuq7tWDaem9Cf_QhQN4b_8'
TARGET_SHEET = 'Raw SV TAP'
FILTER_YEAR = 2026
FILTER_MONTH = None
ALLOW_OVERLAP = False  # tidak dipakai: duplikat sudah dicek per baris
EXCLUDE_KEYWORDS = ()

SCOPES = ['https://www.googleapis.com/auth/spreadsheets']

# kolom tujuan A..T -> nama kolom di file (None = dikosongkan)
TARGET_COLUMNS = [
    ('Date', 'Date'),
    ('Creator name', 'Creator name'),
    ('Product ID', 'Product ID'),
    ('Product name', 'Product name'),
    ('Shop code', 'Shop code'),
    ('Shop ID', 'Shop ID'),
    ('Shop name', 'Shop name'),
    ('Video ID', 'Video ID'),
    ('Video name', 'Video name'),
    ('Post time', 'Post time'),
    ('Affiliate video-attributed GMV', 'Affiliate video-attributed GMV'),
    ('Creator video-attributed orders', 'Creator video-attributed orders'),
    ('Affiliate video orders', 'Affiliate video orders'),
    ('Estimated affiliate partner commission', 'Estimated affiliate partner commission'),
    ('Actual affiliate partner commission', 'Actual affiliate partner commission'),
    ('Duration', 'Duration'),
    ('Video views', 'Video views'),
    ('Video likes', 'Video likes'),
    ('Video product RPM', 'Video product RPM'),
    ('Creator-attributed items sold', 'Creator-attributed items sold'),
]
NUMBER_COLS = {'Affiliate video-attributed GMV', 'Creator video-attributed orders', 'Affiliate video orders',
               'Video views', 'Video likes', 'Creator-attributed items sold'}
TEXT_COLS = {'Estimated affiliate partner commission', 'Actual affiliate partner commission', 'Video product RPM',
             'Duration'}  # sheet simpan "Rp54.327"


def norm(h):
    return ' '.join(str(h or '').split()).lower()


def to_number(val):
    if val is None or isinstance(val, (int, float)):
        return val or 0
    s = str(val).strip().replace('Rp', '').replace('.', '').replace(',', '.').strip()
    if s in ('', '-', '--'):
        return 0
    try:
        f = float(s)
    except ValueError:
        return 0
    return int(f) if f.is_integer() else f


def to_day(val):
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    s = str(val or '').strip()[:10]
    for fmt in ('%Y-%m-%d', '%Y/%m/%d', '%d/%m/%Y', '%d-%m-%Y'):
        try:
            return datetime.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def read_rows(path):
    if zipfile.is_zipfile(path):
        return xlsx_rows.read_rows(path, SOURCE_SHEET_NAME)
    with open(path, 'r', encoding='utf-8-sig', newline='') as f:
        return list(csv.reader(f))


def read_source(path):
    rows = read_rows(path)
    hi = next((i for i, r in enumerate(rows[:20]) if 'date' in [norm(c) for c in r]
               and 'product id' in [norm(c) for c in r]), None)
    if hi is None:
        raise ValueError('Header tidak ketemu (butuh kolom "Date" dan "Product ID"). Pastikan file Custom Report video.')
    idx = {norm(c): j for j, c in enumerate(rows[hi])}
    missing = [src for _, src in TARGET_COLUMNS if src and norm(src) not in idx]
    if missing:
        raise ValueError('Kolom tidak ada di file: ' + ', '.join(missing))
    out = []
    for r in rows[hi + 1:]:
        get = lambda name: r[idx[norm(name)]] if idx[norm(name)] < len(r) else None
        day = to_day(get('Date'))
        if not day:  # baris Summary / kosong
            continue
        rec = {}
        for dst, src in TARGET_COLUMNS:
            v = get(src) if src else ''
            if dst == 'Date':
                v = day.strftime('%Y-%m-%d')
            elif dst in NUMBER_COLS:
                v = to_number(v)
            elif dst in TEXT_COLS:
                v = str(v).strip() if v is not None else ''
            elif dst == 'Video name':
                v = '' if v is None else str(v)  # apa adanya, sama dengan data lama di sheet
            else:
                v = '' if v is None else str(v).strip()
            rec[dst] = v
        rec['_day'] = day
        out.append(rec)
    return out


def key(row):
    """(Date, Creator, Product ID, Video ID) = kolom A, B, C, H."""
    row = [str(c).strip() for c in list(row) + [''] * 8]
    return row[0], row[1], row[2], row[7]


SUM_TEXT_COLS = {'Estimated affiliate partner commission', 'Actual affiliate partner commission'}


def rp(n):
    return 'Rp' + f'{int(round(n)):,}'.replace(',', '.')


def merge_same_key(records):
    """Baris di file yang kuncinya sama (mis. creator/produk/video sama tapi beda campaign) dijumlahkan, bukan dibuang."""
    merged = {}
    for r in records:
        k = key([r[d] for d, _ in TARGET_COLUMNS])
        if k not in merged:
            merged[k] = dict(r)
            continue
        m = merged[k]
        for c in NUMBER_COLS - {'Video views', 'Video likes'}:
            m[c] = (m[c] or 0) + (r[c] or 0)
        for c in SUM_TEXT_COLS:
            m[c] = rp(to_number(m[c]) + to_number(r[c]))
        # views/likes milik video yang sama di tiap campaign: ambil yang terbesar, jangan didobel
        for c in ('Video views', 'Video likes'):
            m[c] = max(m[c] or 0, r[c] or 0)
    return list(merged.values())


def get_service():
    creds = service_account.Credentials.from_service_account_file(CREDENTIALS_FILE, scopes=SCOPES)
    return build('sheets', 'v4', credentials=creds)


def main():
    if not FILTER_MONTH:
        raise ValueError('Bulan belum dipilih.')
    records = read_source(SOURCE_XLSX_PATH)
    print(f'{len(records)} baris data di file.')
    before = len(records)
    records = [r for r in records if (r['_day'].year, r['_day'].month) == (FILTER_YEAR, FILTER_MONTH)]
    print(f'Filter bulan {FILTER_MONTH}/{FILTER_YEAR}: {before - len(records)} baris di luar bulan itu dilewati.')
    before = len(records)
    records = [r for r in records if r['Affiliate video-attributed GMV'] or r['Affiliate video orders']]
    print(f'{before - len(records)} baris tanpa GMV/order video dilewati.')
    before = len(records)
    records = merge_same_key(records)
    if before != len(records):
        print(f'{before - len(records)} baris dengan Date + Creator + Product ID + Video ID sama di file '
              f'(beda campaign) digabung, angkanya dijumlahkan.')
    if not records:
        print('Tidak ada baris untuk ditulis.')
        return

    svc = get_service()
    values = svc.spreadsheets().values()
    existing = values.get(spreadsheetId=TARGET_SPREADSHEET_ID, range=f"'{TARGET_SHEET}'!A:H").execute().get('values', [])
    header = [norm(c) for c in (existing[0] if existing else [])]
    want = [norm(d) for d, _ in TARGET_COLUMNS[:3]]
    if header[:3] != want:
        print(f'ERROR: header tab "{TARGET_SHEET}" A1:C1 harus {want}, ketemu {header[:3]}. Belum ada yang ditulis.')
        return
    keys = {key(row) for row in existing[1:]}
    last_row = max((i + 1 for i, row in enumerate(existing) if any(str(c).strip() for c in row)), default=1)

    new, dup = [], 0
    for r in records:
        k = key([r[d] for d, _ in TARGET_COLUMNS])
        if k in keys:
            dup += 1
            continue
        keys.add(k)
        new.append([r[d] for d, _ in TARGET_COLUMNS])
    print(f'{dup} baris sudah ada di sheet (Date + Creator + Product ID + Video ID sama), dilewati.')
    if not new:
        print('SELESAI. 0 baris baru (semua sudah ada).')
        return

    meta = svc.spreadsheets().get(spreadsheetId=TARGET_SPREADSHEET_ID,
                                  fields='sheets(properties(sheetId,title,gridProperties))').execute()
    prop = next(s['properties'] for s in meta['sheets'] if s['properties']['title'] == TARGET_SHEET)
    need = last_row + len(new) - prop['gridProperties']['rowCount']
    if need > 0:
        svc.spreadsheets().batchUpdate(spreadsheetId=TARGET_SPREADSHEET_ID, body={'requests': [{'appendDimension': {
            'sheetId': prop['sheetId'], 'dimension': 'ROWS', 'length': need + 100}}]}).execute()

    first = last_row + 1
    for i in range(0, len(new), 5000):
        chunk = new[i:i + 5000]
        values.update(spreadsheetId=TARGET_SPREADSHEET_ID, range=f"'{TARGET_SHEET}'!A{first + i}",
                      valueInputOption='RAW', body={'values': chunk}).execute()
    days = sorted({r[0] for r in new})
    print(f'File ini {days[0]} s/d {days[-1]}.')
    print(f'SELESAI. {len(new)} baris baru ditambahkan ke baris {first}-{first + len(new) - 1} tab "{TARGET_SHEET}".')
