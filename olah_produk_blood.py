"""Fitur "Olah Produk" -- KHUSUS BLOOD. File ini berdiri sendiri: modul import brand lain tidak diubah.

Semua data produk masuk ke satu tab, "RAW PRODUCT", cuma kolom yang dibutuhkan; kolom Source = TAP / SC.
1. Upload file TAP_GMV / SC_GMV Blood -> RAW PRODUCT.
   - TAP: baris yang ada GMV / order / refund / video / LIVE, termasuk yang GMV-nya 0. Baris yang cuma punya views
     (video lama) digabung jadi 1 baris per produk per hari. Tanggal yang di-upload ulang diganti seluruhnya.
   - SC: 1 baris per Order ID + Product ID. Order yang sudah ada diperbarui (mis. statusnya), bukan ditambah.
2. "Ambil dari RAW SC & RAW TAP": isi data awal dari dua tab itu (cuma dibaca, tidak pernah ditulis).
3. Rekap per produk untuk rentang tanggal pilihan, dibaca dari RAW PRODUCT.

Satu-satunya tab yang ditulis file ini: RAW PRODUCT kolom A-R. Cek mandiri: python olah_produk_blood.py
"""

import csv
import datetime
import io
import re
import threading
import xml.etree.ElementTree as ET
import zipfile

import blood_rules
import cussons_month
from import_live_streaming_unified import to_number
from import_raw_tap_unified import col_map_cussons, iter_sheet_rows_streaming

# Menu ini hanya muncul untuk brand Blood.
PAGE = 'Olah Produk'
TAB = 'RAW PRODUCT'
HEADER = ['Date', 'Source', 'Creator', 'Product ID', 'Product name', 'Product category', 'GMV', 'Item sold', 'Orders',
          'Refund', 'Order ID', 'Order status', 'Content type', 'Content ID', 'Videos', 'LIVE streams', 'Video views',
          'LIVE views']
COUNTS = HEADER[14:]
NUMBERS = ['GMV', 'Item sold', 'Orders', 'Refund'] + COUNTS
VIEWS_ONLY = '(views konten lama)'  # isi kolom Creator untuk baris gabungan yang cuma punya views
LAST_COL = 'R'
RECAP_HEADER = ['Product name', 'Product ID', 'Product category', 'GMV', 'Item sold', 'Harga rata-rata', 'Orders',
                'Refund', 'Creator dengan sales', 'Videos with sales', 'LIVE with sales'] + COUNTS
_EPOCH = datetime.date(1899, 12, 30)
_WRITE_LOCK = threading.Lock()  # kunci sendiri, jadi tidak menahan import brand lain


# ------------------------------------------------------------- tanggal ----
def to_day(value):
    """Teks 'yyyy-mm-dd' / 'dd/mm/yyyy' / serial Sheets / datetime -> date. None kalau bukan tanggal."""
    s = str(value if value is not None else '').strip()
    m = re.match(r'(\d{2})/(\d{2})/(\d{4})', s)
    if m:
        d, mth, y = map(int, m.groups())
        return datetime.date(y, mth, d)
    m = re.match(r'(\d{4})-(\d{2})-(\d{2})(?:[ T].*)?$', s)  # rentang '2026-12-01-2026-12-20' bukan tanggal
    if m:
        return datetime.date(*map(int, m.groups()))
    if re.fullmatch(r'\d{5}(\.\d+)?', s):
        return _EPOCH + datetime.timedelta(days=int(float(s)))
    return None


def serial(day):
    return (day - _EPOCH).days


# --------------------------------------------------- baris RAW PRODUCT ----
def make(day, source, creator, pid, name, **values):
    row = dict.fromkeys(HEADER, '')
    row.update(dict.fromkeys(NUMBERS, 0))
    row.update({'Date': day, 'Source': source, 'Creator': creator, 'Product ID': pid, 'Product name': name}, **values)
    return row


def key_of(row):
    """SC: per order per produk. TAP: per tanggal per creator per produk."""
    if row['Source'] == 'SC':
        return ('SC', row['Order ID'], row['Product ID'])
    return ('TAP', row['Date'], row['Creator'].lower(), row['Product ID'])


def add_row(out, row):
    """Gabungkan baris berkunci sama (mis. 1 order beli 2 varian produk yang sama)."""
    old = out.get(key_of(row))
    if old is None:
        out[key_of(row)] = row
        return
    for k in NUMBERS:
        if k != 'Orders' or row['Source'] == 'TAP':  # 1 order tetap 1 walau beberapa varian
            old[k] += row[k]


def tap_rows(records):
    """records: dict per nama header TAP_GMV (dari file atau dari tab RAW TAP)."""
    out, seen = {}, set()
    for r in records:
        num = lambda name: to_number(r.get(name))
        day, pid = to_day(r.get('Date')), str(r.get('Product ID') or '').strip()
        if day is None or not pid.isdigit():  # baris "Summary"
            continue
        kinds = [label for label, col in (('Video', 'Creator video-attributed orders'),
                                          ('Livestream', 'Creator LIVE-attributed orders')) if num(col)]
        if num('Creator-attributed orders') and not kinds:
            kinds = ['Showcase / Link']
        row = make(day, 'TAP', str(r.get('Creator name') or '').strip(), pid, str(r.get('Product name') or '').strip(),
                   **{'GMV': num('Creator-attributed GMV'), 'Item sold': num('Creator-attributed items sold'),
                      'Orders': num('Creator-attributed orders'), 'Refund': num('GMV (refund)'),
                      'Content type': ' + '.join(kinds), **{c: num(c) for c in COUNTS}})
        if not any(row[k] for k in ('GMV', 'Item sold', 'Orders', 'Refund', 'Videos', 'LIVE streams')):
            if not (row['Video views'] or row['LIVE views']):
                continue
            row['Creator'] = VIEWS_ONLY
        # baris yang sama ke-paste dua kali waktu file harian digabung manual: hitung sekali
        unit = (day, str(r.get('Creator name') or '').strip().lower(), pid, str(r.get('Campaign ID') or ''))
        if r.get('Campaign ID') and unit in seen:
            continue
        seen.add(unit)
        add_row(out, row)
    return out


def sc_rows(records):
    """records: dict per nama header SC_GMV (dari file atau dari tab RAW SC). GMV = Est. Commission Base."""
    out = {}
    for r in records:
        day = to_day(r.get('Time Created')) or to_day(r.get('Date'))
        order, pid = (str(r.get(k) or '').strip() for k in ('Order ID', 'Product ID'))
        if day is None or not order or not pid:
            continue
        gmv = to_number(r.get('Est. Commission Base'))
        returned = str(r.get('Fully returned or refunded') or '').strip().lower() == 'yes'
        add_row(out, make(day, 'SC', str(r.get('Creator Username') or '').strip(), pid,
                          str(r.get('Product Name') or '').strip(),
                          **{'GMV': gmv, 'Item sold': to_number(r.get('Quantity')), 'Orders': 1,
                             'Refund': gmv if returned else 0, 'Order ID': order,
                             'Order status': str(r.get('Order Status') or '').strip(),
                             'Content type': str(r.get('Content Type') or '').strip(),
                             'Content ID': str(r.get('Content ID') or '').strip()}))
    return out


TAP_COLS = ['Date', 'Creator name', 'Product ID', 'Product name', 'Creator-attributed GMV', 'Creator-attributed orders',
            'Creator video-attributed orders', 'Creator LIVE-attributed orders', 'Creator-attributed items sold',
            'GMV (refund)'] + COUNTS
SC_COLS = ['Order ID', 'Product ID', 'Product Name', 'Creator Username', 'Quantity', 'Est. Commission Base',
           'Order Status', 'Content Type', 'Content ID', 'Fully returned or refunded']


def need(header, cols, what):
    missing = [c for c in cols if c not in header]
    if missing:
        raise ValueError(f'Kolom tidak ketemu di {what}: ' + ', '.join(missing))


# Nama lain header TAP yang pernah dipakai TikTok, mis. "Affiliate GMV" = "Creator-attributed GMV".
_ALIASES = {names[0]: names for _, names in col_map_cussons()}
_norm = lambda h: ' '.join(str(h if h is not None else '').replace('\ufeff', '').split()).lower()


def match_header(cells, cols):
    """{nama kolom yang dibutuhkan: letak di file}. Huruf besar/spasi diabaikan; kalau tidak ada yang sama persis,
    header yang AWALANNYA sama juga diterima (mis. "Creator-attributed GMV (Rp)")."""
    where = {}
    for pos, h in cells.items():
        if _norm(h):
            where.setdefault(_norm(h), pos)
    out = {}
    for c in cols:
        names = [_norm(n) for n in _ALIASES.get(c, [c])]
        hit = next((where[n] for n in names if n in where), None)
        if hit is None:
            near = [pos for h, pos in where.items() if h.startswith(_norm(c))]
            hit = near[0] if len(near) == 1 else None
        if hit is not None:
            out[c] = hit
    return out


def file_tables(name, content):
    """Tiap tab di file -> (nama tab, iterator baris {letak: nilai}). CSV = satu tab."""
    if zipfile.is_zipfile(io.BytesIO(content)):
        with zipfile.ZipFile(io.BytesIO(content)) as z:
            if 'xl/workbook.xml' not in z.namelist():
                raise ValueError(f'File {name} bukan .xlsx yang valid. Export ulang dari TikTok.')
            tabs = [e.get('name') for e in ET.fromstring(z.read('xl/workbook.xml')).iter() if e.tag.endswith('}sheet')]
        for tab in tabs:
            yield tab, iter_sheet_rows_streaming(io.BytesIO(content), tab)
        return
    try:
        text = content.decode('utf-8-sig')
    except UnicodeDecodeError:
        raise ValueError(f'File {name} tidak terbaca. Export ulang dari TikTok sebagai .xlsx atau .csv.')
    yield 'CSV', (dict(enumerate(r)) for r in csv.reader(io.StringIO(text)))


def read_file(name, content):
    """File TAP_GMV / SC_GMV -> ('TAP' / 'SC', baris RAW PRODUCT). Jenis file dari AWAL nama file ("TAP..." / "SC...");
    kalau namanya lain, dari header-nya. Nama tab bebas, header dicari di 10 baris pertama tiap tab."""
    prefix = name.strip().upper()
    kinds = ['TAP'] if prefix.startswith('TAP') else ['SC'] if prefix.startswith('SC') else ['TAP', 'SC']
    spec = {'TAP': (TAP_COLS, ['Date', 'Creator name', 'Product ID']),
            'SC': (SC_COLS + ['Time Created'], ['Order ID', 'Product ID'])}
    found, seen_headers, day_tab = {}, [], {}
    kind = None
    for tab, rows in file_tables(name, content):
        head = None
        for n, cells in enumerate(rows):
            for k in kinds:
                cols, marks = spec[k]
                m = match_header(cells, cols + ['Shop name', 'Campaign ID'])
                if all(c in m for c in marks):
                    head, kind = m, k
                    break
            if head or n >= 9:
                break
            if any(_norm(c) for c in cells.values()):
                seen_headers.append((tab, [str(c).strip() for c in cells.values() if _norm(c)][:8]))
        if not head:
            continue
        kinds = [kind]
        need(head, spec[kind][0], f'file {name}, tab "{tab}"')

        def records(rows=rows, head=head):
            for r in rows:
                shop = str(r.get(head['Shop name']) or '') if 'Shop name' in head else 'blood'
                if kind == 'TAP' and 'blood' not in shop.lower() and to_day(r.get(head['Date'])):
                    raise ValueError(f'File {name} berisi toko "{shop}", bukan Blood. Tidak ada data yang ditulis.')
                yield {c: r.get(pos) for c, pos in head.items()}
        part = tap_rows(records()) if kind == 'TAP' else sc_rows(records())
        if kind == 'TAP':
            for day in {r['Date'] for r in part.values()}:
                if day_tab.setdefault(day, tab) != tab:
                    raise ValueError(f'File {name}: tanggal {day:%d-%m-%Y} ada di tab "{day_tab[day]}" dan "{tab}". '
                                     'Hapus salah satu supaya tidak dobel.')
        found.update(part)
    if kind is None:
        label = ' atau '.join(f'{k} ({", ".join(spec[k][1])})' for k in kinds)
        shown = '; '.join(f'tab "{t}": {", ".join(h)}' for t, h in seen_headers[:3]) or 'tidak ada isi'
        raise ValueError(f'File {name}: baris header {label} tidak ketemu di 10 baris pertama. Yang terbaca: {shown[:500]}')
    if not found:
        raise ValueError(f'File {name}: header ketemu, tapi tidak ada data yang terbaca. '
                         + ('Kolom Date harus per hari (mis. 2026-12-20), bukan rentang tanggal.' if kind == 'TAP'
                            else 'Cek kolom Time Created.'))
    if kind == 'SC' and ('blood' not in name.lower()
                         or not any('blood' in r['Product name'].lower() for r in found.values())):
        raise ValueError(f'File {name}: pastikan ini SC Blood dan nama filenya memuat kata "blood". Tidak ada data yang ditulis.')
    return kind, found


# ------------------------------------------------------------ Google Sheets ----
def get_service(credentials_file):
    from google.oauth2 import service_account
    from googleapiclient.discovery import build
    creds = service_account.Credentials.from_service_account_file(
        credentials_file, scopes=['https://www.googleapis.com/auth/spreadsheets'])
    return build('sheets', 'v4', credentials=creds)


def tab_props(service):
    meta = service.spreadsheets().get(spreadsheetId=blood_rules.SPREADSHEET_ID,
                                      fields='sheets.properties').execute(num_retries=5)
    return {s['properties']['title']: s['properties'] for s in meta['sheets']}


def read_tab(service, tab, cols='A:AZ'):
    return service.spreadsheets().values().get(
        spreadsheetId=blood_rules.SPREADSHEET_ID, range=f"'{tab}'!{cols}",
        valueRenderOption='UNFORMATTED_VALUE').execute(num_retries=5).get('values', [])


def read_product_tab(service, tabs):
    """Isi RAW PRODUCT -> {kunci: baris}. {} kalau tabnya belum ada / kosong."""
    if TAB not in tabs:
        return {}
    rows = read_tab(service, TAB, f'A:{LAST_COL}')
    if not rows:
        return {}
    if [str(c).strip() for c in rows[0]] != HEADER:
        raise ValueError(f'Header tab "{TAB}" kolom A-{LAST_COL} berubah. Kembalikan ke: {", ".join(HEADER)}. '
                         'Tidak ada data yang ditulis.')
    out = {}
    for n, r in enumerate(rows[1:], start=2):
        if not any(str(c).strip() for c in r):
            continue
        row = dict(zip(HEADER, [str(c) for c in r] + [''] * (len(HEADER) - len(r))))
        row['Date'] = to_day(r[0])
        if row['Date'] is None or row['Source'] not in ('TAP', 'SC'):
            # jangan sampai baris yang tidak terbaca hilang waktu tab ditulis ulang
            raise ValueError(f'Baris {n} di tab "{TAB}" tidak terbaca (Date "{r[0]}", Source "{row["Source"]}"). '
                             'Betulkan dulu. Tidak ada data yang ditulis.')
        for k in NUMBERS:
            row[k] = to_number(r[HEADER.index(k)]) if len(r) > HEADER.index(k) else 0
        out[key_of(row)] = row
    return out


def merge(old, new, only_missing=False):
    """TAP: tanggal yang ada di `new` diganti. SC: order diperbarui. only_missing: yang sudah ada tidak disentuh."""
    tap_days = {k[1] for k in (old if only_missing else new) if k[0] == 'TAP'}
    if only_missing:
        new = {k: v for k, v in new.items() if k not in old and not (k[0] == 'TAP' and k[1] in tap_days)}
        return {**old, **new}
    return {**{k: v for k, v in old.items() if not (k[0] == 'TAP' and k[1] in tap_days)}, **new}


def save_rows(service, new, only_missing=False):
    """Gabungkan `new` ke RAW PRODUCT. Return (jumlah baris sebelum, sesudah)."""
    ss = service.spreadsheets()
    sid = blood_rules.SPREADSHEET_ID
    clean = lambda v: int(v) if isinstance(v, float) and v.is_integer() else v
    with _WRITE_LOCK:
        tabs = tab_props(service)
        old = read_product_tab(service, tabs)
        merged = merge(old, new, only_missing)
        cats = load_categories(service, tabs)
        rows = sorted(merged.values(), key=lambda r: (r['Date'], r['Source'], r['Product ID'], r['Creator'].lower(), r['Order ID']))
        for r in rows:
            r['Product category'] = cats.get(r['Product ID']) or category_from_name(r['Product name'])
        values = [HEADER] + [[serial(r['Date'])] + [clean(r[h]) for h in HEADER[1:]] for r in rows]
        if TAB not in tabs:
            reply = ss.batchUpdate(spreadsheetId=sid, body={'requests': [{'addSheet': {'properties': {
                'title': TAB, 'gridProperties': {'rowCount': len(values) + 1000, 'columnCount': 26}}}}]}).execute()
            props = reply['replies'][0]['addSheet']['properties']
        else:
            props = tabs[TAB]
        gid, requests = props['sheetId'], []
        short = len(values) + 1 - props['gridProperties']['rowCount']
        if short > 0:
            requests.append({'appendDimension': {'sheetId': gid, 'dimension': 'ROWS', 'length': short + 1000}})
        if not old:  # pertama kali: format tanggal, Rupiah, header tebal & beku
            fmt = lambda c, kind, pattern: {'repeatCell': {
                'range': {'sheetId': gid, 'startRowIndex': 1, 'startColumnIndex': c, 'endColumnIndex': c + 1},
                'cell': {'userEnteredFormat': {'numberFormat': {'type': kind, 'pattern': pattern}}},
                'fields': 'userEnteredFormat.numberFormat'}}
            requests += [fmt(0, 'DATE', 'yyyy-mm-dd'), fmt(HEADER.index('GMV'), 'NUMBER', '"Rp"#,##0'),
                         fmt(HEADER.index('Refund'), 'NUMBER', '"Rp"#,##0'),
                         {'repeatCell': {'range': {'sheetId': gid, 'startRowIndex': 0, 'endRowIndex': 1,
                                                   'startColumnIndex': 0, 'endColumnIndex': len(HEADER)},
                                         'cell': {'userEnteredFormat': {'textFormat': {'bold': True}}},
                                         'fields': 'userEnteredFormat.textFormat.bold'}},
                         {'updateSheetProperties': {'properties': {'sheetId': gid, 'gridProperties': {'frozenRowCount': 1}},
                                                    'fields': 'gridProperties.frozenRowCount'}}]
        if requests:
            ss.batchUpdate(spreadsheetId=sid, body={'requests': requests}).execute()
        # RAW: ID 19 digit tetap teks. Satu panggilan = semua tertulis atau tidak sama sekali.
        ss.values().update(spreadsheetId=sid, range=f"'{TAB}'!A1", valueInputOption='RAW',
                           body={'values': values}).execute(num_retries=5)
        ss.values().clear(spreadsheetId=sid, range=f"'{TAB}'!A{len(values) + 1}:{LAST_COL}").execute(num_retries=5)
    return len(old), len(merged)


def _table(rows, first):
    """Baris tab RAW -> list of dict per nama header. `first` = nama header kolom A."""
    at = next((i for i, r in enumerate(rows[:10]) if r and str(r[0]).strip() == first), None)
    if at is None:
        raise ValueError(f'Baris header "{first}" tidak ketemu.')
    head = [str(h).strip() for h in rows[at]]
    return head, [dict(zip(head, r + [''] * (len(head) - len(r)))) for r in rows[at + 1:] if any(str(c).strip() for c in r)]


def read_raw_tabs(service):
    """RAW SC + RAW TAP (cuma dibaca) -> baris RAW PRODUCT."""
    tabs, out = tab_props(service), {}
    for kind, first, cols, build in (('RAW SC', 'Order ID', SC_COLS, sc_rows), ('RAW TAP', 'Date', TAP_COLS, tap_rows)):
        name = cussons_month.setting('BLOOD', f'Tab {kind}') or kind
        if name not in tabs:
            raise ValueError(f'Tab "{name}" tidak ketemu di sheet Blood.')
        head, records = _table(read_tab(service, name), first)
        need(head, cols, f'tab "{name}"')
        out.update(build(records))
    return out


def load_categories(service, tabs):
    if 'Product Category' not in tabs:
        return {}
    return {str(r[0]).strip(): str(r[2]).strip() for r in read_tab(service, 'Product Category', 'A:C')
            if len(r) > 2 and str(r[0]).strip().isdigit() and str(r[2]).strip()}


def load_rosters(service, tabs, months):
    """{(tahun, bulan): set creator} dari tab Creator Performance bulan itu; None kalau tabnya belum ada."""
    out = {}
    for year, month in months:
        tab = cussons_month.find_tab(list(tabs), blood_rules.roster_name(year, month, resolved=False), year)
        rows = read_tab(service, tab, f'B{blood_rules.ROSTER_FIRST_ROW}:B') if tab else None
        out[(year, month)] = None if rows is None else {str(r[0]).strip().lower() for r in rows if r and str(r[0]).strip()}
    return out


def load_all(service):
    tabs = tab_props(service)
    rows = list(read_product_tab(service, tabs).values())
    months = sorted({(r['Date'].year, r['Date'].month) for r in rows})
    return dict(rows=rows, categories=load_categories(service, tabs), rosters=load_rosters(service, tabs, months))


# ------------------------------------------------------------------- rekap ----
def category_from_name(name):
    """Aturan nama produk dari tab Product Category, buat Product ID yang belum terdaftar di sana."""
    for pattern, cat in ((r'bundle (cinta|deras|cutie|bersih kering|manis)', 'Mix Bundle'),
                         (r'menstruheat|backheat|kneeheat|neckheat|paket wfh|remaja jompo', 'Heat Patch'),
                         (r'panty pads|celana menstruasi', 'Panty Pads (Celana Menstruasi)'),
                         (r'liner', 'Panty Liner'),
                         (r'mudah dicuci|washable|lutchu', 'Corn Pads Washable')):
        if re.search(pattern, name, re.I):
            return cat
    return 'Corn Pads Ultra Thin'


def recap(data, start, end, community=False, sort='GMV'):
    """Satu dict per produk (kunci = RECAP_HEADER), urut GMV / qty terbesar. Produk yang cuma punya konten ikut tampil."""
    acc = {}
    for r in data['rows']:
        if not start <= r['Date'] <= end:
            continue
        creator = r['Creator'].lower()
        roster = data['rosters'].get((r['Date'].year, r['Date'].month)) or ()
        sales = not community or creator in roster  # konten TAP selalu milik creator community
        if not sales and not any(r[c] for c in COUNTS):
            continue
        a = acc.setdefault(r['Product ID'], dict(name=r['Product name'], creators=set(), videos=set(), lives=set(),
                                                 **dict.fromkeys(NUMBERS, 0)))
        for k in COUNTS + (NUMBERS[:4] if sales else []):
            a[k] += r[k]
        if sales and r['Orders']:
            a['creators'].add(creator)
            # TAP tidak punya Content ID: 1 creator per hari dihitung 1 konten
            unit = r['Content ID'] if r['Source'] == 'SC' else (r['Date'], creator)
            if 'Video' in r['Content type']:
                a['videos'].add(unit)
            if 'Livestream' in r['Content type']:
                a['lives'].add(unit)
    rows = [dict(zip(RECAP_HEADER, [
        a['name'], pid, data['categories'].get(pid) or category_from_name(a['name']), round(a['GMV']), round(a['Item sold']),
        round(a['GMV'] / a['Item sold']) if a['Item sold'] else 0, round(a['Orders']), round(a['Refund']),
        len(a['creators']), len(a['videos']), len(a['lives'])] + [round(a[c]) for c in COUNTS])) for pid, a in acc.items()]
    first, second = ('Item sold', 'GMV') if sort == 'QTY' else ('GMV', 'Item sold')
    return sorted(rows, key=lambda r: (-r[first], -r[second], -r['Videos'], -r['LIVE streams'], r['Product ID']))


def missing_days(data, start, end):
    """Tanggal yang file TAP-nya belum di-upload. RAW TAP cuma menyimpan baris GMV > 0, jadi tanggal yang datanya
    cuma dari sana tidak punya baris TAP dengan GMV 0."""
    have = {r['Date'] for r in data['rows'] if r['Source'] == 'TAP' and not r['GMV']}
    return [d for d in (start + datetime.timedelta(days=i) for i in range((end - start).days + 1)) if d not in have]


def to_xlsx(rows, start, end, label):
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Rekap Produk'
    ws.append([f'Blood - Rekap Produk ({start:%d-%m-%Y} s/d {end:%d-%m-%Y}, {label})'])
    ws.append([])
    ws.append(RECAP_HEADER)
    for r in rows:
        ws.append([r[h] for h in RECAP_HEADER])
    ws['A1'].font = Font(bold=True, size=14)
    for c in ws[3]:
        c.font, c.fill = Font(bold=True, color='FFFFFF'), PatternFill('solid', fgColor='C00000')
    for i, h in enumerate(RECAP_HEADER, start=1):
        ws.column_dimensions[ws.cell(3, i).column_letter].width = {1: 60, 2: 22, 3: 28}.get(i, 15)
        if i > 3:
            for row in ws.iter_rows(min_row=4, min_col=i, max_col=i):
                row[0].number_format = '#,##0'
    ws.freeze_panes = 'B4'
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ------------------------------------------------------- halaman Streamlit ----
def nav_button(st):
    """Tombol menu di sidebar (dipanggil app hanya kalau brand = Blood)."""
    if st.button(PAGE, key='nav_olah_produk', width='stretch',
                 type='primary' if st.session_state.page == PAGE else 'secondary'):
        st.session_state.page = PAGE
        st.rerun()


def _short(days):
    text = ', '.join(d.strftime('%d-%m') for d in days[:12])
    return text + (f', dan {len(days) - 12} tanggal lain' if len(days) > 12 else '')


def page(st, credentials_file, user, app_log):
    import html
    banner = lambda msg, cls='': st.markdown(f'<div class="banner {cls}">{html.escape(msg)}</div>', unsafe_allow_html=True)
    st.markdown(f'<h1 class="ptitle">{PAGE}</h1>', unsafe_allow_html=True)
    st.markdown('<p class="psub">Blood · rekap GMV, qty, dan konten per produk</p>', unsafe_allow_html=True)
    cred = credentials_file()
    if cred is None:
        st.error('credentials.json tidak ketemu dan [gcp_service_account] belum diisi di secrets.')
        return

    def store(files_label, build, only_missing=False):
        """build() -> baris baru; simpan, catat log, tampilkan hasil setelah rerun."""
        new = {}
        try:
            with st.spinner('Membaca data...'):
                new = build()
            with st.spinner(f'Menulis ke tab {TAB}...'):
                before, after = save_rows(get_service(cred), new, only_missing)
        except Exception as e:
            ok, msg = False, str(e) if isinstance(e, ValueError) else f'Gagal ({type(e).__name__}): {str(e)[:300]}'
        else:
            ok, msg = True, f'Tersimpan di tab {TAB}: {before} baris sebelumnya, sekarang {after} baris.'
            st.session_state.pop('op_data', None)
            st.session_state.op_turn += 1
        days = sorted(r['Date'] for r in new.values())
        app_log(user, PAGE, files_label[:300], f'{days[0]:%d-%m-%Y} s/d {days[-1]:%d-%m-%Y}' if days else '',
                blood_rules.SPREADSHEET_ID, TAB, len(new) if ok else 0, ('OK: ' if ok else 'GAGAL: ') + msg)
        st.session_state.op_msg = (ok, msg)
        st.rerun()

    def from_files(files):
        new, tap_days = {}, set()
        for f in files:
            kind, part = read_file(f.name, f.getvalue())
            if kind == 'TAP':
                days = {r['Date'] for r in part.values()}
                if days & tap_days:
                    raise ValueError(f'Tanggal {_short(sorted(days & tap_days))} ada di lebih dari satu file TAP. '
                                     'Upload satu file saja untuk tanggal itu.')
                tap_days |= days
            new.update(part)
        return new

    with st.container(key='form'):
        st.markdown(f'<p class="tgt"><b>1. Upload data</b> TAP_GMV atau SC_GMV ke tab <b>{TAB}</b>. Hanya kolom yang '
                    'dibutuhkan yang disimpan; kolom Source menandai TAP atau SC.</p>', unsafe_allow_html=True)
        turn = st.session_state.setdefault('op_turn', 0)  # ganti key = kosongkan uploader setelah selesai
        files = st.file_uploader('File TAP_GMV / SC_GMV Blood (boleh beberapa sekaligus)', type=['xlsx', 'csv'],
                                 accept_multiple_files=True, key=f'op_files_{turn}')
        st.caption('Upload ulang tidak bikin dobel: tanggal TAP diganti isi file terbaru, order SC diperbarui.')
        c1, c2 = st.columns(2)
        if c1.button('Simpan ke RAW PRODUCT', type='primary', key='op_save', disabled=not files, width='stretch'):
            store(', '.join(f.name for f in files), lambda: from_files(files))
        if c2.button('Ambil dari RAW SC & RAW TAP', key='op_pull', width='stretch',
                     help='Isi data awal, atau susulkan data yang sudah diimport ke RAW SC dan RAW TAP. Kedua tab itu cuma '
                          'dibaca. Data yang sudah ada di RAW PRODUCT tidak ditimpa.'):
            store('RAW SC + RAW TAP', lambda: read_raw_tabs(get_service(cred)), only_missing=True)
        if st.session_state.get('op_msg'):
            ok, msg = st.session_state.pop('op_msg')
            banner(msg, 'ok' if ok else 'bad')

    with st.container(key='result'):
        c1, c2 = st.columns([4, 1], vertical_alignment='center')
        c1.markdown('<p class="tgt"><b>2. Rekap produk</b> dari tab RAW PRODUCT.</p>', unsafe_allow_html=True)
        if c2.button('Muat ulang data', key='op_reload', width='stretch'):
            st.session_state.pop('op_data', None)
        if 'op_data' not in st.session_state:
            try:
                with st.spinner('Membaca sheet Blood...'):
                    st.session_state.op_data = load_all(get_service(cred))
            except Exception as e:
                banner(str(e) if isinstance(e, ValueError) else f'Sheet tidak terbaca ({type(e).__name__}): {str(e)[:300]}', 'bad')
                return
        data = st.session_state.op_data
        all_days = {r['Date'] for r in data['rows']}
        if not all_days:
            banner('RAW PRODUCT masih kosong. Klik "Ambil dari RAW SC & RAW TAP" untuk mengisi data awal, atau upload file di atas.')
            return
        last = max(all_days)
        c1, c2, c3, c4 = st.columns(4)
        start = c1.date_input('Dari tanggal', last.replace(day=1), format='DD/MM/YYYY', key='op_start')
        end = c2.date_input('Sampai tanggal', last, format='DD/MM/YYYY', key='op_end')
        sort = c3.selectbox('Urutkan', ['GMV', 'QTY'], key='op_sort')
        who = c4.selectbox('Creator', ['Semua', 'Community'], key='op_who',
                           help='Community = creator yang ada di tab Creator Performance bulan itu. '
                                'Data konten dari TAP selalu creator community.')
        if start > end:
            banner('"Dari tanggal" harus sebelum "Sampai tanggal".', 'bad')
            return
        if who == 'Community':
            no_roster = [f'{m:02d}-{y}' for (y, m), v in data['rosters'].items()
                         if v is None and (start.year, start.month) <= (y, m) <= (end.year, end.month)]
            if no_roster:
                banner(f'Tab Creator Performance untuk {", ".join(no_roster)} tidak ketemu, jadi rekap Community '
                       'belum bisa dihitung untuk rentang ini.', 'bad')
                return
        gaps = missing_days(data, start, end)
        if gaps:
            banner(f'File TAP belum di-upload untuk {len(gaps)} tanggal: {_short(gaps)}. Kolom Videos, LIVE streams, dan views '
                   'belum lengkap untuk tanggal itu.')
        rows = recap(data, start, end, who == 'Community', sort)
        if not rows:
            banner('Tidak ada penjualan atau konten di rentang tanggal ini.')
            return
        rupiah = lambda n: 'Rp' + f'{n:,}'.replace(',', '.')
        m1, m2, m3 = st.columns(3)
        m1.metric('GMV', rupiah(sum(r['GMV'] for r in rows)))
        m2.metric('Item sold', f"{sum(r['Item sold'] for r in rows):,}".replace(',', '.'))
        m3.metric('Produk terjual', sum(r['Item sold'] > 0 for r in rows))
        st.dataframe(rows, hide_index=True, width='stretch', height=560, column_config={
            'Product name': st.column_config.TextColumn(width='large', pinned=True),
            **{h: st.column_config.NumberColumn(format='localized') for h in RECAP_HEADER[3:]}})
        st.caption('GMV SC = Est. Commission Base, GMV TAP = Creator-attributed GMV. Videos / LIVE with sales dari TAP dihitung '
                   '1 per creator per hari. Satu LIVE dengan banyak produk tercatat di tiap produknya, jadi jangan dijumlah.')
        st.download_button('Download Excel', to_xlsx(rows, start, end, who), key='op_dl',
                           file_name=f'Rekap Produk Blood {start:%d-%m-%Y} sd {end:%d-%m-%Y}.xlsx')


if __name__ == '__main__':
    d = datetime.date
    assert to_day('2026-12-20') == to_day(46376) == to_day('46376') == d(2026, 12, 20) and to_day('Summary') is None
    assert serial(d(2026, 12, 20)) == 46376
    assert category_from_name('Bundle Lutchu | Corn Pads') == 'Corn Pads Washable'
    assert category_from_name('Corn Liner 18cm') == 'Panty Liner'
    sc = dict.fromkeys(SC_COLS, '')
    sc.update({'Order ID': 'o1', 'Product ID': '1', 'Product Name': 'Liner', 'Creator Username': 'A', 'Quantity': '1',
               'Est. Commission Base': '100', 'Time Created': '01/12/2026 10:00:00', 'Content Type': 'Video', 'Content ID': 'v1'})
    tap = dict.fromkeys(TAP_COLS, 0)
    tap.update({'Date': '2026-12-01', 'Creator name': 'b', 'Product ID': '1', 'Product name': 'Liner', 'Videos': 3})
    new = {**sc_rows([sc, dict(sc), dict(sc, **{'Order ID': 'o2', 'Product ID': '2', 'Creator Username': 'luar',
                                               'Est. Commission Base': '300'})]),
           **tap_rows([tap, dict(tap, **{'Videos': 0, 'Video views': 5}), dict(tap, **{'Videos': 0}),
                       dict(tap, **{'Videos': 0, 'Video views': 7, 'Creator name': 'c'})])}
    assert len(new) == 4 and new[('SC', 'o1', '1')]['Item sold'] == 2 and new[('SC', 'o1', '1')]['Orders'] == 1
    assert new[('TAP', d(2026, 12, 1), VIEWS_ONLY, '1')]['Video views'] == 12
    demo = dict(rows=list(new.values()), categories={}, rosters={(2026, 12): {'a', 'b'}})
    r = recap(demo, d(2026, 12, 1), d(2026, 12, 2))
    assert [x['Product ID'] for x in r] == ['2', '1'] and r[1]['Videos'] == 3 and r[1]['GMV'] == 200 and r[1]['Video views'] == 12
    assert [x['Product ID'] for x in recap(demo, d(2026, 12, 1), d(2026, 12, 2), sort='QTY')] == ['1', '2']
    assert [x['Product ID'] for x in recap(demo, d(2026, 12, 1), d(2026, 12, 2), community=True)] == ['1']
    assert missing_days(demo, d(2026, 12, 1), d(2026, 12, 2)) == [d(2026, 12, 2)]
    redo = tap_rows([dict(tap, **{'Videos': 1})])
    assert sum(x['Videos'] for x in merge(new, redo).values()) == 1 and len(merge(new, redo)) == 3
    assert merge(new, redo, only_missing=True) == new
    assert to_day('2026-12-01-2026-12-20') is None and to_day('2026-12-01 00:00:00') == d(2026, 12, 1)
    assert match_header({'A': ' date ', 'B': 'Affiliate GMV', 'C': 'GMV (refund) Rp'}, ['Date', 'Creator-attributed GMV', 'GMV (refund)']) \
        == {'Date': 'A', 'Creator-attributed GMV': 'B', 'GMV (refund)': 'C'}
    print('OK')
