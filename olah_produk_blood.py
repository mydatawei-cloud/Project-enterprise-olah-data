"""Fitur "Olah Produk" -- KHUSUS BLOOD. File ini berdiri sendiri: modul import brand lain tidak diubah.

Sumber: satu file laporan produk TikTok ("Product BLOOD 1-20 Des.xlsx"). Isinya total per produk untuk satu periode,
bukan per hari. Yang disimpan ke tab "RAW PRODUCT" cuma kolom yang dibutuhkan, dari dua kelompok kolom di file:
"Affiliate" (penjualan lewat creator) dan "All" (semua channel).
Periode yang sama di-upload ulang = diganti. Periode di RAW PRODUCT tidak boleh bertumpuk, supaya bisa dijumlah.
Rentang tanggal rekap bisa bebas kalau file di-export per hari; tombol "Terapkan ke sheet" mengirim pilihan yang sama
ke sel filter (B4:E4) tab "Rekomendasi Produk", yang rumusnya membaca RAW PRODUCT.

Yang ditulis file ini cuma RAW PRODUCT dan Rekomendasi Produk!B4:E4. Cek mandiri: python olah_produk_blood.py
"""

import datetime
import io
import re
import threading
import xml.etree.ElementTree as ET
import zipfile

import blood_rules
from import_live_streaming_unified import to_number
from import_raw_tap_unified import iter_sheet_rows_streaming

# Menu ini hanya muncul untuk brand Blood.
PAGE = 'Olah Produk'
TAB = 'RAW PRODUCT'
AFF, ALL = 'Affiliate', 'All'
# kolom di RAW PRODUCT -> (kelompok kolom di file, nama kolom di file)
METRICS = {
    'Creator-attributed GMV': (AFF, 'Attributed GMV'),
    'Creator LIVE GMV': (AFF, 'LIVE-attributed GMV'),
    'Creator video GMV': (AFF, 'Video-attributed GMV'),
    'Creator items sold': (AFF, 'Attributed items sold'),
    'Creator orders': (AFF, 'Attributed orders'),
    'Creator SKU orders': (AFF, 'Attributed SKU orders'),
    'Videos': (AFF, 'New video count'),
    'LIVE streams': (AFF, 'New LIVE counts'),
    'Creator impressions': (AFF, 'Product impressions'),
    'Creator clicks': (AFF, 'Product clicks'),
    'Creator CTR': (AFF, 'CTR'),
    'Creator CTOR': (AFF, 'CTOR (SKU order)'),
    'Total GMV': (ALL, 'GMV'),
    'Total items sold': (ALL, 'Items sold'),
    'Total orders': (ALL, 'Orders'),
    'Total SKU orders': (ALL, 'SKU orders'),
    'Total impressions': (ALL, 'Product impressions'),
    'Total clicks': (ALL, 'Product clicks'),
    'Total CTR': (ALL, 'CTR'),
    'Total CTOR': (ALL, 'CTOR (SKU order)'),
    'Refunds': (ALL, 'Refunds'),
    'Items refunded': (ALL, 'Items refunded'),
}
KEYS = ['Start date', 'End date', 'Product ID', 'Product name', 'Product category']
HEADER = KEYS + list(METRICS)
LAST_COL = 'AA'  # 27 kolom
RECAP_HEADER = ['Product name', 'Product ID', 'Product category', 'GMV', 'Item sold', 'Refunds', 'Items refunded', 'Orders',
                'CTOR', 'Videos', 'LIVE streams', 'CTR', 'Product impressions', 'Product clicks', 'Harga rata-rata']
SCOPES = {'Affiliate': 'Creator', 'Semua channel': 'Total'}
SHEET_TAB = 'Rekomendasi Produk'
MODES = ['Tambah data', 'Ganti semua (hapus data lama)']
SHEET_LABELS = ['Dari tanggal', 'Sampai tanggal', 'Urutkan berdasarkan', 'Penjualan dari']  # B3:E3
_EPOCH = datetime.date(1899, 12, 30)
_WRITE_LOCK = threading.Lock()  # kunci sendiri, jadi tidak menahan import brand lain


def to_day(value):
    """'dd/mm/yyyy' / 'yyyy-mm-dd' / serial Sheets -> date. None kalau bukan tanggal."""
    s = str(value if value is not None else '').strip()
    m = re.fullmatch(r'(\d{2})/(\d{2})/(\d{4})', s)
    if m:
        d, mth, y = map(int, m.groups())
        return datetime.date(y, mth, d)
    m = re.fullmatch(r'(\d{4})-(\d{2})-(\d{2})', s)
    if m:
        return datetime.date(*map(int, m.groups()))
    if re.fullmatch(r'\d{5}(\.\d+)?', s):
        return _EPOCH + datetime.timedelta(days=int(float(s)))
    return None


def serial(day):
    return (day - _EPOCH).days


def number(value):
    """'Rp11.741.938' -> 11741938, '5.67%' -> 0.0567, '27430' -> 27430."""
    s = str(value if value is not None else '').strip()
    if s.endswith('%'):
        return float(s[:-1].replace(',', '.')) / 100
    return to_number(s)


# ------------------------------------------------------------- baca file ----
_norm = lambda h: ' '.join(str(h if h is not None else '').split()).lower()


def _col(letters):
    n = 0
    for c in letters:
        n = n * 26 + ord(c) - 64
    return n


def _tables(name, content):
    if not zipfile.is_zipfile(io.BytesIO(content)):
        raise ValueError(f'File {name} bukan .xlsx yang valid. Export ulang dari TikTok sebagai .xlsx.')
    with zipfile.ZipFile(io.BytesIO(content)) as z:
        if 'xl/workbook.xml' not in z.namelist():
            raise ValueError(f'File {name} bukan .xlsx yang valid. Export ulang dari TikTok sebagai .xlsx.')
        tabs = [e.get('name') for e in ET.fromstring(z.read('xl/workbook.xml')).iter() if e.tag.endswith('}sheet')]
    for tab in tabs:
        yield iter_sheet_rows_streaming(io.BytesIO(content), tab)


def read_file(name, content):
    """File laporan produk -> list baris RAW PRODUCT (dict per HEADER)."""
    for rows in _tables(name, content):
        period, previous, where = None, {}, None
        for n, cells in enumerate(rows):
            m = re.search(r'(\d{2}/\d{2}/\d{4})\s*[~-]\s*(\d{2}/\d{2}/\d{4})', ' '.join(str(v or '') for v in cells.values()))
            if m and period is None:
                period = to_day(m[1]), to_day(m[2])
            names = {_norm(v): c for c, v in cells.items()}
            if 'product id' in names and 'product name' in names:
                # baris di atas header = kelompok kolom ("All", "Affiliate", ...); sel merge cuma terisi di kolom pertama
                where, group = {}, ''
                for c in sorted(set(cells) | set(previous), key=_col):
                    group = _norm(previous.get(c)) or group
                    if _norm(cells.get(c)):
                        where.setdefault((group, _norm(cells[c])), c)
                pid_col, name_col = names['product id'], names['product name']
                break
            if any(_norm(v) for v in cells.values()):
                previous = cells
            if n >= 11:
                break
        if where is None:
            continue
        if period is None:
            raise ValueError(f'File {name}: periode tidak ketemu. Baris pertama harus berisi "Analysis date: '
                             'dd/mm/yyyy~dd/mm/yyyy" seperti export asli TikTok.')
        cols = {k: where.get((_norm(g), _norm(c))) for k, (g, c) in METRICS.items()}
        missing = [f'{c} ({g})' for k, (g, c) in METRICS.items() if cols[k] is None]
        if missing:
            raise ValueError(f'File {name}: kolom tidak ketemu: ' + ', '.join(missing))
        out = {}
        for r in rows:
            pid = str(r.get(pid_col) or '').strip()
            if not pid.isdigit():
                continue
            row = {'Start date': period[0], 'End date': period[1], 'Product ID': pid,
                   'Product name': str(r.get(name_col) or '').strip(), 'Product category': ''}
            row.update({k: number(r.get(c)) for k, c in cols.items()})
            if any(row[k] for k in METRICS):  # produk tanpa aktivitas sama sekali tidak disimpan
                out[pid] = row
        if not out:
            raise ValueError(f'File {name}: tidak ada data produk yang terbaca.')
        if not any('blood' in r['Product name'].lower() for r in out.values()):
            raise ValueError(f'File {name}: tidak ada produk Blood di dalamnya. Tidak ada data yang ditulis.')
        return list(out.values())
    raise ValueError(f'File {name}: bukan laporan produk TikTok (kolom "Product Name" dan "Product ID" tidak ketemu).')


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


def _parse_tab(values):
    """Isi RAW PRODUCT -> list baris. None kalau header-nya bukan format laporan produk."""
    if not values:
        return []
    if [str(c).strip() for c in values[0]][:len(HEADER)] != HEADER:
        return None
    out = []
    for n, r in enumerate(values[1:], start=2):
        if not any(str(c).strip() for c in r):
            continue
        row = dict(zip(HEADER, r + [''] * (len(HEADER) - len(r))))
        row['Start date'], row['End date'] = to_day(row['Start date']), to_day(row['End date'])
        if not row['Start date'] or not row['End date']:
            # jangan sampai baris yang tidak terbaca hilang waktu tab ditulis ulang
            raise ValueError(f'Tanggal di baris {n} tab "{TAB}" tidak terbaca. Betulkan dulu. Tidak ada data yang ditulis.')
        for k in ('Product ID', 'Product name', 'Product category'):
            row[k] = str(row[k]).strip()
        for k in METRICS:
            row[k] = number(row[k])
        out.append(row)
    return out


def period_of(row):
    return row['Start date'], row['End date']


def clashes(new, stored):
    """Periode tersimpan yang bertumpuk dengan periode baru, tapi tidak sama persis."""
    return sorted(p for p in stored if p not in new and any(p[0] <= q[1] and q[0] <= p[1] for q in new))


def save_rows(service, new, replace_overlap=False, replace_all=False):
    """Simpan ke RAW PRODUCT; periode yang sama diganti. Periode lain yang bertumpuk: ditolak, atau dihapus kalau
    replace_overlap. replace_all: semua data lama dihapus, isinya jadi hanya data baru. Return pesan hasil."""
    ss, sid = service.spreadsheets(), blood_rules.SPREADSHEET_ID
    clean = lambda v: int(v) if isinstance(v, float) and v.is_integer() else v
    with _WRITE_LOCK:
        tabs = tab_props(service)
        values = read_tab(service, TAB) if TAB in tabs else []
        note, requests = '', []
        try:
            old = _parse_tab(values)
        except ValueError:
            if not replace_all:
                raise
            old = []  # baris yang tidak terbaca toh ikut dihapus
        if replace_all and old is not None:
            gone = sum(any(str(c).strip() for c in r) for r in values[1:])
            old, note = [], f' Semua data lama dihapus ({gone} baris).' if gone else ''
        if TAB not in tabs:
            reply = ss.batchUpdate(spreadsheetId=sid, body={'requests': [{'addSheet': {'properties': {
                'title': TAB, 'gridProperties': {'rowCount': 1000, 'columnCount': len(HEADER)}}}}]}).execute()
            props = reply['replies'][0]['addSheet']['properties']
        else:
            props = tabs[TAB]
        gid, grid = props['sheetId'], props['gridProperties']
        if old is None:  # isi lama (format TAP/SC): disalin dulu ke tab cadangan, baru diganti
            n, backup = 1, f'{TAB} (lama)'
            while backup in tabs:
                n += 1
                backup = f'{TAB} (lama {n})'
            requests.append({'duplicateSheet': {'sourceSheetId': gid, 'newSheetName': backup}})
            note = f' Isi sebelumnya (format lama) disalin ke tab "{backup}".'
        periods, stored = {period_of(r) for r in new}, {period_of(r) for r in old or []}
        clash = clashes(periods, stored)
        if clash and not replace_overlap:
            raise ValueError(f'Bertumpuk dengan periode yang sudah tersimpan: {", ".join(map(label, clash))}. Tidak ada data yang '
                             'ditulis. Kalau memang mau diganti dengan file ini, centang "Ganti periode yang bertumpuk".')
        if clash:
            note = f' Periode lama yang bertumpuk dihapus: {", ".join(map(label, clash))}.'
        replaced = periods & stored
        rows = [r for r in old or [] if period_of(r) not in periods and period_of(r) not in clash] + new
        cats = load_categories(service, tabs)
        for r in rows:
            r['Product category'] = cats.get(r['Product ID']) or category_from_name(r['Product name'])
        rows.sort(key=lambda r: (r['Start date'], r['End date'], -r['Creator-attributed GMV'], -r['Total GMV'], r['Product ID']))
        table = [HEADER] + [[serial(r['Start date']), serial(r['End date'])] + [clean(r[h]) for h in HEADER[2:]] for r in rows]
        for dim, have, want in (('ROWS', grid['rowCount'], len(table) + 1), ('COLUMNS', grid['columnCount'], len(HEADER))):
            if want > have:
                requests.append({'appendDimension': {'sheetId': gid, 'dimension': dim, 'length': want - have}})
        if not old:  # tab baru / kosong / ganti format
            for i, h in enumerate(HEADER):
                kind, pattern = (('DATE', 'yyyy-mm-dd') if i < 2 else ('TEXT', '@') if h in KEYS
                                 else ('PERCENT', '0.00%') if h.endswith(('CTR', 'CTOR'))
                                 else ('NUMBER', '"Rp"#,##0') if h.endswith('GMV') or h == 'Refunds' else ('NUMBER', '#,##0'))
                requests.append({'repeatCell': {
                    'range': {'sheetId': gid, 'startRowIndex': 1, 'startColumnIndex': i, 'endColumnIndex': i + 1},
                    'cell': {'userEnteredFormat': {'numberFormat': {'type': kind, 'pattern': pattern}}},
                    'fields': 'userEnteredFormat.numberFormat'}})
            requests += [{'repeatCell': {'range': {'sheetId': gid, 'startRowIndex': 0, 'endRowIndex': 1,
                                                   'startColumnIndex': 0, 'endColumnIndex': len(HEADER)},
                                         'cell': {'userEnteredFormat': {'textFormat': {'bold': True}}},
                                         'fields': 'userEnteredFormat.textFormat.bold'}},
                         {'updateSheetProperties': {'properties': {'sheetId': gid, 'gridProperties': {'frozenRowCount': 1}},
                                                    'fields': 'gridProperties.frozenRowCount'}}]
        if requests:
            ss.batchUpdate(spreadsheetId=sid, body={'requests': requests}).execute()
        # RAW: Product ID 19 digit tetap teks. Satu panggilan = semua tertulis atau tidak sama sekali.
        ss.values().update(spreadsheetId=sid, range=f"'{TAB}'!A1", valueInputOption='RAW',
                           body={'values': table}).execute(num_retries=5)
        ss.values().clear(spreadsheetId=sid, range=f"'{TAB}'!A{len(table) + 1}:{LAST_COL}").execute(num_retries=5)
    shown = [label(p) for p in sorted(periods)]
    shown = ', '.join(shown) if len(shown) < 4 else f'{len(shown)} periode ({shown[0]} s/d {shown[-1]})'
    return (f'Tersimpan di tab {TAB}: {len(new)} baris produk, {shown}'
            + (' (data periode yang sama diganti)' if replaced else '') + '.' + note)


def apply_to_sheet(service, start, end, sort, scope):
    """Kirim pilihan filter ke Rekomendasi Produk!B4:E4."""
    if SHEET_TAB not in tab_props(service):
        raise ValueError(f'Tab "{SHEET_TAB}" tidak ketemu di sheet Blood.')
    head = (read_tab(service, SHEET_TAB, 'B3:E3') or [[]])[0]
    if [str(h).strip() for h in head] != SHEET_LABELS:
        raise ValueError(f'Susunan filter di tab "{SHEET_TAB}" berubah (B3:E3 harus: {", ".join(SHEET_LABELS)}). '
                         'Tidak ada yang ditulis.')
    service.spreadsheets().values().update(
        spreadsheetId=blood_rules.SPREADSHEET_ID, range=f"'{SHEET_TAB}'!B4", valueInputOption='RAW',
        body={'values': [[serial(start), serial(end), sort, scope]]}).execute(num_retries=5)


def load_categories(service, tabs):
    if 'Product Category' not in tabs:
        return {}
    return {str(r[0]).strip(): str(r[2]).strip() for r in read_tab(service, 'Product Category', 'A:C')
            if len(r) > 2 and str(r[0]).strip().isdigit() and str(r[2]).strip()}


def load_all(service):
    tabs = tab_props(service)
    rows = _parse_tab(read_tab(service, TAB)) if TAB in tabs else []
    return dict(rows=rows or [], old_format=rows is None, categories=load_categories(service, tabs))


# ------------------------------------------------------------------- rekap ----
def category_from_name(name):
    """Aturan nama produk dari tab Product Category, buat Product ID yang belum terdaftar di sana."""
    for pattern, cat in ((r'bundle (cinta|deras|cutie|bersih kering|manis)', 'Mix Bundle'),
                         (r'menstruheat|backheat|kneeheat|neckheat|paket wfh|remaja jompo', 'Heat Patch'),
                         (r'panty pads|celana menstruasi', 'Panty Pads (Celana Menstruasi)'),
                         (r'liner', 'Panty Liner'),
                         (r'mudah dicuci|washable|lutchu', 'Corn Pads Washable'),
                         (r'jagung|corn', 'Corn Pads Ultra Thin')):
        if re.search(pattern, name, re.I):
            return cat
    return 'Belum dikategorikan'


def label(period):
    a, b = period
    return f'{a:%d/%m/%Y}' if a == b else f'{a:%d/%m/%Y} - {b:%d/%m/%Y}'


def overlapping(periods):
    """Dua periode pertama yang tanggalnya bertumpuk, atau None."""
    ps = sorted(periods)
    return next(((x, y) for x, y in zip(ps, ps[1:]) if y[0] <= x[1]), None)


def pick(periods, start, end):
    """(periode yang utuh di dalam rentang, periode yang cuma sebagian masuk, tanggal yang belum ada datanya)."""
    inside = [p for p in sorted(periods) if start <= p[0] and p[1] <= end]
    partial = [p for p in sorted(periods) if p not in inside and p[0] <= end and start <= p[1]]
    days = [start + datetime.timedelta(days=i) for i in range((end - start).days + 1)]
    return inside, partial, [d for d in days if not any(a <= d <= b for a, b in inside)]


def spans(days):
    """Tanggal berurutan diringkas: [1,2,3,5] -> '01/12/2026 - 03/12/2026, 05/12/2026'."""
    out = []
    for d in days:
        if out and (d - out[-1][1]).days == 1:
            out[-1] = (out[-1][0], d)
        else:
            out.append((d, d))
    return ', '.join(map(label, out))


def recap(data, periods, scope='Creator', sort='GMV'):
    """Satu dict per produk (kunci = RECAP_HEADER). Beberapa periode dijumlah; CTR & CTOR dihitung ulang dari jumlahnya."""
    gmv = 'Creator-attributed GMV' if scope == 'Creator' else 'Total GMV'
    cols = [gmv, f'{scope} items sold', 'Refunds', 'Items refunded', f'{scope} orders', f'{scope} SKU orders', 'Videos',
            'LIVE streams', f'{scope} impressions', f'{scope} clicks']
    acc, names = {}, {}
    for r in sorted((r for r in data['rows'] if period_of(r) in periods), key=period_of):
        names[r['Product ID']] = r['Product name']
        a = acc.setdefault(r['Product ID'], [0] * len(cols))
        for i, c in enumerate(cols):
            a[i] += r[c]
    out = []
    for pid, (g, qty, refund, items, orders, sku, videos, lives, views, clicks) in acc.items():
        if not (g or qty or views or clicks or videos or lives):
            continue
        out.append(dict(zip(RECAP_HEADER, [
            names[pid], pid, data['categories'].get(pid) or category_from_name(names[pid]), round(g), round(qty), round(refund),
            round(items), round(orders), sku / clicks if clicks else 0, round(videos), round(lives),
            clicks / views if views else 0, round(views), round(clicks), round(g / qty) if qty else 0])))
    first, second = ('Item sold', 'GMV') if sort == 'QTY' else ('GMV', 'Item sold')
    return sorted(out, key=lambda r: (-r[first], -r[second], -r['Product clicks'], r['Product ID']))


def to_xlsx(rows, title):
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Rekap Produk'
    ws.append([title])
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
                row[0].number_format = '0.00%' if h in ('CTR', 'CTOR') else '#,##0'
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


def page(st, credentials_file, user, app_log):
    import html
    banner = lambda msg, cls='': st.markdown(f'<div class="banner {cls}">{html.escape(msg)}</div>', unsafe_allow_html=True)
    st.markdown(f'<h1 class="ptitle">{PAGE}</h1>', unsafe_allow_html=True)
    st.markdown('<p class="psub">Blood · dari file laporan produk TikTok</p>', unsafe_allow_html=True)
    cred = credentials_file()
    if cred is None:
        st.error('credentials.json tidak ketemu dan [gcp_service_account] belum diisi di secrets.')
        return

    with st.container(key='form'):
        st.markdown(f'<p class="tgt"><b>1. Upload file produk</b> (mis. "Product BLOOD 1-20 Des.xlsx") ke tab <b>{TAB}</b>. '
                    'Hanya kolom yang dibutuhkan yang disimpan.</p>', unsafe_allow_html=True)
        turn = st.session_state.setdefault('op_turn', 0)  # ganti key = kosongkan uploader setelah selesai
        files = st.file_uploader('File laporan produk Blood', type=['xlsx'], accept_multiple_files=True, key=f'op_files_{turn}')
        st.caption('Tanggal dibaca dari baris "Analysis date" di file dan masuk ke kolom Start date & End date. Supaya rentang '
                   'tanggal di rekap bisa bebas, export satu file per hari lalu upload semuanya sekaligus.')
        replace_all = st.radio('Cara simpan', MODES, key=f'op_mode_{turn}', horizontal=True) == MODES[1]
        if replace_all:
            replace = False
            st.caption(f'Semua isi tab {TAB} dihapus, lalu diisi hanya dengan file yang di-upload sekarang.')
            sure = st.checkbox('Ya, hapus semua data lama', key=f'op_sure_{turn}')
        else:
            sure = True
            st.caption('Data lama tetap ada. Kalau periodenya sama persis dengan yang sudah tersimpan, periode itu saja yang diganti '
                       'supaya tidak dobel.')
            replace = st.checkbox('Ganti periode yang bertumpuk', key=f'op_replace_{turn}',
                                  help='Mis. data 1-20 Des sudah ada, lalu mau diganti dengan file harian 1 s/d 20 Des.')
        if st.button('Simpan ke RAW PRODUCT', type='primary', key='op_save', disabled=not files or not sure):
            new = []
            try:
                with st.spinner('Membaca file...'):
                    for f in files:
                        part = read_file(f.name, f.getvalue())
                        both = overlapping([period_of(part[0]), *{period_of(r) for r in new}])
                        if both:
                            raise ValueError(f'File yang di-upload bertumpuk tanggalnya: {label(both[0])} dan {label(both[1])}. '
                                             'Upload salah satu saja.')
                        new += part
                with st.spinner(f'Menulis ke tab {TAB}...'):
                    ok, msg = True, save_rows(get_service(cred), new, replace, replace_all)
            except Exception as e:
                ok, msg = False, str(e) if isinstance(e, ValueError) else f'Gagal ({type(e).__name__}): {str(e)[:300]}'
            else:
                st.session_state.pop('op_data', None)
                st.session_state.op_start = min(r['Start date'] for r in new)
                st.session_state.op_end = max(r['End date'] for r in new)
                st.session_state.op_turn += 1
            app_log(user, PAGE, ', '.join(f.name for f in files)[:300],
                    ', '.join(label(p) for p in sorted({period_of(r) for r in new})), blood_rules.SPREADSHEET_ID, TAB,
                    len(new) if ok else 0, ('OK: ' if ok else 'GAGAL: ') + msg)
            st.session_state.op_msg = (ok, msg)
            st.rerun()
        if st.session_state.get('op_msg'):
            ok, msg = st.session_state.pop('op_msg')
            banner(msg, 'ok' if ok else 'bad')

    with st.container(key='result'):
        c1, c2 = st.columns([4, 1], vertical_alignment='center')
        c1.markdown(f'<p class="tgt"><b>2. Rekap produk</b> dari tab {TAB}.</p>', unsafe_allow_html=True)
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
        periods = sorted({period_of(r) for r in data['rows']}, key=lambda p: (p[1], p[0]), reverse=True)
        if not periods:
            banner(f'Tab {TAB} masih berisi format lama. Upload file produk di atas; isi lamanya otomatis disalin ke tab cadangan.'
                   if data['old_format'] else f'Tab {TAB} masih kosong. Upload file produk di atas.')
            return
        st.session_state.setdefault('op_start', periods[0][0])
        st.session_state.setdefault('op_end', periods[0][1])
        c1, c2, c3, c4 = st.columns(4)
        start = c1.date_input('Dari tanggal', format='DD/MM/YYYY', key='op_start')
        end = c2.date_input('Sampai tanggal', format='DD/MM/YYYY', key='op_end')
        sort = c3.selectbox('Urutkan', ['GMV', 'QTY'], key='op_sort')
        scope = c4.selectbox('Penjualan dari', list(SCOPES), key='op_scope')
        if start > end:
            banner('"Dari tanggal" harus sebelum "Sampai tanggal".', 'bad')
            return
        chosen, partial, gaps = pick(periods, start, end)
        clash = overlapping(chosen)
        if clash:
            banner(f'Periode {label(clash[0])} dan {label(clash[1])} di tab {TAB} bertumpuk, jadi angkanya akan dobel. '
                   'Hapus salah satu di sheet.', 'bad')
            return
        if partial:
            banner(f'Tidak ikut dihitung karena cuma sebagian masuk rentang: {", ".join(map(label, partial))}. File itu isinya total '
                   'satu periode, tidak bisa dipotong per tanggal.')
        if gaps:
            banner(f'Belum ada data untuk {len(gaps)} dari {(end - start).days + 1} hari: {spans(gaps)}.')
        if not chosen:
            banner('Tidak ada data di rentang ini. Yang tersimpan: ' + ', '.join(label(p) for p in sorted(periods)[:10])
                   + (' ...' if len(periods) > 10 else ''))
            return
        if st.button(f'Terapkan ke sheet {SHEET_TAB}', key='op_apply',
                     help='Mengisi tanggal, urutan, dan sumber penjualan ini ke sel kuning di tab itu.'):
            try:
                apply_to_sheet(get_service(cred), start, end, sort, scope)
                banner(f'Tab {SHEET_TAB} sekarang menampilkan {label((start, end))}, {scope}, urut {sort}.', 'ok')
            except Exception as e:
                banner(str(e) if isinstance(e, ValueError) else f'Gagal ({type(e).__name__}): {str(e)[:300]}', 'bad')
        rows = recap(data, set(chosen), SCOPES[scope], sort)
        if not rows:
            banner('Tidak ada data produk untuk pilihan ini.')
            return
        rupiah = lambda n: 'Rp' + f'{n:,}'.replace(',', '.')
        m1, m2, m3 = st.columns(3)
        m1.metric('GMV', rupiah(sum(r['GMV'] for r in rows)))
        m2.metric('Item sold', f"{sum(r['Item sold'] for r in rows):,}".replace(',', '.'))
        m3.metric('Produk terjual', sum(r['Item sold'] > 0 for r in rows))
        money = [h for h in RECAP_HEADER[3:] if h not in ('CTR', 'CTOR')]
        st.dataframe(rows, hide_index=True, width='stretch', height=560, column_config={
            'Product name': st.column_config.TextColumn(width='large', pinned=True),
            **{h: st.column_config.NumberColumn(format='localized') for h in money},
            **{h: st.column_config.NumberColumn(format='percent') for h in ('CTR', 'CTOR')}})
        st.caption('CTOR = SKU orders / clicks. Refunds dan Items refunded selalu dari semua channel. Videos dan LIVE streams = '
                   'konten baru creator di periode itu; satu konten bisa memuat beberapa produk, jadi jangan dijumlah.')
        names = label((start, end))
        st.download_button('Download Excel', to_xlsx(rows, f'Blood - Rekap Produk ({names}, {scope})'), key='op_dl',
                           file_name=f'Rekap Produk Blood {names}.xlsx'.replace('/', '-').replace(',', ''))


if __name__ == '__main__':
    d = datetime.date
    assert len(HEADER) == _col(LAST_COL)
    assert to_day('01/12/2026') == to_day('2026-12-01') == to_day(46357) == d(2026, 12, 1) and to_day('x') is None
    assert number('Rp11.741.938') == 11741938 and round(number('5.67%'), 4) == 0.0567 and number('27430') == 27430
    assert category_from_name('Bundle Lutchu | Corn Pads') == 'Corn Pads Washable'
    assert category_from_name('Pembalut Cooling Blood') == 'Belum dikategorikan'
    p1, p2, p3 = (d(2026, 12, 1), d(2026, 12, 20)), (d(2026, 12, 21), d(2026, 12, 27)), (d(2026, 12, 20), d(2026, 12, 22))
    assert overlapping([p2, p1]) is None and overlapping([p1, p2, p3]) == (p1, p3)
    assert clashes({p1}, {p1, p2}) == [] and clashes({p3}, {p1, p2}) == [p1, p2]
    assert pick([p1, p2], d(2026, 12, 1), d(2026, 12, 22)) == ([p1], [p2], [d(2026, 12, 21), d(2026, 12, 22)])
    assert spans([d(2026, 12, 1), d(2026, 12, 2), d(2026, 12, 4)]) == '01/12/2026 - 02/12/2026, 04/12/2026'
    base = dict.fromkeys(METRICS, 0)
    mk = lambda p, pid, **k: {**base, 'Start date': p[0], 'End date': p[1], 'Product ID': pid, 'Product name': 'Liner', **k}
    demo = dict(categories={}, rows=[
        mk(p1, '1', **{'Creator-attributed GMV': 100, 'Creator items sold': 2, 'Creator SKU orders': 1, 'Creator clicks': 10, 'Creator impressions': 100}),
        mk(p2, '1', **{'Creator-attributed GMV': 100, 'Creator items sold': 2, 'Creator SKU orders': 3, 'Creator clicks': 10, 'Creator impressions': 300}),
        mk(p1, '2', **{'Creator-attributed GMV': 150, 'Creator items sold': 1, 'Creator clicks': 1})])
    r = recap(demo, {p1, p2})
    assert [x['Product ID'] for x in r] == ['1', '2'] and r[0]['CTOR'] == 0.2 and r[0]['CTR'] == 0.05 and r[0]['Harga rata-rata'] == 50
    assert [x['Product ID'] for x in recap(demo, {p1})] == ['2', '1'] and [x['Product ID'] for x in recap(demo, {p1}, sort='QTY')] == ['1', '2']
    print('OK')
