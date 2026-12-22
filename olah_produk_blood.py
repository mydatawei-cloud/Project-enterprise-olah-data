"""Fitur "Olah Produk" -- KHUSUS BLOOD. File ini berdiri sendiri: modul import brand lain tidak diubah.

1. Upload file TAP_GMV Blood -> video, LIVE, dan views diringkas per produk per hari ke tab "DATA KONTEN PRODUK"
   (termasuk baris yang GMV-nya 0, yang tidak masuk RAW TAP). Tanggal yang di-upload ulang diganti, bukan ditambah.
2. Rekap per produk untuk rentang tanggal pilihan: GMV, qty, order dibaca dari RAW SC + RAW TAP (cuma dibaca,
   tidak pernah ditulis), konten dari tab "DATA KONTEN PRODUK".

Satu-satunya tab yang ditulis file ini: DATA KONTEN PRODUK. Cek mandiri: python olah_produk_blood.py
"""

import datetime
import io
import re
import threading
import zipfile

import blood_rules
import cussons_month
from import_live_streaming_unified import to_number
from import_raw_tap_unified import iter_sheet_rows_streaming

PAGE = 'Olah Produk'
TAB = 'DATA KONTEN PRODUK'
HEADER = ['Date', 'Product ID', 'Product name', 'Videos', 'LIVE streams', 'Video views', 'LIVE views']
COUNTS = HEADER[3:]
RECAP_HEADER = ['Product name', 'Product ID', 'Product category', 'GMV', 'Item sold', 'Harga rata-rata', 'Orders',
                'Refund', 'Creator dengan sales', 'Videos with sales', 'LIVE with sales'] + COUNTS
_EPOCH = datetime.date(1899, 12, 30)
_WRITE_LOCK = threading.Lock()  # kunci sendiri, jadi tidak menahan import brand lain


# ------------------------------------------------------------- tanggal ----
def to_day(value):
    """Teks 'yyyy-mm-dd' / serial Sheets -> date. None kalau bukan tanggal."""
    s = str(value if value is not None else '').strip()
    m = re.match(r'(\d{4})-(\d{2})-(\d{2})', s)
    if m:
        return datetime.date(*map(int, m.groups()))
    if re.fullmatch(r'\d{5}(\.\d+)?', s):
        return _EPOCH + datetime.timedelta(days=int(float(s)))
    return None


def serial(day):
    return (day - _EPOCH).days


# ------------------------------------------------------ file TAP -> ringkas ----
def read_tap_content(source, sheet_name='Custom report'):
    """File TAP_GMV (path / file terbuka) -> {(tanggal, Product ID): [nama, videos, live, video views, live views]}."""
    if not zipfile.is_zipfile(source):
        raise ValueError('File bukan .xlsx yang valid. Export ulang dari TikTok sebagai .xlsx.')
    rows = iter_sheet_rows_streaming(source, sheet_name)
    header = {str(v or '').strip(): letter for letter, v in next(rows, {}).items()}
    missing = [h for h in ['Date', 'Product ID', 'Product name'] + COUNTS if h not in header]
    if missing:
        raise ValueError('Kolom tidak ketemu di file: ' + ', '.join(missing) + '. Pastikan ini file TAP_GMV.')
    shop = header.get('Shop name')
    out = {}
    for row in rows:
        day = to_day(row.get(header['Date']))
        pid = str(row.get(header['Product ID']) or '').strip()
        if day is None or not pid.isdigit():  # baris "Summary"
            continue
        if shop and 'blood' not in str(row.get(shop) or '').lower():
            raise ValueError(f'File ini berisi toko "{row.get(shop)}", bukan Blood. Tidak ada data yang ditulis.')
        rec = out.setdefault((day, pid), [str(row.get(header['Product name']) or '').strip()] + [0] * len(COUNTS))
        for i, name in enumerate(COUNTS, start=1):
            rec[i] += int(to_number(row.get(header[name])))
    if not out:
        raise ValueError('Tidak ada baris produk yang terbaca di file.')
    return out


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


def read_content_tab(service, tabs):
    """Isi DATA KONTEN PRODUK -> {(tanggal, Product ID): [nama, ...angka]}. {} kalau tabnya belum ada / kosong."""
    if TAB not in tabs:
        return {}
    rows = read_tab(service, TAB, 'A:G')
    if not rows:
        return {}
    if [str(c).strip() for c in rows[0]] != HEADER:
        raise ValueError(f'Header tab "{TAB}" berubah. Kembalikan ke: {", ".join(HEADER)}. Tidak ada data yang ditulis.')
    out = {}
    for n, r in enumerate(rows[1:], start=2):
        r = r + [''] * (len(HEADER) - len(r))
        if not any(str(c).strip() for c in r):
            continue
        day = to_day(r[0])
        if day is None:  # jangan sampai baris yang tidak terbaca hilang waktu tab ditulis ulang
            raise ValueError(f'Tanggal di tab "{TAB}" baris {n} tidak terbaca ("{r[0]}"). Betulkan dulu. '
                             'Tidak ada data yang ditulis.')
        out[(day, str(r[1]).strip())] = [str(r[2])] + [int(to_number(v)) for v in r[3:7]]
    return out


def save_content(service, new):
    """Gabungkan ringkasan baru ke DATA KONTEN PRODUK. Tanggal yang ada di `new` diganti seluruhnya.
    Return (jumlah tanggal baru, jumlah tanggal yang diganti)."""
    ss = service.spreadsheets()
    sid = blood_rules.SPREADSHEET_ID
    with _WRITE_LOCK:
        tabs = tab_props(service)
        old = read_content_tab(service, tabs)
        days, old_days = {d for d, _ in new}, {d for d, _ in old}
        merged = {k: v for k, v in old.items() if k[0] not in days}
        merged.update(new)
        values = [HEADER] + [[serial(d), pid] + rec for (d, pid), rec in sorted(merged.items())]
        if TAB not in tabs:
            reply = ss.batchUpdate(spreadsheetId=sid, body={'requests': [{'addSheet': {'properties': {
                'title': TAB, 'gridProperties': {'rowCount': len(values) + 1000, 'columnCount': len(HEADER),
                                                 'frozenRowCount': 1}}}}]}).execute()
            props = reply['replies'][0]['addSheet']['properties']
            ss.batchUpdate(spreadsheetId=sid, body={'requests': [
                {'repeatCell': {'range': {'sheetId': props['sheetId'], 'startRowIndex': 1, 'startColumnIndex': 0,
                                          'endColumnIndex': 1},
                                'cell': {'userEnteredFormat': {'numberFormat': {'type': 'DATE', 'pattern': 'yyyy-mm-dd'}}},
                                'fields': 'userEnteredFormat.numberFormat'}},
                {'repeatCell': {'range': {'sheetId': props['sheetId'], 'startRowIndex': 0, 'endRowIndex': 1},
                                'cell': {'userEnteredFormat': {'textFormat': {'bold': True}}},
                                'fields': 'userEnteredFormat.textFormat.bold'}}]}).execute()
        else:
            props = tabs[TAB]
        short = len(values) + 1 - props['gridProperties']['rowCount']
        if short > 0:
            ss.batchUpdate(spreadsheetId=sid, body={'requests': [{'appendDimension': {
                'sheetId': props['sheetId'], 'dimension': 'ROWS', 'length': short + 1000}}]}).execute()
        # RAW: Product ID 19 digit tetap teks. Satu panggilan = semua tertulis atau tidak sama sekali.
        ss.values().update(spreadsheetId=sid, range=f"'{TAB}'!A1", valueInputOption='RAW',
                           body={'values': values}).execute(num_retries=5)
        ss.values().clear(spreadsheetId=sid, range=f"'{TAB}'!A{len(values) + 1}:G").execute(num_retries=5)
    return len(days - old_days), len(days & old_days)


def _table(rows, first):
    """Baris tab RAW -> list of dict per nama header. `first` = nama header kolom A."""
    at = next((i for i, r in enumerate(rows[:10]) if r and str(r[0]).strip() == first), None)
    if at is None:
        raise ValueError(f'Baris header "{first}" tidak ketemu.')
    head = [str(h).strip() for h in rows[at]]
    return [dict(zip(head, r + [''] * (len(head) - len(r)))) for r in rows[at + 1:] if any(str(c).strip() for c in r)]


def load_sales(service, tabs):
    """RAW SC + RAW TAP -> list baris penjualan dengan bentuk yang sama."""
    names = {k: cussons_month.setting('BLOOD', f'Tab {k}') or k for k in ('RAW SC', 'RAW TAP')}
    need = {'RAW SC': ('Order ID', ['Date', 'Product ID', 'Product Name', 'Creator Username', 'Est. Commission Base',
                                    'Quantity', 'Content Type', 'Content ID', 'Fully returned or refunded']),
            'RAW TAP': ('Date', ['Creator name', 'Product ID', 'Product name', 'Creator-attributed GMV',
                                 'Creator-attributed items sold', 'Creator-attributed orders', 'GMV (refund)',
                                 'Creator video-attributed orders', 'Creator LIVE-attributed orders'])}
    raw = {}
    for kind, (first, cols) in need.items():
        if names[kind] not in tabs:
            raise ValueError(f'Tab "{names[kind]}" tidak ketemu di sheet Blood.')
        raw[kind] = _table(read_tab(service, names[kind]), first)
        missing = [c for c in cols if raw[kind] and c not in raw[kind][0]]
        if missing:
            raise ValueError(f'Kolom tidak ketemu di tab "{names[kind]}": ' + ', '.join(missing))
    out = []
    for r in raw['RAW SC']:
        kind = str(r['Content Type']).strip()
        gmv = to_number(r['Est. Commission Base'])  # keputusan tim: SC pakai Est. Commission Base, bukan Payment Amount
        out.append(dict(day=to_day(r['Date']), pid=str(r['Product ID']).strip(), name=str(r['Product Name']),
                        creator=str(r['Creator Username']).strip().lower(), gmv=gmv, qty=to_number(r['Quantity']),
                        order=str(r['Order ID']), orders=0,
                        refund=gmv if str(r['Fully returned or refunded']).strip().lower() == 'yes' else 0,
                        video=str(r['Content ID']) if kind == 'Video' else None,
                        live=str(r['Content ID']) if kind == 'Livestream' else None))
    for r in raw['RAW TAP']:
        creator = str(r['Creator name']).strip().lower()
        unit = f'TAP|{r["Date"]}|{creator}'  # TAP tidak punya Content ID: 1 creator per hari dihitung 1 konten
        out.append(dict(day=to_day(r['Date']), pid=str(r['Product ID']).strip(), name=str(r['Product name']),
                        creator=creator, gmv=to_number(r['Creator-attributed GMV']),
                        qty=to_number(r['Creator-attributed items sold']), order=None,
                        orders=to_number(r['Creator-attributed orders']), refund=to_number(r['GMV (refund)']),
                        video=unit if to_number(r['Creator video-attributed orders']) else None,
                        live=unit if to_number(r['Creator LIVE-attributed orders']) else None))
    return [r for r in out if r['day'] and r['pid']]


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
    sales = load_sales(service, tabs)
    months = sorted({(r['day'].year, r['day'].month) for r in sales})
    return dict(sales=sales, content=read_content_tab(service, tabs), categories=load_categories(service, tabs),
                rosters=load_rosters(service, tabs, months))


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

    def get(pid, name):
        return acc.setdefault(pid, dict(name=name, gmv=0, qty=0, orders=0, refund=0, order_ids=set(), creators=set(),
                                        videos=set(), lives=set(), content=[0] * len(COUNTS)))

    for r in data['sales']:
        if not start <= r['day'] <= end:
            continue
        if community and r['creator'] not in (data['rosters'].get((r['day'].year, r['day'].month)) or ()):
            continue
        a = get(r['pid'], r['name'])
        for k in ('gmv', 'qty', 'orders', 'refund'):
            a[k] += r[k]
        for key, value in (('order_ids', r['order']), ('creators', r['creator']), ('videos', r['video']), ('lives', r['live'])):
            if value:
                a[key].add(value)
    for (day, pid), rec in data['content'].items():
        if start <= day <= end and any(rec[1:]):
            a = get(pid, rec[0])
            a['content'] = [x + y for x, y in zip(a['content'], rec[1:])]
    rows = [dict(zip(RECAP_HEADER, [
        a['name'], pid, data['categories'].get(pid) or category_from_name(a['name']), round(a['gmv']), round(a['qty']),
        round(a['gmv'] / a['qty']) if a['qty'] else 0, round(len(a['order_ids']) + a['orders']), round(a['refund']),
        len(a['creators']), len(a['videos']), len(a['lives'])] + a['content'])) for pid, a in acc.items()]
    first, second = ('Item sold', 'GMV') if sort == 'QTY' else ('GMV', 'Item sold')
    return sorted(rows, key=lambda r: (-r[first], -r[second], -r['Videos'], -r['LIVE streams'], r['Product ID']))


def missing_days(data, start, end):
    """Tanggal dalam rentang yang belum punya data konten."""
    have = {d for d, _ in data['content']}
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

    with st.container(key='form'):
        st.markdown(f'<p class="tgt"><b>1. Tambah data konten</b> (video, LIVE, views) dari file TAP_GMV ke tab '
                    f'<b>{TAB}</b>. RAW TAP dan RAW SC tidak diubah.</p>', unsafe_allow_html=True)
        turn = st.session_state.setdefault('op_turn', 0)  # ganti key = kosongkan uploader setelah selesai
        files = st.file_uploader('File TAP_GMV Blood (boleh beberapa sekaligus)', type=['xlsx'],
                                 accept_multiple_files=True, key=f'op_files_{turn}')
        st.caption('Tanggal yang sudah ada diganti dengan isi file terbaru, jadi upload ulang tidak bikin dobel.')
        if st.button('Simpan data konten', type='primary', key='op_save', disabled=not files):
            try:
                new = {}
                with st.spinner('Membaca file...'):
                    for f in files:
                        part = read_tap_content(io.BytesIO(f.getvalue()))
                        clash = {d for d, _ in new} & {d for d, _ in part}
                        if clash:
                            raise ValueError(f'Tanggal {_short(sorted(clash))} ada di lebih dari satu file. '
                                             'Upload satu file saja untuk tanggal itu.')
                        new.update(part)
                with st.spinner('Menulis ke sheet...'):
                    added, replaced = save_content(get_service(cred), new)
            except Exception as e:
                msg, ok = (str(e) if isinstance(e, ValueError) else f'Gagal ({type(e).__name__}): {str(e)[:300]}'), False
            else:
                msg, ok = f'Tersimpan: {added} tanggal baru, {replaced} tanggal diganti.', True
                st.session_state.pop('op_data', None)
                st.session_state.op_turn += 1
            days = sorted({d for d, _ in new})
            app_log(user, PAGE, ', '.join(f.name for f in files)[:300],
                    f'{days[0]:%d-%m-%Y} s/d {days[-1]:%d-%m-%Y}' if days else '', blood_rules.SPREADSHEET_ID, TAB,
                    len(new) if ok else 0, ('OK: ' if ok else 'GAGAL: ') + msg)
            st.session_state.op_msg = (ok, msg)
            st.rerun()
        if st.session_state.get('op_msg'):
            ok, msg = st.session_state.pop('op_msg')
            banner(msg, 'ok' if ok else 'bad')

    with st.container(key='result'):
        c1, c2 = st.columns([4, 1], vertical_alignment='center')
        c1.markdown('<p class="tgt"><b>2. Rekap produk</b> dari RAW SC, RAW TAP, dan data konten.</p>', unsafe_allow_html=True)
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
        all_days = {r['day'] for r in data['sales']} | {d for d, _ in data['content']}
        if not all_days:
            banner('Belum ada data di RAW SC, RAW TAP, maupun data konten.')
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
            banner(f'Data konten belum ada untuk {len(gaps)} tanggal: {_short(gaps)}. Kolom Videos, LIVE streams, dan views '
                   'belum lengkap sampai file TAP-nya di-upload di atas.')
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
    s = dict(day=d(2026, 12, 1), pid='1', name='Liner', creator='a', gmv=100, qty=2, order='o1', orders=0, refund=0,
             video='v1', live=None)
    demo = dict(sales=[s, dict(s, pid='2', gmv=300, qty=1, creator='luar'), dict(s, day=d(2026, 11, 30), gmv=999)],
                content={(d(2026, 12, 1), '1'): ['Liner', 3, 1, 50, 9], (d(2026, 12, 2), '3'): ['Pads', 1, 0, 5, 0]},
                categories={}, rosters={(2026, 12): {'a'}, (2026, 11): set()})
    r = recap(demo, d(2026, 12, 1), d(2026, 12, 2))
    assert [x['Product ID'] for x in r] == ['2', '1', '3'] and r[1]['Videos'] == 3 and r[1]['Harga rata-rata'] == 50
    assert [x['Product ID'] for x in recap(demo, d(2026, 12, 1), d(2026, 12, 2), sort='QTY')] == ['1', '2', '3']
    assert [x['Product ID'] for x in recap(demo, d(2026, 12, 1), d(2026, 12, 2), community=True)] == ['1', '3']
    assert missing_days(demo, d(2026, 12, 1), d(2026, 12, 3)) == [d(2026, 12, 3)]
    print('OK')
