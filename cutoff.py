"""Cek sebelum import: tab tujuan & roster bulan itu ada di sheet, tanggal terakhir yang sudah ada
di tab tujuan, dan tumpang tindih sama file yang mau diimport (Raw TAP & Raw SC tidak punya cek duplikat)."""

import datetime
import difflib

from google.oauth2 import service_account
from googleapiclient.discovery import build
from openpyxl.utils import get_column_letter

import blood_rules
import cussons_month
import npure_rules
import ouji_rules
import tango_rules

ROSTER_RULES = {'CUSSONS': cussons_month, 'NPURE': npure_rules, 'BLOOD': blood_rules,
                'OUJI': ouji_rules, 'TANGO': tango_rules}  # Ellips tanpa cek roster
BLOOD_LIKE = ('BLOOD', 'OUJI', 'TANGO')  # template sheet Blood: 1 tab semua bulan, roster mulai baris 14
_EPOCH = datetime.date(1899, 12, 30)
_FORMATS = ('%Y-%m-%d %H:%M:%S', '%Y-%m-%d', '%d/%m/%Y %H:%M:%S', '%d/%m/%Y')


def parse_day(value):
    """Tanggal (date) dari datetime / serial Sheets / teks tanggal. None kalau bukan tanggal."""
    if isinstance(value, datetime.datetime):
        return value.date()
    if isinstance(value, datetime.date):
        return value
    if isinstance(value, str):
        s = value.strip()
        for fmt in _FORMATS:
            try:
                return datetime.datetime.strptime(s, fmt).date()
            except ValueError:
                pass
        try:
            value = float(s)
        except ValueError:
            return None
    if isinstance(value, (int, float)) and 30000 < value < 80000:
        return _EPOCH + datetime.timedelta(days=int(value))
    return None


def fmt(d):
    return d.strftime('%d-%m-%Y')


def read_service(credentials_file):
    creds = service_account.Credentials.from_service_account_file(
        credentials_file, scopes=['https://www.googleapis.com/auth/spreadsheets.readonly'])
    return build('sheets', 'v4', credentials=creds)


def list_tabs(service, spreadsheet_id):
    meta = service.spreadsheets().get(spreadsheetId=spreadsheet_id,
                                      fields='sheets.properties.title').execute(num_retries=5)
    return [s['properties']['title'] for s in meta['sheets']]


def header_row(service, spreadsheet_id, sheet, first):
    """Baris header tab (yang kolom A-nya `first`, dicari di 10 baris teratas) -> {huruf kolom: nama header}."""
    rows = service.spreadsheets().values().get(
        spreadsheetId=spreadsheet_id, range=f"'{sheet}'!A1:AZ10").execute(num_retries=5).get('values', [])
    row = next((r for r in rows if r and str(r[0]).strip() == first), [])
    return {get_column_letter(i + 1): str(h).strip() for i, h in enumerate(row)}


def read_settings(service, sheet_id, tab='Setting'):
    """Baris tab Setting (tanpa header, dipanjangkan ke 7 kolom). [] kalau tabnya belum ada."""
    if tab not in list_tabs(service, sheet_id):
        return []
    rows = service.spreadsheets().values().get(
        spreadsheetId=sheet_id, range=f"'{tab}'!A2:G").execute(num_retries=3).get('values', [])
    return [r + [''] * (7 - len(r)) for r in rows]


def check_month_tabs(service, spreadsheet_id, brand, months, target):
    """Panggil sebelum nulis apa pun. `months` = {(tahun, bulan)} data yang mau masuk, `target` = tab tujuan.
    Cari tab tujuan & roster tiap bulan di daftar tab asli (nama roster aslinya dicatat di ROSTER_TABS, jadi
    rumus VLOOKUP nunjuk tab yang benar). Return (nama asli tab tujuan, pesan error | None)."""
    tabs = list_tabs(service, spreadsheet_id)
    years = [y for y, _ in months] or [datetime.date.today().year]
    real_target = cussons_month.find_tab(tabs, target, years[0])
    missing = [] if real_target else [target]
    rules = ROSTER_RULES.get(brand)
    for year, month in sorted(months) if rules else ():
        wanted = rules.roster_name(year, month, resolved=False)
        real = cussons_month.find_tab(tabs, wanted, year)
        if real:
            rules.ROSTER_TABS[(year, month)] = real
        else:
            missing.append(wanted)
    if not missing:
        return real_target, None
    detail = []
    for name in missing:
        near = difflib.get_close_matches(name, tabs, 2, 0.6)
        detail.append(f'"{name}"' + (f' (yang mirip: {", ".join(near)})' if near else ''))
    return real_target or target, (f'Tab tidak ketemu di sheet: {"; ".join(detail)}. Buat tabnya atau betulkan '
                                   'namanya, lalu import lagi. Belum ada data yang ditulis.')


def sheet_last_day(service, spreadsheet_id, sheet, header_names=(), col=None):
    """Tanggal terbesar di kolom `col` (huruf) atau di kolom yang headernya salah satu `header_names`
    (dicari di 150 baris pertama; nama yang lebih awal di `header_names` diutamakan, bukan yang paling kiri).
    None kalau header gak ketemu / kolom kosong. Error API (tab gak ada) dilempar."""
    values = service.spreadsheets().values()
    if col is None:
        top = values.get(spreadsheetId=spreadsheet_id, range=f"'{sheet}'!A1:AZ150").execute().get('values', [])
        idx = next((j for n in header_names for row in top for j, c in enumerate(row)
                    if str(c).strip().lower() == n.lower()), None)
        if idx is None:
            return None
        col = get_column_letter(idx + 1)
    rows = values.get(spreadsheetId=spreadsheet_id, range=f"'{sheet}'!{col}:{col}",
                      valueRenderOption='UNFORMATTED_VALUE').execute().get('values', [])
    days = [d for d in (parse_day(r[0]) for r in rows if r) if d and 2020 <= d.year <= 2100]
    return max(days) if days else None


def guard(service, spreadsheet_id, sheet, days, allow, header_names=(), col=None):
    """True kalau import boleh lanjut. Cetak cut-off sheet; kalau tanggal file tumpang tindih
    dan belum diizinkan, cetak ERROR dan return False."""
    last = sheet_last_day(service, spreadsheet_id, sheet, header_names, col)
    days = [d for d in days if d]
    if last is None or not days:
        print('Cut-off sheet: tidak terbaca (tab kosong / header tanggal tidak ketemu), cek tumpang tindih dilewati.')
        return True
    print(f'Cut-off sheet "{sheet}": data terakhir {fmt(last)}. File ini {fmt(min(days))} s/d {fmt(max(days))}.')
    if min(days) > last:
        return True
    if allow:
        print('PERINGATAN: tanggal tumpang tindih, tetap lanjut karena diizinkan.')
        return True
    print(f'ERROR: tanggal file tumpang tindih dengan data di sheet (sheet sudah sampai {fmt(last)}, '
          f'file mulai {fmt(min(days))}). Import dibatalkan supaya tidak dobel. '
          'Kalau memang koreksi/backfill, centang "Izinkan tanggal tumpang tindih" di Opsi lanjutan.')
    return False


if __name__ == '__main__':
    d = datetime.date
    assert parse_day(46315) == d(2026, 10, 20) and parse_day("46315") == d(2026, 10, 20)
    assert parse_day('2026-10-05') == d(2026, 10, 5) and parse_day('05/10/2026 13:00:00') == d(2026, 10, 5)
    assert parse_day('Date') is None and parse_day(12) is None

    class _Fake:  # service palsu: header 'Date' di kolom B, tanggal terakhir 2026-10-05
        def spreadsheets(self): return self
        def values(self): return self
        def get(self, spreadsheetId, range, valueRenderOption=None): self.r = range; return self
        def execute(self):
            return {'values': [['x', 'Date']]} if 'AZ150' in self.r else {'values': [['Date'], [46296], [46300]]}
    assert sheet_last_day(_Fake(), 's', 'T', ['Date']) == d(2026, 10, 5)
    f = _Fake()  # nama header yang lebih awal diutamakan walau kolomnya lebih kanan
    sheet_last_day(f, 's', 'T', ['Date', 'x'])
    assert f.r == "'T'!B:B", f.r
    assert guard(_Fake(), 's', 'T', [d(2026, 10, 6)], False, ['Date'])
    assert not guard(_Fake(), 's', 'T', [d(2026, 10, 5)], False, ['Date'])
    assert guard(_Fake(), 's', 'T', [d(2026, 10, 5)], True, ['Date'])

    class _Tabs:  # service palsu: cuma daftar tab
        def __init__(self, *tabs): self.tabs = tabs
        def spreadsheets(self): return self
        def get(self, **_): return self
        def execute(self, **_): return {'sheets': [{'properties': {'title': t}} for t in self.tabs]}

    find = cussons_month.find_tab
    # nama asli yang pernah dipakai di sheet (Sept/Oct/Okt/spasi dobel) harus ketemu
    assert find(['Creator Performance-Oct'], 'Creator Performance-October', 2026) == 'Creator Performance-Oct'
    assert find(['Creator Performance-Okt'], 'Creator Performance-October', 2026) == 'Creator Performance-Okt'
    assert find(['Creator Performance-Sept'], 'Creator Performance-September', 2026) == 'Creator Performance-Sept'
    assert find(['creator performance - NOV'], 'Creator Performance-November', 2026) == 'creator performance - NOV'
    assert find(['TAP Cussons (1-30  November)'], 'TAP Cussons (1-30 November)', 2026) == 'TAP Cussons (1-30  November)'
    assert find(['TAP Cussons (1-31 Nov)'], 'TAP Cussons (1-30 November)', 2026) == 'TAP Cussons (1-31 Nov)'
    assert find([' VIDEO BANK'], ' VIDEO BANK', 2026) == ' VIDEO BANK'
    # jangan salah tab: bulan lain, tahun lain, salinan, TAP vs SC, atau kandidat dobel
    assert find(['Creator Performance-Oct'], 'Creator Performance-November', 2026) is None
    assert find(["Creator Performance PZ Cussons November'25"], "Creator Performance PZ Cussons November'26", 2026) is None
    assert find(['Copy of Creator Performance-Nov'], 'Creator Performance-November', 2026) is None
    assert find(['SC Cussons (1-30 November)'], 'TAP Cussons (1-30 November)', 2026) is None
    assert find(['Creator Performance-Nov', 'Creator Performance Nopember'], 'Creator Performance-November', 2026) is None

    nov = {(2026, 11)}
    sheet, err = check_month_tabs(_Tabs('RAW TAP', 'Creator Performance-Nov'), 's', 'BLOOD', nov, 'RAW TAP')
    assert (sheet, err) == ('RAW TAP', None) and blood_rules.roster_name(2026, 11) == 'Creator Performance-Nov'
    assert npure_rules.roster_name(2026, 11) == 'Creator Performance-November'  # brand lain tidak ikut berubah
    sheet, err = check_month_tabs(_Tabs('RAW TAP', 'Creator Performance-Oct'), 's', 'NPURE', nov, 'RAW TAP')
    assert sheet == 'RAW TAP' and '"Creator Performance-November"' in err and 'Creator Performance-Oct' in err
    sheet, err = check_month_tabs(_Tabs("Creator Performance PZ Cussons Nov'26"), 's', 'CUSSONS', nov, 'TAP Cussons (1-30 November)')
    assert sheet == 'TAP Cussons (1-30 November)' and 'TAP Cussons' in err and 'PZ Cussons' not in err
    assert check_month_tabs(_Tabs('RAW'), 's', 'ELLIPS', nov, 'RAW') == ('RAW', None)
    # Setting: nilai sheet menang atas bawaan, baris salah dilewati + disebut
    s, errs = cussons_month.parse_settings([
        ['Blood', '2026', 'Desember', 'Batas minggu', '6, 13, 20, 27'],
        ['NPURE', '2026', '12', 'tab roster', 'CP Des'],
        ['PZ Cussons', '', '', 'Tab RAW TAP', 'TAP Cussons (semua)'],
        ['NPURE', '', '', 'Tab Video Bank', ' VIDEO BANK'],
        ['', '', '', '', ''],
        ['BLOOD', '2026', 'Nov', 'Batas minggu', 'tidak tahu'],
        ['BLOOD', '', 'Nov', 'Tab roster', 'X'],
        ['BLOOD', '', '', 'Batas minggu', '1, 2, 3, 4'],
        ['ELLIPS', '2026', '11', 'Tab roster', 'X'],
        ['BLOOD', '2026', '11', 'Warna', 'X'],
        ['BLOOD', '2026', '11', 'Batas minggu', '1-10, 11-20, 21-30'],  # 3 minggu, gaya rentang
    ])
    assert [e.split(':')[0] for e in errs] == ['baris 7', 'baris 8', 'baris 9', 'baris 10', 'baris 11'], errs
    assert s == {('BLOOD', 'Batas minggu', 2026, 12): (6, 13, 20, 27), ('NPURE', 'Tab roster', 2026, 12): 'CP Des',
                 ('BLOOD', 'Batas minggu', 2026, 11): (10, 20),
                 ('CUSSONS', 'Tab RAW TAP', None, None): 'TAP Cussons (semua)',
                 ('NPURE', 'Tab Video Bank', None, None): ' VIDEO BANK'}, s
    cussons_month.SETTINGS = s
    assert blood_rules.week_ends(2026, 12) == (6, 13, 20, 27) and blood_rules.week_ends(2026, 11) == (10, 20)
    blood_rules.RUN_WEEK_ENDS = {(2026, 11): (5, 25)}  # kotak isian di halaman import menang atas Setting
    assert blood_rules.week_ends(2026, 11) == (5, 25)
    blood_rules.RUN_WEEK_ENDS = {}
    assert cussons_month.tab_name('TAP', 2026, 11) == 'TAP Cussons (semua)'
    assert cussons_month.tab_name('SC', 2026, 11) == 'SC Cussons (1-30 November)'
    sheet, err = check_month_tabs(_Tabs('RAW TAP', 'CP Des', 'Creator Performance-Des'), 's', 'NPURE', {(2026, 12)}, 'RAW TAP')
    assert err is None and npure_rules.roster_name(2026, 12) == 'CP Des'  # Setting menang atas tebakan nama
    cussons_month.SETTINGS = {}
    assert npure_rules.roster_name(2026, 12, resolved=False) == 'Creator Performance-December'

    # label minggu asli di sheet produksi (dibaca 2026-11-10) harus sama dengan aturan otomatis
    assert [cussons_month.week_ends(2026, m) for m in (7, 8, 9, 10)] == \
        [(5, 12, 19, 26), (2, 9, 16, 23), (6, 13, 20, 27), (4, 11, 18, 25)]  # Cussons: Jul-Okt, akhir minggu = Minggu
    assert [npure_rules.week_ends(2026, m) for m in (8, 9, 10, 11)] == \
        [(5, 12, 19, 26), (2, 9, 16, 23), (7, 14, 21, 28), (4, 11, 18, 25)]  # NPURE: Agu-Nov, Kamis-Rabu
    assert blood_rules.week_ends(2026, 10) == (5, 12, 19, 26) and cussons_month.week_ends(2026, 12) == (6, 13, 20, 27)
    # November 2026 (1-8, 9-15, 16-22, 23-30) datang dari sheet Setting, bukan dari kode
    cussons_month.SETTINGS, _ = cussons_month.parse_settings([
        ['CUSSONS', '2026', 'November', 'Batas minggu', '8, 15, 22'], ['BLOOD', '2026', 'November', 'Batas minggu', '8, 15, 22']])
    assert cussons_month.week_ends(2026, 11) == blood_rules.week_ends(2026, 11) == (8, 15, 22)
    cussons_month.SETTINGS = {}
    assert cussons_month.week_ends(2026, 11) == (1, 8, 15, 22)  # tanpa Setting: aturan otomatis

    # tiap bulan, tiap brand: batas minggu & rumus WEEK harus jadi tanpa diisi manual
    for rules in ROSTER_RULES.values():
        for y in (2026, 2027, 2028):
            for m in range(1, 13):
                ends = rules.week_ends(y, m)
                assert ends and list(ends) == sorted(set(ends)), (rules, y, m, ends)
                assert cussons_month.week_formula('A2', m, ends).startswith('=UPPER')
    print('OK')
