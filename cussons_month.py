"""Aturan per-bulan Cussons buat import_raw_tap_unified & import_raw_data_sc_unified:
nama tab, nama roster, rumus WEEK. Bulan baru otomatis (minggu Senin-Minggu, sama dengan data Jul-Okt 2026).
Bulan yang beda diisi di menu Setting app (sheet Setting), BUKAN di kode."""

import calendar
import datetime
import re

MONTH_NAME_EN = {
    1: 'January', 2: 'February', 3: 'March', 4: 'April', 5: 'May', 6: 'June',
    7: 'July', 8: 'August', 9: 'September', 10: 'October', 11: 'November', 12: 'December',
}

# Semua ejaan bulan yang mungkin dipakai di nama tab.
_MONTH_OF_WORD = {w: m for m, words in {
    1: 'jan january januari', 2: 'feb february februari peb pebruari', 3: 'mar march maret', 4: 'apr april',
    5: 'may mei', 6: 'jun june juni', 7: 'jul july juli', 8: 'aug agu agt ags agus august agustus',
    9: 'sep sept september', 10: 'oct okt october oktober', 11: 'nov nop november nopember',
    12: 'dec des december desember',
}.items() for w in words.split()}

# Nama asli tab roster per (tahun, bulan), diisi cutoff.check_month_tabs.
ROSTER_TABS = {}

# Setting dari halaman Setting app (tab "Setting" di sheet setting): {(brand, jenis, tahun, bulan): nilai}.
# tahun/bulan None = berlaku semua bulan (khusus nama tab). Diganti utuh (bukan diubah isinya) tiap app baca ulang.
SETTINGS = {}
KINDS = ('Batas minggu', 'Tab roster', 'Tab RAW TAP', 'Tab RAW SC', 'Tab Live Streaming', 'Tab Video Bank')
BRAND_KEYS = ('CUSSONS', 'NPURE', 'BLOOD', 'OUJI', 'TANGO')



def weekday_ends(year, month, weekday):
    """Tanggal `weekday` (0=Senin) pertama sampai keempat = akhir minggu 1-4 (minggu 5 = sisa bulan)."""
    last = calendar.monthrange(year, month)[1]
    return tuple([d for d in range(1, last + 1) if datetime.date(year, month, d).weekday() == weekday][:4])


def week_ends(year, month):
    """Tanggal terakhir tiap minggu: dari Setting kalau ada, selain itu hari Minggu pertama-keempat
    (keputusan user 2026-11-10; cocok dengan label Jul, Agu, Sep, Okt 2026 di sheet)."""
    return setting('CUSSONS', 'Batas minggu', year, month) or weekday_ends(year, month, 6)


def setting(brand, kind, year=None, month=None):
    """Nilai dari halaman Setting: yang khusus bulan itu dulu, lalu yang berlaku semua bulan. None kalau tidak ada."""
    return SETTINGS.get((brand, kind, year, month)) or SETTINGS.get((brand, kind, None, None))


def parse_settings(rows):
    """Baris tab Setting (tanpa header: Brand, Tahun, Bulan, Jenis, Nilai, ...) -> ({kunci: nilai}, [pesan error]).
    Baris yang salah dilewati (dan disebut di pesan error), baris sisanya tetap dipakai."""
    out, errors = {}, []
    kinds = {k.lower(): k for k in KINDS}
    for n, row in enumerate(rows, start=2):
        brand, year, month, kind, value = (list(row) + [''] * 5)[:5]
        if not any(str(c).strip() for c in (brand, year, month, kind, value)):
            continue
        brand = str(brand).strip().upper().replace('PZ ', '')
        kind = kinds.get(str(kind).strip().lower())
        year, month = str(year).strip(), str(month).strip().lower()
        try:
            if brand not in BRAND_KEYS:
                raise ValueError(f'brand "{brand}" tidak dikenal')
            if not kind:
                raise ValueError('kolom Jenis harus salah satu: ' + ', '.join(KINDS))
            if month:
                m = int(month) if month.isdigit() else _MONTH_OF_WORD.get(month)
                if not m or not 1 <= m <= 12:
                    raise ValueError(f'bulan "{month}" tidak dikenal')
                if not year.isdigit() or not 2020 <= int(year) <= 2100:
                    raise ValueError('Tahun wajib diisi kalau Bulan diisi')
                key = (brand, kind, int(year), m)
            elif kind == 'Batas minggu':
                raise ValueError('Batas minggu wajib diisi Tahun dan Bulan')
            else:
                key = (brand, kind, None, None)
            if kind == 'Batas minggu':
                out[key] = parse_week_ends(value, key[2], key[3])
            elif not str(value).strip():
                raise ValueError('Nilai (nama tab) kosong')
            else:
                out[key] = str(value)  # apa adanya: nama tab bisa diawali spasi (" VIDEO BANK")
        except ValueError as e:
            errors.append(f'baris {n}: {e}')
    return out, errors


def _tab_key(name, year):
    """'TAP Cussons (1-30  Nov)' -> ['tap', 'cussons', 11]: abaikan huruf besar, spasi, tanda baca,
    rentang tanggal, tahun ini, dan ejaan bulan. Tahun lain tetap beda ("Nov'25" bukan Nov 2026)."""
    words = re.findall(r'[a-z]+|\d+', re.sub(r'\d+\s*-\s*\d+', ' ', name.lower()))
    return [_MONTH_OF_WORD.get(w, w) for w in words if w not in (str(year), str(year)[-2:])]


def find_tab(tabs, wanted, year):
    """Nama tab asli yang dimaksud `wanted`. None kalau tidak ada atau kandidatnya lebih dari satu."""
    if wanted in tabs:
        return wanted
    hits = [t for t in tabs if _tab_key(t, year) == _tab_key(wanted, year)]
    return hits[0] if len(hits) == 1 else None


def target_month(year, month):
    """Bulan wajib dipilih user -- gak ada tebak-tebakan dari isi file."""
    if not month:
        raise ValueError('Bulan belum dipilih. Pilih bulan tujuan import (tab sheet-nya ikut bulan itu).')
    return year, month


def tab_name(prefix, year, month):
    """prefix 'TAP' / 'SC' -> 'TAP Cussons (1-31 October)' (atau nama dari Setting)"""
    return setting('CUSSONS', f'Tab RAW {prefix}', year, month) or f'{prefix} Cussons (1-{calendar.monthrange(year, month)[1]} {MONTH_NAME_EN[month]})'


def gabungan_name(month):
    """Tab hasil gabungan TAP+SC (combine_tap_sc_cussons.py): 'Gabungan TAP&SC Oct', '... Nov', dst."""
    return f'Gabungan TAP&SC {MONTH_NAME_EN[month][:3]}'


def roster_name(year, month, resolved=True):
    """resolved=False: nama yang dicari (Setting / bawaan), belum dicocokkan ke tab asli."""
    return ((resolved and ROSTER_TABS.get((year, month))) or setting('CUSSONS', 'Tab roster', year, month)
            or f"Creator Performance PZ Cussons {MONTH_NAME_EN[month]}'{str(year)[-2:]}")


def week_formula(d, month, ends):
    """Rumus WEEK buat sel tanggal `d` (misal 'A5'), contoh: OCT W2 (6-12).
    `ends` = tanggal akhir tiap minggu kecuali yang terakhir (minggu terakhir = sisa bulan). Biasanya 4 angka,
    tapi jumlahnya bebas (Blood November: 8, 15, 22, 29 -> 5 minggu)."""
    ends = list(ends)

    def nest(vals, last):  # IF(DAY<=e1;v1;IF(DAY<=e2;v2;...;last))
        out = last
        for end, v in reversed(list(zip(ends, vals))):
            out = f'IF(DAY({d})<={end};{v};{out})'
        return out

    n = len(ends)
    w = nest(range(1, n + 1), n + 1)
    s = nest([1] + [x + 1 for x in ends[:-1]], ends[-1] + 1 if ends else 1)
    e = nest(ends, f'DAY(EOMONTH({d};0))')
    return f'=UPPER(TEXT({d};"MMM"))&" W"&{w}&" ("&{s}&"-"&{e}&")"'


def parse_week_ends(text, year, month):
    """Isian batas minggu -> tanggal akhir tiap minggu (minggu terakhir = sisa bulan). Jumlah minggu bebas.
    Terima "8, 15, 22, 29" atau "1-8, 9-15, 16-22, 23-29, 30" (diambil angka akhir tiap minggu).
    Urutan dirapikan otomatis; angka >= akhir bulan diabaikan."""
    parts = [p for p in re.split(r'[,;\s]+', str(text)) if p]
    ends = [int(re.findall(r'\d+', p)[-1]) for p in parts if re.findall(r'\d+', p)]
    last = calendar.monthrange(year, month)[1]
    ends = tuple(sorted({e for e in ends if 0 < e < last}))
    if not ends:
        raise ValueError('Isi tanggal akhir tiap minggu, contoh: 8, 15, 22, 29')
    return ends


# A = Product ID, F = Status ("BISA DIAMBIL" / "TIDAK BISA DIAMBIL"), IMPORTRANGE dari Product_Bank
PRODUCT_STATUS_TAB = 'Product Bank Status'


def product_status(service, spreadsheet_id):
    """{Product ID: Status} dari tab Product Bank Status. Kosong = IMPORTRANGE error -> berhenti, jangan diam-diam lolos semua."""
    try:
        rows = service.spreadsheets().values().get(
            spreadsheetId=spreadsheet_id, range=f"'{PRODUCT_STATUS_TAB}'!A2:F"
        ).execute(num_retries=5).get('values', [])
    except Exception as e:
        raise ValueError(f'Tab "{PRODUCT_STATUS_TAB}" tidak ketemu / gagal dibaca: {e}')
    status = {str(r[0]).strip(): (str(r[5]).strip().upper() if len(r) > 5 else '') for r in rows if r and str(r[0]).strip()}
    if not status:
        raise ValueError(f'Tab "{PRODUCT_STATUS_TAB}" kosong (IMPORTRANGE error?). Import dibatalkan sebelum nulis.')
    return status


def drop_blocked_products(service, spreadsheet_id, records, what):
    """Buang record (sumber SC) yang produk PERTAMA-nya 'TIDAK BISA DIAMBIL'. Produk yang belum ada di bank tetap masuk."""
    status = product_status(service, spreadsheet_id)
    kept, dropped, unknown = [], 0, 0
    for r in records:
        pid = r.get('product_id', '')
        if status.get(pid) == 'TIDAK BISA DIAMBIL':
            dropped += 1
            continue
        unknown += bool(pid) and pid not in status
        kept.append(r)
    print(f'{dropped} {what} dilewati: produk pertamanya TIDAK BISA DIAMBIL (tab "{PRODUCT_STATUS_TAB}").')
    if unknown:
        print(f'  PERHATIAN: {unknown} {what} produk pertamanya belum ada di "{PRODUCT_STATUS_TAB}" -- tetap dimasukkan.')
    return kept
