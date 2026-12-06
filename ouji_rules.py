"""Aturan OUJI buat import_*_unified: spreadsheet, nama tab roster, rumus WEEK.

Layout RAW TAP / RAW SC / roster sama persis kayak Blood (lihat blood_rules.py). Bedanya minggu:
OUJI selalu per 7 hari dari tanggal 1 (1-7, 8-14, 15-21, 22-28, 29-akhir bulan). Bulan yang beda diisi
di menu Setting app, bukan di kode. Belum ada tab Live Streaming, jadi halaman itu disembunyikan di app.
"""

from cussons_month import MONTH_NAME_EN, setting, week_formula

SPREADSHEET_ID = '1MM0Xy4l0RumZR2A8F44wwPYdsLHliGWHnvRD4orZE9A'  # [EXT] Ouji x WEI.ID

# Isian kotak "Batas minggu" di halaman import, cuma berlaku selama import itu (diisi & dikosongkan app).
RUN_WEEK_ENDS = {}
# Nama asli tab roster per (tahun, bulan), diisi cutoff.check_month_tabs.
ROSTER_TABS = {}
# Data roster ("CreatorUsername" di kolom B) mulai baris 14, sama kayak Blood.
ROSTER_FIRST_ROW = 14


def roster_name(year, month, resolved=True):
    """resolved=False: nama yang dicari (Setting / bawaan), belum dicocokkan ke tab asli."""
    return ((resolved and ROSTER_TABS.get((year, month))) or setting('OUJI', 'Tab roster', year, month)
            or f'Performa Creator ({MONTH_NAME_EN[month]})')


def week_ends(year, month):
    return RUN_WEEK_ENDS.get((year, month)) or setting('OUJI', 'Batas minggu', year, month) or (7, 14, 21, 28)


def week(d, year, month):
    """Rumus WEEK buat sel tanggal `d`, contoh: NOV W2 (8-14)."""
    return week_formula(d, month, week_ends(year, month))


if __name__ == '__main__':
    assert roster_name(2026, 11) == 'Performa Creator (November)'
    assert week_ends(2026, 2) == week_ends(2026, 12) == (7, 14, 21, 28)
    f = week('A2', 2026, 11)
    assert 'IF(DAY(A2)<=7;1;IF(DAY(A2)<=14;2;IF(DAY(A2)<=21;3;IF(DAY(A2)<=28;4;5))))' in f, f
    print('OK')
