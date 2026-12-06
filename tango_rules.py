"""Aturan TANGO buat import_*_unified: spreadsheet, nama tab roster, rumus WEEK.

Sheet "[INT] Tango - Affiliate Community 2026" = template Blood persis (RAW TAP, RAW SC, VIDEO BANK baris 77,
Live Streaming baris 76, roster "Creator Performance-<Bulan>" data mulai baris 14). Bedanya minggu: berakhir
hari Minggu kayak Cussons (roster Nov 2026: 1-8, 9-15, 16-22, 23-30). Bulan yang beda diisi di menu Setting app.
"""

from cussons_month import MONTH_NAME_EN, setting, week_formula, weekday_ends

SPREADSHEET_ID = '1SZmS0kNmu04PgpKDORFXdH28W2gpHr76iPd8z7Jm4OY'  # [INT] Tango - Affiliate Community 2026

# Isian kotak "Batas minggu" di halaman import, cuma berlaku selama import itu (diisi & dikosongkan app).
RUN_WEEK_ENDS = {}
# Nama asli tab roster per (tahun, bulan), diisi cutoff.check_month_tabs.
ROSTER_TABS = {}
# Data roster ("CreatorUsername" di kolom B) mulai baris 14, sama kayak Blood.
ROSTER_FIRST_ROW = 14


def roster_name(year, month, resolved=True):
    """resolved=False: nama yang dicari (Setting / bawaan), belum dicocokkan ke tab asli."""
    return ((resolved and ROSTER_TABS.get((year, month))) or setting('TANGO', 'Tab roster', year, month)
            or f'Creator Performance-{MONTH_NAME_EN[month]}')


def week_ends(year, month):
    return (RUN_WEEK_ENDS.get((year, month)) or setting('TANGO', 'Batas minggu', year, month)
            or weekday_ends(year, month, 6))


def week(d, year, month):
    """Rumus WEEK buat sel tanggal `d`, contoh: DEC W2 (7-13)."""
    return week_formula(d, month, week_ends(year, month))


if __name__ == '__main__':
    assert roster_name(2026, 11) == 'Creator Performance-November'
    assert week_ends(2026, 12) == (6, 13, 20, 27)  # Minggu
    print('OK')
