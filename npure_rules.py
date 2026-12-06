"""Aturan NPURE buat import_*_unified: spreadsheet, nama tab roster, rumus WEEK.

Minggu NPURE selalu Kamis-Rabu (Sep: 1-2, 3-9, 10-16, 17-23, 24-30), jadi batas
minggu dihitung dari kalender. Nama tab roster boleh disingkat ("-Sept", "-Oct"): tab aslinya
dicari cutoff.check_month_tabs sebelum import.
"""

from cussons_month import MONTH_NAME_EN, setting, week_formula, weekday_ends

SPREADSHEET_ID = '1DDTEyL4L1Pyn72PejKN0_rZauyYz9Tjf1-XCD77QE_Q'  # [INT] NPURE - Community Performance 2026

# Nama asli tab roster per (tahun, bulan), diisi cutoff.check_month_tabs.
ROSTER_TABS = {}


def roster_name(year, month, resolved=True):
    """resolved=False: nama yang dicari (Setting / bawaan), belum dicocokkan ke tab asli."""
    return ((resolved and ROSTER_TABS.get((year, month))) or setting('NPURE', 'Tab roster', year, month)
            or f'Creator Performance-{MONTH_NAME_EN[month]}')


def week_ends(year, month):
    """Rabu pertama sampai keempat di bulan itu = tanggal akhir minggu 1-4 (minggu 5 = sisa bulan)."""
    return setting('NPURE', 'Batas minggu', year, month) or weekday_ends(year, month, 2)


def week(d, year, month):
    """Rumus WEEK buat sel tanggal `d`, contoh: SEP W5 (24-30)."""
    return week_formula(d, month, week_ends(year, month))


if __name__ == '__main__':
    assert week_ends(2026, 9) == (2, 9, 16, 23)
    assert week_ends(2026, 8) == (5, 12, 19, 26)
    assert roster_name(2026, 8) == 'Creator Performance-August'
    print('OK. Oktober 2026:', week_ends(2026, 10))
