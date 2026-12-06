"""Aturan Blood buat import_*_unified: spreadsheet, nama tab roster, rumus WEEK.

Minggu Blood biasanya Selasa-Senin (Okt: 1-5, 6-12, 13-19, 20-26, 27-31), dihitung dari kalender; bulan yang
beda (mis. Nov 2026: 1-8, 9-15, 16-22, 23-30) diisi di menu Setting app, bukan di kode. Nama tab
roster boleh disingkat ("-Okt", "-Nov"): tab aslinya dicari cutoff.check_month_tabs sebelum import.
"""

from cussons_month import MONTH_NAME_EN, setting, week_formula, weekday_ends

SPREADSHEET_ID = '1BLTC_aaBTNzTjQ06fOke-If-Gi0jo5uWBbLlVIxRZ3o'  # [INT] Blood - Community Performance 2026

# Isian kotak "Batas minggu" di halaman import, cuma berlaku selama import itu (diisi & dikosongkan app).
RUN_WEEK_ENDS = {}
# Nama asli tab roster per (tahun, bulan), diisi cutoff.check_month_tabs.
ROSTER_TABS = {}
# Data roster ("CreatorUsername" di kolom B) mulai baris 14; di atasnya ada ringkasan berisi angka 0.
ROSTER_FIRST_ROW = 14


def roster_name(year, month, resolved=True):
    """resolved=False: nama yang dicari (Setting / bawaan), belum dicocokkan ke tab asli."""
    return ((resolved and ROSTER_TABS.get((year, month))) or setting('BLOOD', 'Tab roster', year, month)
            or f'Creator Performance-{MONTH_NAME_EN[month]}')


def week_ends(year, month):
    return (RUN_WEEK_ENDS.get((year, month)) or setting('BLOOD', 'Batas minggu', year, month)
            or weekday_ends(year, month, 0))


def week(d, year, month):
    """Rumus WEEK buat sel tanggal `d`, contoh: OKT W2 (6-12)."""
    return week_formula(d, month, week_ends(year, month))


if __name__ == '__main__':
    assert roster_name(2026, 11) == 'Creator Performance-November'
    assert week_ends(2026, 10) == (5, 12, 19, 26)
    assert week_formula('A2', 11, (8, 15, 22)).count('IF(DAY(A2)<=22;3;4)') == 1  # 4 minggu: W4 = 23-30
    assert week_ends(2026, 12) == (7, 14, 21, 28)
    assert week('A2', 2026, 10).startswith('=UPPER(TEXT(A2;"MMM"))&" W"&IF(DAY(A2)<=5;1;')
    print('OK')
