"""Deteksi brand dari nama file; typo kecil (mis. "Cusssons", "Cusons") tetap lolos."""

import difflib
import re

BRANDS = ('ELLIPS', 'CUSSONS', 'NPURE', 'BLOOD', 'OUJI', 'TANGO')


def detect(filename):
    """Nama brand (huruf besar) atau None. Ejaan persis diutamakan, baru yang mirip."""
    low = filename.lower()
    exact = next((b for b in BRANDS if b.lower() in low), None)
    if exact:
        return exact
    # 0.82: 1 huruf lebih/kurang lolos, tapi kata lain seperti "flood" / "mango" (0.80) tidak
    scored = [(difflib.SequenceMatcher(None, w, b.lower()).ratio(), b)
              for w in re.findall(r'[a-z]+', low) for b in BRANDS]
    score, brand = max(scored, default=(0, None))
    return brand if score >= 0.82 else None


if __name__ == '__main__':
    for name, want in {
        'TAP_GMV Cusssons (27 Dec).xlsx': 'CUSSONS', 'TAP_GMV Cusons.xlsx': 'CUSSONS', 'SC_GMV_cussons.csv': 'CUSSONS',
        'TAP Npuree.xlsx': 'NPURE', 'TAP Blod.xlsx': 'BLOOD', 'TAP Oujii.xlsx': 'OUJI', 'TAP Tanggo.xlsx': 'TANGO',
        'TAP Elips.xlsx': 'ELLIPS', 'TAP_GMV (27 Dec).xlsx': None, 'Custom report tanggal 27 December.xlsx': None,
        'affiliate_orders_123.csv': None, 'flood mango.xlsx': None, '27.xlsx': None,
    }.items():
        assert detect(name) == want, (name, detect(name))
    print('OK')
