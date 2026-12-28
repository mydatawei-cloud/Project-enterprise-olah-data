"""Upload beberapa file harian sekaligus (RAW TAP / RAW SC / Raw SV TAP): urutkan dari tanggal ISI file dan cek
tumpang tindih SEBELUM ada yang ditulis. Urutan penting: cutoff.guard menolak file yang lebih lama dari data di sheet."""

import cutoff


def file_days(module, brand, path, year, month):
    """(tanggal pertama, terakhir) baris bulan itu di file, None kalau tidak ada. SOURCE_SHEET_NAME modul harus sudah diset."""
    if hasattr(module, 'iter_sheet_rows_streaming'):  # RAW TAP
        rows = module.iter_sheet_rows_streaming(path, module.SOURCE_SHEET_NAME)
        col = next((k for k, v in next(rows, {}).items() if str(v or '').strip() == 'Date'), None)
        days = (cutoff.parse_day(r.get(col)) for r in rows)
    elif hasattr(module, 'read_rows'):  # RAW SC & Raw SV TAP: baris = list/tuple
        if hasattr(module, 'PROFILES'):
            p = module.PROFILES[brand]
            names = dict(p['column_map'])[p['key_cols'][3]]
            names = (names,) if isinstance(names, str) else names
            rows = module.read_rows_from_xlsx(path) if module.zipfile.is_zipfile(path) else module.read_rows_from_csv(path)
            to_day = lambda v: (dt := module.parse_datetime_flexible(v)) and dt.date()
        else:
            names, rows, to_day = ('Date',), module.read_rows(path), module.to_day
        pos = next(((i, [str(c or '').strip() for c in r].index(n)) for i, r in enumerate(rows[:20]) for n in names
                    if n in [str(c or '').strip() for c in r]), None)
        col = pos and pos[1]
        days = (to_day(r[col]) for r in rows[pos[0] + 1:] if len(r) > col) if pos else ()
    else:
        raise ValueError(f'{module.__name__} tidak mendukung beberapa file.')
    if col is None:
        raise ValueError('Kolom tanggal tidak ketemu di header.')
    days = [d for d in days if d and (d.year, d.month) == (year, month)]
    return (min(days), max(days)) if days else None


def plan(items, check_overlap):
    """items = [(nama, isi bytes / hash, (awal, akhir) | None)] -> (urutan indeks, pesan error | None)."""
    seen = {}
    for name, content, _ in items:
        if content in seen:
            return [], f'File {name} isinya sama persis dengan {seen[content]}. Hapus salah satu.'
        seen[content] = name
    # file tanpa data bulan ini ditaruh paling akhir (nanti dilewati modul import)
    order = sorted(range(len(items)), key=lambda i: (items[i][2] is None, items[i][2] or ()))
    if check_overlap:
        dated = [items[i] for i in order if items[i][2]]
        for a, b in zip(dated, dated[1:]):
            if b[2][0] <= a[2][1]:
                return [], (f'Tanggal {a[0]} ({span(a[2])}) tumpang tindih dengan {b[0]} ({span(b[2])}). '
                            'Kalau memang disengaja, centang "Izinkan tanggal tumpang tindih" di Opsi lanjutan.')
    return order, None


def span(days):
    if not days:
        return 'tidak ada data di bulan ini'
    a, b = map(cutoff.fmt, days)
    return a if a == b else f'{a} s/d {b}'


if __name__ == '__main__':
    import datetime
    d = lambda a, b=None: (datetime.date(2026, 12, a), datetime.date(2026, 12, b or a))
    assert plan([('c', 3, d(3)), ('x', 9, None), ('a', 1, d(1)), ('b', 2, d(2))], True) == ([2, 3, 0, 1], None)
    assert 'tumpang tindih' in plan([('a', 1, d(1, 3)), ('b', 2, d(3))], True)[1]
    assert plan([('b', 2, d(3)), ('a', 1, d(1, 3))], False) == ([1, 0], None)
    assert 'sama persis' in plan([('a', 1, d(1)), ('b', 1, d(1))], False)[1]
    print('OK')
