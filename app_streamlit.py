"""
Streamlit - Automasi Import Data (PZ Cussons, NPURE, Blood, OUJI, Tango)
================================================================================
Login Google (@warnaemasindonesia.com) -> pilih brand -> import RAW TAP (GMV) / RAW SC (GMV) /
Live Streaming / Video Bank. Logika import-nya modul yang sama dengan app_gui.py
(import_*_unified.py); halaman ini cuma bungkus: upload file, set konfigurasi, jalankan main().

CARA PAKAI (folder Streamlit_Import):
1. Salin .streamlit/secrets.toml.example -> .streamlit/secrets.toml, isi bagian [auth].
2. pip install "streamlit>=1.42" Authlib
3. Klik dua kali jalankan.bat (atau: cd Streamlit_Import, lalu streamlit run app_streamlit.py)
"""

import base64
import calendar
import contextlib
import datetime
import hashlib
import importlib
import io
import re
import shutil
import sys
import tempfile
import threading
import time
import traceback
from pathlib import Path

import streamlit as st

HERE = Path(__file__).resolve().parent
# deploy (Streamlit_Deploy): modul import_* ada di folder ini; dev (Streamlit_Import): di folder induk (Automasi)
PROJECT_DIR = HERE if (HERE / 'import_raw_tap_unified.py').exists() else HERE.parent
sys.path.insert(0, str(PROJECT_DIR))

import blood_rules
import cussons_month
import cutoff
import import_raw_tap_unified
import multi_upload
import npure_rules
import ouji_rules
import tango_rules

ASSETS = HERE / 'assets' if (HERE / 'assets').exists() else PROJECT_DIR / 'Dashboard_Cussons'
ALLOWED_DOMAIN = '@warnaemasindonesia.com'

BRANDS = {
    'CUSSONS': dict(name='PZ Cussons', logo='logo-cussons.webp', logo_h=112, accent='#e31b23',
                    sheet_id=import_raw_tap_unified.PROFILES['CUSSONS']['spreadsheet_id']),
    'NPURE': dict(name='NPURE', logo='logo-npure.png', logo_h=150, accent='#1e5631',
                  sheet_id=npure_rules.SPREADSHEET_ID),
    'BLOOD': dict(name='Blood', logo='logo-blood.png', logo_h=64, accent='#ce3528',
                  sheet_id=blood_rules.SPREADSHEET_ID),
    # logo = ikon resmi dari ouji.com (favicon.svg); belum ada tab Live Streaming di sheet OUJI
    'OUJI': dict(name='OUJI', logo='logo-ouji.svg', logo_h=110, accent='#2875b0',
                 sheet_id=ouji_rules.SPREADSHEET_ID, skip=('Live Streaming',)),
    # logo resmi dari ot.id (OT Group, pemilik Tango wafer), dipotong & dikecilkan
    'TANGO': dict(name='Tango', logo='logo-tango.png', logo_h=120, accent='#e31e24',
                  sheet_id=tango_rules.SPREADSHEET_ID),
}
ALL_BRAND_WORDS = ('ELLIPS',) + tuple(BRANDS)  # Ellips tidak ada di halaman ini, tapi file-nya tetap harus ditolak

# multi=True: boleh beberapa file harian sekaligus. Live Streaming & Video Bank JANGAN: GMV per ID di sana diambil yang
# terbesar, bukan dijumlah, jadi file harian bikin GMV kurang.
IMPORTS = {
    'RAW TAP (GMV)': dict(sub='dari file TAP_GMV', module='import_raw_tap_unified', types=['xlsx'], auto_brand=True, zip_only=True,
                    multi=True,
                    note='Baris GMV ≠ 0 ditambah di bawah data yang ada, tanpa cek duplikat. Jangan import file '
                         'yang rentang tanggalnya tumpang tindih dengan yang sudah masuk.'),
    'RAW SC (GMV)': dict(sub='dari file SC_GMV', module='import_raw_data_sc_unified', types=['xlsx', 'csv'], auto_brand=True,
                   multi=True, zip_only=False,  # modul SC sendiri bisa baca CSV walau namanya .xlsx
                   note='Semua order ditambah di bawah data yang ada, tanpa cek duplikat. Jangan import file '
                        'yang rentang tanggalnya tumpang tindih dengan yang sudah masuk.'),
    'Live Streaming': dict(sub='dari file TAP_LS / SC_LS', module='import_live_streaming_unified', types=['xlsx'], auto_brand=False,
                           zip_only=True,
                           note='Room yang sudah ada dilewati; room lama hanya diperbarui GMV-nya kalau angka terbaru lebih besar. '
                                'File SC: hanya creator WEI (ada di roster bulan itu) yang dimasukkan.'),
    'Video Bank': dict(sub='dari file TAP_SV / SC_SV', module='import_video_bank_unified', types=['xlsx'], auto_brand=False,
                       zip_only=True,
                       note='Video yang sudah ada dilewati; video lama hanya diperbarui GMV-nya kalau angka terbaru lebih besar. '
                            'File SC: hanya creator WEI (ada di roster bulan itu) yang dimasukkan; '
                            'Cussons juga melewati produk pertama yang TIDAK BISA DIAMBIL (tab Product Bank Status); '
                            'brand lain lewat kotak Exclude produk.'),
    'Raw SV TAP': dict(sub='dari file Custom Report video (CSV)', module='import_raw_sv_tap_cussons', types=['csv', 'xlsx'],
                       auto_brand=False, zip_only=False, only=('CUSSONS',), multi=True,
                       note='Baris dengan GMV / order video ditambah ke tab "Raw SV TAP" (kolom A-T; Kategori Hair Care '
                            'dihitung rumus sheet). Baris yang Date + Creator + Product ID + Video ID-nya sudah ada dilewati.'),
}
TARGET_ID_MODULES = ('import_live_streaming_unified', 'import_video_bank_unified')


def brand_pages(brand):
    """Halaman import yang ada untuk brand ini (OUJI belum punya tab Live Streaming)."""
    return [p for p in IMPORTS if p not in BRANDS[brand].get('skip', ()) and brand in IMPORTS[p].get('only', (brand,))]


PAGE_KIND = {'RAW TAP (GMV)': 'Tab RAW TAP', 'RAW SC (GMV)': 'Tab RAW SC',
             'Live Streaming': 'Tab Live Streaming', 'Video Bank': 'Tab Video Bank', 'Raw SV TAP': 'Tab Raw SV TAP'}
SETTING_PAGE = 'Setting'
SETTING_TAB = 'Setting'
SETTING_HEADER = ['Brand', 'Tahun', 'Bulan', 'Jenis', 'Nilai', 'Diubah oleh', 'Diubah pada (WIB)']
WIB = datetime.timezone(datetime.timedelta(hours=7))
LOG_TAB = 'Log'  # tab di sheet setting yang sama; kolomnya sama dengan LOG PC (app PC)
LOG_HEAD = ['Waktu (WIB)', 'Nama', 'Email', 'Aksi', 'File', 'Tanggal data', 'Spreadsheet', 'Tab', 'Baris', 'Keterangan',
            'Link spreadsheet']

MONTHS = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
          'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember']

CSS = """
<style>
:root{--bg:#f4f4f5;--panel:#fff;--ink:#000;--ink2:#3d3d3d;--muted:#6b6b6b;--line:#e4e4e7;--gold:#ffd700;
  --shadow:0 1px 2px rgba(16,16,16,.05),0 8px 24px rgba(16,16,16,.06)}
html,body,[data-testid="stApp"]{font-family:"Helvetica Neue",Helvetica,Arial,sans-serif;font-variant-numeric:tabular-nums}
[data-testid="stApp"],[data-testid="stAppViewContainer"]{background:var(--bg)}
[data-testid="stHeader"]{background:transparent}
[data-testid="stToolbarActions"],[data-testid="stMainMenu"],[data-testid="stAppDeployButton"],[data-testid="stDecoration"],#MainMenu,footer{display:none}
.block-container{max-width:1280px;padding:28px 32px 64px}

/* sidebar */
section[data-testid="stSidebar"]{background:#000;width:250px !important;min-width:250px !important;border-right:1px solid rgba(255,255,255,.18)}
section[data-testid="stSidebar"] *{color:#fff}
section[data-testid="stSidebar"] .side-brand{color:#c6cbc7;font-size:13px;margin:10px 0 12px}
section[data-testid="stSidebar"] .side-label{color:#c6cbc7;font-size:12px;letter-spacing:.08em;text-transform:uppercase;margin:20px 0 6px}
section[data-testid="stSidebar"] .stButton button{background:transparent;border:1px solid transparent;border-radius:4px;
  justify-content:flex-start;padding:10px 12px;min-height:44px;font-weight:500;text-align:left}
section[data-testid="stSidebar"] .stButton button > div,section[data-testid="stSidebar"] .stButton button p{width:100%;justify-content:flex-start;text-align:left}
section[data-testid="stSidebar"] .stButton button:hover{background:rgba(255,255,255,.12)}
section[data-testid="stSidebar"] .stButton button[data-testid="stBaseButton-primary"]{background:#fff;border-color:#fff}
section[data-testid="stSidebar"] .stButton button[data-testid="stBaseButton-primary"] *{color:#000}
section[data-testid="stSidebar"] .st-key-switch button{border:1px solid rgba(255,255,255,.18);border-radius:6px;font-size:13px}
section[data-testid="stSidebar"] .st-key-logout button{border:1px solid rgba(255,255,255,.18);border-radius:6px}
.user{display:flex;gap:10px;align-items:center;min-width:0;padding-top:16px;border-top:1px solid rgba(255,255,255,.18);margin-top:24px}
.avatar{width:32px;height:32px;border-radius:50%;background:#fff;color:#000 !important;display:grid;place-items:center;font-weight:700;flex:none;overflow:hidden}
.avatar img{width:100%;height:100%;object-fit:cover}
.uname{font-weight:700;font-size:14px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.umail{color:#c6cbc7 !important;font-size:12px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}

/* judul halaman */
h1.ptitle{font-size:32px;line-height:1.1;margin:0 0 6px;letter-spacing:-.01em;padding:0}
.psub{margin:0 0 24px;color:var(--muted);font-size:16px}
.pk-eyebrow{margin:0 0 8px;font-size:13px;font-weight:700;letter-spacing:.08em;text-transform:uppercase;color:var(--muted)}
.pk-lead{margin:0 0 32px;color:var(--ink2);max-width:62ch}

/* tombol utama = emas (hanya tombol aksi) */
.stMain .stButton button[data-testid="stBaseButton-primary"]{background:var(--gold);color:#000;border:0;border-radius:6px;
  font-weight:700;min-height:44px}
.stMain .stButton button[data-testid="stBaseButton-primary"]:hover{filter:brightness(.95)}
.stMain .stButton button[data-testid="stBaseButton-primary"]:disabled{opacity:.5}

/* kartu isi */
.st-key-form,.st-key-result{background:var(--panel);border-radius:10px;padding:22px 24px;box-shadow:var(--shadow)}
.st-key-result{margin-top:24px}
.banner{display:flex;gap:10px;align-items:flex-start;border:1px solid #000;background:var(--panel);border-radius:8px;padding:12px 14px;margin:12px 0}
.banner.bad{border-color:#d03b3b;background:#fbe9e9}
.banner.ok{border-color:#0ca30c;background:#e8f6e8}
.tgt{font-size:13px;color:var(--muted);margin:0 0 16px}

/* pilih brand */
[class*="st-key-card_"]{position:relative;background:var(--panel);border-radius:14px;box-shadow:var(--shadow);overflow:hidden;
  gap:0 !important;transition:transform 280ms cubic-bezier(.2,.8,.2,1),box-shadow 280ms}
[class*="st-key-card_"]::before{content:"";position:absolute;inset:0 0 auto;height:5px;background:var(--accent);z-index:2;
  transform-origin:left;transform:scaleX(.2);transition:transform 360ms cubic-bezier(.2,.8,.2,1)}
/* carousel melingkar kayak Dashboard Cussons: 3 kartu, tengah maju; samping kecil & pudar, diklik -> muter ke tengah.
   Key slot ikut nama brand, jadi tiap putaran elemennya baru dan animasi masuknya jalan lagi. */
[class*="st-key-slotc_"]{animation:pk-in 480ms cubic-bezier(.2,.8,.2,1)}
[class*="st-key-slotl_"],[class*="st-key-slotr_"]{transform:scale(.86);opacity:.55;transition:opacity 240ms;
  animation:pk-side 480ms cubic-bezier(.2,.8,.2,1)}
[class*="st-key-slotl_"]:hover,[class*="st-key-slotr_"]:hover{opacity:.85}
[class*="st-key-slotc_"] [class*="st-key-card_"]{box-shadow:0 2px 4px rgba(16,16,16,.06),0 22px 46px rgba(16,16,16,.15)}
[class*="st-key-slotc_"] [class*="st-key-card_"]:hover{transform:translateY(-10px);box-shadow:0 2px 4px rgba(16,16,16,.06),0 24px 48px rgba(16,16,16,.16)}
[class*="st-key-slotc_"] [class*="st-key-card_"]:hover::before{transform:scaleX(1)}
[class*="st-key-slotl_"] [class*="st-key-card_"] .stButton button,
[class*="st-key-slotr_"] [class*="st-key-card_"] .stButton button{background:#fff;border:1px solid #000}
[class*="st-key-slotl_"] [class*="st-key-card_"] .stButton button *,
[class*="st-key-slotr_"] [class*="st-key-card_"] .stButton button *{color:#000}
.st-key-pk_nav{margin-top:8px}
@keyframes pk-in{from{opacity:0;transform:scale(.92)}}
@keyframes pk-side{from{opacity:0}}
.pk-logo{height:180px;display:grid;place-items:center;background:#fff;border-bottom:1px solid var(--line)}
.pk-logo img{width:auto;max-width:78%;object-fit:contain}
.pk-logo-txt{font-size:30px;font-weight:700;color:#000}
.pk-name{display:flex;justify-content:space-between;align-items:baseline;gap:12px;padding:20px 22px 6px}
.pk-name h2{margin:0;font-size:21px;padding:0}
.pk-tag{font-size:13px;color:var(--muted)}
[class*="st-key-card_"] [data-testid="stElementContainer"]:has(.stButton){padding:8px 22px 22px}
[class*="st-key-card_"] .stButton button{background:#000;color:#fff;border:0;border-radius:6px;min-height:44px;font-weight:700}
[class*="st-key-card_"] .stButton button *{color:#fff}
[class*="st-key-card_"] .stButton button:hover{background:var(--accent)}

/* login */
.st-key-login{background:var(--panel);border:1px solid #000;overflow:hidden;gap:0 !important}
.login-head{background:#000;padding:28px 24px}
.login-head img{height:56px;display:block}
.login-body{padding:24px 24px 8px}
.login-body h1{margin:0 0 6px;font-size:22px;padding:0}
.login-body p{margin:0 0 12px;color:var(--ink2)}
.st-key-login [data-testid="stElementContainer"]:has(.stButton){padding:0 24px 24px}
.st-key-login .stButton button{background:#000;color:#fff;border:0;border-radius:6px;min-height:44px;font-weight:700}
.st-key-login .stButton button *{color:#fff}

@media (max-width:720px){.block-container{padding:20px 16px 40px}h1.ptitle{font-size:25px}
  /* HP: cuma kartu tengah (kolom samping ikut hilang biar gak ada ruang kosong), pindah brand lewat deretan nama */
  [data-testid="stColumn"]:has([class*="st-key-slotl_"]),[data-testid="stColumn"]:has([class*="st-key-slotr_"]),
  .st-key-pk_prev,.st-key-pk_next{display:none}}
@media (prefers-reduced-motion:reduce){[class*="st-key-card_"],[class*="st-key-card_"]::before{transition:none !important}
  [class*="st-key-card_"]:hover{transform:none !important}
  [class*="st-key-slot"]{animation:none !important}}
</style>
"""


@st.cache_data
def data_uri(path):
    p = Path(path)
    mime = {'.png': 'image/png', '.webp': 'image/webp', '.svg': 'image/svg+xml'}.get(p.suffix, 'image/png')
    return f'data:{mime};base64,{base64.b64encode(p.read_bytes()).decode()}'


def has_secret(key):
    try:
        return key in st.secrets
    except FileNotFoundError:  # StreamlitSecretNotFoundError: secrets.toml belum ada
        return False


@st.cache_resource
def import_lock():
    # modul import_*_unified pakai variabel global (path file, bulan, dst) + sys.stdout ditangkap -> satu import sekali jalan
    return threading.Lock()


@st.cache_resource
def credentials_file():
    local = PROJECT_DIR / 'credentials.json'
    if local.exists():
        return str(local)
    if has_secret('gcp_service_account'):
        import json
        info = dict(st.secrets['gcp_service_account'])
        info['private_key'] = fix_pem(info.get('private_key', ''))
        path = Path(tempfile.mkdtemp(prefix='sa_')) / 'credentials.json'
        path.write_text(json.dumps(info))
        return str(path)
    return None


def fix_pem(key):
    """Secrets TOML sering merusak baris baru private key (\\n jadi teks biasa, atau jadi spasi) ->
    error 'MalformedFraming'. Bangun ulang PEM yang valid dari isi base64-nya."""
    m = re.search(r'-----BEGIN ([A-Z ]+)-----(.*?)-----END \1-----', key, re.S)
    if not m:
        return key
    body = re.sub(r'\\n|\s', '', m.group(2))
    lines = '\n'.join(body[i:i + 64] for i in range(0, len(body), 64))
    return f'-----BEGIN {m.group(1)}-----\n{lines}\n-----END {m.group(1)}-----\n'


def detect_brand(filename):
    low = filename.lower()
    return next((b for b in ALL_BRAND_WORDS if b.lower() in low), None)


def sniff_xlsx(upload):
    """None kalau isinya memang xlsx (arsip zip); selain itu penjelasan singkat kenapa import bakal gagal
    (BadZipFile: File is not a zip file)."""
    buf = upload.getbuffer()
    head = bytes(buf[:2048])
    if head[:2] == b'PK':
        return None
    mb = f'{upload.size / 1024 ** 2:.1f} MB'
    if head[:4] == b'\xd0\xcf\x11\xe0':
        return f'File ({mb}) bukan .xlsx: formatnya Excel lama (.xls) atau diberi password. Buka di Excel lalu Save As .xlsx.'
    try:
        first = head.decode('utf-8-sig').splitlines()[0]
        if any(c in first for c in ',;\t'):
            return (f'File ({mb}) ternyata CSV yang diberi ekstensi .xlsx. Export ulang sebagai .xlsx, '
                    'atau buka di Excel lalu Save As .xlsx.')
    except (UnicodeDecodeError, IndexError):
        pass
    return f'File ({mb}) bukan .xlsx yang valid: rusak atau upload terpotong. Upload ulang atau export ulang dari TikTok.'


def first_name(user):
    label = user.get('name') or (user.get('email') or '').split('@')[0]
    return label, label.split(' ')[0] if label else ''


# ------------------------------------------------------------------ login ----
def login_page(message=None, can_logout=False):
    _, mid, _ = st.columns([1, 1.2, 1])
    with mid:
        st.markdown('<div style="height:12vh"></div>', unsafe_allow_html=True)
        with st.container(key='login'):
            st.markdown(
                f'<div class="login-head"><img src="{data_uri(ASSETS / "logo-wei.png")}" alt="WEI"></div>'
                '<div class="login-body"><h1>Masuk</h1>'
                f'<p>Gunakan akun Google {ALLOWED_DOMAIN}.</p>'
                + (f'<div class="banner bad">{message}</div>' if message else '') + '</div>',
                unsafe_allow_html=True)
            if can_logout:
                st.button('Keluar dan coba akun lain', on_click=st.logout, width='stretch')
            else:
                st.button('Masuk dengan Google', on_click=st.login, width='stretch')


def auth_gate():
    """Kembalikan st.user kalau sudah login dengan email WEI yang terverifikasi, selain itu tampilkan layar masuk & berhenti."""
    if not has_secret('auth'):
        st.error('Login Google belum disiapkan: isi bagian [auth] di .streamlit/secrets.toml '
                 '(lihat .streamlit/secrets.toml.example).')
        st.stop()
    if not st.user.is_logged_in:
        login_page()
        st.stop()
    email = (st.user.get('email') or '').lower()
    extra = {str(e).strip().lower() for e in st.secrets.get('allowed_emails', [])}  # akun di luar domain WEI
    if not (st.user.get('email_verified') and (email.endswith(ALLOWED_DOMAIN) or email in extra)):
        login_page(f'Akun {email or "ini"} tidak diizinkan. Hanya email {ALLOWED_DOMAIN} yang terverifikasi Google.',
                   can_logout=True)
        st.stop()
    return st.user


# ----------------------------------------------------------------- sidebar ---
def sidebar(user, brand):
    label, _ = first_name(user)
    pic = user.get('picture')
    avatar = f'<img src="{pic}" alt="" referrerpolicy="no-referrer">' if pic else (label[:1] or '?').upper()
    with st.sidebar:
        st.markdown(f'<img src="{data_uri(ASSETS / "logo-wei.png")}" alt="WEI" style="height:32px">',
                    unsafe_allow_html=True)
        if brand:
            st.markdown(f'<div class="side-brand">{BRANDS[brand]["name"]}</div>', unsafe_allow_html=True)
            if st.button('←  Ganti brand', key='switch', width='stretch'):
                st.query_params.clear()
                st.rerun()
            st.markdown('<div class="side-label">Import</div>', unsafe_allow_html=True)
            for name in brand_pages(brand):
                if st.button(name, key=f'nav_{name}', width='stretch',
                             type='primary' if st.session_state.page == name else 'secondary'):
                    st.session_state.page = name
                    st.rerun()
            if brand == 'BLOOD':  # fitur khusus Blood
                import olah_produk_blood
                olah_produk_blood.nav_button(st)
            st.markdown('<div class="side-label">Pengaturan</div>', unsafe_allow_html=True)
            if st.button(SETTING_PAGE, key='nav_setting', width='stretch',
                         type='primary' if st.session_state.page == SETTING_PAGE else 'secondary'):
                st.session_state.page = SETTING_PAGE
                st.rerun()
        st.markdown(f'<div class="user"><div class="avatar">{avatar}</div><div style="min-width:0">'
                    f'<div class="uname">{label}</div><div class="umail">{user.get("email", "")}</div></div></div>',
                    unsafe_allow_html=True)
        st.button('Keluar', key='logout', on_click=st.logout, width='stretch')


# ------------------------------------------------------------ pilih brand ---
def picker_page(user):
    _, first = first_name(user)
    st.markdown('<p class="pk-eyebrow">Import data</p>', unsafe_allow_html=True)
    st.markdown(f'<h1 class="ptitle">{f"Halo, {first}. " if first else ""}Mau import ke brand mana?</h1>',
                unsafe_allow_html=True)
    st.markdown('<p class="pk-lead">Pilih brand, lalu upload file RAW TAP (GMV), RAW SC (GMV), Live Streaming, atau Video Bank '
                'dari TikTok.</p>', unsafe_allow_html=True)
    st.markdown('<style>' + ''.join(f'.st-key-card_{k}{{--accent:{b["accent"]}}}' for k, b in BRANDS.items())
                + '</style>', unsafe_allow_html=True)
    keys = list(BRANDS)
    st.session_state.setdefault('pk_cur', 0)
    st.session_state.setdefault('pk_sel', keys[st.session_state.pk_cur])
    cur = st.session_state.pk_cur
    # 3 kartu: kiri (sebelumnya), tengah (yang bisa dibuka), kanan (berikutnya); melingkar
    cols = st.columns([1, 1.3, 1], gap='large', vertical_alignment='center')
    for col, off, pos in zip(cols, (-1, 0, 1), 'lcr'):
        key = keys[(cur + off) % len(keys)]
        b = BRANDS[key]
        with col, st.container(key=f'slot{pos}_{key}'), st.container(key=f'card_{key}'):
            logo = (f'<img src="{data_uri(ASSETS / b["logo"])}" alt="Logo {b["name"]}" style="height:{b["logo_h"]}px">'
                    if b['logo'] else f'<span class="pk-logo-txt">{b["name"]}</span>')
            st.markdown(f'<div class="pk-logo">{logo}</div>'
                        f'<div class="pk-name"><h2>{b["name"]}</h2><span class="pk-tag">TikTok affiliate</span></div>',
                        unsafe_allow_html=True)
            if pos != 'c':
                label = f'←  {b["name"]}' if off < 0 else f'{b["name"]}  →'
                st.button(label, key=f'turn_{pos}', on_click=pk_go, args=(cur + off,), width='stretch')
            elif st.button(f'Buka import {b["name"]}  →', key=f'pick_{key}', width='stretch'):
                st.query_params['brand'] = key
                st.session_state.page = next(iter(IMPORTS))
                st.rerun()
    with st.container(key='pk_nav', horizontal=True, horizontal_alignment='center', vertical_alignment='center'):
        st.button(':material/chevron_left:', key='pk_prev', help='Brand sebelumnya', on_click=pk_go, args=(cur - 1,))
        st.segmented_control('Pilih brand', keys, format_func=lambda k: BRANDS[k]['name'], key='pk_sel',
                             on_change=pk_pick, label_visibility='collapsed')
        st.button(':material/chevron_right:', key='pk_next', help='Brand berikutnya', on_click=pk_go, args=(cur + 1,))


def pk_go(i):
    """Putar carousel ke kartu ke-i (melingkar) dan samakan pilihan nama brand di bawahnya."""
    keys = list(BRANDS)
    st.session_state.pk_cur = i % len(keys)
    st.session_state.pk_sel = keys[st.session_state.pk_cur]


def pk_pick():
    """Klik nama brand di bawah carousel -> brand itu ke tengah. Klik ulang nama yang aktif (jadi kosong) = tetap."""
    keys = list(BRANDS)
    if st.session_state.pk_sel is None:
        st.session_state.pk_sel = keys[st.session_state.pk_cur]
    else:
        st.session_state.pk_cur = keys.index(st.session_state.pk_sel)


# ------------------------------------------------------------------ import ---
class LogWriter(io.TextIOBase):
    """Tampung print() dari modul import dan tampilkan live di kotak kode."""

    def __init__(self, box):
        self.box, self.buf, self.t = box, '', 0.0

    def write(self, s):
        self.buf += s
        if time.time() - self.t > 0.3:
            self.flush()
        return len(s)

    def flush(self):
        self.box.code(self.buf[-30000:] or ' ', language=None)
        self.t = time.time()


@st.cache_data(ttl=120, show_spinner=False)
def last_day(sheet_id, sheet, headers, col):
    """(tanggal terakhir di tab tujuan | None, pesan error | None). Di-cache 2 menit, di-clear setelah import."""
    try:
        return cutoff.sheet_last_day(cutoff.read_service(credentials_file()), sheet_id, sheet, headers, col), None
    except Exception as e:
        return None, f'Tab "{sheet}" tidak terbaca ({type(e).__name__}) -- kemungkinan tab bulan ini belum dibuat di sheet.'


@st.cache_data(ttl=30, show_spinner=False)
def month_tabs(sheet_id, brand, year, month, tab, settings_ver=None):
    """(nama asli tab tujuan, pesan kalau ada tab yang belum dibuat | None). Cache pendek: habis bikin tab langsung kebaca."""
    try:
        return cutoff.check_month_tabs(cutoff.read_service(credentials_file()), sheet_id, brand, {(year, month)}, tab)
    except Exception as e:
        return tab, f'Daftar tab sheet tidak terbaca ({type(e).__name__}). Coba lagi sebentar.'


def cutoff_target(page, brand, year, month):
    """(nama tab, header tanggal, huruf kolom) tempat cut-off dicari. Tab None = Cussons dan bulan belum dipilih."""
    mod = importlib.import_module(IMPORTS[page]['module'])
    if page == 'Raw SV TAP':
        return mod.TARGET_SHEET, (), 'A'
    if page in ('RAW TAP (GMV)', 'RAW SC (GMV)'):
        p = mod.PROFILES[brand]
        sheet = (month and cussons_month.tab_name('TAP' if page == 'RAW TAP (GMV)' else 'SC', year, month)) if not p['sheet'] \
            else cussons_month.setting(brand, PAGE_KIND[page], year, month) or p['sheet']
        if page == 'RAW TAP (GMV)':
            return sheet, (), p['dedup_cols']['date']
        names = dict(p['column_map'])[p['key_cols'][3]]
        # kolom Date (nilai bersih) diutamakan: Time Created di sheet bisa campur hari/bulan terbalik dari paste manual
        return sheet, ('Date',) + ((names,) if isinstance(names, str) else tuple(names)), None
    p = mod.TARGET_PROFILES[BRANDS[brand]['sheet_id']]
    sheet = cussons_month.setting(brand, PAGE_KIND[page], year, month) or p['sheet' if page == 'Live Streaming' else 'video_bank_sheet']
    return sheet, ('Live Date',) if page == 'Live Streaming' else ('Upload Date',), None


def run_import(cfg, brand, upload, sheet_name, year, month, box, allow_overlap=False, week_ends=None, exclude=()):
    """Jalankan modul import untuk file upload. Kembalikan (berhasil, log).
    `week_ends` (Blood): batas minggu dari kotak isian, dipakai selama import ini saja.
    `exclude` (Video Bank): kata kunci produk yang dilewati untuk sumber SC."""
    log = LogWriter(box)
    tmp = Path(tempfile.mkdtemp(prefix='import_'))
    ok = True
    blood_rules.RUN_WEEK_ENDS = {(year, month): tuple(week_ends)} if week_ends else {}
    try:
        src = tmp / Path(upload.name).name  # nama asli dipertahankan: brand dideteksi dari nama file
        src.write_bytes(upload.getbuffer())
        module = importlib.import_module(cfg['module'])
        module.CREDENTIALS_FILE = credentials_file()
        module.SOURCE_XLSX_PATH = str(src)
        module.SOURCE_SHEET_NAME = sheet_name or 'Custom report'
        if cfg['module'] in TARGET_ID_MODULES:
            module.TARGET_SPREADSHEET_ID = BRANDS[brand]['sheet_id']
        module.FILTER_YEAR = year
        module.FILTER_MONTH = month
        module.ALLOW_OVERLAP = allow_overlap
        module.EXCLUDE_KEYWORDS = exclude  # selalu diset: modul di-cache, isian import sebelumnya jangan kebawa
        with contextlib.redirect_stdout(log):
            module.main()
    except Exception:
        log.write(traceback.format_exc())
        ok = False
    finally:
        blood_rules.RUN_WEEK_ENDS = {}
        shutil.rmtree(tmp, ignore_errors=True)
    log.flush()
    return ok and not any(line.startswith('ERROR') for line in log.buf.splitlines()), log.buf


def order_uploads(cfg, brand, uploads, sheet_name, year, month, check_overlap):
    """Urutkan beberapa file dari tanggal isinya. Kembalikan ([(upload, rentang tanggal)], pesan error | None)."""
    module = importlib.import_module(cfg['module'])
    module.SOURCE_SHEET_NAME = sheet_name or 'Custom report'
    items = []
    for up in uploads:
        tmp = Path(tempfile.mkdtemp(prefix='cek_'))
        try:
            src = tmp / Path(up.name).name
            src.write_bytes(up.getbuffer())
            days = multi_upload.file_days(module, brand, str(src), year, month)
        except Exception as e:
            return [], f'{up.name} tidak terbaca: {e}'
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
        items.append((up.name, hashlib.sha256(up.getbuffer()).digest(), days))
    order, err = multi_upload.plan(items, check_overlap)
    return [(uploads[i], multi_upload.span(items[i][2])) for i in order], err


def import_page(brand, user):
    page = st.session_state.page
    cfg, b = IMPORTS[page], BRANDS[brand]
    st.markdown(f'<h1 class="ptitle">Import {page}</h1>', unsafe_allow_html=True)
    st.markdown(f'<p class="psub">{b["name"]} · {cfg["sub"]}</p>', unsafe_allow_html=True)

    result_key = f'{brand}:{page}'
    show_log_warning()
    if st.session_state.get('settings_problem'):
        st.markdown(f'<div class="banner bad">{st.session_state.settings_problem} Buka menu Setting.</div>',
                    unsafe_allow_html=True)
    with st.container(key='form'):
        st.markdown(f'<p class="tgt">Tujuan: sheet <b>[INT] {b["name"]}</b> · '
                    f'<a href="https://docs.google.com/spreadsheets/d/{b["sheet_id"]}/edit" target="_blank">buka sheet</a></p>',
                    unsafe_allow_html=True)
        multi = cfg.get('multi', False)
        uploads = st.file_uploader('File sumber (bisa beberapa file sekaligus)' if multi else 'File sumber',
                                   type=cfg['types'], accept_multiple_files=multi, key=f'file_{result_key}')
        uploads = uploads if multi else [uploads] if uploads else []
        if len(uploads) > 1:
            st.caption(f'{len(uploads)} file dipilih. Diimport satu per satu, otomatis urut dari tanggal paling awal.')
        c1, c2 = st.columns(2)
        year = c1.number_input('Tahun', 2024, 2035, datetime.date.today().year, key=f'year_{result_key}')
        month_name = c2.selectbox('Bulan', MONTHS, index=None, placeholder='Pilih bulan', key=f'month_{result_key}',
                                  help='Hanya baris di bulan ini yang masuk, dan Cussons ditulis ke tab bulan itu '
                                       '(mis. Oktober -> "TAP Cussons (1-31 October)").')
        week_ends, week_err = None, None
        if brand == 'BLOOD' and page in ('RAW TAP (GMV)', 'RAW SC (GMV)') and month_name:
            m = MONTHS.index(month_name) + 1
            default = blood_rules.week_ends(int(year), m)  # Setting / bawaan
            text = st.text_input('Batas minggu (tanggal akhir tiap minggu)', ', '.join(map(str, default)),
                                 key=f'weekends_{result_key}_{int(year)}_{m}',
                                 help='Contoh November: 8, 15, 22, 29 -> W1 1-8, W2 9-15, W3 16-22, W4 23-29, '
                                      'W5 sisa bulan. Boleh juga ditulis 1-8, 9-15, 16-22, 23-29, 30. '
                                      'Hanya untuk import ini; supaya permanen, simpan di menu Setting.')
            try:
                week_ends = cussons_month.parse_week_ends(text, int(year), m)
                st.caption(ends_text(int(year), m, week_ends).replace(', ', ' · '))
                week_ends = None if week_ends == default else week_ends
            except ValueError as e:
                week_err = str(e)
                st.markdown(f'<div class="banner bad">{week_err}</div>', unsafe_allow_html=True)
        exclude = ()
        # brand tanpa Product Bank (NPURE, Blood): produk terlarang diisi manual tiap import
        if page == 'Video Bank' and not importlib.import_module(cfg['module']).TARGET_PROFILES[b['sheet_id']].get('product_filter'):
            text = st.text_area('Exclude produk (khusus file SC)', key=f'exclude_{result_key}',
                                placeholder='Contoh: wipes, dot bayi, sample',
                                help='Video dari file SC yang produk pertamanya (nama atau Product ID) mengandung salah satu '
                                     'kata kunci ini tidak dimasukkan. Pisahkan dengan koma atau baris baru; huruf besar/kecil '
                                     'tidak berpengaruh. File TAP tidak terpengaruh.')
            exclude = tuple(k.strip() for k in re.split(r'[,;\n]', text) if k.strip())
            if exclude:
                st.caption(f'{len(exclude)} kata kunci: ' + ' · '.join(exclude))
        with st.expander('Opsi lanjutan'):
            sheet_name = st.text_input('Nama tab di file sumber', 'Custom report', key=f'tab_{result_key}',
                                       help='Biasanya "Custom report". RAW SC (GMV) otomatis pakai tab pertama kalau namanya tidak ketemu.')
            allow_overlap = page in ('RAW TAP (GMV)', 'RAW SC (GMV)') and st.checkbox(
                'Izinkan tanggal tumpang tindih', key=f'overlap_{result_key}',
                help='Biasanya import dibatalkan kalau tanggal file sudah ada di sheet (supaya tidak dobel). '
                     'Centang hanya untuk koreksi / backfill.')

        mismatch = False
        for upload in uploads:
            prefix = f'{upload.name}: ' if len(uploads) > 1 else ''
            detected = detect_brand(upload.name)
            problems = []
            if (detected and detected != brand) or (cfg['auto_brand'] and not detected):
                problems.append(f'File terdeteksi {detected}, tetapi brand yang dipilih {brand}.' if detected
                                else f'Nama file harus memuat kata "{brand.lower()}".')
            if cfg['zip_only'] and (problem := sniff_xlsx(upload)):
                problems.append(problem)
            for msg in problems:
                st.markdown(f'<div class="banner bad">{prefix}{msg}</div>', unsafe_allow_html=True)
            mismatch = mismatch or bool(problems)
        st.markdown(f'<div class="banner">{cfg["note"]}</div>', unsafe_allow_html=True)

        month = MONTHS.index(month_name) + 1 if month_name else None
        tab, headers, col = cutoff_target(page, brand, int(year), month)
        tabs_err = None
        if month:
            tab, tabs_err = month_tabs(b['sheet_id'], brand, int(year), month, tab, settings_ver())
        if tabs_err:
            msg, cls = tabs_err, 'banner bad'
        elif not tab:
            msg, cls = 'Pilih bulan untuk melihat cut-off (tanggal terakhir yang sudah masuk ke sheet).', 'banner'
        else:
            day, err = last_day(b['sheet_id'], tab, headers, col)
            if err:
                msg, cls = err, 'banner bad'
            elif day:
                tail = ('Import hanya file yang mulai setelah tanggal ini.' if page in ('RAW TAP (GMV)', 'RAW SC (GMV)')
                        else 'Yang sudah ada di sheet dilewati otomatis.')
                msg, cls = f'Cut-off: data terakhir di tab <b>{tab}</b> = <b>{cutoff.fmt(day)}</b>. {tail}', 'banner'
            else:
                msg, cls = f'Tab <b>{tab}</b> belum ada data tanggal (kosong), tidak ada cut-off.', 'banner'
        st.markdown(f'<div class="{cls}">{msg}</div>', unsafe_allow_html=True)

        confirmed = st.checkbox(f'File dan bulan sudah benar, import langsung menulis ke sheet {b["name"]}.',
                                key=f'ok_{result_key}')
        go = st.button('Jalankan import', type='primary', key=f'go_{result_key}',
                       disabled=not (uploads and month_name and confirmed) or mismatch or bool(tabs_err) or bool(week_err))

    if go:
        if credentials_file() is None:
            st.error('credentials.json tidak ketemu dan [gcp_service_account] belum diisi di secrets.')
            return
        lock = import_lock()
        if not lock.acquire(blocking=False):
            st.warning('Ada import lain yang sedang berjalan. Tunggu selesai lalu coba lagi.')
            return
        results = []
        try:
            queue, err = [(u, '') for u in uploads], None
            if len(uploads) > 1:
                with st.spinner('Mengecek tanggal semua file...'):
                    queue, err = order_uploads(cfg, brand, uploads, sheet_name.strip(), int(year), month,
                                               check_overlap=page in ('RAW TAP (GMV)', 'RAW SC (GMV)') and not allow_overlap)
            if err:
                results.append((False, 'belum ada data yang ditulis', f'ERROR: {err}'))
                queue = []
            for i, (upload, days) in enumerate(queue):
                name = upload.name + (f' ({days})' if days else '')
                if results and not results[-1][0]:
                    # berhenti di file gagal: kalau tanggal sesudahnya terlanjur masuk, file gagal ini ditolak cek cut-off
                    rest = [u.name for u, _ in queue[i:]]
                    results.append((False, f'{len(rest)} file tidak dijalankan',
                                    'File sebelumnya gagal. Setelah dibetulkan, upload lagi file yang gagal dan file ini saja:\n'
                                    + '\n'.join(rest)))
                    break
                count = f' ({i + 1}/{len(queue)})' if len(queue) > 1 else ''
                with st.status(f'Mengimpor {upload.name}{count}...', expanded=True) as status:
                    ok, text = run_import(cfg, brand, upload, sheet_name.strip(), int(year),
                                          month, st.empty(), allow_overlap, week_ends, exclude)
                    status.update(label=f'{name}: ' + ('selesai' if ok else 'gagal, lihat log'),
                                  state='complete' if ok else 'error', expanded=not ok)
                results.append((ok, name, text))
                st.session_state.results[result_key] = list(results)  # tetap tampil walau halaman terputus di tengah
                baris, ket, tanggal = summarize(ok, text)
                app_log(user, f'Import {page}', upload.name, tanggal or f'{month_name} {int(year)}', b['sheet_id'], tab,
                        baris, ket)
        finally:
            last_day.clear()
            lock.release()
        st.session_state.results[result_key] = results
        st.rerun()

    if result_key in st.session_state.results:
        with st.container(key='result'):
            for ok, name, text in st.session_state.results[result_key]:
                st.markdown(f'<div class="banner {"ok" if ok else "bad"}">'
                            f'{"Selesai" if ok else "Gagal"}: {name}</div>', unsafe_allow_html=True)
                st.code(text[-30000:] or ' ', language=None)


# ----------------------------------------------------------------- setting ---
def settings_sheet_id():
    return str(st.secrets.get('settings_sheet_id', '')).strip() if has_secret('settings_sheet_id') else ''


def sheets_service():
    from google.oauth2 import service_account
    from googleapiclient.discovery import build
    creds = service_account.Credentials.from_service_account_file(
        credentials_file(), scopes=['https://www.googleapis.com/auth/spreadsheets'])
    return build('sheets', 'v4', credentials=creds)


@st.cache_data(ttl=60, show_spinner=False)
def load_settings_rows(sheet_id):
    """(baris tab Setting tanpa header, pesan error | None). Tab belum ada = belum ada setting."""
    try:
        return cutoff.read_settings(sheets_service(), sheet_id, SETTING_TAB), None
    except Exception as e:  # HttpError, token/koneksi gagal, dst.
        return None, f'Sheet setting tidak terbaca ({type(e).__name__}).'


def apply_settings():
    """Pasang setting ke modul import. Kalau sheet setting lagi tidak terbaca, setting terakhir yang berhasil tetap dipakai."""
    st.session_state.settings_problem = None
    sid = settings_sheet_id()
    if not sid or credentials_file() is None:
        return
    rows, err = load_settings_rows(sid)
    if err:
        st.session_state.settings_problem = err + ' Import memakai setting terakhir yang berhasil dibaca.'
        return
    cussons_month.SETTINGS, errors = cussons_month.parse_settings(rows)  # diganti utuh, aman dibaca import yang jalan
    if errors:
        st.session_state.settings_problem = f'{len(errors)} baris setting salah dan dilewati.'


def settings_ver():
    return repr(sorted(cussons_month.SETTINGS.items(), key=repr))


def save_settings(sheet_id, rows):
    """Tulis seluruh tab Setting. Tulis dulu baru hapus sisa baris di bawahnya, jadi kalau gagal di tengah setting lama tidak hilang."""
    svc = sheets_service()
    # ponytail: yang terakhir simpan menang; dua orang menyimpan bersamaan bisa saling timpa (jarang, tabelnya kecil)
    if SETTING_TAB not in cutoff.list_tabs(svc, sheet_id):
        svc.spreadsheets().batchUpdate(spreadsheetId=sheet_id, body={'requests': [
            {'addSheet': {'properties': {'title': SETTING_TAB}}}]}).execute()
    values = [SETTING_HEADER] + rows
    svc.spreadsheets().values().update(spreadsheetId=sheet_id, range=f"'{SETTING_TAB}'!A1",
                                       valueInputOption='RAW', body={'values': values}).execute()
    svc.spreadsheets().values().clear(spreadsheetId=sheet_id, range=f"'{SETTING_TAB}'!A{len(values) + 1}:G").execute()
    load_settings_rows.clear()
    month_tabs.clear()
    last_day.clear()


def ends_text(year, month, ends):
    starts = [1] + [e + 1 for e in ends]
    stops = list(ends) + [calendar.monthrange(year, month)[1]]
    return ', '.join(f'W{i + 1} {a}-{b}' if a < b else f'W{i + 1} {a}' for i, (a, b) in enumerate(zip(starts, stops)) if a <= b)


@st.cache_data(ttl=30, show_spinner=False)
def sheet_tabs(sheet_id):
    try:
        return cutoff.list_tabs(cutoff.read_service(credentials_file()), sheet_id), None
    except Exception as e:
        return [], f'Daftar tab sheet tidak terbaca ({type(e).__name__}).'


def preview(brand, year, month):
    """Yang bakal dipakai import untuk bulan itu, dari mana asalnya, dan apakah tabnya ada di sheet."""
    b = BRANDS[brand]
    rules = cutoff.ROSTER_RULES[brand]
    tabs, err = sheet_tabs(b['sheet_id'])
    auto = {'CUSSONS': 'otomatis Senin-Minggu', 'NPURE': 'otomatis Kamis-Rabu', 'BLOOD': 'otomatis Selasa-Senin',
            'OUJI': 'otomatis 1-7, 8-14, 15-21, 22-28', 'TANGO': 'otomatis Senin-Minggu'}[brand]
    src = lambda kind: 'Setting' if cussons_month.setting(brand, kind, year, month) else 'bawaan'
    week_src = ('Setting' if cussons_month.setting(brand, 'Batas minggu', year, month)
                else auto)
    rows = [{'Setting': 'Batas minggu', 'Dipakai': ends_text(year, month, rules.week_ends(year, month)),
             'Sumber': week_src, 'Di sheet': ''}]
    names = [('Tab roster', rules.roster_name(year, month, resolved=False))]
    names += [(PAGE_KIND[page], cutoff_target(page, brand, year, month)[0]) for page in brand_pages(brand)]
    for kind, name in names:
        real = cussons_month.find_tab(tabs, name, year) if tabs else None
        status = '?' if err else ('Ada' if real == name else f'Ada: "{real}"' if real else 'TIDAK ADA')
        rows.append({'Setting': kind, 'Dipakai': name, 'Sumber': src(kind), 'Di sheet': status})
    return rows, err


KIND_LABEL = {
    'Batas minggu': 'Batas minggu (W1, W2, W3, ...)',
    'Tab roster': 'Nama tab roster creator (Creator Performance)',
    'Tab RAW TAP': 'Nama tab tujuan RAW TAP (GMV)',
    'Tab RAW SC': 'Nama tab tujuan RAW SC (GMV)',
    'Tab Live Streaming': 'Nama tab tujuan Live Streaming',
    'Tab Video Bank': 'Nama tab tujuan Video Bank',
}


def setting_key(row):
    """Kunci (brand, jenis, tahun, bulan) satu baris setting; None kalau barisnya salah."""
    parsed, _ = cussons_month.parse_settings([row])
    return next(iter(parsed), None)


def store_settings(sid, rows, user, ket):
    """Simpan seluruh tab Setting + catat ke Log. True kalau berhasil."""
    try:
        save_settings(sid, rows)
    except Exception as e:
        st.markdown(f'<div class="banner bad">Gagal menyimpan ({type(e).__name__}): {e}</div>', unsafe_allow_html=True)
        app_log(user, 'Simpan setting', '-', '', sid, SETTING_TAB, 0, f'GAGAL: {ket}: {e}'[:300])
        show_log_warning()
        return False
    app_log(user, 'Simpan setting', '-', '', sid, SETTING_TAB, 1, f'OK, {ket}'[:500])
    return True


def settings_page(brand, user):
    b = BRANDS[brand]
    rules = cutoff.ROSTER_RULES[brand]
    st.markdown('<h1 class="ptitle">Setting</h1>', unsafe_allow_html=True)
    st.markdown(f'<p class="psub">{b["name"]} · batas minggu dan nama tab untuk bulan apa pun, tanpa ubah kode</p>',
                unsafe_allow_html=True)
    show_log_warning()
    sid = settings_sheet_id()

    with st.container(key='form'):
        st.markdown('<p class="tgt"><b>1. Pilih bulan</b>. Bisa bulan apa saja: bulan ini, bulan depan, '
                    'Januari tahun depan, dst.</p>', unsafe_allow_html=True)
        c1, c2 = st.columns(2)
        today = datetime.date.today()
        year = int(c1.number_input('Tahun', 2024, 2035, today.year, key=f'set_year_{brand}'))
        month = MONTHS.index(c2.selectbox('Bulan', MONTHS, index=today.month - 1, key=f'set_month_{brand}')) + 1
        period = f'{MONTHS[month - 1]} {year}'

        rows, err = preview(brand, year, month)
        st.markdown(f'<p class="tgt" style="margin-top:16px"><b>2. Cek</b>: yang akan dipakai import untuk '
                    f'<b>{period}</b>.</p>', unsafe_allow_html=True)
        if err:
            st.markdown(f'<div class="banner bad">{err}</div>', unsafe_allow_html=True)
        st.dataframe([{**r, 'Setting': KIND_LABEL[r['Setting']]} for r in rows], hide_index=True, width='stretch')
        missing = [KIND_LABEL[r['Setting']] for r in rows if r['Di sheet'] == 'TIDAK ADA']
        if missing:
            st.markdown(f'<div class="banner bad">Untuk {period}, tab ini belum ketemu di sheet: ' + ', '.join(missing)
                        + '. Buat dulu tabnya di sheet. Kalau tabnya sudah ada tapi namanya beda, pilih tab yang benar '
                        'di langkah 3.</div>', unsafe_allow_html=True)
        else:
            st.caption(f'Semua beres untuk {period}? Tidak perlu mengubah apa pun. Batas minggu & nama tab bulan baru '
                       'sudah dihitung / dicari otomatis; ubah hanya kalau ada yang beda.')

        st.markdown(f'<p class="tgt" style="margin-top:20px"><b>3. Ubah setting {period}</b> (mau bulan lain? '
                    'ganti di langkah 1).</p>', unsafe_allow_html=True)
        all_rows = None
        if not sid:
            email = ''
            try:
                import json
                email = json.loads(Path(credentials_file()).read_text())['client_email']
            except Exception:
                pass
            st.markdown(
                '<div class="banner bad">Tempat simpan setting belum disiapkan. Buat 1 Google Sheet kosong, share ke '
                f'<b>{email or "email service account"}</b> sebagai Editor, lalu isi <code>settings_sheet_id = "&lt;ID sheet&gt;"</code> '
                'di Secrets (paling atas, sebelum [auth]).</div>', unsafe_allow_html=True)
        else:
            all_rows, err = load_settings_rows(sid)
            if err:
                st.markdown(f'<div class="banner bad">{err} Coba muat ulang halaman.</div>', unsafe_allow_html=True)
        if all_rows is not None:
            settings_form(brand, user, sid, all_rows, rules, rows, year, month, period)

    if all_rows is not None:
        with st.container(key='result'):
            settings_list(brand, user, sid, all_rows)


def settings_form(brand, user, sid, all_rows, rules, rows, year, month, period):
    b = BRANDS[brand]
    kinds = [k for k in KIND_LABEL if k not in {PAGE_KIND[p] for p in BRANDS[brand].get('skip', ())}]
    kind = st.radio('Apa yang mau diubah?', kinds, format_func=KIND_LABEL.get, key=f'set_kind_{brand}')
    value, monthly = None, True
    if kind == 'Batas minggu':
        current = rules.week_ends(year, month)
        text = st.text_input(f'Tanggal terakhir tiap minggu di {period}', ', '.join(map(str, current)),
                             key=f'set_week_{brand}_{year}_{month}',
                             help='Tulis tanggal TERAKHIR tiap minggu, pisahkan dengan koma. Minggu terakhir otomatis '
                                  'sampai akhir bulan.')
        st.caption('Contoh: 8, 15, 22 artinya W1 = 1-8, W2 = 9-15, W3 = 16-22, W4 = 23 sampai akhir bulan. '
                   'Boleh juga ditulis 1-8, 9-15, 16-22, 23-30.')
        try:
            ends = cussons_month.parse_week_ends(text, year, month)
            st.markdown(f'<div class="banner ok">Hasilnya untuk {period}: <b>'
                        + ends_text(year, month, ends).replace(', ', '</b> · <b>') + '</b></div>', unsafe_allow_html=True)
            value = ', '.join(map(str, ends))
        except ValueError as e:
            st.markdown(f'<div class="banner bad">{e}</div>', unsafe_allow_html=True)
    else:
        name = next(r['Dipakai'] for r in rows if r['Setting'] == kind)
        st.caption(f'Untuk {period} import mencari tab "{name}". Biasanya tidak perlu diubah: nama tab bulan baru '
                   'dicari otomatis. Pilih di bawah hanya kalau tab di sheet namanya beda.')
        tabs, terr = sheet_tabs(b['sheet_id'])
        if tabs:
            real = cussons_month.find_tab(tabs, name, year)
            value = st.selectbox(f'Tab yang benar di sheet {b["name"]}', tabs,
                                 index=tabs.index(real) if real in tabs else None, placeholder='Pilih tab',
                                 key=f'set_tab_{brand}_{kind}_{year}_{month}',
                                 help='Daftar ini diambil langsung dari sheet. Tab belum ada? Buat dulu di sheet, '
                                      'lalu muat ulang halaman ini.')
        else:
            st.markdown(f'<div class="banner bad">{terr} Tulis nama tabnya persis seperti di sheet.</div>',
                        unsafe_allow_html=True)
            value = st.text_input('Nama tab', name, key=f'set_tabtext_{brand}_{kind}_{year}_{month}') or None
        scope = st.radio('Berlaku untuk', [f'Hanya {period}', 'Semua bulan'], horizontal=True,
                         key=f'set_scope_{brand}_{kind}',
                         help='"Semua bulan" untuk tab yang namanya tetap tiap bulan (mis. RAW TAP, VIDEO BANK).')
        monthly = scope != 'Semua bulan'

    if st.button('Simpan', type='primary', key=f'save_{brand}', disabled=not value):
        new = [brand, str(year) if monthly else '', MONTHS[month - 1] if monthly else '', kind, value,
               user.get('email', ''), datetime.datetime.now(WIB).strftime('%d/%m/%Y %H:%M')]
        k = setting_key(new)
        kept = [r for r in all_rows if setting_key(r) != k]
        where = period if monthly else 'semua bulan'
        if store_settings(sid, kept + [new], user, f'{b["name"]} {where}: {kind} = {value}'):
            st.session_state.settings_saved = (brand, f'Tersimpan: {KIND_LABEL[kind]} untuk {where} = {value}.')
            st.rerun()
    saved = st.session_state.get('settings_saved')
    if saved and saved[0] == brand:
        st.markdown(f'<div class="banner ok">{saved[1]} Import berikutnya langsung memakainya.</div>',
                    unsafe_allow_html=True)
        st.session_state.settings_saved = None


def settings_list(brand, user, sid, all_rows):
    b = BRANDS[brand]
    st.markdown(f'<p class="tgt"><b>Semua setting tersimpan untuk {b["name"]}</b> (semua bulan)</p>',
                unsafe_allow_html=True)
    mine = [r for r in all_rows if str(r[0]).strip().upper().replace('PZ ', '') == brand]
    mine.sort(key=lambda r: tuple(x or 0 for x in (setting_key(r) or (0, 0, 9999, 99))[2:]))
    if not mine:
        st.caption('Belum ada. Semua bulan memakai aturan otomatis.')
    for i, r in enumerate(mine):
        when = f'{r[2]} {r[1]}'.strip() or 'Semua bulan'
        bad = setting_key(r) is None
        c1, c2 = st.columns([5, 1], vertical_alignment='center')
        c1.markdown(f'**{when}** · {KIND_LABEL.get(r[3], r[3] or "?")}: `{r[4]}`'
                    + (' — **baris ini salah, tidak dipakai**' if bad else '')
                    + (f'  \n<span style="color:var(--muted);font-size:13px">diubah {r[5]} · {r[6]}</span>' if r[5] else ''),
                    unsafe_allow_html=True)
        if c2.button('Hapus', key=f'del_{brand}_{i}', width='stretch'):
            if store_settings(sid, [x for x in all_rows if x is not r], user, f'{b["name"]} hapus: {when} {r[3]} = {r[4]}'):
                st.session_state.settings_saved = (brand, f'Dihapus: {KIND_LABEL.get(r[3], r[3])} untuk {when}.')
                st.rerun()


# --------------------------------------------------------------------- log ---
@st.cache_data(ttl=3600, show_spinner=False)
def sheet_title(sheet_id):
    try:
        return cutoff.read_service(credentials_file()).spreadsheets().get(
            spreadsheetId=sheet_id, fields='properties.title').execute(num_retries=3)['properties']['title']
    except Exception:
        return sheet_id


def summarize(ok, text):
    """Log import -> (jumlah baris baru, keterangan, rentang tanggal file | '')."""
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    done = next((l for l in reversed(lines) if l.startswith('SELESAI')), '')
    n = re.search(r'SELESAI\. (\d+)', done)
    rows = re.search(r'ditambahkan ke baris (\d+)-(\d+)', text)
    dates = re.search(r'File ini (\S+) s/d (\S+)\.', text)
    if ok:
        ket = 'OK' + (f', baris {rows.group(1)} - {rows.group(2)}' if rows and n and int(n.group(1)) else '')
        ket += f': {done[len("SELESAI. "):]}' if done else (f': {lines[-1]}' if lines else '')
    else:
        ket = 'GAGAL: ' + (next((l for l in lines if l.startswith('ERROR')), None) or (lines[-1] if lines else 'tanpa log'))
    return (int(n.group(1)) if n else 0), ket[:500], (f'{dates.group(1)} s/d {dates.group(2)}' if dates else '')


def app_log(user, aksi, file, tanggal, sheet_id, tab, baris, ket):
    """Tambah 1 baris ke tab Log di sheet setting (dibuat kalau belum ada). Gagal mencatat tidak menggagalkan
    import/simpan: cukup peringatan (disimpan di session supaya tetap tampil setelah rerun)."""
    sid = settings_sheet_id()
    if not sid or credentials_file() is None:
        return
    try:
        svc = sheets_service()
        if LOG_TAB not in cutoff.list_tabs(svc, sid):
            svc.spreadsheets().batchUpdate(spreadsheetId=sid, body={'requests': [{'addSheet': {'properties': {
                'title': LOG_TAB, 'gridProperties': {'frozenRowCount': 1}}}}]}).execute()
            svc.spreadsheets().values().update(spreadsheetId=sid, range=f"'{LOG_TAB}'!A1", valueInputOption='RAW',
                                               body={'values': [LOG_HEAD]}).execute()
        row = [datetime.datetime.now(WIB).strftime('%Y-%m-%d %H:%M:%S'), user.get('name') or '', user.get('email') or '',
               aksi, file, tanggal, sheet_title(sheet_id), tab or '', baris, ket,
               f'https://docs.google.com/spreadsheets/d/{sheet_id}/edit']
        svc.spreadsheets().values().append(spreadsheetId=sid, range=f"'{LOG_TAB}'!A1", valueInputOption='RAW',
                                           insertDataOption='INSERT_ROWS', body={'values': [row]}).execute()
    except Exception as e:  # log hanya pelengkap
        st.session_state.log_warning = (f'Catatan ke tab Log gagal ({type(e).__name__}: {str(e)[:150]}). '
                                        'Import / simpan-nya sendiri tidak terpengaruh.')


def show_log_warning():
    msg = st.session_state.pop('log_warning', None)
    if msg:
        st.warning(msg)


# -------------------------------------------------------------------- main ---
def render(user):
    st.session_state.setdefault('page', next(iter(IMPORTS)))
    st.session_state.setdefault('results', {})
    brand = st.query_params.get('brand')
    brand = brand if brand in BRANDS else None
    if brand == 'BLOOD' and st.session_state.page == 'Olah Produk':  # fitur khusus Blood
        import olah_produk_blood
        apply_settings()
        sidebar(user, brand)
        olah_produk_blood.page(st, credentials_file, user, app_log)
        return
    if brand and st.session_state.page not in brand_pages(brand) + [SETTING_PAGE]:
        st.session_state.page = brand_pages(brand)[0]  # mis. pindah dari Live Streaming brand lain ke OUJI
    apply_settings()
    sidebar(user, brand)
    if brand and st.session_state.page == SETTING_PAGE:
        settings_page(brand, user)
    elif brand:
        import_page(brand, user)
    else:
        picker_page(user)


def main():
    st.set_page_config(page_title='Import Data · WEI', page_icon=str(ASSETS / 'favicon.png'),
                       layout='wide', initial_sidebar_state='expanded')
    st.markdown(CSS, unsafe_allow_html=True)
    render(auth_gate())


if __name__ == '__main__':
    main()
