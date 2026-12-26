import streamlit as st
import pandas as pd
from datetime import datetime, date, timedelta
import pytz
from docx import Document
from docx.shared import Pt, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
import urllib.parse
import io
import os
import re
import requests

# --- KONSTAN & MAPPING DATA ---
TEMPLATE_PKDS = [
    'PKD GOMBAK', 'PKD HULU LANGAT', 'PKD HULU SELANGOR', 'PKD KLANG',
    'PKD KUALA LANGAT', 'PKD KUALA SELANGOR', 'PKD PETALING',
    'PKD SABAK BERNAM', 'PKD SEPANG'
]

AVG_HARIAN_FIGURES = {
    "Denggi": 426, "COVID-19": 54, "HFMD": 52, "Tuberculosis": 28,
    "Keracunan Makanan": 22, "Measles": 12, "Viral Hepatitis": 9,
    "Avian Influenza": 0, "HIV/AIDS": 7, "Leptospirosis": 6,
    "Dysentery": 5, "Syphilis": 5, "Typhoid/Paratyphoid": 5,
    "Gonorrhoea": 2, "Pertussis": 2, "Malaria": 1, "Mers-Cov": 1
}

SHEET_ID = "1bjyNcntm-I6nRaIVkVdJqJRAzn5r2tYFfjUAN0emv9w"
GID = "0"

# --- URL GOOGLE SHEET WABAK ---
SHEET_ID_WABAK = "1SMu8z0MONnxkduZEaRyVNrEnH7KkvnJ9EjuVxSi3WOY"

# --- KEDUDUKAN LAJUR SHEET 'raw' UNTUK PENENTUAN WABAK AKTIF (0-based) ---
# Lajur CS = Tarikh Sebenar Tamat Wabak
# Lajur AN = Tarikh Wabak Dijangka Tamat
# Kiraan: A=0 ... Z=25, AA=26 ... AN=39 ; CS = (3*26 + 19) - 1 = 96
IDX_CS = 96
IDX_AN = 39
# Lajur tambahan untuk semakan tarikh tamat Diphtheria (0-based): AL = Tarikh Isytihar Wabak, AM = Tempoh Inkubasi
IDX_ISYTIHAR = 37
IDX_INKUBASI = 38
# Penyakit yang tarikh tamatnya disemak semula oleh skrip (padanan nama, huruf kecil) & tempoh inkubasi lalai (hari)
PENYAKIT_SEMAK_TARIKH_TAMAT = {"diphtheria": 10}

# GID tab "raw" (pilihan, tapi PALING SELAMAT). Buka tab "raw" dalam Google Sheet,
# salin nombor selepas "#gid=" di URL (contoh: "1234567890") dan letak di bawah.
# Kalau dibiarkan kosong, skrip cuba cari gid secara automatik.
GID_RAW_MANUAL = ""

# --- URL GOOGLE SHEET BKK ---
BKK_SPREADSHEET_ID = "1Fp6IORRfdWSJCTC8vqSSoQz6RpCpNXHzO6jj0tHEf2c"

# --- KONFIGURASI PPS BANJIR ---
DAERAH_SELANGOR = [
    'Petaling', 'Gombak', 'Klang', 'Sepang', 'Hulu Langat',
    'Kuala Langat', 'Hulu Selangor', 'Kuala Selangor', 'Sabak Bernam'
]
SHEET_ID_KECEDERAAN = "1mmR26ClNxWDhax92CYGGzOkKVqcXMDLg6gRcfmD_xhQ"
TARIKH_MULA_BANJIR = "2 November 2026"   # fix
TARIKH_BUKA_BILIK_GERAKAN = "19 November 2026"   # fix
# Tarikh Bilik Gerakan Banjir CPRC JKN Selangor ditutup. Kosongkan ("") jika bilik gerakan dibuka semula.
TARIKH_TUTUP_BILIK_GERAKAN = "18 Disember 2026"

# Terjemahan nama penyakit (Sheet2) ke Bahasa Melayu dalam laporan. Ubah di sini jika perlu.
# Penyakit di Sheet2 yang TIDAK dikira dalam laporan (bukan lajur kuning). Padan ikut awalan nama (huruf kecil).
PENYAKIT_PPS_DIKECUALIKAN = ["ari", "demam", "skin infection"]

TERJEMAH_PENYAKIT_PPS = {
    "other notifiable diseases": "Penyakit Wajib Notifikasi Lain",
}

# --- HELPER NUMBER FORMATTER ---
def format_number_with_comma(val):
    """Menukar nombor atau string berangka kepada format dengan koma ribuan."""
    try:
        if pd.isna(val) or str(val).strip() in ["", "-", "nan", "TIADA", "NA"]:
            return "-"
        
        # Jika nilai sudah berbentuk teks (bukan nombor), kembalikan seperti asal
        num = float(str(val).replace(',', '').strip())
        
        if num.is_integer():
            return f"{int(num):,}"
        else:
            return f"{num:,.2f}"
    except ValueError:
        return str(val).strip() if str(val).strip() != "" else "-"

# --- HELPER DUAL-ENDPOINT CSV READER ---
def read_gsheet_csv(sheet_id, gid="0", sheet_name=None, header='default', range_val=None):
    sheet_id = str(sheet_id).strip()
    
    if sheet_name:
        encoded_name = urllib.parse.quote(sheet_name)
        gviz_url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/gviz/tq?tqx=out:csv&sheet={encoded_name}"
        export_url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&sheet={encoded_name}"
        if range_val:
            gviz_url += f"&range={range_val}"
            export_url += f"&range={range_val}"
        url_list = [gviz_url, export_url]
    else:
        gid = str(gid).replace("#", "").replace("gid=", "").strip()
        gviz_url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/gviz/tq?tqx=out:csv&gid={gid}"
        export_url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&gid={gid}"
        if range_val:
            gviz_url += f"&range={range_val}"
            export_url += f"&range={range_val}"
        url_list = [export_url, gviz_url]
    
    last_err = None
    for url in url_list:
        try:
            if header is None:
                return pd.read_csv(url, header=None)
            else:
                return pd.read_csv(url)
        except Exception as e:
            last_err = e
            continue
            
    raise Exception(f"Gagal memuat turun data dari Google Sheet (ID: {sheet_id}, Sheet: {sheet_name or gid}). Ralat: {last_err}")

# --- HELPER BACA TAB SEBAGAI TEKS (TANPA TEKAAN JENIS DATA) ---
def cari_gid_tab(sheet_id, nama_tab):
    """Cuba cari gid sesuatu tab melalui halaman htmlview Google Sheet."""
    try:
        r = requests.get(f"https://docs.google.com/spreadsheets/d/{sheet_id}/htmlview", timeout=30)
        html = r.text
        for m in re.finditer(r'name:\s*"([^"]+)"[^}]{0,400}?gid(?:=|\\x3d|:\s*")(\d+)', html):
            if m.group(1).strip().lower() == nama_tab.strip().lower():
                return m.group(2)
    except Exception:
        pass
    return None

def baca_tab_sebagai_teks(sheet_id, nama_tab, gid_manual=""):
    """
    Baca tab melalui endpoint export (ikut gid) dengan semua sel sebagai teks.
    Endpoint gviz akan mengosongkan sel yang jenisnya berbeza daripada majoriti lajur
    (contoh: tarikh bertaip teks dalam lajur tarikh), jadi ia hanya digunakan sebagai pilihan terakhir.
    """
    gid = str(gid_manual).strip() or cari_gid_tab(sheet_id, nama_tab)
    if gid:
        url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&gid={gid}"
        try:
            return pd.read_csv(url, dtype=str), f"export (gid={gid}) - semua sel dibaca sebagai teks"
        except Exception:
            pass
    return read_gsheet_csv(sheet_id, sheet_name=nama_tab), "gviz (ikut nama tab) - AMARAN: sel bercampur jenis mungkin hilang"

# --- HELPER PENCARIAN LAJUR DINAMIK ---
def find_col(df, keywords):
    for col in df.columns:
        if any(re.search(kw, str(col), re.IGNORECASE) for kw in keywords):
            return col
    return None

def safe_float(val):
    try:
        if pd.isna(val) or str(val).strip() in ["", "-", "nan", "TIADA", "NA"]:
            return 0.0
        return float(str(val).strip())
    except (ValueError, TypeError):
        return 0.0

# --- HELPER PARSE TARIKH (UNTUK LAJUR CS / AN) ---
def parse_date_col(series):
    s = series.astype(str).str.replace(r'\s+', ' ', regex=True).str.strip()
    s = s.replace({'nan': None, 'NaT': None, 'None': None, '': None, '-': None})
    try:
        return pd.to_datetime(s, dayfirst=True, format='mixed', errors='coerce').dt.date
    except Exception:
        return pd.to_datetime(s, dayfirst=True, errors='coerce').dt.date

def set_repeat_table_header(row):
    tr = row._tr
    trPr = tr.get_or_add_trPr()
    tblHeader = parse_xml(r'<w:tblHeader {}/>'.format(nsdecls('w')))
    trPr.append(tblHeader)

def get_msia_time():
    msia_tz = pytz.timezone('Asia/Kuala_Lumpur')
    return datetime.now(msia_tz)

def format_penyakit_name(name):
    name_str = str(name).strip().upper()
    # Seragamkan ejaan Diphtheria (Difteria / Diptheria / Diphteria -> Diphtheria)
    if re.search(r'DI(F|PH|P)T?H?ERIA', name_str):
        return "Diphtheria"
    if any(x in name_str for x in ["HIV", "AIDS", "HFMD", "COVID-19"]):
        return name_str
    if "FOOD POISONING" in name_str:
        return "Keracunan Makanan"
    if name_str in ["DENGUE/DHF", "DENGUE"]:
        return "Denggi"
    if "MONKEYPOX" in name_str:
        return "Mpox"
    if "DYSENTRY" in name_str or "DYSENTERY" in name_str:
        return "Dysentery"
    return name_str.title()

def set_col_widths(table, widths):
    """Tetapkan lebar lajur secara tetap supaya Word tidak auto-resize (nama penyakit tidak berlipat)."""
    tbl = table._tbl
    tblPr = tbl.tblPr
    for el in tblPr.findall(qn('w:tblLayout')):
        tblPr.remove(el)
    tblPr.append(parse_xml(r'<w:tblLayout {} w:type="fixed"/>'.format(nsdecls('w'))))
    for el in tblPr.findall(qn('w:tblW')):
        tblPr.remove(el)
    tblPr.append(parse_xml(r'<w:tblW {} w:w="{}" w:type="dxa"/>'.format(nsdecls('w'), int(sum(widths) / 635))))
    # Kecilkan padding kiri/kanan sel supaya teks muat tanpa berlipat
    for el in tblPr.findall(qn('w:tblCellMar')):
        tblPr.remove(el)
    tblPr.append(parse_xml(r'<w:tblCellMar {}><w:left w:w="57" w:type="dxa"/><w:right w:w="57" w:type="dxa"/></w:tblCellMar>'.format(nsdecls('w'))))
    grid = tbl.tblGrid
    for gc, w in zip(grid.findall(qn('w:gridCol')), widths):
        gc.set(qn('w:w'), str(int(w / 635)))
    for row in table.rows:
        for idx, cell in enumerate(row.cells):
            if idx < len(widths):
                cell.width = int(widths[idx])

def set_cell_background(cell, hex_color):
    shading_elm = parse_xml(r'<w:shd {} w:fill="{}"/>'.format(nsdecls('w'), hex_color))
    cell._tc.get_or_add_tcPr().append(shading_elm)

def clean_val(val):
    if pd.isna(val) or str(val).strip() == "" or str(val).strip() == "-" or str(val).lower() == "nan":
        return "-"
    cleaned = re.sub(r'\s*\(.*?\)', '', str(val)).strip()
    return cleaned if cleaned != "" else "-"

def capitalize_each_word(text):
    """Huruf besar di awal setiap perkataan, selebihnya huruf kecil. Cth: 'JALAN BRP 7' -> 'Jalan Brp 7'"""
    t = str(text).strip().lower()
    return re.sub(r"(?<!')\b[a-z]+", lambda m: m.group(0).capitalize(), t)

def get_epi_week(target_date):
    start_date = date(2026, 1, 4)
    if target_date < start_date: return "N/A"
    days_diff = (target_date - start_date).days
    return f"{(days_diff // 7) + 1}/{target_date.year}"

def get_epi_week_last_week(target_date):
    start_date = date(2026, 1, 4)
    if target_date < start_date: return "N/A"
    days_diff = (target_date - start_date).days
    current_epi = (days_diff // 7) + 1
    last_epi = current_epi - 1
    if last_epi == 0:
        return f"52/{target_date.year - 1}"
    return f"{last_epi}/{target_date.year}"

def get_malay_date(target_date):
    days_ms = {"Monday": "Isnin", "Tuesday": "Selasa", "Wednesday": "Rabu", "Thursday": "Khamis", "Friday": "Jumaat", "Saturday": "Sabtu", "Sunday": "Ahad"}
    months_ms = {1: "Januari", 2: "Februari", 3: "Mac", 4: "April", 5: "Mei", 6: "Jun", 7: "Julai", 8: "Ogos", 9: "September", 10: "Oktober", 11: "November", 12: "Disember"}
    day_name = days_ms.get(target_date.strftime("%A"), "")
    month_name = months_ms.get(target_date.month, "")
    return f"{target_date.day:02d} {month_name} {target_date.year} ({day_name})"

def get_malay_date_hari(target_date):
    """Format tarikh dengan hari & tanpa sifar di depan, cth: 1 Disember 2026 (Selasa)"""
    days_ms = {"Monday": "Isnin", "Tuesday": "Selasa", "Wednesday": "Rabu", "Thursday": "Khamis", "Friday": "Jumaat", "Saturday": "Sabtu", "Sunday": "Ahad"}
    return f"{get_malay_date_short(target_date)} ({days_ms.get(target_date.strftime('%A'), '')})"

def bina_ayat_wabak_baharu(df_yesterday_list, harian_total, tarikh):
    """Ayat pembuka bahagian 2.0, cth:
    'Sebanyak empat (4) wabak bukan vektor baharu di negeri Selangor telah direkodkan dalam sistem pelaporan rasmi pada 1 Disember 2026 (Selasa),
     melibatkan tiga (3) wabak HFMD di Gombak dan Petaling serta satu (1) wabak Influenza A & B di Sepang.'"""
    tarikh_str = get_malay_date_hari(tarikh)
    if df_yesterday_list:
        kumpulan = {}
        for item in df_yesterday_list:
            nama = format_penyakit_name(item[0])
            info = kumpulan.setdefault(nama, {'n': 0, 'daerah': []})
            info['n'] += 1
            d = str(item[1]).strip().title()
            if d and d not in info['daerah']:
                info['daerah'].append(d)
        bahagian = [f"{format_bkk_number(v['n'])} wabak {nama} di {join_malay(v['daerah'])}"
                    for nama, v in sorted(kumpulan.items(), key=lambda kv: -kv[1]['n'])]
        if len(bahagian) > 1:
            senarai = ", ".join(bahagian[:-1]) + " serta " + bahagian[-1]
        else:
            senarai = bahagian[0]
        jumlah = len(df_yesterday_list)
        return f"Sebanyak {format_bkk_number(jumlah)} wabak bukan vektor baharu di negeri Selangor telah direkodkan dalam sistem pelaporan rasmi pada {tarikh_str}, melibatkan {senarai}."
    if harian_total > 0:
        return f"Sebanyak {format_bkk_number(harian_total)} wabak bukan vektor baharu di negeri Selangor telah direkodkan dalam sistem pelaporan rasmi pada {tarikh_str}."
    return f"Tiada wabak bukan vektor baharu di negeri Selangor direkodkan dalam sistem pelaporan rasmi pada {tarikh_str}."

# Turutan penyakit dalam jadual vektor (setiap satu ada lajur Harian & Kumulatif)
PENYAKIT_VEKTOR = ["Denggi", "Malaria", "Chikungunya", "Zika"]

def bina_ayat_wabak_vektor(vector_df, tarikh):
    """Ayat pecahan wabak vektor bahagian 3.0, cth:
    'Sebanyak 36 wabak vektor baharu telah dilaporkan pada 24 Disember 2026 (Khamis),
     melibatkan 35 wabak Denggi dan satu (1) wabak Zika di Gombak.'
    Daerah disebut untuk semua penyakit kecuali Denggi (terlalu banyak daerah)."""
    def nombor(v):
        return int(safe_float(str(v).replace(',', '')))

    bahagian, jumlah = [], 0
    for k, nama in enumerate(PENYAKIT_VEKTOR[:(vector_df.shape[1] - 1) // 2]):
        n, daerah = 0, []
        for _, baris in vector_df.iterrows():
            nama_daerah = str(baris.iloc[0]).strip()
            bil = nombor(baris.iloc[1 + 2 * k])
            if nama_daerah.upper() == "JUMLAH":
                n = bil
            elif bil > 0:
                daerah.append(nama_daerah.title())
        if n > 0:
            jumlah += n
            lokasi = f" di {join_malay(daerah)}" if nama != "Denggi" and daerah else ""
            bahagian.append(f"{format_bkk_number(n)} wabak {nama}{lokasi}")

    tarikh_str = get_malay_date_hari(tarikh)
    if not bahagian:
        return f"Tiada wabak vektor baharu dilaporkan pada {tarikh_str}."
    # Guna 'serta' jika ada lebih satu penyakit dan daerah disenaraikan dengan 'dan'
    if len(bahagian) > 1 and any(" dan " in b for b in bahagian):
        senarai = ", ".join(bahagian[:-1]) + " serta " + bahagian[-1]
    else:
        senarai = join_malay(bahagian)
    return f"Sebanyak {format_bkk_number(jumlah)} wabak vektor baharu telah dilaporkan pada {tarikh_str}, melibatkan {senarai}."

def get_malay_date_short(target_date):
    """Format tarikh tanpa hari & tanpa sifar di depan, cth: 13 November 2026"""
    months_ms = {1: "Januari", 2: "Februari", 3: "Mac", 4: "April", 5: "Mei", 6: "Jun",
                 7: "Julai", 8: "Ogos", 9: "September", 10: "Oktober", 11: "November", 12: "Disember"}
    return f"{target_date.day} {months_ms[target_date.month]} {target_date.year}"

def apply_font(run, size, bold=True):
    run.font.name = 'Arial'
    run.font.size = Pt(size)
    run.bold = bold

def add_table_title(doc, label, title, space_before=12):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(space_before)
    run_label = p.add_run(f"{label} : ")
    apply_font(run_label, 11, bold=True)
    run_title = p.add_run(title)
    apply_font(run_title, 11, bold=False)
    p.paragraph_format.space_after = Pt(6)

def add_pkd_note(doc):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.15

    run_main = p.add_run("Nota :\n")
    apply_font(run_main, 8, bold=True)

    senarai_daerah = [
        "GBK = Gombak", "HL = Hulu Langat", "HS = Hulu Selangor",
        "KLG = Klang", "KL = Kuala Langat", "KS = Kuala Selangor",
        "PTG = Petaling", "SB = Sabak Bernam", "SPG = Sepang"
    ]
    
    teks_daerah = "\n".join(senarai_daerah)
    run_item = p.add_run(teks_daerah)
    apply_font(run_item, 7, bold=False)

def add_bkk_note(doc):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(30) 
    p.paragraph_format.line_spacing = 1.15

    run_main = p.add_run("*Nota :\n")
    apply_font(run_main, 8, bold=True)

    senarai_nota_bkk = [
        "PK PK = Pejabat Kesihatan Pelabuhan Klang",
        "PK KLIA = Pejabat Kesihatan KLIA"
    ]
    
    teks_nota = "\n".join(senarai_nota_bkk)
    run_item = p.add_run(teks_nota)
    apply_font(run_item, 7, bold=False)

def format_bkk_number(val, is_person=False):
    try:
        num = int(float(str(val).strip()))
    except:
        num = 0
        
    if num == 0:
        return "0"
        
    if num == 1 and is_person:
        return "seorang"
    
    num_word = {
        1: "satu (1)", 2: "dua (2)", 3: "tiga (3)", 4: "empat (4)", 5: "lima (5)",
        6: "enam (6)", 7: "tujuh (7)", 8: "lapan (8)", 9: "sembilan (9)"
    }
    
    return num_word.get(num, str(num))

# --- HELPER PPS BANJIR ---
def join_malay(items):
    """['A'] -> 'A' ; ['A','B'] -> 'A dan B' ; ['A','B','C'] -> 'A, B dan C'"""
    items = list(items)
    if len(items) <= 1:
        return "".join(items)
    return ", ".join(items[:-1]) + " dan " + items[-1]

def parse_pps_data(text):
    """Parse data PPS yang ditampal. Hanya daerah Selangor dikira."""
    if not text or not text.strip():
        return None

    rows = []
    for line in text.replace("\\'", "'").splitlines():
        if not line.strip():
            continue

        # Baris data PPS ada tarikh 'Buka' (cth: 06 Nov)
        m = re.search(r'(\d{1,2}\s+[A-Za-z]{3})\b(.*)$', line)
        if not m:
            continue

        pre = line[:m.start()]
        daerah = None
        if '\t' in line:
            first = pre.split('\t')[0].strip()
            daerah = next((d for d in DAERAH_SELANGOR if first.lower() == d.lower()), None)
        else:  # fallback jika tab bertukar jadi ruang
            for d in sorted(DAERAH_SELANGOR, key=len, reverse=True):
                if re.match(rf'{re.escape(d)}\b', pre.strip(), re.IGNORECASE):
                    daerah = d
                    break
        if not daerah:
            continue  # bukan Selangor / bukan baris data

        # Selepas tarikh: [%kapasiti] [Mangsa] [Keluarga] [Lelaki Dewasa] ...
        nums = re.findall(r'\d[\d,]*(?:\.\d+)?%?', m.group(2))
        mangsa = keluarga = None
        if len(nums) >= 3 and nums[0].endswith('%'):
            try:
                mangsa = int(float(nums[1].replace(',', '')))
                keluarga = int(float(nums[2].replace(',', '')))
            except ValueError:
                mangsa = keluarga = None

        rows.append({'daerah': daerah, 'mangsa': mangsa, 'keluarga': keluarga})

    if not rows:
        return None

    with_stats = [r for r in rows if r['mangsa'] is not None]
    return {
        'daerah': list(dict.fromkeys(r['daerah'] for r in rows)),   # ikut turutan muncul
        'per_daerah': {d: sum(1 for r in rows if r['daerah'] == d) for d in dict.fromkeys(r['daerah'] for r in rows)},
        'jumlah_pps': len(rows),
        'pps_statistik': len(with_stats),
        'mangsa': sum(r['mangsa'] for r in with_stats),
        'keluarga': sum(r['keluarga'] for r in with_stats),
    }

def get_penyakit_berjangkit_pps():
    """
    Baca Sheet2 (Jadual 7.1 Kejadian Penyakit Berjangkit di Kalangan Mangsa Banjir).
    Ambil baris 'Jumlah hari ini' bagi setiap lajur 'Bil' penyakit (lajur kuning).
    Pulang senarai [(nama_penyakit, bilangan), ...] atau None jika gagal.
    """
    sid = SHEET_ID_KECEDERAAN
    df = None

    # Cara 1: export ikut gid (semua sel sebagai teks, kedudukan baris tepat)
    gid = cari_gid_tab(sid, "Sheet2")
    if gid:
        try:
            df = pd.read_csv(
                f"https://docs.google.com/spreadsheets/d/{sid}/export?format=csv&gid={gid}",
                header=None, dtype=str
            )
        except Exception:
            df = None

    # Cara 2 (fallback): ikut nama tab
    if df is None:
        try:
            df = read_gsheet_csv(sid, sheet_name="Sheet2", header=None)
        except Exception:
            return None

    try:
        df = df.fillna("").astype(str)

        def norm(x):
            return re.sub(r'\s+', ' ', str(x)).strip()

        # Cari baris 'Jumlah hari ini' dan baris header 'Bil / Kum' secara dinamik
        r_jumlah = next(i for i in range(len(df)) if norm(df.iat[i, 0]).lower().startswith("jumlah hari ini"))
        r_bil = next(i for i in range(len(df)) if sum(norm(v).lower() == "bil" for v in df.iloc[i]) >= 3)

        hasil = []
        for c in range(df.shape[1]):
            if norm(df.iat[r_bil, c]).lower() != "bil":
                continue
            nama = norm(df.iat[r_bil - 1, c]) if r_bil > 0 else ""
            # Abaikan lajur jumlah keseluruhan (dikira sendiri)
            if not nama or "keseluruhan" in nama.lower() or "jumlah" in nama.lower():
                continue
            nama_l = nama.lower()
            if any(nama_l == k or nama_l.startswith(k + " ") for k in PENYAKIT_PPS_DIKECUALIKAN):
                continue
            try:
                n = int(float(norm(df.iat[r_jumlah, c]).replace(',', '')))
            except ValueError:
                n = 0
            hasil.append((nama, n))
        return hasil if hasil else None
    except Exception:
        return None

def get_kejadian_wabak_pps():
    """Ambil bilangan kejadian wabak (Sheet1, sel J15 'Jumlah Hari Ini'). Pulang None jika gagal."""
    sid = SHEET_ID_KECEDERAAN
    # Cara 1: export tab pertama (gid=0), kedudukan baris/lajur tepat: J15 -> baris 14, lajur 9
    try:
        df = pd.read_csv(
            f"https://docs.google.com/spreadsheets/d/{sid}/export?format=csv&gid=0",
            header=None, dtype=str
        )
        val = df.iat[14, 9]
        if pd.isna(val) or str(val).strip() in ["", "-"]:
            return 0
        return int(float(str(val).replace(',', '').strip()))
    except Exception:
        pass
    # Cara 2 (fallback): terus ambil sel J15 melalui gviz
    try:
        url = (f"https://docs.google.com/spreadsheets/d/{sid}/gviz/tq"
               f"?tqx=out:csv&sheet=Sheet1&range=J15&headers=0")
        r = requests.get(url, timeout=30)
        r.raise_for_status()
        lines = [l.strip().strip('"') for l in r.text.splitlines() if l.strip().strip('"')]
        return int(float(lines[-1].replace(',', '')))
    except Exception:
        return None

def bina_perenggan_pps(pps, penyakit, tarikh, kejadian_wabak=None):
    ada_pps = bool(pps)
    if ada_pps:
        if len(pps['daerah']) > 1:
            daerah_str = join_malay([f"{d} ({pps['per_daerah'][d]})" for d in pps['daerah']])
        else:
            daerah_str = join_malay(pps['daerah'])
        pkd_str = join_malay([f"PKD {d}" for d in pps['daerah']])

    if penyakit is None:
        kec_str = "xx kes penyakit berjangkit di PPS yang dilaporkan dalam tarikh pelaporan iaitu xx."
    else:
        ada_kes = [(n, k) for n, k in penyakit if k > 0]
        if not ada_kes:
            kec_str = "Tiada kes penyakit berjangkit di PPS yang dilaporkan dalam tarikh pelaporan."
        else:
            jumlah_kes = sum(k for _, k in ada_kes)
            senarai = join_malay([f"{TERJEMAH_PENYAKIT_PPS.get(n.lower(), n)} ({format_number_with_comma(k)} kes)" for n, k in ada_kes])
            kec_str = (f"Terdapat {format_bkk_number(jumlah_kes)} kes penyakit berjangkit di PPS yang "
                       f"dilaporkan dalam tarikh pelaporan iaitu {senarai}.")

    if kejadian_wabak is None:
        wabak_str = "xx kejadian wabak dilaporkan dalam tempoh pelaporan."
    elif kejadian_wabak == 0:
        wabak_str = "Tiada kejadian wabak dilaporkan dalam tempoh pelaporan."
    else:
        wabak_str = f"Terdapat {format_bkk_number(kejadian_wabak)} kejadian wabak dilaporkan dalam tempoh pelaporan."

    if ada_pps:
        status_pps = (
            f"{format_bkk_number(pps['jumlah_pps'])} PPS aktif di {daerah_str} dengan sekurang-kurangnya "
            f"{format_number_with_comma(pps['mangsa'])} penghuni daripada "
            f"{format_number_with_comma(pps['keluarga'])} keluarga berdasarkan statistik "
            f"{format_bkk_number(pps['pps_statistik'])} PPS."
        )
        bg_str = (f"Bilik Gerakan Banjir CPRC JKN Selangor yang dibuka pada {TARIKH_BUKA_BILIK_GERAKAN} serta "
                  f"Bilik Gerakan Banjir {pkd_str} kekal aktif")
    else:
        status_pps = "tiada PPS yang aktif di negeri Selangor."
        bg_str = f"Bilik Gerakan Banjir CPRC JKN Selangor yang dibuka pada {TARIKH_BUKA_BILIK_GERAKAN} kekal aktif"

    if not ada_pps and TARIKH_TUTUP_BILIK_GERAKAN:
        # Tiada PPS aktif & Bilik Gerakan sudah ditutup
        p2 = (
            f"Tiada PPS aktif di negeri Selangor setakat {get_malay_date_short(tarikh)}, jam 10.00 pagi. "
            f"Susulan penutupan Bilik Gerakan Banjir CPRC JKN Selangor pada {TARIKH_TUTUP_BILIK_GERAKAN}, "
            f"pemantauan risiko kesihatan pascabanjir dan kesiapsiagaan menghadapi kemungkinan banjir susulan "
            f"diteruskan melalui mekanisme survelan rutin."
        )
        return p2, None

    if not ada_pps:
        # Tiada PPS aktif, Bilik Gerakan masih dibuka: satu perenggan sahaja
        p2 = (
            f"Situasi banjir di negeri Selangor yang bermula sejak {TARIKH_MULA_BANJIR} semakin pulih, "
            f"dengan tiada PPS aktif setakat {get_malay_date_short(tarikh)}, jam 10.00 pagi. "
            f"Pemantauan risiko kesihatan pascabanjir dan kesiapsiagaan menghadapi kemungkinan banjir susulan diteruskan. "
            f"Bilik Gerakan Banjir CPRC JKN Selangor yang dibuka pada {TARIKH_BUKA_BILIK_GERAKAN} kekal aktif "
            f"bagi memantau perkembangan banjir dan menyelaras respons kesihatan awam."
        )
        return p2, None

    p2 = (
        f"Kejadian banjir yang bermula sejak {TARIKH_MULA_BANJIR} masih berterusan. "
        f"Setakat {get_malay_date_short(tarikh)} jam 10.00 pagi, {status_pps} {kec_str} {wabak_str}"
    )
    p3 = (
        f"{bg_str} bagi memantau perkembangan banjir dan menyelaras respons kesihatan awam. "
        f"Pemantauan kesihatan penghuni PPS diteruskan oleh PKD berkaitan."
    )
    return p2, p3

# --- DOCX GENERATOR ---
def generate_docx(matrix_df, col_sums, wabak_df, vector_df, bkk_table_df, is_bkk_empty, bkk_details, df_yesterday_list, pps_info=None, penyakit_pps=None, wabak_pps=None):
    doc = Document()
    now_msia = get_msia_time()
    today = now_msia.date()
    yesterday = today - timedelta(days=1)

    section = doc.sections[0]
    section.top_margin = section.bottom_margin = section.left_margin = section.right_margin = Cm(2.54)
    content_width = section.page_width - section.left_margin - section.right_margin

    logo_path = "logo.png.jpg"
    if os.path.exists(logo_path):
        p_logo = doc.add_paragraph()
        p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run_logo = p_logo.add_run()
        run_logo.add_picture(logo_path, width=Inches(1.8))
        p_logo.paragraph_format.space_after = Pt(6)

    titles = [
        "LAPORAN HARIAN KEJADIAN BENCANA, WABAK, KECEMASAN, KRISIS (BWKK)",
        "PUSAT KESIAPSIAGAAN DAN TINDAKCEPAT KRISIS (CPRC)",
        "JABATAN KESIHATAN NEGERI SELANGOR"
    ]
    for idx, text in enumerate(titles):
        para = doc.add_paragraph()
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run(text)
        apply_font(run, 10.5, bold=True)
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.line_spacing = 1.0
        
        if idx == len(titles) - 1:
            para.paragraph_format.space_after = Pt(6)
        else:
            para.paragraph_format.space_after = Pt(0)

    # --- KOTAK HIJAU ---
    info_table = doc.add_table(rows=2, cols=2)
    info_table.style = 'Table Grid'  # sempadan hitam
    info_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    info_table.autofit = False

    col_widths_info = [content_width * 0.5, content_width * 0.5]
    for row in info_table.rows:
        for idx, width in enumerate(col_widths_info):
            row.cells[idx].width = width

    for row in info_table.rows:
        for cell in row.cells:
            set_cell_background(cell, "C6E0B4")
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    cell_tarikh = info_table.cell(0, 0)
    p_tarikh = cell_tarikh.paragraphs[0]
    p_tarikh.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_tarikh.paragraph_format.space_before = Pt(6)
    p_tarikh.paragraph_format.space_after = Pt(2)
    run_tarikh = p_tarikh.add_run(f"Tarikh: {get_malay_date(today)}")
    apply_font(run_tarikh, 10, bold=True)

    cell_epi = info_table.cell(0, 1)
    p_epi = cell_epi.paragraphs[0]
    p_epi.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_epi.paragraph_format.space_before = Pt(6)
    p_epi.paragraph_format.space_after = Pt(2)
    run_epi = p_epi.add_run(f"Minggu Epidemiologi: {get_epi_week(today)}")
    apply_font(run_epi, 10, bold=True)

    cell_nota = info_table.cell(1, 0)
    cell_nota.merge(info_table.cell(1, 1))
    p_nota = cell_nota.paragraphs[0]
    p_nota.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_nota.paragraph_format.space_before = Pt(2)
    p_nota.paragraph_format.space_after = Pt(6)
    p_nota.paragraph_format.line_spacing = 1.15  

    ayat_baris1 = f"Data harian adalah berdasarkan input yang direkodkan pada {get_malay_date(yesterday)}, bermula jam 12.00am sehingga 11.59pm.\n"
    ayat_baris2 = f"Dimuat turun dan disemak pada {get_malay_date(today)}, jam 8.00 pagi"
    
    run_nota = p_nota.add_run(ayat_baris1 + ayat_baris2)
    apply_font(run_nota, 10, bold=True)

    # Jarak dirapatkan supaya Jadual 1.1 dan Nota muat dalam halaman 1
    doc.add_paragraph().paragraph_format.space_after = Pt(0)

    # --- 1.0 Ringkasan Laporan Input e-Notifikasi ---
    p1_head = doc.add_paragraph()
    p1_head.paragraph_format.space_after = Pt(0)
    apply_font(p1_head.add_run("1.0 Ringkasan Laporan Input e-Notifikasi"), 11, bold=True)
    
    total_notifications = int(col_sums['Grand Total'])
    h11 = doc.add_paragraph()
    h11.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY 
    h11_text = f"Jadual di bawah menunjukkan jumlah input e-Notifikasi di negeri Selangor yang direkodkan pada {get_malay_date(yesterday)}. Sejumlah {format_number_with_comma(total_notifications)} input notifikasi diterima pada tarikh tersebut dengan pecahan mengikut penyakit seperti dalam Jadual 1.1."
    apply_font(h11.add_run(h11_text), 11, bold=False)

    add_table_title(doc, "Jadual 1.1", "Jumlah Input e-Notifikasi", space_before=18)
    t1 = doc.add_table(rows=len(matrix_df) + 2, cols=len(TEMPLATE_PKDS) + 3)
    t1.style = 'Table Grid'
    t1.width = content_width 
    
    pkd_map = {'PKD GOMBAK': 'GBK', 'PKD HULU LANGAT': 'HL', 'PKD HULU SELANGOR': 'HS', 'PKD KLANG': 'KLG', 'PKD KUALA LANGAT': 'KL', 'PKD KUALA SELANGOR': 'KS', 'PKD PETALING': 'PTG', 'PKD SABAK BERNAM': 'SB', 'PKD SEPANG': 'SPG'}
    
    h_cells = t1.rows[0].cells
    for i in range(len(h_cells)):
        h_cells[i].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        h_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    apply_font(h_cells[0].paragraphs[0].add_run("Penyakit"), 10, bold=True)
    set_cell_background(h_cells[0], "BFDFFF")
    
    for i, pkd in enumerate(TEMPLATE_PKDS):
        cell = h_cells[i+1]
        apply_font(cell.paragraphs[0].add_run(pkd_map.get(pkd, pkd)), 10, bold=True)
        set_cell_background(cell, "BFDFFF")
    
    apply_font(h_cells[len(TEMPLATE_PKDS)+1].paragraphs[0].add_run("Jumlah"), 9, bold=True)
    set_cell_background(h_cells[len(TEMPLATE_PKDS)+1], "FFFF00")
    apply_font(h_cells[len(TEMPLATE_PKDS)+2].paragraphs[0].add_run("Purata Harian\n(2025)"), 9, bold=True)
    set_cell_background(h_cells[len(TEMPLATE_PKDS)+2], "FFC000")

    for r_idx, (penyakit, row_data) in enumerate(matrix_df.iterrows()):
        row = t1.rows[r_idx + 1].cells
        nama_formatted = format_penyakit_name(penyakit)
        apply_font(row[0].paragraphs[0].add_run(nama_formatted), 8, bold=True)
        set_cell_background(row[0], "D9E9FF")
        row[0].vertical_alignment = WD_ALIGN_VERTICAL.CENTER

        for c_idx, pkd in enumerate(TEMPLATE_PKDS):
            cell = row[c_idx+1]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            apply_font(p.add_run(format_number_with_comma(row_data[pkd])), 8, bold=True)
        
        gt_cell = row[len(TEMPLATE_PKDS)+1]
        gt_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        gt_cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        apply_font(gt_cell.paragraphs[0].add_run(format_number_with_comma(row_data['Grand Total'])), 8, bold=True)
        set_cell_background(gt_cell, "FFFFB3")
        
        avg_cell = row[len(TEMPLATE_PKDS)+2]
        avg_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        avg_cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        apply_font(avg_cell.paragraphs[0].add_run(format_number_with_comma(row_data.get('Average Harian', 0))), 8, bold=True)
        set_cell_background(avg_cell, "FFC000")

    f_cells = t1.rows[-1].cells
    apply_font(f_cells[0].paragraphs[0].add_run("Jumlah"), 8, bold=True)
    set_cell_background(f_cells[0], "FFFF00")
    f_cells[0].vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    for i, pkd in enumerate(TEMPLATE_PKDS):
        cell = f_cells[i+1]
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        apply_font(cell.paragraphs[0].add_run(format_number_with_comma(col_sums[pkd])), 8, bold=True)
        set_cell_background(cell, "FFFF00")

    f_cells[len(TEMPLATE_PKDS)+1].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    f_cells[len(TEMPLATE_PKDS)+1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    apply_font(f_cells[len(TEMPLATE_PKDS)+1].paragraphs[0].add_run(format_number_with_comma(col_sums['Grand Total'])), 8, bold=True)
    set_cell_background(f_cells[len(TEMPLATE_PKDS)+1], "FFFF00")

    avg_total_cell = f_cells[len(TEMPLATE_PKDS)+2]
    avg_total_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    avg_total_cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    apply_font(avg_total_cell.paragraphs[0].add_run(format_number_with_comma(matrix_df['Average Harian'].sum())), 8, bold=True)
    set_cell_background(avg_total_cell, "FFC000")

    # Lebar lajur tetap: lajur Penyakit lebih lebar supaya nama tidak berlipat
    set_col_widths(t1, [content_width * 0.21] + [content_width * 0.0615] * len(TEMPLATE_PKDS)
                   + [content_width * 0.09, content_width * 0.1465])

    add_pkd_note(doc)
    
    # --- 2.0 Ringkasan Laporan Wabak Bukan Vektor ---
    p2_head = doc.add_paragraph()
    p2_head.paragraph_format.page_break_before = True 
    p2_head.paragraph_format.space_before = Pt(12)
    apply_font(p2_head.add_run("2.0 Ringkasan Laporan Wabak Bukan Vektor"), 11, bold=True)
    
    harian_total = int(wabak_df['HARIAN'].sum()) if not wabak_df.empty else 0
    
    h21 = doc.add_paragraph()
    h21.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY 
    
    ayat_pembuka = bina_ayat_wabak_baharu(df_yesterday_list, harian_total, yesterday)
    if df_yesterday_list:
        ayat_jadual = " Jadual 2.1 menunjukkan jumlah wabak harian, aktif dan kumulatif berdasarkan pelaporan rasmi PKD kepada CPRC Kebangsaan, manakala Jadual 2.2 memperincikan wabak baharu yang direkodkan."
    else:
        ayat_jadual = " Jadual 2.1 menunjukkan jumlah wabak harian, aktif dan kumulatif berdasarkan pelaporan rasmi PKD kepada CPRC Kebangsaan."
    h21_text = ayat_pembuka + ayat_jadual

    apply_font(h21.add_run(h21_text), 11, bold=False)

    add_table_title(doc, "Jadual 2.1", "Senarai Notifikasi Wabak Bukan Vektor")
    t2 = doc.add_table(rows=len(wabak_df) + 2, cols=4)
    t2.style = 'Table Grid'
    t2.alignment = WD_TABLE_ALIGNMENT.CENTER
    t2.autofit = False  
    
    col_widths_t2 = [content_width * 0.48, content_width * 0.1733, content_width * 0.1733, content_width * 0.1733]

    for i, h in enumerate(["Penyakit", "Harian", "Aktif", "Kumulatif"]):
        cell = t2.cell(0, i)
        cell.width = col_widths_t2[i]
        apply_font(cell.paragraphs[0].add_run(h), 8, bold=True)
        set_cell_background(cell, "BFDFFF")
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

    for i, (penyakit, row_data) in enumerate(wabak_df.iterrows()):
        cells = t2.rows[i+1].cells
        for idx_w in range(4):
            cells[idx_w].width = col_widths_t2[idx_w]
            
        apply_font(cells[0].paragraphs[0].add_run(str(penyakit)), 8, bold=True)
        set_cell_background(cells[0], "D9E9FF")
        for idx, col_key in enumerate(['HARIAN', 'AKTIF', 'KUMULATIF'], start=1):
            run = cells[idx].paragraphs[0].add_run(format_number_with_comma(row_data[col_key]))
            apply_font(run, 8, bold=True)
            cells[idx].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

    f2_cells = t2.rows[-1].cells
    footer_vals = [
        "Jumlah",
        format_number_with_comma(wabak_df['HARIAN'].sum()) if not wabak_df.empty else "0",
        format_number_with_comma(wabak_df['AKTIF'].sum()) if not wabak_df.empty else "0",
        format_number_with_comma(wabak_df['KUMULATIF'].sum()) if not wabak_df.empty else "0"
    ]
    for i, txt in enumerate(footer_vals):
        f2_cells[i].width = col_widths_t2[i]
        apply_font(f2_cells[i].paragraphs[0].add_run(txt), 8, bold=True)
        set_cell_background(f2_cells[i], "FFFF00")
        f2_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

    set_col_widths(t2, col_widths_t2)

    if df_yesterday_list:
        doc.add_paragraph()
        tarikh_semalam_str = get_malay_date(yesterday)
        add_table_title(doc, "Jadual 2.2", f"Senarai Wabak Bukan Vektor Yang Dilaporkan pada {tarikh_semalam_str}")
        
        t21 = doc.add_table(rows=1, cols=5)
        t21.style = 'Table Grid'
        t21.width = content_width 
        t21.allow_autofit = False
        set_repeat_table_header(t21.rows[0])

        widths_21 = [content_width * 0.05, content_width * 0.2, content_width * 0.2, content_width * 0.4, content_width * 0.15]
        h21_headers = ["Bil", "Wabak", "Daerah", "Tempat Berlaku", "Kadar Serangan"]
        for i, txt in enumerate(h21_headers):
            cell = t21.cell(0, i)
            cell.width = widths_21[i]
            set_cell_background(cell, "BFDFFF")
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            apply_font(p.add_run(txt), 10, bold=True)

        for idx, item in enumerate(df_yesterday_list, start=1):
            row = t21.add_row().cells
            for i in range(5): 
                row[i].width = widths_21[i]
                row[i].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            
            row[0].text = f"{idx}."
            
            p_wabak = row[1].paragraphs[0]
            p_wabak.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run_name = p_wabak.add_run(str(item[0]))
            apply_font(run_name, 8, bold=False)
            p_wabak.add_run("\n")
            kategori_display = "(Household)" if str(item[3]).strip() == "Rumah Persendirian" else "(Institusi)"
            run_cat = p_wabak.add_run(kategori_display)
            apply_font(run_cat, 8, bold=False)

            row[2].text = str(item[1]).title() 
            row[3].text = capitalize_each_word(item[2])

            n_kes = safe_float(item[4])
            n_dedah = safe_float(item[5])
            
            if n_dedah > 0:
                calc_pct = (n_kes / n_dedah) * 100
                pct_str = f"{int(calc_pct)}%" if calc_pct % 1 == 0 else f"{calc_pct:.2f}%"
            else:
                pct_str = "0%"

            p_ar = row[4].paragraphs[0]
            p_ar.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run_ar_main = p_ar.add_run(f"{format_number_with_comma(n_kes)}/{format_number_with_comma(n_dedah)}")
            apply_font(run_ar_main, 8, bold=False)
            p_ar.add_run("\n")
            run_ar_pct = p_ar.add_run(f"({pct_str})")
            apply_font(run_ar_pct, 8, bold=False)

            for c in range(5):
                p = row[c].paragraphs[0]
                p.paragraph_format.space_before = Pt(6)
                p.paragraph_format.space_after = Pt(6)
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c == 3 else WD_ALIGN_PARAGRAPH.CENTER
                if p.runs: apply_font(p.runs[0], 8, bold=False)

    doc.add_paragraph()
    doc.add_paragraph()

    # --- 3.0 Ringkasan Laporan Wabak Vektor ---
    p3_head = doc.add_paragraph()
    apply_font(p3_head.add_run("3.0 Ringkasan Laporan Wabak Vektor"), 11, bold=True)
    
    ayat_vektor = bina_ayat_wabak_vektor(vector_df, yesterday)
    for teks_v in (
        f"Jadual di bawah menunjukkan jumlah wabak vektor harian dan kumulatif di negeri Selangor. {ayat_vektor}",
        "Rajah 3.1 pula menunjukkan tren kes mingguan Denggi yang didaftarkan dari tahun 2025 hingga kini.",
    ):
        h31 = doc.add_paragraph()
        h31.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        apply_font(h31.add_run(teks_v), 11, bold=False)

    add_table_title(doc, "Jadual 3.1", "Senarai Notifikasi Wabak Vektor")
    penyakit_vektor = PENYAKIT_VEKTOR[:(vector_df.shape[1] - 1) // 2]
    n_col_v = 1 + 2 * len(penyakit_vektor)
    t3 = doc.add_table(rows=len(vector_df) + 2, cols=n_col_v)
    t3.style = 'Table Grid'
    t3.width = content_width 
    t3.allow_autofit = False  

    # Daerah 20%; selebihnya dibahagi sama antara penyakit (Kumulatif lebih lebar daripada Harian)
    lebar_penyakit = 0.80 / len(penyakit_vektor)
    col_widths_v = [content_width * 0.20] + [content_width * lebar_penyakit * x for _ in penyakit_vektor for x in (0.43, 0.57)]
    set_col_widths(t3, col_widths_v)  # sebelum sel digabung

    h3_r1 = t3.rows[0].cells
    h3_r1[0].merge(t3.rows[1].cells[0]).text = "Daerah"
    for k, nama_v in enumerate(penyakit_vektor):
        h3_r1[1 + 2 * k].merge(h3_r1[2 + 2 * k]).text = nama_v

    for i in [0] + list(range(1, n_col_v, 2)):
        cell = h3_r1[i]
        set_cell_background(cell, "BFDFFF")
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        if i == 0: cell.width = col_widths_v[0]
        else: cell.width = int(col_widths_v[i] + col_widths_v[i+1])
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if p.runs: apply_font(p.runs[0], 10, bold=True)
        else: apply_font(p.add_run(cell.text), 10, bold=True)

    h3_r2 = t3.rows[1].cells
    for i in range(1, n_col_v):
        h3_r2[i].text = "Harian" if i % 2 != 0 else "Kumulatif"
        h3_r2[i].width = int(col_widths_v[i])
        set_cell_background(h3_r2[i], "BFDFFF")
        h3_r2[i].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = h3_r2[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        apply_font(p.runs[0], 9, bold=True)

    for i in range(len(vector_df)):
        row_cells = t3.rows[i+2].cells
        is_jumlah_row = str(vector_df.iloc[i, 0]).strip().upper() == "JUMLAH"
        
        for j in range(n_col_v):
            val = vector_df.iloc[i, j]
            row_cells[j].width = int(col_widths_v[j])
            if pd.isna(val) or str(val).lower() == "nan": display_val = "-"
            elif j == 0: 
                display_val = "Jumlah" if is_jumlah_row else str(val).title()
            else:
                display_val = format_number_with_comma(val)
            
            p = row_cells[j].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            run = p.add_run(display_val)
            
            if is_jumlah_row: 
                set_cell_background(row_cells[j], "FFFF00") 
            elif j == 0: 
                set_cell_background(row_cells[j], "FCE4D6") 
                
            apply_font(run, 9, bold=True)
            row_cells[j].vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    doc.add_paragraph()

    # --- TAMBAH RAJAH 3.1 (Tren Denggi) ---
    try:
        CHART_IMAGE_URL = "https://docs.google.com/spreadsheets/d/e/2PACX-1vTDprYai1uaP1L-JP6kuHRZX18AmDHX0ROEzRE37DaCHMo0cNWUvRa8R-65RZAK7XFWI6pb_-X-jF24/pubchart?oid=1681812411&format=image"
        
        response = requests.get(CHART_IMAGE_URL)
        if response.status_code == 200:
            doc.add_paragraph()
            
            border_table = doc.add_table(rows=1, cols=1)
            border_table.style = 'Table Grid'
            border_table.alignment = WD_TABLE_ALIGNMENT.CENTER
            border_table.autofit = False
            
            cell_graf = border_table.cell(0, 0)
            cell_graf.width = Inches(6.2)
            cell_graf.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            
            img_stream = io.BytesIO(response.content)
            p_img = cell_graf.paragraphs[0]
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(6)
            p_img.paragraph_format.space_after = Pt(6)
            run_img = p_img.add_run()
            run_img.add_picture(img_stream, width=Inches(6.0))
            
            p_rajah_head = doc.add_paragraph()
            p_rajah_head.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_rajah_head.paragraph_format.space_before = Pt(8)
            p_rajah_head.paragraph_format.space_after = Pt(12)
            
            run_rajah_label = p_rajah_head.add_run("Rajah 3.1 : ")
            apply_font(run_rajah_label, 11, bold=True)
            run_rajah_title = p_rajah_head.add_run("Tren Kes Mingguan Denggi Didaftar Bagi Tahun 2025 - 2026 Negeri Selangor")
            apply_font(run_rajah_title, 11, bold=False)
            
        else:
            print("Gagal memuat turun imej graf.")
    except Exception as e:
        print(f"Ralat semasa memproses Rajah 3.1: {e}")

    # --- 4.0 Ringkasan Laporan Kejadian Bencana, Kecemasan dan Krisis (BKK) ---
    doc.add_page_break()
    p4_head = doc.add_paragraph()
    apply_font(p4_head.add_run("4.0 Ringkasan Laporan Kejadian Bencana, Kecemasan dan Krisis (BKK)"), 11, bold=True)

    h41 = doc.add_paragraph()
    h41.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY 

    penutup_text = ""

    if is_bkk_empty:
        h41_text = f"Tiada kejadian BKK baharu dilaporkan pada {get_malay_date(yesterday)}.{penutup_text}"
    else:
        count = len(bkk_details)
        count_str = format_bkk_number(count, is_person=False)
        
        h41_text = f"Terdapat {count_str} kejadian BKK yang dilaporkan pada {get_malay_date(yesterday)} iaitu kejadian"
        
        ordinal_words = {1: " pertama ialah ", 2: " Kedua ialah insiden ", 3: " Ketiga ialah insiden ", 4: " Keempat ialah insiden ", 5: " Kelima ialah insiden "}
        
        narrative_parts = []
        for idx, item in enumerate(bkk_details, start=1):
            prefix = ordinal_words.get(idx, f" Insiden ke-{idx} ialah ") if count > 1 else ""
            
            kej_str = str(item['kejadian']).lower()
            # Buang 'Selangor' (dan tanda baca) di hujung alamat supaya tidak berulang dengan daerah
            alamat_str = re.sub(r'[\s,.]*\bselangor\b[\s,.]*$', '', str(item['alamat']).strip(), flags=re.IGNORECASE).strip(' ,.')
            daerah_str = str(item['daerah']).title()
            
            def clean_to_int(v):
                if pd.isna(v) or str(v).strip() in ["", "-", "nan", "0"]:
                    return 0
                try:
                    return int(float(str(v).strip()))
                except:
                    return 0

            kes_val = clean_to_int(item.get('bil_kes', 0))
            kem_val = clean_to_int(item.get('bil_kematian', 0))
            
            kes_str_formatted = format_bkk_number(kes_val, is_person=True)
            kem_str_formatted = format_bkk_number(kem_val, is_person=True)
            
            if kes_val > 0:
                if kes_val == 1:
                    mangsa_prefix = " Seorang mangsa terlibat"
                else:
                    mangsa_prefix = f" Sejumlah {kes_str_formatted} orang mangsa terlibat"

                if kem_val > 0:
                    if kem_val == 1:
                        status_str = f"{mangsa_prefix} dalam kejadian tersebut dengan satu (1) kematian dilaporkan."
                    else:
                        status_str = f"{mangsa_prefix} dalam kejadian tersebut dengan {kem_str_formatted} kematian dilaporkan."
                else:
                    status_str = f"{mangsa_prefix} dalam kejadian tersebut."
            else:
                if kem_val > 0:
                    if kem_val == 1:
                        status_str = f" satu (1) kematian dilaporkan dalam kejadian tersebut."
                    else:
                        status_str = f" {kem_str_formatted} kematian dilaporkan dalam kejadian tersebut."
                else:
                    status_str = ""
            
            if count == 1:
                full_event_sentence = f" {kej_str} berlaku di {alamat_str}, {daerah_str}.{status_str}"
            else:
                full_event_sentence = f"{prefix}{kej_str} di {alamat_str}, {daerah_str}.{status_str}"
                
            narrative_parts.append(full_event_sentence)
            
        h41_text += "".join(narrative_parts) + penutup_text

    apply_font(h41.add_run(h41_text), 11, bold=False)

    # --- PERENGGAN 2 & 3: PPS BANJIR (sentiasa dimasukkan; jika tiada PPS -> 'tiada PPS yang aktif') ---
    h41.paragraph_format.space_after = Pt(6)
    p2_text, p3_text = bina_perenggan_pps(pps_info, penyakit_pps, today, wabak_pps)
    for teks in (p2_text, p3_text):
        if not teks:
            continue
        p_pps = doc.add_paragraph()
        p_pps.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_pps.paragraph_format.space_before = Pt(0)
        p_pps.paragraph_format.space_after = Pt(6)
        apply_font(p_pps.add_run(teks), 11, bold=False)

    add_table_title(doc, "Jadual 4.1", "Jumlah Kejadian Bencana, Kecemasan dan Krisis (BKK) di Selangor Pada Tahun 2026 Mengikut Daerah")
    t4 = doc.add_table(rows=len(bkk_table_df) + 1, cols=len(bkk_table_df.columns))
    t4.style = 'Table Grid'
    t4.width = content_width 
    
    # Indeks lajur Jumlah (diwarnakan kuning); jika tiada nama 'Jumlah', guna lajur terakhir
    idx_jumlah = next((i for i, c in enumerate(bkk_table_df.columns) if str(c).strip().lower() == "jumlah"),
                      len(bkk_table_df.columns) - 1)
    for i, col in enumerate(bkk_table_df.columns):
        cell = t4.rows[0].cells[i]
        if i != idx_jumlah: 
            set_cell_background(cell, "BFDFFF")
        else: 
            set_cell_background(cell, "FFFF00") 
            
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        header_text = str(col).strip()
        if header_text.upper() == "INSIDEN/BENCANA": header_text = "Insiden/Bencana"
        apply_font(p.add_run(header_text.replace(" ", "\n")), 8, bold=True)
    
    for r_idx, row_data in enumerate(bkk_table_df.values):
        cells = t4.rows[r_idx+1].cells
        is_last_row = (r_idx == len(bkk_table_df)-1)
        for c_idx, val in enumerate(row_data):
            cells[c_idx].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cells[c_idx].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.CENTER
            
            if c_idx == 0:
                run = p.add_run(clean_val(val))
            else:
                run = p.add_run(format_number_with_comma(clean_val(val)))
                
            apply_font(run, 8, bold=is_last_row or c_idx == 0)
            if is_last_row: 
                set_cell_background(cells[c_idx], "FFFF00")
            elif c_idx == 0: 
                set_cell_background(cells[c_idx], "D9E9FF")
            elif c_idx == idx_jumlah: 
                set_cell_background(cells[c_idx], "FFFF00") 

    # Lebar lajur tetap: lajur Insiden/Bencana lebih lebar supaya nama tidak berlipat
    n_col = len(bkk_table_df.columns)
    if n_col >= 3:
        # [Insiden/Bencana] [daerah ...] [Jumlah]
        w_first = 0.24
        lebar = []
        for i_c in range(n_col):
            if i_c == 0:
                lebar.append(content_width * w_first)
            elif i_c == idx_jumlah:
                lebar.append(content_width * 0.09)
            else:
                lebar.append(content_width * (1 - w_first - 0.09) / (n_col - 2))
        set_col_widths(t4, lebar)

    # Nota PK PK / PK KLIA dibuang (lajur tersebut tiada lagi dalam Jadual 4.1); kekalkan jarak sebelum 5.0
    p_jarak = doc.add_paragraph()
    p_jarak.paragraph_format.space_after = Pt(30)

    # --- 5.0 Pemantauan Rumor Survelan ---
    p5_head = doc.add_paragraph()
    p5_head.paragraph_format.space_before = Pt(12)
    apply_font(p5_head.add_run("5.0 Pemantauan Rumor Survelan"), 11, bold=True)
    
    p5_space = doc.add_paragraph()
    apply_font(p5_space.add_run(""), 11)

    # --- 6.0 Rumusan oleh Ketua Petugas CPRC Selangor ---
    doc.add_page_break()
    p7_head = doc.add_paragraph()
    p7_head.paragraph_format.space_before = Pt(12)
    apply_font(p7_head.add_run("6.0 Rumusan oleh Ketua Petugas CPRC Selangor"), 11, bold=True)
    
    p7_space = doc.add_paragraph()
    apply_font(p7_space.add_run(""), 11)

    # --- JADUAL TANDATANGAN ---
    doc.add_paragraph() 
    
    def add_sig_block(doc, title):
        p_main = doc.add_paragraph()
        p_main.paragraph_format.space_before = Pt(12)  
        p_main.paragraph_format.space_after = Pt(2)
        p_main.paragraph_format.line_spacing = 1.0
        p_main.paragraph_format.tab_stops.add_tab_stop(Inches(2.0))
        apply_font(p_main.add_run(f"{title}\t:"), 11, bold=False)
        
        p_jawatan = doc.add_paragraph()
        p_jawatan.paragraph_format.space_before = Pt(2)
        p_jawatan.paragraph_format.space_after = Pt(2)
        p_jawatan.paragraph_format.line_spacing = 1.0
        p_jawatan.paragraph_format.tab_stops.add_tab_stop(Inches(2.0))
        apply_font(p_jawatan.add_run("Jawatan\t:"), 11, bold=False)
        
        p_tarikh = doc.add_paragraph()
        p_tarikh.paragraph_format.space_before = Pt(2)
        p_tarikh.paragraph_format.space_after = Pt(2)
        p_tarikh.paragraph_format.line_spacing = 1.0
        p_tarikh.paragraph_format.tab_stops.add_tab_stop(Inches(2.0))
        apply_font(p_tarikh.add_run("Tarikh\t:"), 11, bold=False)

    add_sig_block(doc, "Disediakan oleh")
    add_sig_block(doc, "Disemak oleh")
    add_sig_block(doc, "Disahkan oleh")

    target = io.BytesIO()
    doc.save(target)
    target.seek(0)
    return target


# --- STREAMLIT UI ---
st.set_page_config(
    page_title="LAPORAN CPRC SELANGOR", 
    page_icon="Logo Jab Kesihatan Negeri Selangor.png", 
    layout="centered"
)

st.markdown("""
    <style>
    /* Paksa Latar Belakang Dark Mode */
    .stAppViewContainer, .stApp {
        background-color: #0E1117 !important;
        color: #FAFAFA !important;
    }
    
    /* Sembunyikan Header & Footer Streamlit */
    #MainMenu, header, .stAppHeader, [data-testid="stHeader"],
    footer, .stAppFooter, [data-testid="stFooter"], .stAppDeployDropdown {
        visibility: hidden !important;
        display: none !important;
    }
    
    /* TETAPAN KHUSUS TEXTAREA & INPUT BOX (DARK GREY BACKGROUND + WHITE TEXT) */
    .stTextArea textarea,
    div[data-baseweb="textarea"],
    div[data-baseweb="textarea"] > div,
    div[data-baseweb="base-input"],
    div[data-baseweb="input"] {
        background-color: #1E293B !important;
        color: #FFFFFF !important;
        border-color: #4B5563 !important;
    }

    .stTextArea textarea::placeholder,
    div[data-baseweb="textarea"] textarea::placeholder {
        color: #9CA3AF !important;
        opacity: 1 !important;
    }

    /* TETAPAN KHUSUS KOTAK UPLOAD FILE */
    div[data-testid="stFileUploader"] > section {
        background-color: #1E293B !important;
        border: 1px dashed #64748B !important;
    }
    div[data-testid="stFileUploader"] span, 
    div[data-testid="stFileUploader"] small,
    div[data-testid="stFileUploader"] p {
        color: #E2E8F0 !important;
    }

    /* TETAPAN KHUSUS KOTAK MAKLUMAT (st.info, st.success, st.error, st.warning) */
    div[data-testid="stAlert"],
    div[data-testid="stAlertContainer"],
    div[data-testid="stNotification"],
    div[data-baseweb="notification"],
    .stAlert {
        background-color: #1E293B !important;
        background: #1E293B !important;
        border: 1px solid #334155 !important;
        border-radius: 8px !important;
    }
    /* Semua elemen dalam kotak: paksa teks cerah & latar lutsinar
       (versi Streamlit baharu letak warna latar pada elemen dalaman) */
    div[data-testid="stAlert"] *,
    div[data-testid="stAlertContainer"] *,
    div[data-testid="stNotification"] *,
    div[data-baseweb="notification"] *,
    .stAlert * {
        color: #F8FAFC !important;
        background-color: transparent !important;
    }
    /* Garis warna di kiri mengikut jenis kotak */
    div[data-testid="stAlert"]:has([data-testid="stAlertContentInfo"]) { border-left: 5px solid #38BDF8 !important; }
    div[data-testid="stAlert"]:has([data-testid="stAlertContentSuccess"]) { border-left: 5px solid #4ADE80 !important; }
    div[data-testid="stAlert"]:has([data-testid="stAlertContentWarning"]) { border-left: 5px solid #FBBF24 !important; }
    div[data-testid="stAlert"]:has([data-testid="stAlertContentError"]) { border-left: 5px solid #F87171 !important; }

    /* Caption / teks kecil supaya jelas di latar gelap */
    div[data-testid="stCaptionContainer"], .stCaption, small {
        color: #CBD5E1 !important;
    }

    /* TETAPAN BUTANG (JANA & DOWNLOAD) */
    div.stButton > button, 
    div.stDownloadButton > button,
    button[kind="primary"],
    button[kind="secondary"] {
        background-color: #374151 !important;
        color: #FFFFFF !important;
        border: 1px solid #4B5563 !important;
        font-weight: bold !important;
    }

    div.stButton > button:hover, 
    div.stDownloadButton > button:hover {
        background-color: #4B5563 !important;
        color: #FFFFFF !important;
        border-color: #9CA3AF !important;
    }
    </style>
""", unsafe_allow_html=True)

st.title("📋 Jana Laporan Harian CPRC Selangor")

now_msia = get_msia_time()
today = now_msia.date()
yesterday = today - timedelta(days=1)
tarikh_guideline = get_malay_date(yesterday)

st.subheader("📁 Muat Naik Excel Notifikasi Harian")
st.info(f"**Guideline:** Sila muat turun fail notifikasi pada **{tarikh_guideline}** dari sistem eNotifikasi dan muat naik di sini.")
f1 = st.file_uploader("Pilih fail Notifikasi Harian", type=["xlsx", "xls"], label_visibility="collapsed")

# --- KOTAK DATA PPS BANJIR ---
st.subheader("🌊 Data PPS Banjir (pilihan)")
st.caption("Tampal data PPS dari sistem. Hanya 9 daerah Selangor akan dikira. Kosongkan jika tiada PPS aktif (laporan akan menyatakan tiada PPS aktif).")
pps_text = st.text_area(
    "Data PPS", height=180, label_visibility="collapsed",
    placeholder="Nama\tDaerah\tMukim\tBuka\tKapasiti\tMangsa\tKeluarga ..."
)

if pps_text.strip():
    _pps_preview = parse_pps_data(pps_text)
    if _pps_preview:
        st.success(
            f"Dikesan: {_pps_preview['jumlah_pps']} PPS di {join_malay(_pps_preview['daerah'])} | "
            f"{_pps_preview['mangsa']:,} mangsa | {_pps_preview['keluarga']:,} keluarga"
        )
    else:
        st.warning("Tiada PPS di Selangor dikesan. Laporan akan menyatakan tiada PPS banjir yang aktif.")

st.markdown("---")

if 'report_generated' not in st.session_state:
    st.session_state.report_generated = False

if f1:
    if st.session_state.get('last_file') != f1.name:
        st.session_state.report_generated = False
        st.session_state.last_file = f1.name

    if st.button("🚀 Jana Laporan Lengkap"):
        with st.spinner("Sedang memproses data dan memuat turun jadual/graf secara live..."):
            try:
                # --- 1. PEMPROSESAN EXCEL NOTIFIKASI ---
                engine_type = "xlrd" if f1.name.endswith(".xls") else "openpyxl"
                # Baca tab "Sheet1"; jika tiada, guna tab pertama dan beri amaran
                xls = pd.ExcelFile(f1, engine=engine_type)
                nama_tab_enotis = next((t for t in xls.sheet_names if t.strip().lower() == "sheet1"), None)
                if nama_tab_enotis is None:
                    nama_tab_enotis = xls.sheet_names[0]
                    st.warning(f"Tab 'Sheet1' tiada dalam fail. Data dibaca dari tab '{nama_tab_enotis}'.")
                df1 = pd.read_excel(xls, sheet_name=nama_tab_enotis)
                df1 = df1[df1['Notifikasi Status'] != 'Abai Notifikasi']
                df1 = df1[df1['Pejabat Kesihatan'].isin(TEMPLATE_PKDS)]
                matrix = pd.crosstab(df1['Diagnosis'], df1['Pejabat Kesihatan']).reindex(columns=TEMPLATE_PKDS, fill_value=0)
                matrix['Grand Total'] = matrix.sum(axis=1)
                matrix['Average Harian'] = [AVG_HARIAN_FIGURES.get(format_penyakit_name(idx), 0) for idx in matrix.index]
                matrix = matrix.sort_values(by='Grand Total', ascending=False)
                col_totals = matrix[TEMPLATE_PKDS + ['Grand Total']].sum(axis=0)

                # --- 2. PROSES PEMBACAAN LIVE GOOGLE SHEET WABAK (HARI INI) ---
                df2 = read_gsheet_csv(SHEET_ID_WABAK, sheet_name="lock")
                df_raw, raw_source_info = baca_tab_sebagai_teks(SHEET_ID_WABAK, "raw", GID_RAW_MANUAL)
                
                df2.columns = df2.columns.str.strip()
                df_raw.columns = df_raw.columns.str.strip()
                
                # SETUP BACAAN UNTUK SHEET LOCK
                col_A = df2.columns[0]
                col_alamat = find_col(df2, ['Tempat Berlaku', 'Alamat', 'Lokaliti'])
                col_kategori = find_col(df2, ['Kategori Tempat'])

                df2[col_A] = df2[col_A].astype(str).str.replace(r'\s+', ' ', regex=True).str.strip()
                try:
                    df2['Timestamp_Date'] = pd.to_datetime(df2[col_A], dayfirst=True, format='mixed', errors='coerce').dt.date
                except:
                    df2['Timestamp_Date'] = pd.to_datetime(df2[col_A], dayfirst=True, errors='coerce').dt.date

                # SETUP BACAAN UNTUK SHEET RAW (UNTUK DATA AKTIF SAHAJA)
                # PENTING: lajur CS & AN dibaca ikut kedudukan tetap (iloc) SEBELUM
                # sebarang lajur baharu ditambah, supaya indeks asal tidak berubah.
                if df_raw.shape[1] > IDX_CS:
                    raw_cs_series = df_raw.iloc[:, IDX_CS].copy()
                else:
                    raw_cs_series = pd.Series([None] * len(df_raw), index=df_raw.index)

                if df_raw.shape[1] > IDX_AN:
                    raw_an_series = df_raw.iloc[:, IDX_AN].copy()
                else:
                    raw_an_series = pd.Series([None] * len(df_raw), index=df_raw.index)
                raw_isytihar_series = df_raw.iloc[:, IDX_ISYTIHAR].copy() if df_raw.shape[1] > IDX_ISYTIHAR else pd.Series([None] * len(df_raw), index=df_raw.index)
                raw_inkubasi_series = df_raw.iloc[:, IDX_INKUBASI].copy() if df_raw.shape[1] > IDX_INKUBASI else pd.Series([None] * len(df_raw), index=df_raw.index)

                col_A_raw = df_raw.columns[0]
                df_raw[col_A_raw] = df_raw[col_A_raw].astype(str).str.replace(r'\s+', ' ', regex=True).str.strip()
                try:
                    df_raw['Timestamp_Date'] = pd.to_datetime(df_raw[col_A_raw], dayfirst=True, format='mixed', errors='coerce').dt.date
                except:
                    df_raw['Timestamp_Date'] = pd.to_datetime(df_raw[col_A_raw], dayfirst=True, errors='coerce').dt.date

                # CS = Tarikh Sebenar Tamat Wabak ; AN = Tarikh Wabak Dijangka Tamat
                df_raw['Tarikh Sebenar Tamat Wabak'] = parse_date_col(raw_cs_series)
                df_raw['Tarikh Wabak Dijangka Tamat'] = parse_date_col(raw_an_series)

                # HELPER COLUMN: tarikh tamat yang digunakan untuk tentukan wabak aktif
                #  - CS kosong  -> ambil AN
                #  - CS ada     -> ambil CS
                df_raw['_Tarikh Isytihar'] = parse_date_col(raw_isytihar_series)
                df_raw['_Tempoh Inkubasi'] = raw_inkubasi_series.astype(str)
                _pny_col = 'PENYAKIT' if 'PENYAKIT' in df_raw.columns else find_col(df_raw, ['PENYAKIT'])

                def tentukan_tarikh_tamat(row):
                    cs = row['Tarikh Sebenar Tamat Wabak']
                    an = row['Tarikh Wabak Dijangka Tamat']
                    if pd.notna(cs):
                        return cs
                    # Semakan khas (setakat ini Diphtheria sahaja):
                    # jika Tarikh Sebenar Tamat kosong dan Tarikh Dijangka Tamat kosong / terlalu awal,
                    # guna Tarikh Isytihar + 2 x tempoh inkubasi.
                    nama = format_penyakit_name(row[_pny_col]).lower() if _pny_col else ""
                    if nama in PENYAKIT_SEMAK_TARIKH_TAMAT:
                        m = re.search(r'(\d+)\s*hari', str(row['_Tempoh Inkubasi']), re.IGNORECASE)
                        inkubasi = int(m.group(1)) if m else PENYAKIT_SEMAK_TARIKH_TAMAT[nama]
                        isytihar = row['_Tarikh Isytihar']
                        if pd.notna(isytihar):
                            tamat_kiraan = isytihar + timedelta(days=2 * inkubasi)
                            if pd.isna(an) or an < tamat_kiraan:
                                return tamat_kiraan
                    return an

                df_raw['Tarikh Tamat Efektif'] = df_raw.apply(tentukan_tarikh_tamat, axis=1)

                # Tarikh wabak MULA dimasukkan (dari tab 'lock', ikut baris yang sama dengan tab 'raw').
                # Lajur A tab 'raw' ialah timestamp KEMASKINI TERAKHIR, jadi tidak sesuai untuk tentukan bila wabak dilaporkan.
                def _kunci(df_, i):
                    try:
                        return (str(df_.at[i, 'PENYAKIT']).strip().lower(), str(df_.at[i, 'DAERAH (HURUF BESAR)']).strip().lower())
                    except Exception:
                        return None
                tarikh_masuk_lock = {}
                for _i in df2.index:
                    _t = df2.at[_i, 'Timestamp_Date']
                    if pd.notna(_t):
                        tarikh_masuk_lock[_i] = (_kunci(df2, _i), _t)

                df2 = df2.dropna(subset=['Timestamp_Date'])
                # Sheet 'raw': JANGAN gugurkan baris yang tarikh notifikasinya gagal diparse,
                # kerana status aktif hanya bergantung pada lajur CS / AN.
                # Buang hanya baris yang benar-benar kosong (tiada penyakit & tiada tarikh).
                df_raw_total_rows = len(df_raw)

                df_yesterday = df2[df2['Timestamp_Date'] == yesterday].copy()
                
                col_kes = find_col(df_yesterday, ['Bilangan Kes', 'Jumlah Kes'])
                col_dedah = find_col(df_yesterday, ['Bilangan Terdedah', 'Jumlah Terdedah'])
                
                if col_kes and col_dedah:
                    df_yesterday_list = df_yesterday[['PENYAKIT', 'DAERAH (HURUF BESAR)', col_alamat, col_kategori, col_kes, col_dedah]].values.tolist()
                    for _item in df_yesterday_list:
                        if re.search(r'DI(F|PH|P)T?H?ERIA', str(_item[0]).upper()):
                            _item[0] = "Diphtheria"
                else:
                    df_yesterday_list = []

                df2_filt = df2[df2['Timestamp_Date'] <= yesterday].copy()
                # Kiraan AKTIF TIDAK dikaitkan dengan timestamp:
                # semua baris sheet 'raw' diambil kira, status aktif hanya bergantung pada lajur CS dan AN.
                pny_col_raw = 'PENYAKIT' if 'PENYAKIT' in df_raw.columns else find_col(df_raw, ['PENYAKIT'])
                ada_penyakit = df_raw[pny_col_raw].notna() if pny_col_raw else pd.Series(False, index=df_raw.index)
                ada_tarikh_tamat = df_raw['Tarikh Tamat Efektif'].notna()
                df_raw_filt = df_raw[ada_penyakit | ada_tarikh_tamat].copy()
                if pny_col_raw and pny_col_raw != 'PENYAKIT':
                    df_raw_filt['PENYAKIT'] = df_raw_filt[pny_col_raw]
                if 'PENYAKIT' in df_raw_filt.columns:
                    df_raw_filt['PENYAKIT'] = df_raw_filt['PENYAKIT'].fillna("(Tiada Nama Penyakit)")
                
                def group_inf(n):
                    if any(x in str(n).upper() for x in ["INFLUENZA", "ILI"]):
                        return "ILI/ Influenza"
                    # Seragamkan ejaan Diphtheria (sheet guna 'Difteria')
                    if re.search(r'DI(F|PH|P)T?H?ERIA', str(n).upper()):
                        return "Diphtheria"
                    return n
                
                df2_filt['PENYAKIT'] = df2_filt['PENYAKIT'].apply(group_inf)
                
                if 'PENYAKIT' in df_raw_filt.columns:
                    df_raw_filt['PENYAKIT'] = df_raw_filt['PENYAKIT'].apply(group_inf)
                else:
                    col_penyakit_raw = find_col(df_raw_filt, ['PENYAKIT'])
                    if col_penyakit_raw:
                        df_raw_filt['PENYAKIT'] = df_raw_filt[col_penyakit_raw].apply(group_inf)

                wb_sum = []
                
                # Menggabungkan nama penyakit dari kedua-dua fail
                all_diseases = set(df2_filt['PENYAKIT'].dropna().unique())
                if 'PENYAKIT' in df_raw_filt.columns:
                    all_diseases = all_diseases.union(set(df_raw_filt['PENYAKIT'].dropna().unique()))
                    
                # LOGIK WABAK AKTIF:
                #  - Jika lajur CS (tarikh sebenar tamat) ada nilai -> guna CS
                #  - Jika lajur CS kosong -> guna lajur AN (tarikh jangka tamat)
                #  - Aktif jika tarikh tamat belum lepas (>= hari ini)
                #  - Jika CS dan AN kedua-duanya kosong -> tidak dapat ditentukan, tidak dikira aktif
                # Aktif jika 'Tarikh Tamat Efektif' ada dan belum lepas (>= hari ini).
                # Jika kosong (CS dan AN kedua-duanya kosong) -> tidak dikira aktif.
                df_raw_filt['AKTIF_FLAG'] = df_raw_filt['Tarikh Tamat Efektif'].apply(
                    lambda t: bool(pd.notna(t) and t >= today)
                )
                # Wabak yang dilaporkan pada hari ini (selepas 11.59pm semalam) belum masuk tempoh laporan:
                # tidak dikira aktif. Baris yang timestamp-nya gagal diparse tetap dikira.
                def _tarikh_masuk(i):
                    # Guna tarikh dari tab 'lock' jika baris sama (penyakit & daerah sepadan); jika tidak, guna timestamp 'raw'
                    if i in tarikh_masuk_lock and tarikh_masuk_lock[i][0] == _kunci(df_raw, i):  # nama asal (sebelum diseragamkan)
                        return tarikh_masuk_lock[i][1]
                    return df_raw_filt.at[i, 'Timestamp_Date']
                dilapor_selepas = pd.Series(
                    [bool(pd.notna(t) and t > yesterday) for t in (_tarikh_masuk(i) for i in df_raw_filt.index)],
                    index=df_raw_filt.index)
                df_raw_filt.loc[dilapor_selepas, 'AKTIF_FLAG'] = False

                for d in all_diseases:
                    if pd.isna(d) or str(d).strip() == "": continue
                    
                    # 1. Kiraan HARIAN & KUMULATIF dari sheet 'lock'
                    disease_df_lock = df2_filt[df2_filt['PENYAKIT'] == d]
                    h = len(disease_df_lock[disease_df_lock['Timestamp_Date'] == yesterday])
                    k = len(disease_df_lock)
                    
                    # 2. Kiraan AKTIF dari sheet 'raw'
                    if 'PENYAKIT' in df_raw_filt.columns:
                        disease_df_raw = df_raw_filt[df_raw_filt['PENYAKIT'] == d]
                    else:
                        disease_df_raw = pd.DataFrame()
                        
                    if not disease_df_raw.empty:
                        active_count = int(disease_df_raw['AKTIF_FLAG'].sum())
                    else:
                        active_count = 0
                        
                    if h > 0 or k > 0 or active_count > 0:
                        wb_sum.append({'PENYAKIT': d, 'HARIAN': h, 'AKTIF': active_count, 'KUMULATIF': k})
                
                if wb_sum:
                    wabak_df = pd.DataFrame(wb_sum).set_index('PENYAKIT').sort_values(by='KUMULATIF', ascending=False)
                else:
                    wabak_df = pd.DataFrame(columns=['PENYAKIT', 'HARIAN', 'AKTIF', 'KUMULATIF']).set_index('PENYAKIT')

                # --- 3. PEMPROSESAN DATA GOOGLE SHEET BKK & VECTOR ---
                raw_gs = read_gsheet_csv(SHEET_ID, GID, header=None)
                mask_v = raw_gs.apply(lambda r: r.astype(str).str.contains('Petaling').any(), axis=1)
                v_data = raw_gs.iloc[mask_v.idxmax() : mask_v.idxmax() + 11, 13:22]  # N:V (Daerah, Denggi, Malaria, Chikungunya, Zika)
                v_data = v_data.dropna(how='all')
                v_data = v_data[~v_data.iloc[:, 0].astype(str).str.lower().str.contains('nan')]
                v_data = v_data[~v_data.iloc[:, 0].astype(str).str.lower().str.contains('dari tarikh|tarikh')]

                df_bkk_raw_data = read_gsheet_csv(BKK_SPREADSHEET_ID, "1352807145", header=None)
                clean_date_series = df_bkk_raw_data.iloc[:, 2].astype(str).str.strip()
                df_bkk_raw_data['datetime_lapor'] = pd.to_datetime(clean_date_series, dayfirst=True, errors='coerce').dt.date
                
                insiden_semalam = df_bkk_raw_data[df_bkk_raw_data['datetime_lapor'] == yesterday]
                
                bkk_details = [{
                    'kejadian': r[5], 
                    'alamat': r[8], 
                    'daerah': r[4],
                    'bil_kes': r[9],     
                    'bil_kematian': r[10]  
                } for _, r in insiden_semalam.iterrows()]

                # --- DATA PPS BANJIR ---
                pps_info = parse_pps_data(pps_text)
                penyakit_pps = None
                wabak_pps = None
                if True:  # dibaca walaupun tiada PPS aktif
                    penyakit_pps = get_penyakit_berjangkit_pps()
                    if penyakit_pps is None:
                        st.warning("Gagal baca Sheet2 (penyakit berjangkit di PPS). Ayat ditulis 'xx', sila semak manual. Pastikan sheet dikongsi 'Anyone with the link'.")
                    wabak_pps = get_kejadian_wabak_pps()
                    if wabak_pps is None:
                        st.warning("Gagal baca Sheet1!J15 (kejadian wabak di PPS). Ayat ditulis 'xx', sila semak manual.")
                
                # --- JADUAL 4.1: range diambil terus dari Google Sheet (A2:M) ---
                df_bkk_jadual_full = read_gsheet_csv(BKK_SPREADSHEET_ID, "1342717767", header=None, range_val="A2:L")
                
                # Buang baris DAN lajur yang kosong sepenuhnya (supaya lajur lebihan tidak jadi lajur 'nan')
                bkk_raw = df_bkk_jadual_full.dropna(how='all').dropna(axis=1, how='all').reset_index(drop=True)
                bkk_raw.columns = bkk_raw.iloc[0]
                
                new_cols = []
                for col in bkk_raw.columns:
                    col_str = str(col).strip()
                    if re.search(r'(moving|median|4 tahun)', col_str, re.IGNORECASE):
                        new_cols.append('Purata Bergerak 4 Tahun (2022,2023,2024,2025)')
                    else:
                        new_cols.append(col_str)
                bkk_raw.columns = new_cols

                bkk_table_final = bkk_raw[1:].reset_index(drop=True).rename(columns={
                    'GOMBAK':'GBK','HULU LANGAT':'HL','HULU SELANGOR':'HS','KLANG':'KLG','KUALA LANGAT':'KL','KUALA SELANGOR':'KS','PETALING':'PTG','SABAK BERNAM':'SB','SEPANG':'SPG',
                    'PK P.KLANG': 'PK PK'
                })
                # Buang lajur 'Diisytihar oleh CPRC KKM' dari Jadual 4.1
                bkk_table_final = bkk_table_final[[c for c in bkk_table_final.columns
                                                   if not re.search(r'diisytihar', str(c), re.IGNORECASE)]]

                # --- 4. JANA DOKUMEN ---
                doc_out = generate_docx(matrix, col_totals, wabak_df, v_data, bkk_table_final,
                                        (len(bkk_details)==0), bkk_details, df_yesterday_list,
                                        pps_info=pps_info, penyakit_pps=penyakit_pps, wabak_pps=wabak_pps)
                
                file_date = today.strftime("%d.%m.%y")
                
                st.session_state.doc_bytes = doc_out.getvalue()
                st.session_state.file_name_custom = f"Laporan CPRC Selangor ({file_date}).docx"
                st.session_state.report_generated = True
                
                st.success("🎉 Laporan telah berjaya dijana!")

            except Exception as e:
                st.error(f"Ralat semasa memproses data: {e}")

    # --- PAPARAN HASIL LAPORAN ---
    if st.session_state.get('report_generated', False):
        st.markdown("---")
        st.markdown("### 📥 Muat Turun Hasil Laporan")
        
        st.download_button(
            label="📄 Muat Turun Laporan Word (.docx)", 
            data=st.session_state.doc_bytes, 
            file_name=st.session_state.file_name_custom,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True
        )