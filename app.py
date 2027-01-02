import os
import glob
import re
import subprocess
import io
import json
import hashlib
import calendar
from datetime import datetime
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Performance Collection Automation",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');
    
    html, body, [class*="css"] {
        font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif;
    }
    [data-testid="stSidebar"] { display: none; }
    .main .block-container {
        padding-top: 0.6rem;
        padding-bottom: 2rem;
        max-width: 98%;
    }
    
    .stTabs [data-baseweb="tab-list"] {
        gap: 4px;
        margin-bottom: 0.8rem;
        border-bottom: 2px solid #e2e8f0;
        padding-bottom: 2px;
        flex-wrap: wrap !important;
        overflow-x: visible !important;
    }
    .stTabs [data-baseweb="tab"] {
        padding: 6px 12px;
        font-weight: 600;
        font-size: 0.81rem;
        color: #64748b;
        border-radius: 6px 6px 0 0;
        transition: all 0.2s ease;
        white-space: nowrap;
    }
    .stTabs [aria-selected="true"] {
        color: #0f172a !important;
        background-color: #f1f5f9;
        border-bottom: 3px solid #2563eb !important;
    }
    
    .clean-group-title {
        font-size: 1.05rem;
        font-weight: 800;
        color: #0f172a;
        padding: 10px 0 6px 0;
        border-bottom: 2px solid #cbd5e1;
        margin-bottom: 12px;
        letter-spacing: -0.3px;
    }
    
    .exec-card-container {
        display: flex;
        gap: 12px;
        margin-bottom: 14px;
        flex-wrap: wrap;
    }
    .exec-card {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 8px;
        padding: 10px 16px;
        box-shadow: 0 2px 4px rgba(0,0,0,0.03);
        min-width: 170px;
    }
    .exec-card-title {
        font-size: 0.73rem;
        font-weight: 700;
        color: #64748b;
        text-transform: uppercase;
        letter-spacing: 0.5px;
    }
    .exec-card-value {
        font-size: 1.25rem;
        font-weight: 800;
        color: #0f172a;
        margin-top: 2px;
    }

    .section-banner-title {
        font-size: 1.12rem;
        font-weight: 800;
        letter-spacing: 0.5px;
        color: #0f172a;
        display: flex;
        align-items: center;
        gap: 8px;
        margin-top: 6px;
        margin-bottom: 10px;
    }
    .section-banner-title::before {
        content: "";
        display: inline-block;
        width: 5px;
        height: 18px;
        background: #2563eb;
        border-radius: 3px;
    }
    .section-banner-title.tl::before {
        background: #059669;
    }
    .section-banner-title.daily::before {
        background: #d97706;
    }
    
    .month-header-clean {
        background: #0f172a;
        border: 1px solid #0f172a;
        padding: 6px 10px;
        border-radius: 6px 6px 0 0;
        text-align: center;
        font-weight: 700;
        font-size: 0.84rem;
        color: #f8fafc;
        letter-spacing: 0.5px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RAWDATA_DIR = os.path.join(BASE_DIR, "rawdata")
MASTER_FILE = os.path.join(BASE_DIR, "data_karyawan.xlsx")
TRAINING_FILE = os.path.join(BASE_DIR, "training_schedule.json")
os.makedirs(RAWDATA_DIR, exist_ok=True)

# =========================================================
# PERFORMA: signature data + cache lintas rerun
# Streamlit menjalankan ulang SELURUH script di setiap interaksi. Hasil hitung berat disimpan
# di cache dan hanya dihitung ulang jika file di rawdata/ atau data_karyawan.xlsx berubah.
# =========================================================
def _mtime(path):
    try:
        return os.path.getmtime(path)
    except OSError:
        return 0.0

def compute_data_signature(rawdata_dir, master_file):
    h = hashlib.md5()
    # Versi kode ikut menjadi kunci cache: setiap app.py diubah/di-deploy, cache lama otomatis tidak dipakai.
    try:
        with open(os.path.abspath(__file__), "rb") as _f:
            h.update(_f.read())
    except Exception:
        pass
    h.update(f"{master_file}:{_mtime(master_file)}".encode())
    for root, dirs, files in os.walk(rawdata_dir):
        dirs.sort()
        for fn in sorted(files):
            fp = os.path.join(root, fn)
            try:
                stt = os.stat(fp)
                h.update(f"{fp}:{stt.st_mtime_ns}:{stt.st_size}".encode())
            except OSError:
                pass
    return h.hexdigest()

DATA_SIG = compute_data_signature(RAWDATA_DIR, MASTER_FILE)

_HEAVY_FUNCS = {}

@st.cache_data(ttl=None, show_spinner=False, max_entries=256)
def _heavy_cached(fn_name, data_sig, args):
    return _HEAVY_FUNCS[fn_name](*args)

def heavy(fn):
    """Cache hasil fungsi berat berdasarkan (argumen + DATA_SIG). Tanpa perubahan file -> tidak dihitung ulang."""
    _HEAVY_FUNCS[fn.__name__] = fn
    def wrapper(*args):
        return _heavy_cached(fn.__name__, DATA_SIG, args)
    wrapper.__name__ = fn.__name__
    return wrapper


# =========================================================
# PENYIMPANAN PERMANEN (target productivity, jadwal training, template penagihan)
# Streamlit Cloud TIDAK punya disk permanen: file yang ditulis saat app berjalan hilang setiap
# restart / redeploy / push GitHub. Karena itu data isian disimpan ke branch khusus di GitHub
# (default: branch "app-data") lewat GitHub API. Branch ini bukan branch yang dideploy, jadi
# menyimpan data TIDAK memicu redeploy. Tanpa konfigurasi, data disimpan lokal saja (sementara).
# =========================================================
import base64
import urllib.request
import urllib.error
import urllib.parse

def _gh_conf():
    cfg = {}
    try:
        sec = st.secrets.get("github", None)
        if sec: cfg = {k: str(sec[k]) for k in sec.keys()}
    except Exception:
        cfg = {}
    token = cfg.get("token") or os.environ.get("GITHUB_TOKEN", "")
    repo = cfg.get("repo") or os.environ.get("GITHUB_REPO", "")
    if not token or not repo:
        return None
    return {
        "token": token, "repo": repo,
        "branch": cfg.get("branch") or os.environ.get("GITHUB_DATA_BRANCH", "app-data"),
        "folder": (cfg.get("folder") or "appdata").strip("/"),
        "api": (cfg.get("api_url") or os.environ.get("GITHUB_API_URL") or "https://api.github.com").rstrip("/"),
    }

def _gh_call(cfg, method, path, body=None, timeout=15):
    data = json.dumps(body).encode("utf-8") if body is not None else None
    req = urllib.request.Request(cfg["api"] + path, data=data, method=method, headers={
        "Authorization": f"Bearer {cfg['token']}", "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28", "User-Agent": "mpt05-performance-dashboard",
        "Content-Type": "application/json",
    })
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8") or "{}"
            return resp.status, json.loads(raw)
    except urllib.error.HTTPError as e:
        try: payload = json.loads(e.read().decode("utf-8") or "{}")
        except Exception: payload = {}
        return e.code, payload
    except Exception as e:
        return 0, {"message": str(e)}

def _gh_file_path(cfg, name):
    return f"/repos/{cfg['repo']}/contents/{cfg['folder']}/{urllib.parse.quote(name)}"

@st.cache_data(ttl=20, show_spinner=False)
def _gh_read_cached(cfg_tuple, name):
    cfg = dict(cfg_tuple)
    code, payload = _gh_call(cfg, "GET", _gh_file_path(cfg, name) + "?ref=" + urllib.parse.quote(cfg["branch"]))
    if code == 200 and isinstance(payload, dict) and "content" in payload:
        try:
            return ("ok", json.loads(base64.b64decode(payload["content"]).decode("utf-8")))
        except Exception as e:
            return ("error", f"Isi file {name} di GitHub tidak valid: {e}")
    if code == 404:
        return ("missing", None)
    return ("error", f"GitHub HTTP {code}: {payload.get('message', '')}")

def _gh_ensure_branch(cfg):
    code, _ = _gh_call(cfg, "GET", f"/repos/{cfg['repo']}/git/ref/heads/{urllib.parse.quote(cfg['branch'])}")
    if code == 200: return True, ""
    code, repo_info = _gh_call(cfg, "GET", f"/repos/{cfg['repo']}")
    if code != 200: return False, f"Repo tidak bisa diakses (HTTP {code}): {repo_info.get('message', '')}"
    default_branch = repo_info.get("default_branch", "main")
    code, ref = _gh_call(cfg, "GET", f"/repos/{cfg['repo']}/git/ref/heads/{urllib.parse.quote(default_branch)}")
    if code != 200: return False, f"Branch {default_branch} tidak ditemukan (HTTP {code})."
    code, res = _gh_call(cfg, "POST", f"/repos/{cfg['repo']}/git/refs",
                         {"ref": f"refs/heads/{cfg['branch']}", "sha": ref["object"]["sha"]})
    if code in (200, 201): return True, ""
    return False, f"Gagal membuat branch {cfg['branch']} (HTTP {code}): {res.get('message', '')}"

def _gh_write(cfg, name, data):
    ok, msg = _gh_ensure_branch(cfg)
    if not ok: return False, msg
    content = base64.b64encode(json.dumps(data, indent=2, ensure_ascii=False).encode("utf-8")).decode("ascii")
    for _attempt in range(2):
        code, cur = _gh_call(cfg, "GET", _gh_file_path(cfg, name) + "?ref=" + urllib.parse.quote(cfg["branch"]))
        body = {"message": f"Update {name} dari dashboard ({datetime.now().strftime('%Y-%m-%d %H:%M')})",
                "content": content, "branch": cfg["branch"]}
        if code == 200 and isinstance(cur, dict) and cur.get("sha"): body["sha"] = cur["sha"]
        code, res = _gh_call(cfg, "PUT", _gh_file_path(cfg, name), body)
        if code in (200, 201): return True, ""
        if code not in (409, 422): break
    return False, f"Gagal menyimpan ke GitHub (HTTP {code}): {res.get('message', '')}"

def store_load(name, default):
    """Baca data permanen. Urutan: GitHub (branch data) -> file lokal di repo (seed) -> default."""
    status_map = st.session_state.setdefault("_store_status", {})
    cfg = _gh_conf()
    if cfg:
        status, payload = _gh_read_cached(tuple(sorted(cfg.items())), name)
        status_map[name] = status
        if status == "ok":
            return rename_team(payload)
    else:
        status_map[name] = "local"
    local = os.path.join(BASE_DIR, name)
    if os.path.exists(local):
        try:
            with open(local, "r", encoding="utf-8") as f:
                return rename_team(json.load(f))
        except Exception:
            pass
    return default

def store_save(name, data):
    """Simpan data permanen. Return (ok, pesan)."""
    cfg = _gh_conf()
    local_ok = True
    try:
        with open(os.path.join(BASE_DIR, name), "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
    except Exception:
        local_ok = False
    if not cfg:
        return (local_ok, "Tersimpan SEMENTARA (belum ada penyimpanan permanen GitHub; data hilang saat app restart)." if local_ok
                else "Gagal menyimpan data.")
    if st.session_state.get("_store_status", {}).get(name) == "error":
        return False, "GitHub sedang tidak terjangkau saat data dimuat; simpan dibatalkan agar data lama tidak tertimpa. Coba lagi sebentar lagi."
    ok, msg = _gh_write(cfg, name, data)
    if ok: _gh_read_cached.clear()
    return ok, ("Tersimpan permanen di GitHub." if ok else msg)

def flash(msg, kind="success"):
    st.session_state["_flash"] = (kind, msg)

def show_flash():
    item = st.session_state.pop("_flash", None)
    if item:
        {"success": st.success, "error": st.error, "warning": st.warning}.get(item[0], st.info)(item[1])

def persist_banner():
    """Peringatan jika penyimpanan permanen belum aktif / bermasalah."""
    cfg = _gh_conf()
    if not cfg:
        with st.expander("⚠️ Penyimpanan permanen belum aktif — isian akan hilang saat app restart (klik untuk panduan)", expanded=False):
            st.markdown(
                "Streamlit Cloud tidak menyimpan file yang ditulis saat app berjalan. Agar isian tetap ada:\n\n"
                "1. GitHub → **Settings → Developer settings → Fine-grained tokens** → buat token untuk repo dashboard "
                "dengan izin **Contents: Read and write**.\n"
                "2. Streamlit Cloud → app → **Settings → Secrets**, tambahkan:\n"
                '```toml\n[github]\ntoken = "github_pat_xxx"\nrepo = "gmzeeds-art/performance-dashboard"\nbranch = "app-data"\n```\n'
                "3. Simpan & reboot app. Data disimpan di branch `app-data` (tidak memicu redeploy)."
            )
    elif any(v == "error" for v in st.session_state.get("_store_status", {}).values()):
        st.warning("GitHub tidak terjangkau / token bermasalah. Data yang tampil bisa jadi cadangan lama dan penyimpanan dinonaktifkan sementara.")


# Tim berganti nama MPT -> PMPI. File & isian lama yang masih memakai "MPT" dibaca sebagai "PMPI".
_OLD_TEAM_RE = re.compile(r"(?<![A-Za-z])MPT(?=B?\d|B?(?![A-Za-z]))", re.IGNORECASE)

def rename_team(val):
    if isinstance(val, str):
        return _OLD_TEAM_RE.sub("PMPI", val)
    if isinstance(val, list):
        return [rename_team(v) for v in val]
    if isinstance(val, dict):
        return {k: rename_team(v) for k, v in val.items()}
    return val

def rename_team_df(df):
    for c in df.columns:
        if not pd.api.types.is_numeric_dtype(df[c]) and not pd.api.types.is_datetime64_any_dtype(df[c]):
            df[c] = df[c].map(rename_team)
    return df

def month_order(month):
    """Urutan bulan yang benar saat ganti tahun: bulan berjalan = terbaru, mis. di Januari: 11 < 12 < 1."""
    return (month - datetime.now().month - 1) % 12

TARGET_BUCKETS = [
    ("S1 - SK", "S1", "SK"),
    ("D0 - SK", "D0", "SK"),
    ("S1 - LD", "S1", "LD"),
    ("S1 - LD-BA", "S1", "LD-BA"),
    ("S0 - LD", "S0", "LD"),
    ("C - LD-C", "C", "LD-C"),
    ("Semua Bucket", None, None),
]

RANK_ORDER = {
    "Konsisten TOP 🌟": 1,
    "Terus Meningkat 📈": 2,
    "Fluktuatif 🔄": 3,
    "Terus Menurun 📉": 4,
    "Konsisten BOTTOM ⚠️": 5,
    "Data Baru 🆕": 6,
}

METRIC_SUM_COLS = ["Total Penambahan Hari Ini", "Total Penerimaan Hari Ini"]
METRIC_AVG_COLS = [
    "Jumlah total data hari ini", "Jumlah Panggilan", "Jumlah Panggilan Berhasil",
    "Waktu Kerja Rata-rata", "Jumlah SMS", "Jumlah Pengiriman Template WABA"
]
ALL_METRICS = METRIC_SUM_COLS + METRIC_AVG_COLS

HEADER_TRANSLATIONS = {
    "ID Agent": "ID Agent<br>(坐席工号)",
    "Nama Agent": "Nama Agent<br>(坐席姓名)",
    "ID Pengguna": "ID Pengguna<br>(用户ID)",
    "Nama Pengguna": "Nama Pengguna<br>(用户名)",
    "Perusahaan": "Perusahaan<br>(公司)",
    "Total Agent Active": "Total Agent Active<br>(在职坐席数)",
    "Agent Online": "Agent Online<br>(今日在线坐席)",
    "Vendor": "Vendor / Perusahaan<br>(机构公司)",
    "Status Kerja": "Status Kerja<br>(工作状态)",
    "Hari Kerja": "Hari Kerja<br>(出勤天数)",
    "Bucket": "Bucket<br>(逾期阶段)",
    "Hiredate": "Hiredate<br>(入职日期)",
    "Project": "Project<br>(项目)",
    "Apakah Ikut Berkompetisi": "Ikut Kompetisi<br>(是否参赛)",
    "Rank": "Rank<br>(排名)",
    "Ranking": "Ranking<br>(排名)",
    "Ranking (Avg)": "Ranking Avg<br>(平均排名)",
    "Ranking Interval": "Ranking Interval<br>(排名区间)",
    "Bonus Harian": "Bonus Harian<br>(每日奖励资格)",
    "Nama TL": "Nama TL<br>(组长姓名)",
    "Nama Team Leader": "Nama Team Leader<br>(组长姓名)",
    "Total Agent": "Total Agent Aktif<br>(在职总坐席)",
    "Total Penambahan (Monthly)": "Total Penambahan (M)<br>(月累计新增本金)",
    "Total Penerimaan (Monthly)": "Total Penerimaan (M)<br>(月累计回款总额)",
    "Recovery Rate (Monthly)": "Recovery Rate (M)<br>(月催回率)",
    "Recovery Rate (%)": "Recovery Rate<br>(催回率)",
    "Recovery Rate": "Recovery Rate<br>(催回率)",
    "Gap": "Gap<br>(差距率)",
    "Gap Amount": "Gap Amount<br>(差距金额)",
    "Gap (+1 Rank)": "Gap (+1 Rank)<br>(升1名差距金额)",
    "Gap (Rank #1)": "Gap (Rank #1)<br>(登顶差距金额)",
    "Penambahan (Hari Ini)": "Penambahan (Today)<br>(今日新增本金)",
    "Penerimaan (Hari Ini)": "Penerimaan (Today)<br>(今日回款总额)",
    "Recovery Rate (Hari Ini)": "Recovery Rate (Today)<br>(今日催回率)",
    "Status WL": "Status WL<br>(警告信状态)",
    "Peringkat di Bucket": "Rank / Total<br>(组内排名/总数)",
    "Persentil Rank": "Persentil<br>(排名百分比)",
    "Periode Evaluasi": "Periode<br>(考核周期)",
    "Jumlah total data hari ini": "Total Data<br>(今日分配量)",
    "Jumlah Panggilan": "Jumlah Panggilan<br>(呼叫次数)",
    "Connected Rate": "Connected Rate<br>(接通率)",
    "Waktu Kerja Rata-rata": "Waktu Kerja<br>(工作时长)",
    "Jumlah SMS": "Jumlah SMS<br>(短信发送量)",
    "Jumlah Pengiriman Template WABA": "Template WABA<br>(WABA模板)",
    "Penambahan": "Penambahan<br>(今日新增本金)",
    "Penerimaan": "Penerimaan<br>(今日回款总额)",
    "Status TL": "Status TL<br>(组长状态)",
    "Rata-rata Rate (All-Time)": "Avg Rate (All-Time)<br>(历史平均催回率)",
    "Analisis Kinerja": "Analisis Kinerja<br>(绩效分析)",
    "Kategori Agent": "Kategori Agent<br>(员工属性)",
    "% Agent Baru": "% Agent Baru<br>(新坐席占比)",
    "% Agent Lama": "% Agent Lama<br>(老坐席占比)",
    "Baru: Top 30%": "Baru: Top 30%<br>(新-前30%)",
    "Baru: Middle 30-70%": "Baru: Mid 30-70%<br>(新-中40%)",
    "Baru: Bottom 30%": "Baru: Bot 30%<br>(新-后30%)",
    "Lama: Top 30%": "Lama: Top 30%<br>(老-前30%)",
    "Lama: Middle 30-70%": "Lama: Mid 30-70%<br>(老-中40%)",
    "Lama: Bottom 30%": "Lama: Bot 30%<br>(老-后30%)",
    "jadwal_training": "Jadwal Training (Hari & Jam)<br>(培训时间安排)",
    "topic_pembahasan": "Topic Pembahasan<br>(培训主题与要点)",
    "link_meeting": "Link Gmeet / Zoom<br>(线上会议链接)",
}

def translate_columns(df):
    new_cols = {}
    for c in df.columns:
        if c in HEADER_TRANSLATIONS:
            new_cols[c] = HEADER_TRANSLATIONS[c]
        else:
            if "Bln" in str(c):
                new_cols[c] = f"{c}<br>(月份数据)"
            elif "Tgl " in str(c) or "Tanggal " in str(c):
                new_cols[c] = f"{c}<br>(Closing)"
            elif " (" in str(c):
                new_cols[c] = str(c).replace(" (", "<br>(")
            else:
                new_cols[c] = c
    return df.rename(columns=new_cols)

def display_full_table(df_input, fit_content=False, highlight=True):
    df = df_input.data if hasattr(df_input, "data") else df_input

    container_css = "display: inline-block; width: auto; max-width: 100%;" if fit_content else "width: 100%;"
    tbl_css = "width: auto;" if fit_content else "width: 100%;"

    html = [
        f'<div style="{container_css} overflow-x: auto; margin-bottom: 0.9rem; '
        f'border: 1.5px solid #94a3b8; border-radius: 6px; box-shadow: 0 4px 10px rgba(15, 23, 42, 0.08); background-color: #ffffff;">'
    ]
    html.append(
        f'<table style="{tbl_css} border-collapse: separate; border-spacing: 0; '
        'font-size: 0.81rem; text-align: center; background-color: #ffffff;">'
    )
    
    html.append('<thead><tr>')
    for col in df.columns:
        col_header = str(col).replace("\n", "<br>")
        html.append(
            f'<th style="position: sticky; top: 0; z-index: 5; background: #0f172a; '
            f'color: #ffffff; padding: 9px 12px; font-weight: 700; white-space: nowrap; line-height: 1.25; vertical-align: middle; '
            f'border-bottom: 2.5px solid #020617; border-right: 1px solid #475569; letter-spacing: 0.3px;">{col_header}</th>'
        )
    html.append('</tr></thead><tbody>')
    
    for idx, row in df.iterrows():
        row_str = " ".join([str(v) for v in row.values]).upper()
        is_mpt05 = highlight and "PMPI05" in row_str
        is_resign = "RESIGN" in row_str
        is_wl = highlight and ("WL" in row_str or "WARNING" in row_str)

        if is_wl:
            row_style = "background-color: #fee2e2; font-weight: 700; color: #991b1b;"
        elif is_resign:
            row_style = "background-color: #f1f5f9; color: #94a3b8;"
        elif is_mpt05:
            row_style = "background-color: #fef3c7; font-weight: 700; color: #92400e;"
        else:
            bg_zebra = "#ffffff" if idx % 2 == 0 else "#f8fafc"
            row_style = f"background-color: {bg_zebra}; color: #0f172a; font-weight: 500;"
            
        html.append(f'<tr style="{row_style}">')
        for col_name, val in zip(df.columns, row.values):
            val_str = str(val)
            
            if col_name in ["Rank", "Rank<br>(排名)", "Ranking", "Ranking<br>(排名)"]:
                if val_str in ["#1", "1"]:
                    val_render = '<span style="background: #fde047; color: #713f12; padding: 2px 7px; border-radius: 9999px; font-weight: 800; font-size: 0.76rem; border: 1px solid #ca8a04;">#1</span>'
                elif val_str in ["#2", "2"]:
                    val_render = '<span style="background: #e2e8f0; color: #1e293b; padding: 2px 7px; border-radius: 9999px; font-weight: 800; font-size: 0.76rem; border: 1px solid #94a3b8;">#2</span>'
                elif val_str in ["#3", "3"]:
                    val_render = '<span style="background: #fed7aa; color: #9a3412; padding: 2px 7px; border-radius: 9999px; font-weight: 800; font-size: 0.76rem; border: 1px solid #ea580c;">#3</span>'
                else:
                    val_render = f'<span style="color: #475569; font-weight: 700;">{val_str}</span>'
            elif "GAP" in str(col_name).upper() and val_str.startswith("-") and val_str != "-":
                val_render = f'<span style="background: #fee2e2; color: #b91c1c; padding: 2px 6px; border-radius: 4px; font-weight: 700; font-family: monospace; border: 1px solid #fca5a5;">{val_str}</span>'
            elif "ELIGIBLE" in val_str.upper() and "INELIGIBLE" not in val_str.upper():
                val_render = f'<span style="background: #dcfce7; color: #166534; padding: 3px 9px; border-radius: 6px; font-weight: 800; border: 1px solid #86efac; box-shadow: 0 1px 2px rgba(0,0,0,0.05); white-space: nowrap;">🎁 {val_str}</span>'
            elif "INELIGIBLE" in val_str.upper():
                val_render = '<span style="background: #f1f5f9; color: #94a3b8; padding: 3px 8px; border-radius: 6px; font-weight: 600;">Ineligible</span>'
            elif "TOP 10%" in val_str.upper() or val_str.upper() == "TOP10%":
                val_render = '<span style="background: #dcfce7; color: #166534; padding: 2px 7px; border-radius: 4px; font-weight: 800;">TOP 10%</span>'
            elif "10–20%" in val_str or "10-20%" in val_str:
                val_render = '<span style="background: #e0f2fe; color: #0369a1; padding: 2px 7px; border-radius: 4px; font-weight: 800;">10–20%</span>'
            elif "BOTTOM 20%" in val_str.upper() or val_str.upper() == "BOTTOM20%":
                val_render = '<span style="background: #fee2e2; color: #991b1b; padding: 2px 7px; border-radius: 4px; font-weight: 800;">BOTTOM 20%</span>'
            elif "HTTP://" in val_str.upper() or "HTTPS://" in val_str.upper():
                val_render = f'<a href="{val_str}" target="_blank" style="color: #2563eb; font-weight: 700; text-decoration: underline;">🔗 Buka Link</a>'
            else:
                val_render = val_str

            html.append(
                f'<td style="padding: 8px 12px; border-bottom: 1px solid #cbd5e1; border-right: 1px solid #cbd5e1; '
                f'vertical-align: middle; white-space: nowrap; font-variant-numeric: tabular-nums;">{val_render}</td>'
            )
        html.append('</tr>')
        
    html.append('</tbody></table></div>')
    st.markdown("".join(html), unsafe_allow_html=True)

def clean_numeric(val):
    if pd.isna(val): return 0.0
    val_str = str(val).strip().replace(",", "")
    val_str = re.sub(r"[^\d.-]", "", val_str)
    try:
        return float(val_str) if val_str != "" else 0.0
    except ValueError:
        return 0.0

def format_num(val, is_currency=False):
    if pd.isna(val) or val == 0: return "0"
    if is_currency:
        return f"{int(round(val)):,}".replace(",", ".")
    return f"{val:,.2f}".rstrip("0").rstrip(".") if isinstance(val, float) else str(val)

def normalize_clean(val):
    if pd.isna(val): return ""
    cleaned = str(val).replace(" ", " ").strip().upper()
    return " ".join(cleaned.split())

def map_status_kerja(st_raw):
    s = str(st_raw).strip().lower()
    if "mengundurkan" in s or "resign" in s or "tidak aktif" in s or "non aktif" in s:
        return "Resign"
    elif "aktif" in s or "istirahat" in s:
        return "Aktif"
    return "Resign" if s != "" and s != "nan" else "-"

def get_ranking_interval(rank, total):
    if total <= 0: return "-"
    pct = rank / total
    if pct <= 0.10:
        return "TOP 10%"
    elif pct <= 0.20:
        return "10–20%"
    elif pct <= 0.30:
        return "20–30%"
    elif pct <= 0.50:
        return "30–50%"
    elif pct <= 0.70:
        return "50–70%"
    elif pct <= 0.80:
        return "70–80%"
    else:
        return "Bottom 20%"

def get_interval_3cat(rank, total):
    if total <= 0: return "-"
    pct = rank / total
    if pct <= 0.30:
        return "Top 30%"
    elif pct <= 0.70:
        return "Middle 30-70%"
    else:
        return "Bottom 30%"

@st.cache_data(ttl=None, show_spinner=False)
def load_database_and_master(file_path, file_mtime=0.0):
    if not os.path.exists(file_path):
        return None, None
    try:
        xls = pd.ExcelFile(file_path)
        sheet_names = xls.sheet_names

        df_karyawan = pd.read_excel(file_path, sheet_name=sheet_names[0])
        df_master = pd.read_excel(file_path, sheet_name=sheet_names[1]) if len(sheet_names) > 1 else pd.DataFrame()

        df_karyawan.columns = [str(c).strip() for c in df_karyawan.columns]
        if not df_master.empty:
            df_master.columns = [str(c).strip() for c in df_master.columns]

        return rename_team_df(df_karyawan), rename_team_df(df_master)
    except Exception as e:
        st.error(f"Error membaca database: {e}")
        return None, None

@st.cache_data(ttl=None, show_spinner=False)
def calculate_agent_working_days(rawdata_folder, current_daily_files, data_sig=""):
    agent_days_attended = {}
    absen_base_dir = os.path.join(rawdata_folder, "DailyRawdata_absen")

    if os.path.exists(absen_base_dir):
        subfolders = [d for d in os.listdir(absen_base_dir) if os.path.isdir(os.path.join(absen_base_dir, d))]
        month_numbers = []
        for sf in subfolders:
            m = re.match(r"^(\d+)", sf)
            if m:
                month_numbers.append(int(m.group(1)))
        
        latest_month = max(month_numbers, key=month_order) if month_numbers else None

        for item in subfolders:
            if latest_month is not None and item.startswith(f"{latest_month}."):
                p = os.path.join(absen_base_dir, item)
                item_upper = item.upper()

                if "SK" in item_upper:
                    proj_cat = "SK"
                elif "LD" in item_upper:
                    proj_cat = "LD"
                else:
                    continue

                daily_excel_files = glob.glob(os.path.join(p, "*.xlsx")) + glob.glob(os.path.join(p, "*.xls"))
                for d_file in daily_excel_files:
                    day_tag = os.path.splitext(os.path.basename(d_file))[0]
                    try:
                        df_day = _read_excel_raw(d_file, _mtime(d_file))
                        n_rows = len(df_day)
                        col_id = df_day["Nama Pengguna"].tolist() if "Nama Pengguna" in df_day.columns else [""] * n_rows
                        col_nm = df_day["Nama"].tolist() if "Nama" in df_day.columns else [""] * n_rows

                        for id_val, nm_val in zip(col_id, col_nm):
                            id_raw = normalize_clean(id_val)
                            nm_raw = normalize_clean(nm_val)

                            if id_raw:
                                k_id = (id_raw, proj_cat)
                                agent_days_attended.setdefault(k_id, set()).add(f"{proj_cat}_{day_tag}")
                            if nm_raw and nm_raw != id_raw:
                                k_nm = (nm_raw, proj_cat)
                                agent_days_attended.setdefault(k_nm, set()).add(f"{proj_cat}_{day_tag}")
                    except Exception:
                        pass

    working_days_map = {}
    for k, days_set in agent_days_attended.items():
        working_days_map[k] = len(days_set)

    return working_days_map

def natural_sort_month_key(file_path):
    fname = os.path.basename(file_path)
    m = re.match(r"^(\d+)", fname)
    if m:
        return (month_order(int(m.group(1))), fname)
    return (-1, fname)

@st.cache_data(ttl=None, show_spinner=False, max_entries=512)
def _read_excel_raw(file_path, file_mtime=0.0):
    """Parse Excel mentah SEKALI per versi file (dipakai bersama oleh semua fungsi)."""
    df = pd.read_excel(file_path)
    df.columns = [str(c).strip() for c in df.columns]
    return rename_team_df(df)

@st.cache_data(ttl=None, show_spinner=False, max_entries=512)
def _read_excel_standard_cached(file_path, file_mtime=0.0):
    try:
        df = _read_excel_raw(file_path, file_mtime).copy()
        fname = os.path.basename(file_path).upper()
        parent_name = os.path.basename(os.path.dirname(file_path)).upper()

        if "_SK" in fname or "-SK" in fname or " SK" in fname or "SK" in parent_name:
            detected_proj = "SK"
        else:
            detected_proj = "LD"

        df["_source_project"] = detected_proj

        for col in ALL_METRICS:
            if col in df.columns:
                df[col] = df[col].apply(clean_numeric)
            else:
                df[col] = 0.0
        return df
    except Exception:
        return pd.DataFrame()

def read_excel_standard(file_path):
    return _read_excel_standard_cached(file_path, _mtime(file_path))

def scan_dailyrawdata_absen(base_rawdata_dir):
    absen_base = os.path.join(base_rawdata_dir, "DailyRawdata_absen")
    daily_date_dict = {}

    if os.path.exists(absen_base):
        subfolders = [d for d in os.listdir(absen_base) if os.path.isdir(os.path.join(absen_base, d))]
        if not subfolders:
            return daily_date_dict

        month_numbers = []
        for sf in subfolders:
            m = re.match(r"^(\d+)", sf)
            if m:
                month_numbers.append(int(m.group(1)))
        
        latest_month = max(month_numbers, key=month_order) if month_numbers else None

        for item in subfolders:
            if latest_month is not None and item.startswith(f"{latest_month}."):
                p = os.path.join(absen_base, item)
                excel_files = glob.glob(os.path.join(p, "*.xlsx")) + glob.glob(os.path.join(p, "*.xls"))
                for f_path in excel_files:
                    fname_clean = os.path.splitext(os.path.basename(f_path))[0]
                    m_num = re.search(r"(\d+)", fname_clean)
                    day_key = int(m_num.group(1)) if m_num else fname_clean
                    daily_date_dict.setdefault(day_key, []).append(f_path)

    return daily_date_dict

def scan_dashboard_folders(base_rawdata_dir):
    bulanan_dir = os.path.join(base_rawdata_dir, "Bulanan")
    if not os.path.exists(bulanan_dir):
        bulanan_dir = os.path.join(base_rawdata_dir, "rawdata-Bulanan")

    mingguan_dir = os.path.join(base_rawdata_dir, "Mingguan")
    if not os.path.exists(mingguan_dir):
        mingguan_dir = os.path.join(base_rawdata_dir, "1. Weekly & Monthly")

    all_bulanan_files = {}
    monthly_files = []
    if os.path.exists(bulanan_dir):
        b_excels = glob.glob(os.path.join(bulanan_dir, "*.xlsx")) + glob.glob(os.path.join(bulanan_dir, "*.xls"))
        for bf in b_excels:
            m = re.match(r"^(\d+)", os.path.basename(bf))
            p_key = m.group(1).zfill(2) if m else "00"
            all_bulanan_files.setdefault(p_key, []).append(bf)

        sk_b = sorted([f for f in b_excels if "SK" in os.path.basename(f).upper()], key=natural_sort_month_key)
        ld_b = sorted([f for f in b_excels if "LD" in os.path.basename(f).upper()], key=natural_sort_month_key)
        if sk_b: monthly_files.append(sk_b[-1])
        if ld_b: monthly_files.append(ld_b[-1])

    weekly_dict = {}
    if monthly_files:
        weekly_dict["Monthly"] = monthly_files

    if os.path.exists(mingguan_dir):
        w_excels = glob.glob(os.path.join(mingguan_dir, "*.xlsx")) + glob.glob(os.path.join(mingguan_dir, "*.xls"))
        for wf in w_excels:
            bw = os.path.basename(wf).upper()
            if "W1" in bw or "1-7" in bw or "1-8" in bw:
                weekly_dict.setdefault("W1", []).append(wf)
            elif "W2" in bw or "8-14" in bw or "9-14" in bw:
                weekly_dict.setdefault("W2", []).append(wf)
            elif "W3" in bw or "15-21" in bw:
                weekly_dict.setdefault("W3", []).append(wf)
            elif "W4" in bw or "22-28" in bw:
                weekly_dict.setdefault("W4", []).append(wf)

    mtd_agent_files = []
    all_rawdata_excels = glob.glob(os.path.join(base_rawdata_dir, "*.xlsx")) + glob.glob(os.path.join(base_rawdata_dir, "*.xls"))
    sk_mtd_ag = sorted([f for f in all_rawdata_excels if "MTDAGENT" in os.path.basename(f).upper() and "SK" in os.path.basename(f).upper()])
    ld_mtd_ag = sorted([f for f in all_rawdata_excels if "MTDAGENT" in os.path.basename(f).upper() and "LD" in os.path.basename(f).upper()])
    if sk_mtd_ag: mtd_agent_files.append(sk_mtd_ag[-1])
    if ld_mtd_ag: mtd_agent_files.append(ld_mtd_ag[-1])

    daily_cands = glob.glob(os.path.join(base_rawdata_dir, "workStatistics*.xlsx")) + glob.glob(os.path.join(base_rawdata_dir, "workStatistics*.xls"))
    daily_files = []
    sk_dailies = sorted([f for f in daily_cands if "SK" in os.path.basename(f).upper()])
    ld_dailies = sorted([f for f in daily_cands if "LD" in os.path.basename(f).upper()])
    if sk_dailies: daily_files.append(sk_dailies[-1])
    if ld_dailies: daily_files.append(ld_dailies[-1])

    wl_dict = {}
    wl_dir = os.path.join(base_rawdata_dir, "WarningLetter")
    if os.path.exists(wl_dir):
        wl_excels = glob.glob(os.path.join(wl_dir, "*.xlsx")) + glob.glob(os.path.join(wl_dir, "*.xls"))
        for f in wl_excels:
            clean_name = os.path.basename(f).upper()
            m_wl = re.match(r"^(\d+-\d+)[-_ ]?.*", clean_name)
            if m_wl:
                wl_dict.setdefault(m_wl.group(1), []).append(f)

    track_agent_dict = {}
    track_dir = os.path.join(base_rawdata_dir, "TrackRecordAgent")
    if os.path.exists(track_dir):
        t_excels = glob.glob(os.path.join(track_dir, "*.xlsx")) + glob.glob(os.path.join(track_dir, "*.xls"))
        for f in t_excels:
            m_code = re.match(r"^(\d{6})[-_].*", os.path.basename(f))
            if m_code:
                track_agent_dict.setdefault(m_code.group(1), []).append(f)

    return weekly_dict, mtd_agent_files, daily_files, all_bulanan_files, wl_dict, track_agent_dict

df_karyawan, df_master = load_database_and_master(MASTER_FILE, _mtime(MASTER_FILE))
weekly_dict, mtd_agent_files, daily_files, all_bulanan_dict, wl_dict, track_agent_dict = scan_dashboard_folders(RAWDATA_DIR)
daily_absen_files_dict = scan_dailyrawdata_absen(RAWDATA_DIR)
agent_workdays_map = calculate_agent_working_days(RAWDATA_DIR, daily_files, DATA_SIG)

col_h1, col_h2 = st.columns([3, 1])
with col_h1:
    st.markdown("### **Performance Collection Automation (催收绩效自动化系统)**")
with col_h2:
    if st.button("Refresh Data (刷新数据)", use_container_width=True):
        try:
            subprocess.run(["git", "pull"], cwd=BASE_DIR, capture_output=True, text=True, timeout=15)
        except Exception:
            pass
        st.cache_data.clear()
        st.rerun()

if df_karyawan is None:
    st.error("File `data_karyawan.xlsx` tidak ditemukan.")
    st.stop()

tl_col = "Nama TL" if "Nama TL" in df_karyawan.columns else "Perusahaan"
bucket_col = "Bucket" if "Bucket" in df_karyawan.columns else "Bucket"
project_col = "Project" if "Project" in df_karyawan.columns else "Project"

karyawan_dict = {}
for _, row in df_karyawan.iterrows():
    id_akun = normalize_clean(row.get("ID Pengguna", ""))
    nama_orang = normalize_clean(row.get("Nama Pengguna", ""))
    proj_exact = str(row.get(project_col, "")).strip().upper()
    proj_cat = "SK" if proj_exact == "SK" else "LD"
    raw_status = row.get("Status Kerja", "")

    info = {
        "Nama TL": str(row.get(tl_col, "")).strip(),
        "Bucket": str(row.get(bucket_col, "")).strip(),
        "Project": proj_exact,
        "Status Kerja": map_status_kerja(raw_status),
        "Hiredate": row.get("Hiredate", None),
        "ID_Akun_Resmi": str(row.get("ID Pengguna", "")).strip(),
        "Nama_Orang_Resmi": str(row.get("Nama Pengguna", "")).strip(),
    }

    if id_akun:
        karyawan_dict[(id_akun, proj_cat)] = info
        karyawan_dict[(id_akun, proj_exact)] = info
    if nama_orang:
        karyawan_dict[(nama_orang, proj_cat)] = info
        karyawan_dict[(nama_orang, proj_exact)] = info

master_rules = []
if df_master is not None and not df_master.empty:
    for _, r in df_master.iterrows():
        master_rules.append({
            "tl": normalize_clean(r.get("Nama TL", "")),
            "bucket": normalize_clean(r.get("Bucket", "")),
            "project": normalize_clean(r.get("Project", "")),
            "perusahaan_master": str(r.get("Perusahaan", "")).strip(),
        })

# --- Index master sekali per rerun: lookup O(1), bukan iterrows() di setiap pemanggilan ---
_master_index = {}
if df_master is not None and not df_master.empty:
    _n = len(df_master)
    for _tl, _bk, _pj, _ps in zip(
        df_master.get("Nama TL", pd.Series([""] * _n)),
        df_master.get("Bucket", pd.Series([""] * _n)),
        df_master.get("Project", pd.Series([""] * _n)),
        df_master.get("Perusahaan", pd.Series([""] * _n)),
    ):
        _master_index.setdefault((normalize_clean(_tl), normalize_clean(_bk)), []).append(
            (normalize_clean(_pj), str(_ps).strip())
        )
_master_status_memo = {}

def _master_match(tl, bucket, project):
    """(is_comp, perusahaan, project_master) - di-memo; lookup O(1)."""
    memo_key = (tl, bucket, project)
    hit = _master_status_memo.get(memo_key)
    if hit is not None:
        return hit

    t_clean = normalize_clean(tl)
    b_clean = normalize_clean(bucket)
    p_clean = normalize_clean(project)

    result = ("Tidak", "Non-Kompetisi", "")
    if "EXTERNAL COLLECTION" in t_clean or t_clean in ["INTERNAL COLLECTION-2", "W-PMPI02-AVG"]:
        pass
    elif _master_index:
        for m_proj, m_perush in _master_index.get((t_clean, b_clean), ()):
            if p_clean == m_proj or p_clean in m_proj or m_proj in p_clean:
                result = ("Ya", m_perush, m_proj)
                break

    _master_status_memo[memo_key] = result
    return result

def get_master_status(tl, bucket, project):
    r = _master_match(tl, bucket, project)
    return r[0], r[1]

def get_master_project(tl, bucket, project):
    """Project resmi dari master (SK / LD / LD-BA / LD-C) untuk TL + bucket tsb."""
    return _master_match(tl, bucket, project)[2]

# Jumlah agent aktif (Status Kerja = Aktif di data_karyawan) per (project master, bucket, perusahaan master)
ACTIVE_AGENT_COUNTS = {}
_seen_infos = set()
for _info in karyawan_dict.values():
    if id(_info) in _seen_infos: continue
    _seen_infos.add(id(_info))
    if _info.get("Status Kerja") != "Aktif": continue
    _is_c, _perush, _m_proj = _master_match(_info.get("Nama TL", ""), _info.get("Bucket", ""), _info.get("Project", ""))
    if _is_c != "Ya": continue
    _k = (normalize_clean(_m_proj), normalize_clean(_info.get("Bucket", "")), _perush)
    ACTIVE_AGENT_COUNTS[_k] = ACTIVE_AGENT_COUNTS.get(_k, 0) + 1

@heavy
def compute_daily_comp_maps(daily_files):
    daily_comp_map = {}
    daily_tl_map = {}
    for df_path in daily_files:
        try:
            df_d = _read_excel_raw(df_path, _mtime(df_path))
            df_d.columns = [str(c).strip() for c in df_d.columns]
            fname = os.path.basename(df_path).upper()
            proj_hint = "SK" if "SK" in fname else "LD"
            p_cat = "SK" if "SK" in proj_hint else "LD"

            for _, r in df_d.iterrows():
                id_a = normalize_clean(r.get("Nama Pengguna", ""))
                nm_a = normalize_clean(r.get("Nama", ""))
                acc_k = id_a if id_a else nm_a
                if not acc_k: continue

                k_info = karyawan_dict.get((acc_k, p_cat)) or karyawan_dict.get((nm_a, p_cat)) or {}
                tl_val = k_info.get("Nama TL", "")
                buck_val = k_info.get("Bucket", "")
                proj_val = k_info.get("Project", proj_hint)

                if not tl_val or tl_val == "Unknown":
                    if "PMPI05-S1-W4" in acc_k:
                        tl_val = "W-PMPI05-2" if p_cat == "LD" else "PMPI05-TL-004"
                        buck_val = "S1"
                    elif "PMPI05-S1-W3" in acc_k:
                        tl_val = "W-PMPI05-3" if p_cat == "LD" else "PMPI05-TL-003"
                        buck_val = "S1"
                    elif "PMPI05-S1-BA" in acc_k:
                        tl_val = "W-PMPI05-BA"
                        buck_val = "S1"
                        proj_val = "LD-BA"
                    elif "PMPI05-S1-W0" in acc_k or "PMPI05-S1-W2" in acc_k:
                        tl_val = "W-PMPI05" if p_cat == "LD" else "PMPI05-TL-001"
                        buck_val = "S1"
                    elif "PMPI05-S0-02" in acc_k or "S0-02" in acc_k:
                        tl_val = "W-PMPI05-S0-02"
                        buck_val = "S0"
                    elif "PMPI05-S0" in acc_k:
                        tl_val = "W-PMPI05-S0-01"
                        buck_val = "S0"
                    elif "W-PMPI05-C" in acc_k:
                        tl_val = "W-PMPI05-C"
                        buck_val = "C"
                        proj_val = "LD-C"
                    elif "DC01" in acc_k: tl_val, buck_val = "DC01", "S1"
                    elif "DC06" in acc_k: tl_val, buck_val = "DC06", "S1"
                    elif "DC07" in acc_k: tl_val, buck_val = "DC07", "S1"
                    elif "INTERNAL" in acc_k: tl_val, buck_val = "Internal Collection", "S1"

                is_comp, perush = get_master_status(tl_val, buck_val, proj_val)
                if is_comp == "Ya":
                    pen_d = clean_numeric(r.get("Total Penambahan Hari Ini", 0))
                    rec_d = clean_numeric(r.get("Total Penerimaan Hari Ini", 0))

                    # KUNCI memakai project resmi master (SK / LD / LD-BA / LD-C) - sama dengan data bulanan/mingguan,
                    # supaya daily tim BA/C masuk divisinya sendiri dan tidak tercampur ke LD reguler.
                    proj_key = get_master_project(tl_val, buck_val, proj_val) or proj_val

                    k_comp = (proj_key, buck_val, perush)
                    daily_comp_map.setdefault(k_comp, {"pen": 0.0, "rec": 0.0})
                    daily_comp_map[k_comp]["pen"] += pen_d
                    daily_comp_map[k_comp]["rec"] += rec_d

                    k_tl = (proj_key, buck_val, tl_val)  # dicari dengan NAMA TL oleh tabel Performa Harian
                    daily_tl_map.setdefault(k_tl, {"pen": 0.0, "rec": 0.0})
                    daily_tl_map[k_tl]["pen"] += pen_d
                    daily_tl_map[k_tl]["rec"] += rec_d
                    # Online = sudah ada waktu kerja atau panggilan hari ini (satu agen dihitung sekali)
                    daily_tl_map[k_tl].setdefault("online", set())
                    if (clean_numeric(r.get("Waktu Kerja Rata-rata", 0)) > 0
                            or clean_numeric(r.get("Jumlah Panggilan", 0)) > 0):
                        daily_tl_map[k_tl]["online"].add(acc_k)
        except Exception:
            pass
    return daily_comp_map, daily_tl_map

daily_comp_map, daily_tl_map = compute_daily_comp_maps(daily_files)

def daily_file_time(project):
    """Waktu data harian dari nama file, mis. workStatistics_LD_2027-01-02_13_59_29.xlsx."""
    tag = "SK" if project == "SK" else "LD"
    for f in daily_files:
        name = os.path.basename(f)
        m = re.search(r"(\d{4}-\d{2}-\d{2})_(\d{2})_(\d{2})_\d{2}", name)
        if m and tag in name.upper():
            return f"{m.group(1)} {m.group(2)}:{m.group(3)}"
    return ""

def add_daily_only_teams(df_m):
    """Tim yang sudah ada di file harian (workStatistics) tetapi belum ada di file Bulanan (mis. tim baru)
    ditambahkan dengan nilai bulanan 0, supaya tetap tampil di Summary/Team Performance."""
    if df_m is None or df_m.empty:
        return df_m
    have = set(zip(df_m["Project"].map(normalize_clean), df_m["Bucket"].map(normalize_clean), df_m["Nama TL"].map(normalize_clean)))
    extra = []
    for (p_k, b_k, tl_k), _v in daily_tl_map.items():
        if (normalize_clean(p_k), normalize_clean(b_k), normalize_clean(tl_k)) in have:
            continue
        is_c, perush = get_master_status(tl_k, b_k, p_k)
        if is_c == "Ya":
            extra.append({"Project": p_k, "Bucket": b_k, "Nama TL": tl_k, "Perusahaan": perush,
                          "Total Penambahan": 0.0, "Total Penerimaan": 0.0})
    if extra:
        return pd.concat([df_m, pd.DataFrame(extra)], ignore_index=True)
    return df_m


@heavy
def process_department_weekly_data(file_list):
    records = []
    for f in file_list:
        try:
            df = _read_excel_raw(f, _mtime(f))
            fname = os.path.basename(f).upper()
            proj_hint = "SK" if "SK" in fname else "LD"

            if "Departemen" in df.columns:
                for _, r in df.iterrows():
                    tl_raw = str(r.get("Departemen", "")).strip()
                    bucket_raw = str(r.get("Kelompok", "")).strip()
                    if not tl_raw or not bucket_raw or tl_raw.upper() == "TOTAL":
                        continue

                    pen = clean_numeric(r.get("Jumlah yang dibagikan", 0))
                    rec = clean_numeric(r.get("Jumlah pembayaran", 0))

                    is_comp, matched_comp = get_master_status(tl_raw, bucket_raw, proj_hint)
                    # Divisi ditentukan master: tim BA (LD-BA) & bucket C (LD-C) TIDAK dicampur ke LD reguler
                    matched_proj = get_master_project(tl_raw, bucket_raw, proj_hint) or proj_hint

                    if is_comp == "Ya":
                        records.append({
                            "Project": matched_proj,
                            "Bucket": bucket_raw,
                            "Nama TL": tl_raw,
                            "Perusahaan": matched_comp,
                            "Total Penambahan": pen,
                            "Total Penerimaan": rec,
                        })
        except Exception:
            pass
    return pd.DataFrame(records)

@heavy
def diagnose_department_files(file_list):
    """Nama Departemen (tim) milik PMPI05 di file Bulanan/Mingguan yang TIDAK cocok dengan master -> tim tidak muncul."""
    unmatched, present = set(), set()
    for f in file_list:
        try:
            df = _read_excel_raw(f, _mtime(f))
            if "Departemen" not in df.columns: continue
            proj_hint = "SK" if "SK" in os.path.basename(f).upper() else "LD"
            for tl_raw, bucket_raw in zip(df["Departemen"].tolist(), df.get("Kelompok", pd.Series([""] * len(df))).tolist()):
                tl_raw = str(tl_raw).strip(); bucket_raw = str(bucket_raw).strip()
                if not tl_raw or tl_raw.upper() == "TOTAL": continue
                is_comp, _ = get_master_status(tl_raw, bucket_raw, proj_hint)
                if is_comp == "Ya":
                    present.add((normalize_clean(tl_raw), normalize_clean(bucket_raw)))
                elif "PMPI05" in tl_raw.upper():
                    unmatched.add((tl_raw, bucket_raw, proj_hint))
        except Exception:
            pass
    return sorted(unmatched), present

@heavy
def process_agent_performance_data(mtd_agent_files, daily_files):
    if not mtd_agent_files and not daily_files:
        return pd.DataFrame()

    mtd_dfs = [read_excel_standard(f) for f in mtd_agent_files]
    df_mtd_all = pd.concat([d for d in mtd_dfs if not d.empty], ignore_index=True) if mtd_dfs else pd.DataFrame()

    daily_dfs = [read_excel_standard(f) for f in daily_files]
    df_daily_all = pd.concat([d for d in daily_dfs if not d.empty], ignore_index=True) if daily_dfs else pd.DataFrame()

    daily_map = {}
    if not df_daily_all.empty:
        for _, r in df_daily_all.iterrows():
            id_d = normalize_clean(r.get("Nama Pengguna", ""))
            nm_d = normalize_clean(r.get("Nama", ""))
            p_src = normalize_clean(r.get("_source_project", ""))
            p_cat = "SK" if "SK" in p_src else "LD"

            acc_key = id_d if id_d else nm_d
            if not acc_key: continue

            pen_today = clean_numeric(r.get("Total Penambahan Hari Ini", 0))
            rec_today = clean_numeric(r.get("Total Penerimaan Hari Ini", 0))

            vals = {m: clean_numeric(r.get(m, 0)) for m in ALL_METRICS}
            vals["_raw_id"] = str(r.get("Nama Pengguna", "")).strip()
            vals["_raw_nama"] = str(r.get("Nama", "")).strip()
            vals["_proj"] = p_src
            vals["_proj_cat"] = p_cat
            vals["_is_active_today"] = (pen_today > 0)

            k_tuple = (acc_key, p_cat)
            if k_tuple not in daily_map:
                daily_map[k_tuple] = vals
            else:
                daily_map[k_tuple]["Total Penambahan Hari Ini"] += pen_today
                daily_map[k_tuple]["Total Penerimaan Hari Ini"] += rec_today
                if pen_today > 0:
                    daily_map[k_tuple]["_is_active_today"] = True

    mtd_map = {}
    if not df_mtd_all.empty:
        for _, r in df_mtd_all.iterrows():
            id_m = normalize_clean(r.get("Nama Pengguna", ""))
            nm_m = normalize_clean(r.get("Nama", ""))
            p_src = normalize_clean(r.get("_source_project", ""))
            p_cat = "SK" if "SK" in p_src else "LD"

            acc_key = id_m if id_m else nm_m
            if not acc_key: continue

            pen_val = clean_numeric(r.get("Total Penambahan Hari Ini", 0))
            rec_val = clean_numeric(r.get("Total Penerimaan Hari Ini", 0))

            k_tuple = (acc_key, p_cat)
            if k_tuple not in mtd_map:
                mtd_map[k_tuple] = {
                    "Total Penambahan Hari Ini": pen_val,
                    "Total Penerimaan Hari Ini": rec_val,
                    "_raw_id": str(r.get("Nama Pengguna", "")).strip(),
                    "_raw_nama": str(r.get("Nama", "")).strip(),
                    "_proj": p_src,
                    "_proj_cat": p_cat,
                    "_count": 1
                }
                for m in METRIC_AVG_COLS: mtd_map[k_tuple][m] = clean_numeric(r.get(m, 0))
            else:
                mtd_map[k_tuple]["Total Penambahan Hari Ini"] += pen_val
                mtd_map[k_tuple]["Total Penerimaan Hari Ini"] += rec_val
                mtd_map[k_tuple]["_count"] += 1
                for m in METRIC_AVG_COLS: mtd_map[k_tuple][m] += clean_numeric(r.get(m, 0))

        for k_tuple in mtd_map:
            cnt = mtd_map[k_tuple]["_count"]
            if cnt > 1:
                for m in METRIC_AVG_COLS: mtd_map[k_tuple][m] /= cnt

    all_keys = set(mtd_map.keys()).union(set(daily_map.keys()))
    records = []
    now_dt = datetime.now()
    cur_year = now_dt.year
    cur_month = now_dt.month

    for (acc_key, proj_cat) in all_keys:
        m_vals = mtd_map.get((acc_key, proj_cat), {})
        d_vals = daily_map.get((acc_key, proj_cat), {})

        raw_id_str = d_vals.get("_raw_id", "") or m_vals.get("_raw_id", "") or acc_key
        raw_nm_str = d_vals.get("_raw_nama", "") or m_vals.get("_raw_nama", "") or acc_key
        p_src = d_vals.get("_proj", "") or m_vals.get("_proj", "") or proj_cat

        k_info = karyawan_dict.get((acc_key, proj_cat)) or {}
        if not k_info:
            alt_id = normalize_clean(raw_nm_str)
            k_info = karyawan_dict.get((alt_id, proj_cat)) or karyawan_dict.get((acc_key, p_src)) or {}

        tl_val = k_info.get("Nama TL", "Unknown")
        bucket_val = k_info.get("Bucket", "Unknown")
        project_val = k_info.get("Project", p_src or "Unknown")
        status_val = k_info.get("Status Kerja", "Aktif")
        raw_hiredate = k_info.get("Hiredate", None)

        kat_agent = "Agent Lama"
        hire_str = "-"
        if raw_hiredate is not None and not pd.isna(raw_hiredate):
            try:
                h_dt = pd.to_datetime(raw_hiredate)
                hire_str = h_dt.strftime("%Y-%m-%d")
                if h_dt.year == cur_year and h_dt.month == cur_month:
                    kat_agent = "Agent Baru"
                else:
                    kat_agent = "Agent Lama"
            except Exception:
                pass

        is_comp, perush_master = get_master_status(tl_val, bucket_val, project_val)

        pen_mtd = m_vals.get("Total Penambahan Hari Ini", 0.0)
        rec_mtd = m_vals.get("Total Penerimaan Hari Ini", 0.0)
        pen_daily = d_vals.get("Total Penambahan Hari Ini", 0.0)
        rec_daily = d_vals.get("Total Penerimaan Hari Ini", 0.0)

        clean_id_u = normalize_clean(raw_id_str)
        proj_bucket_cat = "SK" if proj_cat == "SK" or "SK" in str(project_val).upper() else "LD"

        w_days = agent_workdays_map.get((clean_id_u, proj_bucket_cat), 0)
        if w_days == 0:
            alt_nm_u = normalize_clean(raw_nm_str)
            w_days = agent_workdays_map.get((alt_nm_u, proj_bucket_cat), 0)

        is_active_today = d_vals.get("_is_active_today", False)
        tot_pen_agent = pen_mtd + pen_daily
        tot_rec_agent = rec_mtd + rec_daily
        rec_rate_num = (tot_rec_agent / tot_pen_agent * 100.0) if tot_pen_agent > 0 else 0.0

        row_item = {
            "ID Agent": raw_id_str,
            "Nama Pengguna": raw_nm_str,
            "Status Kerja": status_val,
            "Hiredate": hire_str,
            "Kategori Agent": kat_agent,
            "Hari Kerja Angka": w_days,
            "Hari Kerja": f"{w_days} Hari" if w_days > 0 else "-",
            "Nama TL": tl_val,
            "Bucket": bucket_val,
            "Project": project_val,
            "Perusahaan": perush_master,
            "Apakah Ikut Berkompetisi": is_comp,
            "Total Penambahan Hari Ini_Total": tot_pen_agent,
            "Total Penerimaan Hari Ini_Total": rec_mtd + rec_daily,
            "Recovery Rate Num": rec_rate_num,
            "Total Penambahan Hari Ini_Daily": pen_daily,
            "Total Penerimaan Hari Ini_Daily": rec_daily,
            "Is Active Today": is_active_today,
            "Jumlah total data hari ini_Daily": d_vals.get("Jumlah total data hari ini", 0.0),
            "Jumlah Panggilan_Daily": d_vals.get("Jumlah Panggilan", 0.0),
            "Jumlah Panggilan Berhasil_Daily": d_vals.get("Jumlah Panggilan Berhasil", 0.0),
            "Waktu Kerja Rata-rata_Daily": d_vals.get("Waktu Kerja Rata-rata", 0.0),
            "Jumlah SMS_Daily": d_vals.get("Jumlah SMS", 0.0),
            "Jumlah Pengiriman Template WABA_Daily": d_vals.get("Jumlah Pengiriman Template WABA", 0.0),
        }
        records.append(row_item)

    df_res_agents = pd.DataFrame(records)

    if not df_res_agents.empty:
        rank_map = {}
        intv_map = {}
        intv_3cat_map = {}

        df_comp_only = df_res_agents[df_res_agents["Apakah Ikut Berkompetisi"] == "Ya"].copy()
        for (p, b), grp in df_comp_only.groupby(["Project", "Bucket"]):
            grp_sorted = grp.sort_values(by="Recovery Rate Num", ascending=False)
            tot_b = len(grp_sorted)
            for idx_b, (_, r_b) in enumerate(grp_sorted.iterrows()):
                rk = idx_b + 1
                rank_map[(r_b["ID Agent"], r_b["Project"])] = f"#{rk}"
                intv_map[(r_b["ID Agent"], r_b["Project"])] = get_ranking_interval(rk, tot_b)
                intv_3cat_map[(r_b["ID Agent"], r_b["Project"])] = get_interval_3cat(rk, tot_b)

        df_res_agents["Rank MTD"] = df_res_agents.apply(lambda r: rank_map.get((r["ID Agent"], r["Project"]), "-"), axis=1)
        df_res_agents["Ranking Interval"] = df_res_agents.apply(lambda r: intv_map.get((r["ID Agent"], r["Project"]), "-"), axis=1)
        df_res_agents["Ranking Interval 3Cat"] = df_res_agents.apply(lambda r: intv_3cat_map.get((r["ID Agent"], r["Project"]), "-"), axis=1)

    return df_res_agents

df_agents_processed = process_agent_performance_data(mtd_agent_files, daily_files)

@st.cache_data(ttl=None, show_spinner=False)
def get_daily_historical_tl_performance(absen_dict_keys_str):
    daily_history_matrix = {}
    daily_history_tls = {}

    sorted_day_keys = sorted(daily_absen_files_dict.keys(), key=lambda x: int(x) if str(x).isdigit() else 999)

    for day_k in sorted_day_keys:
        files = daily_absen_files_dict.get(day_k, [])
        for f in files:
            try:
                df = read_excel_standard(f)
                if df.empty: continue
                p_src = df["_source_project"].iloc[0] if "_source_project" in df.columns else "SK"
                p_cat = "SK" if "SK" in p_src else "LD"

                for _, r in df.iterrows():
                    pen = clean_numeric(r.get("Total Penambahan Hari Ini", 0))
                    rec = clean_numeric(r.get("Total Penerimaan Hari Ini", 0))
                    if pen <= 0: continue

                    id_a = normalize_clean(r.get("Nama Pengguna", ""))
                    nm_a = normalize_clean(r.get("Nama", ""))
                    acc_k = id_a if id_a else nm_a
                    if not acc_k: continue

                    k_info = karyawan_dict.get((acc_k, p_cat)) or karyawan_dict.get((nm_a, p_cat)) or {}
                    tl_val = k_info.get("Nama TL", "Unknown")
                    buck_val = k_info.get("Bucket", "Unknown")
                    proj_val = k_info.get("Project", p_src)

                    is_comp, perush_master = get_master_status(tl_val, buck_val, proj_val)
                    if is_comp == "Ya":
                        k_tl = (proj_val, buck_val, tl_val)
                        if k_tl not in daily_history_tls:
                            daily_history_tls[k_tl] = {"perush": perush_master, "bucket": buck_val, "project": proj_val, "tl": tl_val}

                        daily_history_matrix.setdefault(k_tl, {}).setdefault(day_k, {"pen": 0.0, "rec": 0.0})
                        daily_history_matrix[k_tl][day_k]["pen"] += pen
                        daily_history_matrix[k_tl][day_k]["rec"] += rec
            except Exception:
                pass

    return daily_history_matrix, daily_history_tls, sorted_day_keys

# =========================================================
# BONUS HARIAN TEAM LEADER (Summary Bonus TL)
# Skema insentif:
#  - Divisi 2-3 tim : wajib Rank 1 monthly DAN Rank 1 daily
#  - Divisi > 3 tim : wajib Rank 1/2 monthly DAN Rank 1/2 daily
#  - Divisi < 2 tim : tidak ada kompetisi -> tidak ada bonus
# Monthly = akumulasi file tanggal 1 s/d tanggal berjalan (upto_day).
# =========================================================
TL_BONUS_REGULER = {1: 40000, 2: 30000}
TL_BONUS_BA = {1: 50000, 2: 40000}

def calculate_tl_daily_bonus(history_matrix, history_tls, upto_day):
    """history_matrix: {(project, bucket, tl): {day: {"pen": x, "rec": y}}}
    Mengembalikan (list_ringkasan_bonus, dict_log_harian_per_TL)."""
    days = sorted({d for per_day in history_matrix.values() for d in per_day
                   if isinstance(d, int) and 1 <= d <= upto_day})

    cum = {}
    acc = {}
    logs = {}
    last_status = {}

    for d in days:
        # 1) Akumulasi monthly: file tgl 1 s/d d
        for k, per_day in history_matrix.items():
            v = per_day.get(d)
            if v:
                c = cum.setdefault(k, {"pen": 0.0, "rec": 0.0})
                c["pen"] += v["pen"]
                c["rec"] += v["rec"]

        # 2) Rank monthly per divisi (Project, Bucket)
        by_div_m = {}
        for k, c in cum.items():
            if c["pen"] > 0:
                by_div_m.setdefault((k[0], k[1]), []).append((k, c["rec"] / c["pen"] * 100.0))
        monthly_rank, div_size = {}, {}
        for div, lst in by_div_m.items():
            lst.sort(key=lambda x: (-x[1], str(x[0][2])))
            div_size[div] = len(lst)
            for i, (k, _) in enumerate(lst, 1):
                monthly_rank[k] = i

        # 3) Rank daily per divisi pada tanggal d
        by_div_d = {}
        for k, per_day in history_matrix.items():
            v = per_day.get(d)
            if v and v["pen"] > 0:
                by_div_d.setdefault((k[0], k[1]), []).append((k, v["rec"] / v["pen"] * 100.0))

        for div, lst in by_div_d.items():
            lst.sort(key=lambda x: (-x[1], str(x[0][2])))
            n_div = div_size.get(div, len(lst))          # total tim di divisi (basis monthly)
            max_rank = 1 if n_div <= 3 else 2            # batas rank yang lolos
            is_ba = "LD-BA" in str(div[0]).upper() or "LD-BA" in str(div[1]).upper()
            table = TL_BONUS_BA if is_ba else TL_BONUS_REGULER

            for rk_d, (k, rate) in enumerate(lst, 1):
                rk_m = monthly_rank.get(k)
                competing = n_div >= 2
                m_ok = competing and rk_m is not None and rk_m <= max_rank
                d_ok = competing and rk_d <= max_rank
                amt = table.get(rk_d, 0) if (m_ok and d_ok) else 0

                if m_ok:
                    st_m = "Lolos Rank #1" if max_rank == 1 else "Lolos Rank 1/2"
                else:
                    st_m = "Tidak Lolos Monthly"

                logs.setdefault(k, []).append({
                    "Tanggal": f"Tgl {d}",
                    "Project": k[0],
                    "Bucket": k[1],
                    "Recovery Rate (Hari Ini)": f"{rate:.2f}%",
                    "Rank Harian": f"#{rk_d} dari {len(lst)} Tim",
                    "Rank Monthly (Kumulatif)": f"#{rk_m} dari {n_div} Tim" if rk_m else "-",
                    "Status Monthly": st_m,
                    "Bonus TL Harian": f"Rp {amt:,}".replace(",", ".") if amt > 0 else "Rp 0",
                })
                last_status[k] = st_m

                if amt > 0:
                    a = acc.setdefault(k, {
                        "Nama TL": k[2], "Project": k[0], "Bucket": k[1],
                        "Perusahaan": history_tls.get(k, {}).get("perush", "-"),
                        "Hari Rank 1": 0, "Hari Rank 2": 0, "Total Bonus TL (Rp)": 0,
                    })
                    if rk_d == 1: a["Hari Rank 1"] += 1
                    elif rk_d == 2: a["Hari Rank 2"] += 1
                    a["Total Bonus TL (Rp)"] += amt

    rows = []
    for k, a in acc.items():
        rows.append({**a, "Status Monthly (Dinamis)": last_status.get(k, "-"), "_key": k})

    # Label log unik (jika nama TL sama muncul di >1 divisi, tambahkan project-bucket)
    name_count = {}
    for k in logs: name_count[k[2]] = name_count.get(k[2], 0) + 1
    logs_by_label = {}
    for k, lst in logs.items():
        label = k[2] if name_count[k[2]] == 1 else f"{k[2]} ({k[0]} - {k[1]})"
        logs_by_label[label] = lst
    for r in rows:
        k = r.pop("_key")
        r["_log_label"] = k[2] if name_count[k[2]] == 1 else f"{k[2]} ({k[0]} - {k[1]})"
    return rows, logs_by_label

def get_eligible_top_teams_with_rules(df_tl_daily_view):
    if df_tl_daily_view.empty:
        return set()
    tot_teams = len(df_tl_daily_view)
    if tot_teams >= 3:
        return set(df_tl_daily_view.loc[:1, "Nama TL"].tolist())
    elif tot_teams == 2 or tot_teams == 1:
        return set(df_tl_daily_view.loc[:0, "Nama TL"].tolist())
    return set()

def get_tl_wl_cutoff(total_teams):
    if total_teams <= 1: return 0
    elif total_teams in [2, 3, 4]: return 1
    elif total_teams == 5: return 2
    elif total_teams == 6: return 3
    else: return total_teams // 2

def calculate_warning_letter_data(df_period_all, periode_name=""):
    if df_period_all.empty: return pd.DataFrame(), pd.DataFrame()
    df_comp = df_period_all[df_period_all["Apakah Ikut Berkompetisi"] == "Ya"].copy()
    if df_comp.empty: return pd.DataFrame(), pd.DataFrame()

    wl_agents, wl_tls = [], []
    for (p, b), grp in df_comp.groupby(["Project", "Bucket"]):
        # Semua agen dalam file periode ikut dievaluasi (tanpa syarat >7 hari kerja)
        grp_ag = grp.copy()
        # Agen yang resign (Status Kerja di data_karyawan.xlsx = "Mengundurkan diri") tidak ikut ranking/WL
        if "Status Kerja" in grp_ag.columns:
            grp_ag = grp_ag[grp_ag["Status Kerja"].astype(str).str.strip().str.lower() != "resign"].reset_index(drop=True)
        if not grp_ag.empty:
            grp_ag["_tot_pen"] = grp_ag["Total Penambahan Hari Ini_Total"]
            grp_ag["_tot_rec"] = grp_ag["Total Penerimaan Hari Ini_Total"]
            grp_ag["_rate"] = (grp_ag["_tot_pen"] > 0).astype(int) * (
                grp_ag["_tot_rec"] / grp_ag["_tot_pen"].replace(0, 1) * 100
            )
            grp_ag = grp_ag.sort_values(by="_rate", ascending=False).reset_index(drop=True)
            total_ag = len(grp_ag)

            for idx, row_ag in grp_ag.iterrows():
                rank_ag = idx + 1
                pct_ag = rank_ag / total_ag if total_ag > 0 else 1.0

                if pct_ag > 0.70:
                    perush = str(row_ag.get("Perusahaan", "")).upper()
                    tl_nm = str(row_ag.get("Nama TL", "")).upper()
                    id_ag = str(row_ag.get("ID Agent", "")).upper()

                    if "PMPI05" in perush or "PMPI05" in tl_nm or "PMPI05" in id_ag:
                        wl_agents.append({
                            "Periode Evaluasi": periode_name,
                            "Project": p,
                            "Bucket": b,
                            "Rank": f"#{rank_ag}",
                            "Peringkat di Bucket": f"Rank #{rank_ag} dari {total_ag} Agen",
                            "Persentil Rank": f"Bottom {int(round((1 - pct_ag + (1/total_ag))*100))}%",
                            "Nama TL": row_ag.get("Nama TL", ""),
                            "ID Agent": row_ag.get("ID Agent", ""),
                            "Nama Pengguna": row_ag.get("Nama Pengguna", ""),
                            "Status Kerja": row_ag.get("Status Kerja", ""),
                            "Hari Kerja": row_ag.get("Hari Kerja", "-"),
                            "Total Penambahan (Periode)": format_num(row_ag["_tot_pen"], is_currency=True),
                            "Total Penerimaan (Periode)": format_num(row_ag["_tot_rec"], is_currency=True),
                            "Recovery Rate (%)": f"{row_ag['_rate']:.2f}%",
                            "Status WL": "⚠️ WL AGENT",
                        })

        tl_list = []
        for tl_name, tl_group in grp.groupby("Nama TL"):
            t_pen = tl_group["Total Penambahan Hari Ini_Total"].sum()
            t_rec = tl_group["Total Penerimaan Hari Ini_Total"].sum()
            t_rate = (t_rec / t_pen * 100) if t_pen > 0 else 0.0
            tl_list.append({
                "Project": p,
                "Bucket": b,
                "Nama TL": tl_name,
                "Perusahaan": tl_group.iloc[0].get("Perusahaan", ""),
                "Total Agent": len(tl_group),
                "_pen": t_pen,
                "_rec": t_rec,
                "_rate": t_rate,
            })

        df_tl_rank = pd.DataFrame(tl_list)
        if not df_tl_rank.empty:
            df_tl_rank = df_tl_rank.sort_values(by="_rate", ascending=False).reset_index(drop=True)
            total_teams = len(df_tl_rank)
            cutoff = get_tl_wl_cutoff(total_teams)

            if cutoff > 0:
                bottom_tls = df_tl_rank.tail(cutoff)
                for _, row_tl in bottom_tls.iterrows():
                    tl_nm = str(row_tl.get("Nama TL", "")).upper()
                    perush = str(row_tl.get("Perusahaan", "")).upper()

                    if "PMPI05" in tl_nm or "PMPI05" in perush:
                        actual_rank = df_tl_rank[df_tl_rank["Nama TL"] == row_tl["Nama TL"]].index[0] + 1
                        wl_tls.append({
                            "Periode Evaluasi": periode_name,
                            "Project": p,
                            "Bucket": b,
                            "Rank": f"#{actual_rank}",
                            "Peringkat di Bucket": f"Rank #{actual_rank} dari {total_teams} Tim",
                            "Nama TL": row_tl["Nama TL"],
                            "Perusahaan": row_tl["Perusahaan"],
                            "Total Agent": row_tl["Total Agent"],
                            "Total Penambahan (Periode)": format_num(row_tl["_pen"], is_currency=True),
                            "Total Penerimaan (Periode)": format_num(row_tl["_rec"], is_currency=True),
                            "Recovery Rate (%)": f"{row_tl['_rate']:.2f}%",
                            "Status WL": "🚨 WL TL",
                        })

    return pd.DataFrame(wl_agents), pd.DataFrame(wl_tls)

def render_agent_split_tables(target_agents_df, title_text=None):
    if title_text:
        st.markdown(f'<div class="clean-group-title">{title_text}</div>', unsafe_allow_html=True)

    rows_m = []
    rows_d = []
    for _, r in target_agents_df.iterrows():
        st_kerja = r.get("Status Kerja", "Aktif")
        h_kerja = r.get("Hari Kerja", "-")

        pen_m = r["Total Penambahan Hari Ini_Total"]
        rec_m = r["Total Penerimaan Hari Ini_Total"]
        rate_m = (rec_m / pen_m * 100) if pen_m > 0 else 0.0

        rows_m.append({
            "Project": r.get("Project", ""),
            "Bucket": r.get("Bucket", ""),
            "Nama TL": r.get("Nama TL", ""),
            "ID Agent": r.get("ID Agent", ""),
            "Nama Pengguna": r.get("Nama Pengguna", ""),
            "Status Kerja": st_kerja,
            "Hari Kerja": h_kerja,
            "_tot_pen": pen_m,
            "Total Penambahan (Monthly)": format_num(pen_m, is_currency=True),
            "Total Penerimaan (Monthly)": format_num(rec_m, is_currency=True),
            "_rate_num": rate_m,
            "Recovery Rate (%)": f"{rate_m:.2f}%",
        })

        if r.get("Is Active Today", False):
            pen_d = r["Total Penambahan Hari Ini_Daily"]
            rec_d = r["Total Penerimaan Hari Ini_Daily"]
            rate_d = (rec_d / pen_d * 100) if pen_d > 0 else 0.0

            rows_d.append({
                "ID Agent": r.get("ID Agent", ""),
                "Nama Pengguna": r.get("Nama Pengguna", ""),
                "Status Kerja": st_kerja,
                "Hari Kerja": h_kerja,
                "_daily_pen": pen_d,
                "Penambahan (Hari Ini)": format_num(pen_d, is_currency=True),
                "Penerimaan (Hari Ini)": format_num(rec_d, is_currency=True),
                "_rate_num": rate_d,
                "Recovery Rate (Hari Ini)": f"{rate_d:.2f}%",
                "Jumlah Panggilan": f"{r['Jumlah Panggilan_Daily']:.2f}",
                "Waktu Kerja Rata-rata": f"{r['Waktu Kerja Rata-rata_Daily']:.2f}",
                "Jumlah SMS": f"{r['Jumlah SMS_Daily']:.2f}",
                "Jumlah Pengiriman Template WABA": f"{r['Jumlah Pengiriman Template WABA_Daily']:.2f}",
            })

    df_am = pd.DataFrame(rows_m)
    if not df_am.empty:
        df_am = df_am.sort_values(by="_rate_num", ascending=False).reset_index(drop=True)
        total_n = len(df_am)
        gaps, gaps_amt, intervals = ["-"], ["-"], [get_ranking_interval(1, total_n)]
        for i in range(1, total_n):
            diff = df_am.loc[i - 1, "_rate_num"] - df_am.loc[i, "_rate_num"]
            pen_c = df_am.loc[i, "_tot_pen"]
            if diff > 0 and pen_c > 0:
                gaps.append(f"+{diff:.2f}%")
                gaps_amt.append(f"-{format_num((diff / 100.0) * pen_c, is_currency=True)}")
            else:
                gaps.append("0.00%")
                gaps_amt.append("-")
            intervals.append(get_ranking_interval(i + 1, total_n))

        df_am["Gap"] = gaps
        df_am["Gap Amount"] = gaps_amt
        df_am["Ranking Interval"] = intervals
        df_am["Rank"] = [f"#{i+1}" for i in range(total_n)]
        cols_am = ["Rank", "Ranking Interval", "Project", "Bucket", "Nama TL", "ID Agent", "Nama Pengguna", "Status Kerja", "Hari Kerja", "Total Penambahan (Monthly)", "Total Penerimaan (Monthly)", "Recovery Rate (%)", "Gap", "Gap Amount"]
        df_am = df_am[cols_am]

    df_ad = pd.DataFrame(rows_d)
    if not df_ad.empty:
        df_ad = df_ad.sort_values(by="_rate_num", ascending=False).reset_index(drop=True)
        total_nd = len(df_ad)
        gaps_d, gaps_amt_d, intervals_d = ["-"], ["-"], [get_ranking_interval(1, total_nd)]
        for i in range(1, total_nd):
            diff_d = df_ad.loc[i - 1, "_rate_num"] - df_ad.loc[i, "_rate_num"]
            pen_dc = df_ad.loc[i, "_daily_pen"]
            if diff_d > 0 and pen_dc > 0:
                gaps_d.append(f"+{diff_d:.2f}%")
                gaps_amt_d.append(f"-{format_num((diff_d / 100.0) * pen_dc, is_currency=True)}")
            else:
                gaps_d.append("0.00%")
                gaps_amt_d.append("-")
            intervals_d.append(get_ranking_interval(i + 1, total_nd))

        df_ad["Gap"] = gaps_d
        df_ad["Gap Amount"] = gaps_amt_d
        df_ad["Ranking Interval"] = intervals_d
        df_ad["Rank"] = [f"#{i+1}" for i in range(total_nd)]
        cols_ad = ["Rank", "Ranking Interval", "ID Agent", "Nama Pengguna", "Status Kerja", "Hari Kerja", "Penambahan (Hari Ini)", "Penerimaan (Hari Ini)", "Recovery Rate (Hari Ini)", "Gap", "Gap Amount", "Jumlah Panggilan", "Waktu Kerja Rata-rata", "Jumlah SMS", "Jumlah Pengiriman Template WABA"]
        df_ad = df_ad[cols_ad]

    col_left, col_right = st.columns([1, 1], gap="small")
    with col_left:
        st.markdown('<div class="section-banner-title">Agent Bulanan (月度坐席绩效)</div>', unsafe_allow_html=True)
        if not df_am.empty:
            display_full_table(translate_columns(df_am))
        else:
            st.info("Tidak ada data bulanan.")
    with col_right:
        st.markdown('<div class="section-banner-title tl">Agent Harian (今日实时绩效 - Khusus Hadir)</div>', unsafe_allow_html=True)
        if not df_ad.empty:
            display_full_table(translate_columns(df_ad))
        else:
            st.caption("Tidak ada agen yang terdistribusi pada file daily hari ini.")

def render_agent_bucket_tabs(df_agent_source):
    if df_agent_source.empty:
        st.info("Tidak ada data agen.")
        return

    sub_tabs = st.tabs([label for label, _, _ in TARGET_BUCKETS])
    for tab, (tab_label, b_filter, p_filter) in zip(sub_tabs, TARGET_BUCKETS):
        with tab:
            if b_filter and p_filter:
                filtered_df = df_agent_source[(df_agent_source["Bucket"] == b_filter) & (df_agent_source["Project"] == p_filter) & (df_agent_source["Apakah Ikut Berkompetisi"] == "Ya")]
                if filtered_df.empty:
                    st.info("Tidak ada data agen pada bucket ini.")
                    continue
                render_agent_split_tables(filtered_df)
            else:
                projects = sorted(df_agent_source["Project"].dropna().unique().tolist())
                for p in projects:
                    p_df = df_agent_source[df_agent_source["Project"] == p]
                    p_buckets = sorted(p_df["Bucket"].dropna().unique().tolist())
                    for b in p_buckets:
                        b_df = p_df[p_df["Bucket"] == b]
                        if b_df.empty: continue
                        render_agent_split_tables(b_df, f"Project: {p} &nbsp;|&nbsp; Bucket: {b} ({len(b_df)} Total Agent)")


@heavy
def compute_agent_bonus_summary(bonus_days):
    """Akumulasi bonus agen per hari + log harian transparan (di-cache lintas rerun)."""
    agent_bonus_accumulator = {}
    agent_daily_logs = {}  # id_agent -> list log harian (khusus agen PMPI05)

    for d_key in bonus_days:
        files_d = daily_absen_files_dict.get(d_key, [])
        df_d_list = [read_excel_standard(fp) for fp in files_d if not read_excel_standard(fp).empty]
        if not df_d_list: continue
        df_d_day = pd.concat(df_d_list, ignore_index=True)

        day_tl_perf = {}
        for _, r in df_d_day.iterrows():
            id_raw = normalize_clean(r.get("Nama Pengguna", ""))
            nm_raw = normalize_clean(r.get("Nama", ""))
            proj_src = r.get("_source_project", "")
            p_cat = "SK" if "SK" in proj_src else "LD"
            acc_k = id_raw if id_raw else nm_raw
            if not acc_k: continue
            k_info = karyawan_dict.get((acc_k, p_cat)) or karyawan_dict.get((nm_raw, p_cat)) or {}
            tl_v = k_info.get("Nama TL", "Unknown")
            b_v = k_info.get("Bucket", "Unknown")
            p_v = k_info.get("Project", proj_src)
            is_c, _ = get_master_status(tl_v, b_v, p_v)
            if is_c != "Ya": continue
            pen_v = clean_numeric(r.get("Total Penambahan Hari Ini", 0))
            rec_v = clean_numeric(r.get("Total Penerimaan Hari Ini", 0))
            if pen_v > 0:
                k_t_key = (p_v, b_v, tl_v)
                day_tl_perf.setdefault(k_t_key, {"pen": 0.0, "rec": 0.0})
                day_tl_perf[k_t_key]["pen"] += pen_v
                day_tl_perf[k_t_key]["rec"] += rec_v

        eligible_tls_today_by_div = {}
        tls_by_div_dict = {}
        for (p_d, b_d, tl_d), vals in day_tl_perf.items():
            rate_t = (vals["rec"] / vals["pen"] * 100.0) if vals["pen"] > 0 else 0.0
            tls_by_div_dict.setdefault((p_d, b_d), []).append((tl_d, rate_t))

        for (p_d, b_d), lst in tls_by_div_dict.items():
            lst_sorted = sorted(lst, key=lambda x: x[1], reverse=True)
            tot_teams_div = len(lst_sorted)
            if tot_teams_div >= 3:
                eligible_tls_today_by_div[(p_d, b_d)] = set([item[0] for item in lst_sorted[:2]])
            elif tot_teams_div in [1, 2]:
                eligible_tls_today_by_div[(p_d, b_d)] = set([item[0] for item in lst_sorted[:1]])
            else:
                eligible_tls_today_by_div[(p_d, b_d)] = set()

        div_agents_day = {}
        for _, r in df_d_day.iterrows():
            id_raw = normalize_clean(r.get("Nama Pengguna", ""))
            nm_raw = normalize_clean(r.get("Nama", ""))
            proj_src = r.get("_source_project", "")
            p_cat = "SK" if "SK" in proj_src else "LD"
            acc_k = id_raw if id_raw else nm_raw
            if not acc_k: continue
            k_info = karyawan_dict.get((acc_k, p_cat)) or karyawan_dict.get((nm_raw, p_cat)) or {}
            tl_v = k_info.get("Nama TL", "Unknown")
            b_v = k_info.get("Bucket", "Unknown")
            p_v = k_info.get("Project", proj_src)
            is_c, perush_m = get_master_status(tl_v, b_v, p_v)
            if is_c != "Ya": continue
            pen_v = clean_numeric(r.get("Total Penambahan Hari Ini", 0))
            rec_v = clean_numeric(r.get("Total Penerimaan Hari Ini", 0))
            if pen_v > 0:
                r_num = (rec_v / pen_v * 100.0)
                div_agents_day.setdefault((p_v, b_v), []).append({
                    "id_agent": k_info.get("ID_Akun_Resmi", id_raw),
                    "nama": k_info.get("Nama_Orang_Resmi", nm_raw),
                    "tl": tl_v,
                    "perusahaan": perush_m,
                    "pen": pen_v,
                    "rec": rec_v,
                    "rate": r_num
                })

        for (p_d, b_d), ag_list in div_agents_day.items():
            ag_list_sorted = sorted(ag_list, key=lambda x: x["rate"], reverse=True)
            tot_ag_div = len(ag_list_sorted)
            is_ba_div = (p_d == "LD-BA" or b_d == "LD-BA" or "LD-BA" in str(p_d).upper())
            eligible_set_div = eligible_tls_today_by_div.get((p_d, b_d), set())

            for idx_ag, ag_item in enumerate(ag_list_sorted):
                rk_ag = idx_ag + 1
                pct_ag = rk_ag / tot_ag_div if tot_ag_div > 0 else 1.0

                is_mpt05 = ("PMPI05" in ag_item["tl"].upper()) or ("PMPI05" in ag_item["perusahaan"].upper()) or ("PMPI05" in ag_item["id_agent"].upper())
                is_t_top = (ag_item["tl"] in eligible_set_div)

                bonus_amt = 0
                if is_mpt05 and is_t_top:
                    if pct_ag <= 0.10:
                        bonus_amt = 50000 if is_ba_div else 40000
                    elif pct_ag <= 0.20:
                        bonus_amt = 40000 if is_ba_div else 30000

                if is_mpt05:
                    agent_daily_logs.setdefault(ag_item["id_agent"], []).append({
                        "Tanggal": f"Tgl {d_key}",
                        "Project": p_d,
                        "Bucket": b_d,
                        "Nama TL": ag_item["tl"],
                        "Penambahan (Hari Ini)": format_num(ag_item["pen"], is_currency=True),
                        "Penerimaan (Hari Ini)": format_num(ag_item["rec"], is_currency=True),
                        "Recovery Rate (%)": f"{ag_item['rate']:.2f}%",
                        "Rank Harian": f"#{rk_ag} dari {tot_ag_div}",
                        "Status Tim": "Lolos Top Team" if is_t_top else "Tidak Lolos Top Team",
                        "Bonus Harian": f"Rp {bonus_amt:,}".replace(",", ".") if bonus_amt > 0 else "Rp 0",
                    })

                if bonus_amt > 0:
                    ag_key = ag_item["id_agent"]
                    if ag_key not in agent_bonus_accumulator:
                        agent_bonus_accumulator[ag_key] = {
                            "ID Agent": ag_key,
                            "Nama Agent": ag_item["nama"],
                            "Nama TL": ag_item["tl"],
                            "Project": p_d,
                            "Bucket": b_d,
                            "Hari Eligible": 0,
                            "Total Bonus (Rp)": 0,
                        }
                    agent_bonus_accumulator[ag_key]["Hari Eligible"] += 1
                    agent_bonus_accumulator[ag_key]["Total Bonus (Rp)"] += bonus_amt
    return agent_bonus_accumulator, agent_daily_logs


WEEKLY_DIV_ORDER = {("SK", "S1"): 0, ("SK", "D0"): 1, ("LD", "S1"): 2, ("LD-BA", "S1"): 3, ("LD", "S0"): 4, ("LD-C", "C"): 5}

@heavy
def compute_weekly_bonus_raw(weekly_days_valid):
    """Agregasi weekly bonus (di-cache lintas rerun)."""
    MIN_HARI_KERJA_WEEKLY = 5  # minimal hari kerja dalam periode weekly agar eligible bonus mingguan
    weekly_agent_accum = {}
    attendance_days = {}  # (id_agent, project, bucket) -> set tanggal agen muncul di file harian

    for d_key in weekly_days_valid:
        files_d = daily_absen_files_dict.get(d_key, [])
        df_d_list = [read_excel_standard(fp) for fp in files_d if not read_excel_standard(fp).empty]
        if not df_d_list: continue
        df_d_wk = pd.concat(df_d_list, ignore_index=True)

        for _, r in df_d_wk.iterrows():
            id_raw = normalize_clean(r.get("Nama Pengguna", ""))
            nm_raw = normalize_clean(r.get("Nama", ""))
            proj_src = r.get("_source_project", "")
            p_cat = "SK" if "SK" in proj_src else "LD"
            acc_k = id_raw if id_raw else nm_raw
            if not acc_k: continue
            k_info = karyawan_dict.get((acc_k, p_cat)) or karyawan_dict.get((nm_raw, p_cat)) or {}
            tl_v = k_info.get("Nama TL", "Unknown")
            b_v = k_info.get("Bucket", "Unknown")
            p_v = k_info.get("Project", proj_src)
            is_c, perush_m = get_master_status(tl_v, b_v, p_v)
            if is_c != "Ya": continue

            pen_v = clean_numeric(r.get("Total Penambahan Hari Ini", 0))
            rec_v = clean_numeric(r.get("Total Penerimaan Hari Ini", 0))

            # Absensi: nama agen muncul di file tanggal tsb = masuk kerja hari itu
            attendance_days.setdefault((k_info.get("ID_Akun_Resmi", id_raw), p_v, b_v), set()).add(d_key)

            if pen_v > 0:
                ag_key = (k_info.get("ID_Akun_Resmi", id_raw), p_v, b_v)
                if ag_key not in weekly_agent_accum:
                    weekly_agent_accum[ag_key] = {
                        "ID Agent": k_info.get("ID_Akun_Resmi", id_raw),
                        "Nama Agent": k_info.get("Nama_Orang_Resmi", nm_raw),
                        "Nama TL": tl_v,
                        "Project": p_v,
                        "Bucket": b_v,
                        "Perusahaan": perush_m,
                        "pen": 0.0,
                        "rec": 0.0,
                    }
                weekly_agent_accum[ag_key]["pen"] += pen_v
                weekly_agent_accum[ag_key]["rec"] += rec_v

    for ag_k, meta in weekly_agent_accum.items():
        meta["hari_kerja"] = len(attendance_days.get(ag_k, ()))

    wk_tl_accum = {}
    for ag_k, meta in weekly_agent_accum.items():
        t_key = (meta["Project"], meta["Bucket"], meta["Nama TL"])
        wk_tl_accum.setdefault(t_key, {"pen": 0.0, "rec": 0.0})
        wk_tl_accum[t_key]["pen"] += meta["pen"]
        wk_tl_accum[t_key]["rec"] += meta["rec"]

    wk_eligible_tls = set()
    wk_tls_by_div = {}
    for (p_d, b_d, tl_d), vals in wk_tl_accum.items():
        rate_t = (vals["rec"] / vals["pen"] * 100.0) if vals["pen"] > 0 else 0.0
        wk_tls_by_div.setdefault((p_d, b_d), []).append((tl_d, rate_t))

    for (p_d, b_d), lst in wk_tls_by_div.items():
        lst_sorted = sorted(lst, key=lambda x: x[1], reverse=True)
        tot_teams_div = len(lst_sorted)
        if tot_teams_div == 3:
            for t_n, _ in lst_sorted[:2]:
                wk_eligible_tls.add((p_d, b_d, t_n))
        elif 4 <= tot_teams_div <= 7:
            for t_n, _ in lst_sorted[:2]:
                wk_eligible_tls.add((p_d, b_d, t_n))
        elif tot_teams_div in [1, 2]:
            for t_n, _ in lst_sorted[:1]:
                wk_eligible_tls.add((p_d, b_d, t_n))

    # --- Tabel Performance Team Leader untuk periode weekly terpilih (sumber: file harian DailyRawdata_absen) ---
    wk_tl_meta = {}
    for ag_k, meta in weekly_agent_accum.items():
        tm = wk_tl_meta.setdefault((meta["Project"], meta["Bucket"], meta["Nama TL"]), {"perush": meta["Perusahaan"], "n": 0})
        tm["n"] += 1

    weekly_tl_rows = []
    for (p_d, b_d), lst in wk_tls_by_div.items():
        lst_sorted = sorted(lst, key=lambda x: x[1], reverse=True)
        prev_rate = None
        for i_t, (tl_d, rate_t) in enumerate(lst_sorted):
            vals = wk_tl_accum[(p_d, b_d, tl_d)]
            if prev_rate is None:
                gap_pct, gap_amt = "-", "-"
            else:
                diff = prev_rate - rate_t
                if diff > 0 and vals["pen"] > 0:
                    gap_pct = f"+{diff:.2f}%"
                    gap_amt = f"-{format_num((diff / 100.0) * vals['pen'], is_currency=True)}"
                else:
                    gap_pct, gap_amt = "0.00%", "-"
            prev_rate = rate_t
            weekly_tl_rows.append({
                "_div_ord": WEEKLY_DIV_ORDER.get((p_d, b_d), 99),
                "_rate_num": rate_t,
                "Rank": f"#{i_t + 1}",
                "Project": p_d,
                "Bucket": b_d,
                "Nama TL": tl_d,
                "Perusahaan": wk_tl_meta.get((p_d, b_d, tl_d), {}).get("perush", ""),
                "Total Agent Hadir": wk_tl_meta.get((p_d, b_d, tl_d), {}).get("n", 0),
                "Total Penambahan (Periode)": format_num(vals["pen"], is_currency=True),
                "Total Penerimaan (Periode)": format_num(vals["rec"], is_currency=True),
                "Recovery Rate (Periode)": f"{rate_t:.2f}%",
                "Gap": gap_pct,
                "Gap Amount": gap_amt,
                "Status Tim": "Eligible" if (p_d, b_d, tl_d) in wk_eligible_tls else "Ineligible",
            })
    weekly_tl_rows.sort(key=lambda r: (r["_div_ord"], -r["_rate_num"]))

    wk_ag_list = []
    for ag_k, meta in weekly_agent_accum.items():
        rate_a = (meta["rec"] / meta["pen"] * 100.0) if meta["pen"] > 0 else 0.0
        wk_ag_list.append({**meta, "rate": rate_a})

    div_wk_agents = {}
    for ag_item in wk_ag_list:
        div_wk_agents.setdefault((ag_item["Project"], ag_item["Bucket"]), []).append(ag_item)

    eligible_weekly_rows = []
    for (p_d, b_d), ags in div_wk_agents.items():
        ags_sorted = sorted(ags, key=lambda x: x["rate"], reverse=True)
        tot_div_ag = len(ags_sorted)
        is_ba_div = (p_d == "LD-BA" or b_d == "LD-BA" or "LD-BA" in str(p_d).upper())

        for idx_a, ag_item in enumerate(ags_sorted):
            rk_a = idx_a + 1
            pct_a = rk_a / tot_div_ag if tot_div_ag > 0 else 1.0

            is_mpt05 = ("PMPI05" in ag_item["Nama TL"].upper()) or ("PMPI05" in ag_item["Perusahaan"].upper()) or ("PMPI05" in ag_item["ID Agent"].upper())
            is_team_eligible = ((ag_item["Project"], ag_item["Bucket"], ag_item["Nama TL"]) in wk_eligible_tls)
            is_top10 = (pct_a <= 0.10)

            hari_kerja_w = ag_item.get("hari_kerja", 0)
            status_w = "Ineligible"
            if is_mpt05 and is_team_eligible and is_top10 and hari_kerja_w >= MIN_HARI_KERJA_WEEKLY:
                bonus_w_amt = 150000 if is_ba_div else 100000
                status_w = f"Eligible (Rp {bonus_w_amt:,})".replace(",", ".")

            eligible_weekly_rows.append({
                "ID Agent": ag_item["ID Agent"],
                "Nama Agent": ag_item["Nama Agent"],
                "Nama TL": ag_item["Nama TL"],
                "Project": ag_item["Project"],
                "Bucket": ag_item["Bucket"],
                "Ranking Interval": get_ranking_interval(rk_a, tot_div_ag),
                "Recovery Rate (Periode)": f"{ag_item['rate']:.2f}%",
                "_rate_num": ag_item["rate"],
                "Total Hari Kerja": f"{hari_kerja_w} Hari",
                "Weekly Status": status_w,
            })
    return weekly_agent_accum, eligible_weekly_rows, weekly_tl_rows


@heavy
def compute_productivity_rows(daily_file_list):
    daily_dfs_prod = []
    for f in daily_file_list:
        try:
            df_temp = _read_excel_raw(f, _mtime(f)).copy()
            fname = os.path.basename(f).upper()
            df_temp["_source_project"] = "SK" if "SK" in fname else "LD"
            daily_dfs_prod.append(df_temp)
        except Exception:
            pass
    if not daily_dfs_prod:
        return None
    df_daily_raw = pd.concat(daily_dfs_prod, ignore_index=True)
    agent_productivity_list = []
    for _, r in df_daily_raw.iterrows():
        id_raw = str(r.get("Nama Pengguna", "")).strip()
        nm_raw = str(r.get("Nama", "")).strip()
        proj_src = r.get("_source_project", "")
        p_cat = "SK" if "SK" in proj_src else "LD"

        id_clean = normalize_clean(id_raw)
        nm_clean = normalize_clean(nm_raw)

        k_info = karyawan_dict.get((id_clean, p_cat)) or karyawan_dict.get((nm_clean, p_cat)) or karyawan_dict.get((id_clean, proj_src)) or {}
        tl_name = k_info.get("Nama TL", "Unknown")
        bucket_name = k_info.get("Bucket", "Unknown")
        proj_name = k_info.get("Project", proj_src)
        perusahaan_name = k_info.get("Perusahaan", "")

        is_mpt05 = ("PMPI05" in tl_name.upper()) or ("PMPI05" in id_clean) or ("PMPI05" in perusahaan_name.upper())
        if not is_mpt05:
            continue

        pen_hari_ini = clean_numeric(r.get("Total Penambahan Hari Ini", 0))
        rec_hari_ini = clean_numeric(r.get("Total Penerimaan Hari Ini", 0))
        rec_rate = (rec_hari_ini / pen_hari_ini * 100.0) if pen_hari_ini > 0 else 0.0

        tot_data_today = clean_numeric(r.get("Jumlah total data hari ini", 0))
        jml_calls = clean_numeric(r.get("Jumlah Panggilan", 0))
        jml_calls_success = clean_numeric(r.get("Jumlah Panggilan Berhasil", 0))
        # Connected Rate diambil LANGSUNG dari kolom "Tingkat Keberhasilan Panggilan" (mis. "4.29%" -> 4.29)
        if "Tingkat Keberhasilan Panggilan" in r.index and not pd.isna(r.get("Tingkat Keberhasilan Panggilan")):
            connected_rate = clean_numeric(r.get("Tingkat Keberhasilan Panggilan", 0))
        else:
            connected_rate = (jml_calls_success / jml_calls * 100.0) if jml_calls > 0 else 0.0

        work_time = clean_numeric(r.get("Waktu Kerja Rata-rata", 0))
        jml_sms = clean_numeric(r.get("Jumlah SMS", 0))
        waba_sent = clean_numeric(r.get("Jumlah Pengiriman Template WABA", 0))

        agent_productivity_list.append({
            "Project": proj_name,
            "Bucket": bucket_name,
            "Nama TL": tl_name,
            "ID Agent": k_info.get("ID_Akun_Resmi", id_raw),
            "Nama Agent": k_info.get("Nama_Orang_Resmi", nm_raw),
            "Total_Data": tot_data_today,
            "Calls": jml_calls,
            "Calls_Success": jml_calls_success,
            "Connected_Rate": connected_rate,
            "Work_Time": work_time,
            "SMS": jml_sms,
            "WABA": waba_sent,
            "Penambahan": pen_hari_ini,
            "Penerimaan": rec_hari_ini,
            "Rec_Rate": rec_rate,
        })

    return agent_productivity_list

@heavy
def compute_daily_agent_matrix(day_keys):
    """Recovery rate harian per agen PMPI05 (kolom Tgl 1..N) + ranking interval kumulatif bulan berjalan."""
    per_agent = {}   # ag_key -> {"meta": {...}, "days": {day: [pen, rec]}}
    for d_key in day_keys:
        dfs = []
        for fp in daily_absen_files_dict.get(d_key, []):
            dfx = read_excel_standard(fp)
            if not dfx.empty: dfs.append(dfx)
        if not dfs: continue
        df_d = pd.concat(dfs, ignore_index=True)
        n_d = len(df_d)
        col_id = df_d["Nama Pengguna"].tolist() if "Nama Pengguna" in df_d.columns else [""] * n_d
        col_nm = df_d["Nama"].tolist() if "Nama" in df_d.columns else [""] * n_d
        col_src = df_d["_source_project"].tolist() if "_source_project" in df_d.columns else ["SK"] * n_d
        col_pen = df_d["Total Penambahan Hari Ini"].tolist()
        col_rec = df_d["Total Penerimaan Hari Ini"].tolist()

        for id_v, nm_v, src_v, pen_v, rec_v in zip(col_id, col_nm, col_src, col_pen, col_rec):
            id_raw = normalize_clean(id_v)
            nm_raw = normalize_clean(nm_v)
            acc_k = id_raw if id_raw else nm_raw
            if not acc_k: continue
            p_cat = "SK" if "SK" in str(src_v) else "LD"
            k_info = karyawan_dict.get((acc_k, p_cat)) or karyawan_dict.get((nm_raw, p_cat)) or {}
            tl_v = k_info.get("Nama TL", "Unknown")
            b_v = k_info.get("Bucket", "Unknown")
            p_v = k_info.get("Project", src_v)
            is_c, perush_m = get_master_status(tl_v, b_v, p_v)
            if is_c != "Ya": continue

            ag_id = k_info.get("ID_Akun_Resmi", str(id_v).strip())
            ag_key = (ag_id, p_v, b_v)
            ent = per_agent.get(ag_key)
            if ent is None:
                ent = {"meta": {
                    "Project": p_v, "Bucket": b_v, "Nama TL": tl_v, "ID Agent": ag_id,
                    "Nama Pengguna": k_info.get("Nama_Orang_Resmi", str(nm_v).strip()),
                    "Status Kerja": k_info.get("Status Kerja", "Aktif"),
                    "mpt05": ("PMPI05" in str(tl_v).upper()) or ("PMPI05" in str(perush_m).upper()) or ("PMPI05" in str(ag_id).upper()),
                }, "days": {}}
                per_agent[ag_key] = ent
            cell = ent["days"].setdefault(d_key, [0.0, 0.0])
            cell[0] += float(pen_v); cell[1] += float(rec_v)

    # Ranking interval: kumulatif bulan berjalan, dibandingkan dengan SEMUA agen kompetisi di divisi yang sama
    div_rates = {}
    totals = {}
    for ag_key, ent in per_agent.items():
        tp = sum(v[0] for v in ent["days"].values()); tr = sum(v[1] for v in ent["days"].values())
        totals[ag_key] = (tp, tr)
        if tp > 0:
            div_rates.setdefault((ent["meta"]["Project"], ent["meta"]["Bucket"]), []).append((ag_key, tr / tp * 100.0))
    rank_map = {}
    for dv, lst in div_rates.items():
        lst.sort(key=lambda x: x[1], reverse=True)
        for i_r, (ag_key, _) in enumerate(lst):
            rank_map[ag_key] = (i_r + 1, len(lst))

    # Rata-rata recovery rate per divisi per hari (semua agen kompetisi dengan penambahan > 0)
    _acc = {}
    for ag_key, ent in per_agent.items():
        dk = (ent["meta"]["Project"], ent["meta"]["Bucket"])
        for d_k, (pp, rr) in ent["days"].items():
            if pp > 0:
                _acc.setdefault(dk, {}).setdefault(d_k, []).append(rr / pp * 100.0)
    div_avgs = {dk: {d_k: sum(v) / len(v) for d_k, v in dd.items()} for dk, dd in _acc.items()}

    rows = []
    for ag_key, ent in per_agent.items():
        m = ent["meta"]
        if not m["mpt05"]: continue
        tp, tr = totals[ag_key]
        rate = (tr / tp * 100.0) if tp > 0 else 0.0
        rk = rank_map.get(ag_key)
        row = {
            "_div_ord": WEEKLY_DIV_ORDER.get((m["Project"], m["Bucket"]), 99),
            "_rate_num": rate,
            "Ranking Interval": get_ranking_interval(rk[0], rk[1]) if rk else "-",
            "Project": m["Project"], "Bucket": m["Bucket"], "Nama TL": m["Nama TL"],
            "ID Agent": m["ID Agent"], "Nama Pengguna": m["Nama Pengguna"],
            "Status Kerja": m["Status Kerja"],
            "Hari Kerja": f"{len(ent['days'])} Hari",
            "Recovery Rate": f"{rate:.2f}%",
        }
        for d_k, (pp, rr) in ent["days"].items():
            r_day = (rr / pp * 100.0) if pp > 0 else 0.0
            txt_day = f"{r_day:.2f}%"
            avg_day = div_avgs.get((m["Project"], m["Bucket"]), {}).get(d_k)
            # Merah jika di bawah rata-rata divisinya pada hari tsb
            if avg_day is not None and r_day < avg_day:
                txt_day = f'<span style="color: #dc2626; font-weight: 700;">{txt_day}</span>'
            row[f"Tgl {d_k}"] = txt_day
        rows.append(row)
    rows.sort(key=lambda r: (r["_div_ord"], -r["_rate_num"]))
    return rows, div_avgs


@heavy
def build_daily_master_agents(selected_day_key):
    """Baris agen untuk satu tanggal (di-cache lintas rerun). None bila file tidak terbaca."""
    daily_dfs_loaded = []
    for f_path in daily_absen_files_dict.get(selected_day_key, []):
        df_f = read_excel_standard(f_path)
        if not df_f.empty:
            daily_dfs_loaded.append(df_f)
    if not daily_dfs_loaded:
        return None
    df_daily_file_all = pd.concat(daily_dfs_loaded, ignore_index=True)

    agent_daily_rows = []
    for _, r in df_daily_file_all.iterrows():
        id_raw = str(r.get("Nama Pengguna", "")).strip()
        nm_raw = str(r.get("Nama", "")).strip()
        proj_src = r.get("_source_project", "")
        p_cat = "SK" if "SK" in proj_src else "LD"

        id_clean = normalize_clean(id_raw)
        nm_clean = normalize_clean(nm_raw)
        acc_k = id_clean if id_clean else nm_clean
        if not acc_k: continue

        k_info = karyawan_dict.get((acc_k, p_cat)) or karyawan_dict.get((nm_clean, p_cat)) or karyawan_dict.get((acc_k, proj_src)) or {}
        tl_val = k_info.get("Nama TL", "Unknown")
        buck_val = k_info.get("Bucket", "Unknown")
        proj_val = k_info.get("Project", proj_src)
        st_kerja = k_info.get("Status Kerja", "Aktif")

        is_comp, perush_master = get_master_status(tl_val, buck_val, proj_val)
        if is_comp != "Ya":
            continue

        pen_hari_ini = clean_numeric(r.get("Total Penambahan Hari Ini", 0))
        rec_hari_ini = clean_numeric(r.get("Total Penerimaan Hari Ini", 0))

        if pen_hari_ini > 0:
            rate_d = (rec_hari_ini / pen_hari_ini * 100.0)

            proj_bucket_cat = "SK" if p_cat == "SK" or "SK" in str(proj_val).upper() else "LD"
            w_days = agent_workdays_map.get((id_clean, proj_bucket_cat), 0)
            if w_days == 0:
                w_days = agent_workdays_map.get((nm_clean, proj_bucket_cat), 0)

            agent_daily_rows.append({
                "Project": proj_val,
                "Bucket": buck_val,
                "Nama TL": tl_val,
                "Perusahaan": perush_master,
                "ID Agent": k_info.get("ID_Akun_Resmi", id_raw),
                "Nama Pengguna": k_info.get("Nama_Orang_Resmi", nm_raw),
                "Status Kerja": st_kerja,
                "Hari Kerja": f"{w_days} Hari" if w_days > 0 else "-",
                "_daily_pen": pen_hari_ini,
                "_daily_rec": rec_hari_ini,
                "_rate_num": rate_d,
                "Penambahan (Hari Ini)": format_num(pen_hari_ini, is_currency=True),
                "Penerimaan (Hari Ini)": format_num(rec_hari_ini, is_currency=True),
                "Recovery Rate (Hari Ini)": f"{rate_d:.2f}%",
                "Jumlah Panggilan": f"{clean_numeric(r.get('Jumlah Panggilan', 0)):.2f}",
                "Waktu Kerja Rata-rata": f"{clean_numeric(r.get('Waktu Kerja Rata-rata', 0)):.2f}",
                "Jumlah SMS": f"{clean_numeric(r.get('Jumlah SMS', 0)):.2f}",
                "Jumlah Pengiriman Template WABA": f"{clean_numeric(r.get('Jumlah Pengiriman Template WABA', 0)):.2f}",
            })
    return pd.DataFrame(agent_daily_rows)


MAIN_TAB_LABELS = [
    "Summary Weekly & Monthly",
    "Team Performance",
    "Daily Performance",
    "Daily Performance Agents",
    "Performance Agent (>7 Hari Kerja)",
    "Performance Agent (<=7 Hari Kerja)",
    "Komposisi Agent (Baru vs Lama)",
    "Schedule Training Team Leader",
    "Productivity Agents",
    "Warning Letter",
    "Track Record Performance Agents",
    "Track Record Performance TL",
    "Track Record Performance Gabungan",
    "Template Penagihan",
    "Filter Data",
]
(tab_summary_weekly, tab_team_perf, tab_daily_perf, tab_daily_agents, tab_agent_senior, tab_agent_junior,
 tab_agent_comp, tab_training, tab_productivity, tab_wl, tab_track_agent, tab_track_tl, tab_track_comp,
 tab_template, tab_filter) = MAIN_TAB_LABELS

# Menu utama ala tab, TETAPI hanya isi menu yang dipilih yang dijalankan (jauh lebih ringan
# daripada st.tabs yang mengeksekusi seluruh tab pada setiap interaksi).
st.markdown("""
<style>
div[data-testid="stRadio"][class*="st-key-main_menu"] div[role="radiogroup"]{gap:0.15rem 0.35rem;flex-wrap:wrap;border-bottom:1px solid #e2e8f0;padding-bottom:0.35rem;}
div[class*="st-key-main_menu"] label{padding:6px 12px;border-radius:8px 8px 0 0;cursor:pointer;}
div[class*="st-key-main_menu"] label > div:first-child{display:none;}
div[class*="st-key-main_menu"] label:has(input:checked){background:#0f172a;}
div[class*="st-key-main_menu"] label:has(input:checked) p{color:#ffffff !important;font-weight:700;}
</style>
""", unsafe_allow_html=True)
ACTIVE_TAB = st.radio("Menu", MAIN_TAB_LABELS, horizontal=True, key="main_menu", label_visibility="collapsed")
show_flash()

# Hari-hari yang punya file harian (bulan berjalan) + jumlah hari dalam bulan tsb (untuk kolom Tgl 1..akhir)
sorted_day_keys_all = sorted(k for k in daily_absen_files_dict.keys() if isinstance(k, int))

def _month_total_days():
    try:
        absen_base = os.path.join(RAWDATA_DIR, "DailyRawdata_absen")
        nums = [int(m.group(1)) for d in os.listdir(absen_base)
                if os.path.isdir(os.path.join(absen_base, d)) for m in [re.match(r"^(\d+)", d)] if m]
        month_n = max(nums, key=month_order)
        today = datetime.now()
        year_n = today.year if month_n <= today.month else today.year - 1
        return calendar.monthrange(year_n, month_n)[1]
    except Exception:
        return 31

month_total_days = _month_total_days()

if ACTIVE_TAB == tab_summary_weekly:
    if not weekly_dict:
        st.info("Belum ada file di dalam folder `rawdata/Bulanan/` atau `rawdata/Mingguan/`.")
    else:
        summary_order = ["Monthly", "W1", "W2", "W3", "W4"]
        available_periods = [p for p in summary_order if p in weekly_dict]

        weekly_processed = {}
        for p_label in available_periods:
            df_w_proc = process_department_weekly_data(weekly_dict[p_label])
            if not df_w_proc.empty:
                if p_label == "Monthly":
                    df_w_proc = add_daily_only_teams(df_w_proc)
                weekly_processed[p_label] = df_w_proc

        if not weekly_processed:
            st.warning("Tidak ditemukan data kompetisi pada folder `Bulanan` maupun `Mingguan`.")
        else:
            # Diagnosa: tim PMPI05 di master yang belum muncul di file Monthly (mis. tim baru / nama Departemen berbeda)
            try:
                _unm, _pres = diagnose_department_files(tuple(weekly_dict.get("Monthly", [])))
                _missing = []
                if df_master is not None and not df_master.empty:
                    for _, _mr in df_master.iterrows():
                        if "PMPI05" in str(_mr.get("Perusahaan", "")).upper() or "PMPI05" in str(_mr.get("Nama TL", "")).upper():
                            if (normalize_clean(_mr.get("Nama TL", "")), normalize_clean(_mr.get("Bucket", ""))) not in _pres:
                                _missing.append(f"{_mr.get('Nama TL', '')} ({_mr.get('Bucket', '')} - {_mr.get('Project', '')})")
                if _missing or _unm:
                    with st.expander("ℹ️ Tim PMPI05 yang belum tampil di Summary (klik untuk detail)", expanded=bool(_unm)):
                        if _missing:
                            st.write("Ada di data_karyawan (sheet master) tetapi **belum ada barisnya** di file `Bulanan` (tim baru / belum ada data bulan ini): " + ", ".join(_missing))
                        if _unm:
                            st.write("Ada di file `Bulanan` tetapi **namanya tidak cocok** dengan master (cek ejaan Nama TL / Bucket / Project): " +
                                     ", ".join(f"{a} (bucket {b}, {c})" for a, b, c in _unm))
            except Exception:
                pass

            sum_sub_tabs = st.tabs([label for label, _, _ in TARGET_BUCKETS])

            def render_summary_three_rows_block(b_filt, p_filt, title_header=None):
                if title_header:
                    st.markdown(f'<div class="clean-group-title">{title_header}</div>', unsafe_allow_html=True)

                def filter_data(df_in):
                    if df_in.empty: return df_in
                    return df_in[(df_in["Bucket"] == b_filt) & (df_in["Project"] == p_filt)]

                has_any_data = any(
                    not filter_data(weekly_processed.get(p, pd.DataFrame())).empty
                    for p in available_periods
                )
                if not has_any_data:
                    st.info(f"Tidak ada data kompetisi untuk divisi {p_filt} - {b_filt}.")
                    return

                df_monthly_base = filter_data(weekly_processed.get("Monthly", pd.DataFrame()))

                comp_summary_df = pd.DataFrame()
                top_mpt_rank, top_mpt_rate, gap_to_top = "-", "-", "-"

                if not df_monthly_base.empty:
                    comp_rows = []
                    for comp_name, grp in df_monthly_base.groupby("Perusahaan"):
                        pen_file = grp["Total Penambahan"].sum()
                        rec_file = grp["Total Penerimaan"].sum()

                        d_info = daily_comp_map.get((p_filt, b_filt, comp_name), {"pen": 0.0, "rec": 0.0})
                        pen_total = pen_file + d_info["pen"]
                        rec_total = rec_file + d_info["rec"]
                        rate_total = (rec_total / pen_total * 100) if pen_total > 0 else 0.0

                        comp_rows.append({
                            "Perusahaan": comp_name,
                            "Total Agent Active": ACTIVE_AGENT_COUNTS.get((normalize_clean(p_filt), normalize_clean(b_filt), str(comp_name).strip()), 0),
                            "_pen_num": pen_total,
                            "Total Penambahan (Monthly)": format_num(pen_total, is_currency=True),
                            "Total Penerimaan (Monthly)": format_num(rec_total, is_currency=True),
                            "_rate_num": rate_total,
                            "Recovery Rate (Monthly)": f"{rate_total:.2f}%",
                        })

                    df_comp_temp = pd.DataFrame(comp_rows)
                    if not df_comp_temp.empty:
                        df_comp_temp = df_comp_temp.sort_values(by="_rate_num", ascending=False).reset_index(drop=True)
                        top_rate = df_comp_temp.loc[0, "_rate_num"]
                        gaps_plus_one, gaps_to_first = ["-"], ["-"]

                        for i in range(1, len(df_comp_temp)):
                            pen_cur = df_comp_temp.loc[i, "_pen_num"]
                            rate_cur = df_comp_temp.loc[i, "_rate_num"]

                            diff_1 = df_comp_temp.loc[i - 1, "_rate_num"] - rate_cur
                            gaps_plus_one.append(f"-{format_num((diff_1 / 100.0) * pen_cur, is_currency=True)}" if diff_1 > 0 and pen_cur > 0 else "-")

                            diff_top = top_rate - rate_cur
                            gaps_to_first.append(f"-{format_num((diff_top / 100.0) * pen_cur, is_currency=True)}" if diff_top > 0 and pen_cur > 0 else "-")

                        df_comp_temp["Rank"] = [f"#{i+1}" for i in range(len(df_comp_temp))]
                        df_comp_temp["Gap (+1 Rank)"] = gaps_plus_one
                        df_comp_temp["Gap (Rank #1)"] = gaps_to_first
                        comp_summary_df = df_comp_temp

                        mpt_match = df_comp_temp[df_comp_temp["Perusahaan"].str.contains("PMPI05")]
                        if not mpt_match.empty:
                            top_mpt_rank = mpt_match.iloc[0]["Rank"]
                            top_mpt_rate = mpt_match.iloc[0]["Recovery Rate (Monthly)"]
                            gap_to_top = mpt_match.iloc[0]["Gap (Rank #1)"]

                card_html = f"""
                <div class="exec-card-container">
                    <div class="exec-card" style="border-left: 4px solid #2563eb;">
                        <div class="exec-card-title">Ranking PMPI05</div>
                        <div class="exec-card-value" style="color: #2563eb;">{top_mpt_rank}</div>
                    </div>
                    <div class="exec-card" style="border-left: 4px solid #10b981;">
                        <div class="exec-card-title">Recovery Rate PMPI05</div>
                        <div class="exec-card-value" style="color: #059669;">{top_mpt_rate}</div>
                    </div>
                    <div class="exec-card" style="border-left: 4px solid #ef4444;">
                        <div class="exec-card-title">Gap Amount Menuju Juara #1</div>
                        <div class="exec-card-value" style="color: #dc2626; font-size: 1.15rem;">{gap_to_top}</div>
                    </div>
                </div>
                """
                st.markdown(card_html, unsafe_allow_html=True)

                st.markdown('<div class="section-banner-title">机构月度累计绩效 (Performa Gabungan Perusahaan)</div>', unsafe_allow_html=True)
                if not comp_summary_df.empty:
                    cols_c = ["Rank", "Perusahaan", "Total Agent Active", "Total Penambahan (Monthly)", "Total Penerimaan (Monthly)", "Recovery Rate (Monthly)", "Gap (+1 Rank)", "Gap (Rank #1)"]
                    display_full_table(translate_columns(comp_summary_df[cols_c]))
                else:
                    st.caption("Tidak ada data.")

                st.write("")

                df_tl_monthly = pd.DataFrame()
                if not df_monthly_base.empty:
                    tl_m_rows = []
                    for tl_name, grp in df_monthly_base.groupby("Nama TL"):
                        c_name = grp.iloc[0].get("Perusahaan", "")
                        pen_file = grp["Total Penambahan"].sum()
                        rec_file = grp["Total Penerimaan"].sum()

                        d_tl = daily_tl_map.get((p_filt, b_filt, tl_name), {"pen": 0.0, "rec": 0.0})
                        pen_total = pen_file + d_tl["pen"]
                        rec_total = rec_file + d_tl["rec"]
                        rate_total = (rec_total / pen_total * 100) if pen_total > 0 else 0.0

                        tl_m_rows.append({
                            "Nama TL": tl_name,
                            "Perusahaan": c_name,
                            "_pen_num": pen_total,
                            "Total Penambahan (Monthly)": format_num(pen_total, is_currency=True),
                            "Total Penerimaan (Monthly)": format_num(rec_total, is_currency=True),
                            "_rate_num": rate_total,
                            "Recovery Rate (Monthly)": f"{rate_total:.2f}%",
                        })

                    df_tl_m_temp = pd.DataFrame(tl_m_rows)
                    if not df_tl_m_temp.empty:
                        df_tl_m_temp = df_tl_m_temp.sort_values(by="_rate_num", ascending=False).reset_index(drop=True)
                        gaps_pct_m, gaps_amt_m = ["-"], ["-"]
                        for i in range(1, len(df_tl_m_temp)):
                            diff = df_tl_m_temp.loc[i - 1, "_rate_num"] - df_tl_m_temp.loc[i, "_rate_num"]
                            pen_c = df_tl_m_temp.loc[i, "_pen_num"]
                            if diff > 0 and pen_c > 0:
                                gaps_pct_m.append(f"+{diff:.2f}%")
                                gaps_amt_m.append(f"-{format_num((diff / 100.0) * pen_c, is_currency=True)}")
                            else:
                                gaps_pct_m.append("0.00%")
                                gaps_amt_m.append("-")

                        df_tl_m_temp["Rank"] = [f"#{i+1}" for i in range(len(df_tl_m_temp))]
                        df_tl_m_temp["Gap"] = gaps_pct_m
                        df_tl_m_temp["Gap Amount"] = gaps_amt_m
                        cols_tl_m = ["Rank", "Nama TL", "Perusahaan", "Total Penambahan (Monthly)", "Total Penerimaan (Monthly)", "Recovery Rate (Monthly)", "Gap", "Gap Amount"]
                        df_tl_monthly = df_tl_m_temp[cols_tl_m]

                df_tl_daily = pd.DataFrame()
                if not df_monthly_base.empty:
                    tl_d_rows = []
                    for tl_name, grp in df_monthly_base.groupby("Nama TL"):
                        d_tl = daily_tl_map.get((p_filt, b_filt, tl_name), {"pen": 0.0, "rec": 0.0})
                        d_pen = d_tl["pen"]
                        d_rec = d_tl["rec"]
                        d_rate = (d_rec / d_pen * 100) if d_pen > 0 else 0.0

                        if d_pen > 0:
                            tl_d_rows.append({
                                "Nama TL": tl_name,
                                "Agent Online": len(d_tl.get("online", ())),
                                "_daily_pen": d_pen,
                                "Penambahan (Hari Ini)": format_num(d_pen, is_currency=True),
                                "Penerimaan (Hari Ini)": format_num(d_rec, is_currency=True),
                                "_rate_num": d_rate,
                                "Recovery Rate (Hari Ini)": f"{d_rate:.2f}%",
                            })

                    df_tl_d_temp = pd.DataFrame(tl_d_rows)
                    if not df_tl_d_temp.empty:
                        df_tl_d_temp = df_tl_d_temp.sort_values(by="_rate_num", ascending=False).reset_index(drop=True)
                        gaps_pct_d, gaps_amt_d = ["-"], ["-"]
                        for i in range(1, len(df_tl_d_temp)):
                            diff_d = df_tl_d_temp.loc[i - 1, "_rate_num"] - df_tl_d_temp.loc[i, "_rate_num"]
                            pen_dc = df_tl_d_temp.loc[i, "_daily_pen"]
                            if diff_d > 0 and pen_dc > 0:
                                gaps_pct_d.append(f"+{diff_d:.2f}%")
                                gaps_amt_d.append(f"-{format_num((diff_d / 100.0) * pen_dc, is_currency=True)}")
                            else:
                                gaps_pct_d.append("0.00%")
                                gaps_amt_d.append("-")

                        df_tl_d_temp["Rank"] = [f"#{i+1}" for i in range(len(df_tl_d_temp))]
                        df_tl_d_temp["Gap"] = gaps_pct_d
                        df_tl_d_temp["Gap Amount"] = gaps_amt_d
                        cols_tl_d = ["Rank", "Nama TL", "Agent Online", "Penambahan (Hari Ini)", "Penerimaan (Hari Ini)", "Recovery Rate (Hari Ini)", "Gap", "Gap Amount"]
                        df_tl_daily = df_tl_d_temp[cols_tl_d]

                col_r2_left, col_r2_right = st.columns([1, 1], gap="small")

                with col_r2_left:
                    st.markdown('<div class="section-banner-title tl">组长月度累计绩效 (Performa TL Monthly)</div>', unsafe_allow_html=True)
                    if not df_tl_monthly.empty:
                        display_full_table(translate_columns(df_tl_monthly))
                    else:
                        st.caption("Tidak ada data.")

                with col_r2_right:
                    st.markdown('<div class="section-banner-title daily">组长今日实时绩效 (Performa TL Daily)</div>', unsafe_allow_html=True)
                    if not df_tl_daily.empty:
                        jam = daily_file_time(p_filt)
                        if jam:
                            st.caption(f"Data per {jam}. Agent Online = sudah ada waktu kerja atau panggilan hari ini.")
                        display_full_table(translate_columns(df_tl_daily))
                    else:
                        st.caption("Belum ada data setoran harian hari ini.")

                st.write("")

                weekly_only_periods = [p for p in available_periods if p != "Monthly"]
                if weekly_only_periods:
                    st.markdown('<div class="section-banner-title">组长周度绩效对比 (Performa Weekly 1, 2, 3, 4)</div>', unsafe_allow_html=True)
                    cols_w_layout = st.columns(len(weekly_only_periods))

                    active_running_w = weekly_only_periods[-1]

                    for idx_w, w_label in enumerate(weekly_only_periods):
                        with cols_w_layout[idx_w]:
                            st.markdown(f'<div class="month-header-clean">{w_label}</div>', unsafe_allow_html=True)
                            df_w_data = filter_data(weekly_processed.get(w_label, pd.DataFrame()))

                            if df_w_data.empty:
                                st.caption("Tidak ada data (暂无数据)")
                            else:
                                is_running = (w_label == active_running_w)
                                tl_w_rows = []
                                for tl_name, grp in df_w_data.groupby("Nama TL"):
                                    c_name = grp.iloc[0].get("Perusahaan", "")
                                    pen_val = grp["Total Penambahan"].sum()
                                    rec_val = grp["Total Penerimaan"].sum()

                                    if is_running:
                                        d_tl = daily_tl_map.get((p_filt, b_filt, tl_name), {"pen": 0.0, "rec": 0.0})
                                        pen_val += d_tl["pen"]
                                        rec_val += d_tl["rec"]

                                    rate_val = (rec_val / pen_val * 100) if pen_val > 0 else 0.0

                                    tl_w_rows.append({
                                        "Nama TL": tl_name,
                                        "Perusahaan": c_name,
                                        "_rate_num": rate_val,
                                        "Recovery Rate": f"{rate_val:.2f}%",
                                    })

                                df_tl_w_card = pd.DataFrame(tl_w_rows)
                                if not df_tl_w_card.empty:
                                    df_tl_w_card = df_tl_w_card.sort_values(by="_rate_num", ascending=False).reset_index(drop=True)
                                    df_tl_w_card["Rank"] = [f"#{i+1}" for i in range(len(df_tl_w_card))]
                                    cols_w_view = ["Rank", "Nama TL", "Perusahaan", "Recovery Rate"]
                                    display_full_table(translate_columns(df_tl_w_card[cols_w_view]))

                st.write("")

            for s_tab, (s_label, b_filt, p_filt) in zip(sum_sub_tabs, TARGET_BUCKETS):
                with s_tab:
                    if b_filt and p_filt:
                        render_summary_three_rows_block(b_filt, p_filt)
                    else:
                        actual_divisions = [
                            ("S1 - SK", "S1", "SK"),
                            ("D0 - SK", "D0", "SK"),
                            ("S1 - LD", "S1", "LD"),
                            ("S1 - LD-BA", "S1", "LD-BA"),
                            ("S0 - LD", "S0", "LD"),
                            ("C - LD-C", "C", "LD-C"),
                        ]
                        for div_label, b_div, p_div in actual_divisions:
                            render_summary_three_rows_block(
                                b_div, 
                                p_div, 
                                title_header=f"Project (项目): {p_div} &nbsp;|&nbsp; Bucket (阶段): {b_div}"
                            )

if ACTIVE_TAB == tab_team_perf:
    st.caption("Team Performance (团队绩效排行榜) — Performa Bulanan & Harian Seluruh Bucket Tanpa Pemisahan Tab")

    df_monthly_team_all = weekly_processed.get("Monthly", pd.DataFrame()) if "weekly_processed" in locals() and weekly_processed else pd.DataFrame()
    if df_monthly_team_all.empty and "Monthly" in weekly_dict:
        df_monthly_team_all = add_daily_only_teams(process_department_weekly_data(weekly_dict["Monthly"]))

    if df_monthly_team_all.empty:
        st.info("Belum ada data bulanan di folder `rawdata/Bulanan/`.")
    else:
        actual_divisions = [
            ("S1 - SK", "S1", "SK"),
            ("D0 - SK", "D0", "SK"),
            ("S1 - LD", "S1", "LD"),
            ("S1 - LD-BA", "S1", "LD-BA"),
            ("S0 - LD", "S0", "LD"),
            ("C - LD-C", "C", "LD-C"),
        ]

        for div_label, b_code, p_code in actual_divisions:
            df_div_base = df_monthly_team_all[
                (df_monthly_team_all["Bucket"] == b_code) & 
                (df_monthly_team_all["Project"] == p_code)
            ]
            if df_div_base.empty:
                continue

            st.markdown(f'<div class="clean-group-title">Project: {p_code} &nbsp;|&nbsp; Bucket: {b_code}</div>', unsafe_allow_html=True)

            tl_m_rows = []
            for tl_name, grp in df_div_base.groupby("Nama TL"):
                c_name = grp.iloc[0].get("Perusahaan", "")
                pen_file = grp["Total Penambahan"].sum()
                rec_file = grp["Total Penerimaan"].sum()

                d_tl = daily_tl_map.get((p_code, b_code, tl_name), {"pen": 0.0, "rec": 0.0})
                pen_total = pen_file + d_tl["pen"]
                rec_total = rec_file + d_tl["rec"]
                rate_total = (rec_total / pen_total * 100) if pen_total > 0 else 0.0

                tl_m_rows.append({
                    "Project": p_code,
                    "Bucket": b_code,
                    "Nama TL": tl_name,
                    "Perusahaan": c_name,
                    "_pen_num": pen_total,
                    "Total Penambahan (Monthly)": format_num(pen_total, is_currency=True),
                    "Total Penerimaan (Monthly)": format_num(rec_total, is_currency=True),
                    "_rate_num": rate_total,
                    "Recovery Rate (Monthly)": f"{rate_total:.2f}%",
                })

            df_tl_m = pd.DataFrame(tl_m_rows)
            if not df_tl_m.empty:
                df_tl_m = df_tl_m.sort_values(by="_rate_num", ascending=False).reset_index(drop=True)
                gaps_pct_m, gaps_amt_m = ["-"], ["-"]
                for i in range(1, len(df_tl_m)):
                    diff = df_tl_m.loc[i - 1, "_rate_num"] - df_tl_m.loc[i, "_rate_num"]
                    pen_c = df_tl_m.loc[i, "_pen_num"]
                    if diff > 0 and pen_c > 0:
                        gaps_pct_m.append(f"+{diff:.2f}%")
                        gaps_amt_m.append(f"-{format_num((diff / 100.0) * pen_c, is_currency=True)}")
                    else:
                        gaps_pct_m.append("0.00%")
                        gaps_amt_m.append("-")

                df_tl_m["Rank"] = [f"#{i+1}" for i in range(len(df_tl_m))]
                df_tl_m["Gap"] = gaps_pct_m
                df_tl_m["Gap Amount"] = gaps_amt_m
                cols_tl_m = ["Rank", "Project", "Bucket", "Nama TL", "Perusahaan", "Total Penambahan (Monthly)", "Total Penerimaan (Monthly)", "Recovery Rate (Monthly)", "Gap", "Gap Amount"]
                df_tl_m = df_tl_m[cols_tl_m]

            tl_d_rows = []
            for tl_name, grp in df_div_base.groupby("Nama TL"):
                d_tl = daily_tl_map.get((p_code, b_code, tl_name), {"pen": 0.0, "rec": 0.0})
                d_pen = d_tl["pen"]
                d_rec = d_tl["rec"]
                d_rate = (d_rec / d_pen * 100) if d_pen > 0 else 0.0

                if d_pen > 0:
                    tl_d_rows.append({
                        "Nama TL": tl_name,
                        "_daily_pen": d_pen,
                        "Penambahan (Hari Ini)": format_num(d_pen, is_currency=True),
                        "Penerimaan (Hari Ini)": format_num(d_rec, is_currency=True),
                        "_rate_num": d_rate,
                        "Recovery Rate (Hari Ini)": f"{d_rate:.2f}%",
                    })

            df_tl_d = pd.DataFrame(tl_d_rows)
            if not df_tl_d.empty:
                df_tl_d = df_tl_d.sort_values(by="_rate_num", ascending=False).reset_index(drop=True)
                gaps_pct_d, gaps_amt_d = ["-"], ["-"]
                for i in range(1, len(df_tl_d)):
                    diff_d = df_tl_d.loc[i - 1, "_rate_num"] - df_tl_d.loc[i, "_rate_num"]
                    pen_dc = df_tl_d.loc[i, "_daily_pen"]
                    if diff_d > 0 and pen_dc > 0:
                        gaps_pct_d.append(f"+{diff_d:.2f}%")
                        gaps_amt_d.append(f"-{format_num((diff_d / 100.0) * pen_dc, is_currency=True)}")
                    else:
                        gaps_pct_d.append("0.00%")
                        gaps_amt_d.append("-")

                df_tl_d["Rank"] = [f"#{i+1}" for i in range(len(df_tl_d))]
                df_tl_d["Gap"] = gaps_pct_d
                df_tl_d["Gap Amount"] = gaps_amt_d
                cols_tl_d = ["Rank", "Nama TL", "Penambahan (Hari Ini)", "Penerimaan (Hari Ini)", "Recovery Rate (Hari Ini)", "Gap", "Gap Amount"]
                df_tl_d = df_tl_d[cols_tl_d]

            c_left, c_right = st.columns([1.15, 1], gap="small")
            with c_left:
                st.markdown('<div class="section-banner-title">Performa Bulanan (月度累计绩效)</div>', unsafe_allow_html=True)
                if not df_tl_m.empty:
                    display_full_table(translate_columns(df_tl_m))
                else:
                    st.caption("Tidak ada data.")

            with c_right:
                st.markdown('<div class="section-banner-title tl">Performa Harian (今日实时绩效)</div>', unsafe_allow_html=True)
                if not df_tl_d.empty:
                    display_full_table(translate_columns(df_tl_d))
                else:
                    st.caption("Belum ada data setoran harian hari ini.")

            st.write("")

if ACTIVE_TAB == tab_daily_perf:
    st.markdown("### ⚡ **Daily Performance & PMPI05 Incentive Management**")
    st.caption("Pilih file harian tanggal untuk memantau performa harian Team Leader, evaluasi bonus harian agen PMPI05, serta 3 sub-menu bonus khusus.")

    if not daily_absen_files_dict:
        st.info("Folder `rawdata/DailyRawdata_absen/` belum memiliki berkas harian (misal `1.xlsx`, `2.xlsx`, dst.).")
    else:
        sorted_day_keys = sorted(daily_absen_files_dict.keys(), key=lambda x: int(x) if str(x).isdigit() else 999)
        day_options = [f"Tanggal {k} ({k}.xlsx)" for k in sorted_day_keys]
        
        col_sel_d, _ = st.columns([3, 4])
        with col_sel_d:
            selected_day_label = st.selectbox(
                "📅 **Pilih Tanggal / File Daily:**", 
                day_options, 
                index=len(day_options)-1, 
                key="sel_daily_absen_day"
            )

        selected_day_key = sorted_day_keys[day_options.index(selected_day_label)]
        selected_daily_files = daily_absen_files_dict.get(selected_day_key, [])

        absen_keys_signature = "-".join([str(k) for k in sorted_day_keys])
        daily_history_matrix, daily_history_tls, all_days_in_folder = get_daily_historical_tl_performance(absen_keys_signature + "|" + DATA_SIG)

        df_daily_master_agents = build_daily_master_agents(selected_day_key)

        if df_daily_master_agents is None:
            st.warning("Tidak ada data yang dapat dibaca pada file tanggal yang dipilih.")
        else:

            daily_sub_tabs = st.tabs([
                "S1 - SK", "D0 - SK", "S1 - LD", "S1 - LD-BA", "S0 - LD", "C - LD-C", "Semua Bucket",
                "🎁 Summary Bonus Agents", "🏆 Summary Bonus TL", "🌟 Weekly Bonus Agents (25-31)"
            ])

            def render_daily_absen_view(df_subset_agents, p_code, b_code, title_box=None):
                if title_box:
                    st.markdown(f'<div class="clean-group-title">{title_box}</div>', unsafe_allow_html=True)

                st.markdown(
                    '<div class="section-banner-title">📊 Table 1: Summary Daily Performance Team (Tanggal 1 - Terakhir)</div>', 
                    unsafe_allow_html=True
                )
                st.caption("🔴 *Angka dengan warna merah menandakan perolehan tim berada di bawah rata-rata divisi (below average) pada tanggal tersebut.*")
                
                tls_in_bucket = [k for k, meta in daily_history_tls.items() if meta["project"] == p_code and meta["bucket"] == b_code]
                
                if not tls_in_bucket:
                    st.caption("Tidak ada riwayat tim kompetisi pada bucket ini.")
                else:
                    day_rates_numeric = {d_num: [] for d_num in all_days_in_folder}
                    for k_tl in tls_in_bucket:
                        for d_num in all_days_in_folder:
                            day_vals = daily_history_matrix.get(k_tl, {}).get(d_num, None)
                            if day_vals and day_vals["pen"] > 0:
                                r_val = (day_vals["rec"] / day_vals["pen"] * 100.0)
                                day_rates_numeric[d_num].append(r_val)

                    day_avg_map = {}
                    for d_num, r_list in day_rates_numeric.items():
                        day_avg_map[d_num] = (sum(r_list) / len(r_list)) if r_list else None

                    t1_rows = []
                    for k_tl in tls_in_bucket:
                        meta = daily_history_tls[k_tl]
                        row_dict = {
                            "Vendor": meta["perush"],
                            "Nama TL": meta["tl"],
                            "Bucket": meta["bucket"],
                        }
                        
                        tot_pen_all = 0.0
                        tot_rec_all = 0.0
                        
                        for d_num in all_days_in_folder:
                            col_header = f"Tgl {d_num}"
                            day_vals = daily_history_matrix.get(k_tl, {}).get(d_num, None)
                            if day_vals and day_vals["pen"] > 0:
                                r_val = (day_vals["rec"] / day_vals["pen"] * 100.0)
                                tot_pen_all += day_vals["pen"]
                                tot_rec_all += day_vals["rec"]
                                
                                avg_today = day_avg_map.get(d_num)
                                if avg_today is not None and r_val < avg_today:
                                    row_dict[col_header] = f'<span style="color: #dc2626; font-weight: 700;">{r_val:.2f}%</span>'
                                else:
                                    row_dict[col_header] = f"{r_val:.2f}%"
                            else:
                                row_dict[col_header] = "-"
                        
                        avg_rate = (tot_rec_all / tot_pen_all * 100.0) if tot_pen_all > 0 else 0.0
                        row_dict["_avg_rate"] = avg_rate
                        t1_rows.append(row_dict)

                    df_t1 = pd.DataFrame(t1_rows)
                    if not df_t1.empty:
                        df_t1 = df_t1.sort_values(by="_avg_rate", ascending=False).reset_index(drop=True)
                        df_t1.insert(0, "Rank", [f"#{i+1}" for i in range(len(df_t1))])
                        df_t1.drop(columns=["_avg_rate"], inplace=True)

                        avg_summary_row = {
                            "Rank": "AVG",
                            "Vendor": "AVERAGE",
                            "Nama TL": "Rata-rata Divisi",
                            "Bucket": b_code,
                        }
                        for d_num in all_days_in_folder:
                            col_header = f"Tgl {d_num}"
                            val_avg_col = day_avg_map.get(d_num)
                            avg_summary_row[col_header] = f"{val_avg_col:.2f}%" if val_avg_col is not None else "-"
                        
                        df_t1 = pd.concat([df_t1, pd.DataFrame([avg_summary_row])], ignore_index=True)
                        display_full_table(translate_columns(df_t1))

                st.write("")

                if df_subset_agents.empty:
                    st.info(f"Tidak ada agen kompetisi yang hadir pada tanggal ini ({selected_day_label}) untuk bucket ini.")
                    return

                st.markdown(f'<div class="section-banner-title tl">⚡ Table 2: Daily Performance Team Leader ({selected_day_label})</div>', unsafe_allow_html=True)
                tl_summary_list = []
                for tl_name, grp in df_subset_agents.groupby("Nama TL"):
                    pen_tl = grp["_daily_pen"].sum()
                    rec_tl = grp["_daily_rec"].sum()
                    rate_tl = (rec_tl / pen_tl * 100.0) if pen_tl > 0 else 0.0
                    c_name = grp.iloc[0].get("Perusahaan", "")

                    tl_summary_list.append({
                        "Project": p_code,
                        "Bucket": b_code,
                        "Nama TL": tl_name,
                        "Perusahaan": c_name,
                        "Total Agent Hadir": len(grp),
                        "_pen_num": pen_tl,
                        "Penambahan (Hari Ini)": format_num(pen_tl, is_currency=True),
                        "Penerimaan (Hari Ini)": format_num(rec_tl, is_currency=True),
                        "_rate_num": rate_tl,
                        "Recovery Rate (Hari Ini)": f"{rate_tl:.2f}%",
                    })

                df_tl_daily_view = pd.DataFrame(tl_summary_list)
                eligible_tls_today = set()

                if not df_tl_daily_view.empty:
                    df_tl_daily_view = df_tl_daily_view.sort_values(by="_rate_num", ascending=False).reset_index(drop=True)
                    tot_tl_cnt = len(df_tl_daily_view)

                    eligible_tls_today = get_eligible_top_teams_with_rules(df_tl_daily_view)

                    gaps_tl, gaps_amt_tl = ["-"], ["-"]
                    for i in range(1, tot_tl_cnt):
                        diff_tl = df_tl_daily_view.loc[i - 1, "_rate_num"] - df_tl_daily_view.loc[i, "_rate_num"]
                        pen_cur_tl = df_tl_daily_view.loc[i, "_pen_num"]
                        if diff_tl > 0 and pen_cur_tl > 0:
                            gaps_tl.append(f"+{diff_tl:.2f}%")
                            gaps_amt_tl.append(f"-{format_num((diff_tl / 100.0) * pen_cur_tl, is_currency=True)}")
                        else:
                            gaps_tl.append("0.00%")
                            gaps_amt_tl.append("-")

                    df_tl_daily_view["Rank"] = [f"#{i+1}" for i in range(tot_tl_cnt)]
                    df_tl_daily_view["Gap"] = gaps_tl
                    df_tl_daily_view["Gap Amount"] = gaps_amt_tl

                    cols_tl_tbl = ["Rank", "Project", "Bucket", "Nama TL", "Perusahaan", "Total Agent Hadir", "Penambahan (Hari Ini)", "Penerimaan (Hari Ini)", "Recovery Rate (Hari Ini)", "Gap", "Gap Amount"]
                    display_full_table(translate_columns(df_tl_daily_view[cols_tl_tbl]))

                st.write("")

                st.markdown(f'<div class="section-banner-title">👥 Table 3: Daily Performance Agent & Evaluasi Bonus ({selected_day_label})</div>', unsafe_allow_html=True)
                df_ag_sorted = df_subset_agents.sort_values(by="_rate_num", ascending=False).reset_index(drop=True)
                total_ag_n = len(df_ag_sorted)

                gaps_ag = ["-"]
                gaps_amt_ag = ["-"]
                intervals_ag = [get_ranking_interval(1, total_ag_n)]
                bonus_status = []

                is_divisi_ld_ba = (p_code == "LD-BA" or b_code == "LD-BA" or "LD-BA" in str(p_code).upper())

                for i in range(total_ag_n):
                    r_rank = i + 1
                    r_intv = get_ranking_interval(r_rank, total_ag_n)
                    if i > 0:
                        intervals_ag.append(r_intv)
                        diff_ag = df_ag_sorted.loc[i - 1, "_rate_num"] - df_ag_sorted.loc[i, "_rate_num"]
                        pen_c = df_ag_sorted.loc[i, "_daily_pen"]
                        if diff_ag > 0 and pen_c > 0:
                            gaps_ag.append(f"+{diff_ag:.2f}%")
                            gaps_amt_ag.append(f"-{format_num((diff_ag / 100.0) * pen_c, is_currency=True)}")
                        else:
                            gaps_ag.append("0.00%")
                            gaps_amt_ag.append("-")

                    tl_ag = df_ag_sorted.loc[i, "Nama TL"]
                    perush_ag = str(df_ag_sorted.loc[i, "Perusahaan"]).upper()
                    id_ag_str = str(df_ag_sorted.loc[i, "ID Agent"]).upper()

                    is_mpt05_agent = ("PMPI05" in tl_ag.upper()) or ("PMPI05" in perush_ag) or ("PMPI05" in id_ag_str)
                    is_team_eligible = (tl_ag in eligible_tls_today)

                    if is_mpt05_agent and is_team_eligible:
                        if r_intv == "TOP 10%":
                            bonus_status.append("Eligible (Rp 50.000)" if is_divisi_ld_ba else "Eligible (Rp 40.000)")
                        elif r_intv in ["10–20%", "10-20%"]:
                            bonus_status.append("Eligible (Rp 40.000)" if is_divisi_ld_ba else "Eligible (Rp 30.000)")
                        else:
                            bonus_status.append("Ineligible")
                    else:
                        bonus_status.append("Ineligible")

                df_ag_sorted["Rank"] = [f"#{i+1}" for i in range(total_ag_n)]
                df_ag_sorted["Bonus Harian"] = bonus_status
                df_ag_sorted["Ranking Interval"] = intervals_ag
                df_ag_sorted["Gap"] = gaps_ag
                df_ag_sorted["Gap Amount"] = gaps_amt_ag

                cols_ag_view = [
                    "Rank", "Bonus Harian", "Ranking Interval", "Project", "Bucket", "Nama TL",
                    "ID Agent", "Nama Pengguna", "Status Kerja", "Hari Kerja",
                    "Penambahan (Hari Ini)", "Penerimaan (Hari Ini)", "Recovery Rate (Hari Ini)",
                    "Gap", "Gap Amount", "Jumlah Panggilan", "Waktu Kerja Rata-rata", "Jumlah SMS", "Jumlah Pengiriman Template WABA"
                ]
                display_full_table(translate_columns(df_ag_sorted[cols_ag_view]))

            for idx_t, (tab_label, b_filter, p_filter) in enumerate(TARGET_BUCKETS):
                with daily_sub_tabs[idx_t]:
                    if b_filter and p_filter:
                        filt_d = df_daily_master_agents[
                            (df_daily_master_agents["Bucket"] == b_filter) & 
                            (df_daily_master_agents["Project"] == p_filter)
                        ]
                        render_daily_absen_view(filt_d, p_filter, b_filter)
                    else:
                        actual_divisions = [
                            ("S1 - SK", "S1", "SK"),
                            ("D0 - SK", "D0", "SK"),
                            ("S1 - LD", "S1", "LD"),
                            ("S1 - LD-BA", "S1", "LD-BA"),
                            ("S0 - LD", "S0", "LD"),
                            ("C - LD-C", "C", "LD-C"),
                        ]
                        for div_lbl, b_c, p_c in actual_divisions:
                            sub_ag = df_daily_master_agents[
                                (df_daily_master_agents["Bucket"] == b_c) & 
                                (df_daily_master_agents["Project"] == p_c)
                            ]
                            render_daily_absen_view(sub_ag, p_c, b_c, f"Project: {p_c} &nbsp;|&nbsp; Bucket: {b_c}")

            # =========================================================
            # SUB-TAB 8: SUMMARY BONUS AGENTS (Mulai Tgl 1 s/d Akhir Bulan)
            # =========================================================
            with daily_sub_tabs[7]:
                st.markdown("### 🎁 **Summary Bonus Agents (Akumulasi Tanggal 1 - Akhir Bulan)**")
                st.caption("Total bonus akumulatif harian yang didapatkan agen PMPI05 dari tanggal 1 sampai akhir bulan dengan aturan jumlah tim.")

                # Sesuai permintaan: dari awal bulan (tgl 1 sampai 30/31)
                bonus_days = [d for d in sorted_day_keys if isinstance(d, int) and d >= 1]
                if not bonus_days:
                    st.info("Belum ada data harian.")
                else:
                    agent_bonus_accumulator, agent_daily_logs = compute_agent_bonus_summary(tuple(bonus_days))

                    df_bonus_agents = pd.DataFrame(list(agent_bonus_accumulator.values()))
                    if df_bonus_agents.empty:
                        st.info("Belum ada agen yang memenuhi syarat bonus harian.")
                    else:
                        df_bonus_agents = df_bonus_agents.sort_values(by="Total Bonus (Rp)", ascending=False).reset_index(drop=True)
                        df_bonus_agents.insert(0, "Rank", [f"#{i+1}" for i in range(len(df_bonus_agents))])
                        df_bonus_agents["Total Bonus (Rp) Format"] = df_bonus_agents["Total Bonus (Rp)"].apply(lambda v: f"Rp {int(v):,}".replace(",", "."))
                        
                        display_cols = ["Rank", "ID Agent", "Nama Agent", "Nama TL", "Project", "Bucket", "Hari Eligible", "Total Bonus (Rp) Format"]
                        display_full_table(translate_columns(df_bonus_agents[display_cols]))

                        with st.expander("🔍 **Lihat Rincian Log Harian Transparan Agen**", expanded=False):
                            # Agen yang mendapat bonus (urut Rank) tampil lebih dulu, lalu agen PMPI05 lainnya
                            ag_order = list(df_bonus_agents["ID Agent"])
                            ag_order += sorted(k for k in agent_daily_logs.keys() if k not in set(ag_order))
                            sel_ag_log = st.selectbox("Pilih Agen untuk Melihat Log Harian:", options=ag_order, key="sel_ag_log_box")
                            if sel_ag_log and sel_ag_log in agent_daily_logs:
                                display_full_table(translate_columns(pd.DataFrame(agent_daily_logs[sel_ag_log])))

                        excel_buf_ag = io.BytesIO()
                        with pd.ExcelWriter(excel_buf_ag, engine="openpyxl") as writer:
                            df_bonus_agents.drop(columns=["Total Bonus (Rp) Format"]).to_excel(writer, sheet_name="Summary_Bonus_Agents", index=False)
                        
                        st.download_button(
                            label="📥 Download Summary Bonus Agents (.xlsx)",
                            data=excel_buf_ag.getvalue(),
                            file_name=f"Summary_Bonus_Agents_Tgl_1_onwards.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )

            # =========================================================
            # SUB-TAB 9: SUMMARY BONUS TEAM LEADER (Dengan Rincian Harian)
            # =========================================================
            with daily_sub_tabs[8]:
                st.markdown("### 🏆 **Summary Bonus Team Leader (Akumulasi Tanggal 1 - Akhir Bulan)**")
                st.caption(
                    "Skema: Monthly = akumulasi file tgl 1 s/d tanggal terpilih. "
                    "Divisi 2-3 tim: wajib Rank 1 monthly & Rank 1 harian. "
                    "Divisi > 3 tim: wajib Rank 1/2 monthly & Rank 1/2 harian."
                )

                if not isinstance(selected_day_key, int):
                    st.info("Nama file harian harus berupa angka tanggal (misal `5.xlsx`).")
                else:
                    st.caption(f"📌 Data dihitung dari file tanggal 1 s/d {selected_day_key}.")
                    bonus_rows_tl, tl_daily_logs = calculate_tl_daily_bonus(
                        daily_history_matrix, daily_history_tls, selected_day_key
                    )

                    df_bonus_tls = pd.DataFrame(bonus_rows_tl)
                    if df_bonus_tls.empty:
                        st.info("Belum ada Team Leader yang memenuhi syarat bonus.")
                    else:
                        df_bonus_tls = df_bonus_tls.sort_values(
                            by=["Total Bonus TL (Rp)", "Hari Rank 1"], ascending=[False, False]
                        ).reset_index(drop=True)
                        df_bonus_tls.insert(0, "Rank", [f"#{i+1}" for i in range(len(df_bonus_tls))])
                        df_bonus_tls["Total Bonus TL Format"] = df_bonus_tls["Total Bonus TL (Rp)"].apply(
                            lambda v: f"Rp {int(v):,}".replace(",", ".")
                        )

                        cols_tl_view = ["Rank", "Nama TL", "Perusahaan", "Project", "Bucket",
                                        "Status Monthly (Dinamis)", "Hari Rank 1", "Hari Rank 2", "Total Bonus TL Format"]
                        display_full_table(translate_columns(df_bonus_tls[cols_tl_view]))

                        with st.expander("🔍 **Lihat Rincian Log Harian Transparan Team Leader**", expanded=False):
                            sel_tl_log = st.selectbox(
                                "Pilih Team Leader untuk Melihat Log Harian:",
                                options=list(tl_daily_logs.keys()), key="sel_tl_log_box"
                            )
                            if sel_tl_log and sel_tl_log in tl_daily_logs:
                                display_full_table(translate_columns(pd.DataFrame(tl_daily_logs[sel_tl_log])))

                        excel_buf_tl = io.BytesIO()
                        with pd.ExcelWriter(excel_buf_tl, engine="openpyxl") as writer:
                            df_bonus_tls.drop(columns=["Total Bonus TL Format", "_log_label"]).to_excel(
                                writer, sheet_name="Summary_Bonus_TL", index=False)

                        st.download_button(
                            label="📥 Download Summary Bonus TL (.xlsx)",
                            data=excel_buf_tl.getvalue(),
                            file_name=f"Summary_Bonus_TL_Tgl_1_sd_{selected_day_key}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )

            # =========================================================
            # SUB-TAB 10: WEEKLY BONUS AGENTS (Dengan Periode W1, W2, W3, W4)
            # =========================================================
            with daily_sub_tabs[9]:
                st.markdown("### 🌟 **Weekly Bonus Agents (W1, W2, W3, W4)**")
                st.caption("Skema: 3 tim (Rank 1) atau 4-7 tim (Rank 1/2), agent Top 10%, minimal 5 hari kerja dalam periode. Nominal: Rp 100.000 (Reg) | Rp 150.000 (BA).")

                weekly_periods_map = {
                    "W1 (Tgl 1 - 7)": list(range(1, 8)),
                    "W2 (Tgl 8 - 14)": list(range(8, 15)),
                    "W3 (Tgl 15 - 21)": list(range(15, 22)),
                    "W4 (Tgl 22 - Akhir Bulan)": list(range(22, 32)),
                }

                sel_wk_label = st.selectbox("Pilih Periode Weekly:", list(weekly_periods_map.keys()), key="sel_weekly_bonus_period")
                target_wk_days = weekly_periods_map[sel_wk_label]

                weekly_days_valid = [d for d in sorted_day_keys if isinstance(d, int) and d in target_wk_days]
                if not weekly_days_valid:
                    st.info(f"Belum ada data harian untuk periode {sel_wk_label} di folder absensi bulan berjalan.")
                else:
                    weekly_agent_accum, eligible_weekly_rows, weekly_tl_rows = compute_weekly_bonus_raw(tuple(weekly_days_valid))

                    # --- Tabel Performance Team Leader (periode weekly terpilih) ---
                    st.markdown(f"#### 🏢 Performance Team Leader — {sel_wk_label}")
                    st.caption(f"Akumulasi file harian tanggal {min(weekly_days_valid)} s/d {max(weekly_days_valid)} (hanya agen yang masuk kompetisi). Rank dihitung per divisi (Project + Bucket).")
                    if weekly_tl_rows:
                        df_wk_tl = pd.DataFrame(weekly_tl_rows).drop(columns=["_div_ord", "_rate_num"], errors="ignore")
                        display_full_table(translate_columns(df_wk_tl))
                    else:
                        st.info(f"Belum ada data Team Leader untuk {sel_wk_label}.")
                    st.markdown(f"#### 👤 Weekly Bonus Agents — {sel_wk_label}")

                    df_weekly_res = pd.DataFrame(eligible_weekly_rows)
                    if df_weekly_res.empty:
                        st.info(f"Tidak ada data weekly bonus untuk {sel_wk_label}.")
                    else:
                        # Satu sub-tab per divisi; di tiap tab diurutkan Recovery Rate tertinggi -> terendah
                        weekly_div_tabs = [
                            ("S1 - SK", "S1", "SK"),
                            ("D0 - SK", "D0", "SK"),
                            ("S1 - LD", "S1", "LD"),
                            ("S1 - LD-BA", "S1", "LD-BA"),
                            ("S0 - LD", "S0", "LD"),
                            ("C - LD-C", "C", "LD-C"),
                            ("Semua Bucket", None, None),
                        ]
                        wk_tab_objs = st.tabs([lbl for lbl, _, _ in weekly_div_tabs])
                        for wk_tab, (wk_lbl, wk_b, wk_p) in zip(wk_tab_objs, weekly_div_tabs):
                            with wk_tab:
                                if wk_b is None:
                                    df_wk_div = df_weekly_res.copy()
                                else:
                                    df_wk_div = df_weekly_res[
                                        (df_weekly_res["Bucket"] == wk_b) & (df_weekly_res["Project"] == wk_p)
                                    ].copy()

                                if df_wk_div.empty:
                                    st.info(f"Tidak ada data weekly bonus untuk divisi {wk_lbl} pada {sel_wk_label}.")
                                else:
                                    # Urutkan dari angka yang tampil di kolom Recovery Rate (tidak bergantung pada kolom tersembunyi)
                                    if "_rate_num" in df_wk_div.columns:
                                        df_wk_div["_sort_rate"] = df_wk_div["_rate_num"].astype(float)
                                    else:
                                        df_wk_div["_sort_rate"] = pd.to_numeric(
                                            df_wk_div["Recovery Rate (Periode)"].astype(str).str.replace("%", "", regex=False),
                                            errors="coerce"
                                        ).fillna(0.0)
                                    df_wk_div = df_wk_div.sort_values(by="_sort_rate", ascending=False, kind="stable").reset_index(drop=True)
                                    df_wk_div = df_wk_div.drop(columns=["_sort_rate", "_rate_num"], errors="ignore")
                                    df_wk_div.insert(0, "Rank", [f"#{i+1}" for i in range(len(df_wk_div))])
                                    wk_cols = ["Rank", "Ranking Interval", "ID Agent", "Nama Agent", "Nama TL", "Project", "Bucket",
                                               "Recovery Rate (Periode)", "Total Hari Kerja", "Weekly Status"]
                                    df_wk_div = df_wk_div[[c for c in wk_cols if c in df_wk_div.columns]]
                                    display_full_table(translate_columns(df_wk_div))

if ACTIVE_TAB == tab_daily_agents:
    st.markdown("### 📅 **Daily Performance Agents PMPI05 (Tgl 1 s/d Akhir Bulan)**")
    st.caption("Recovery Rate harian per agen PMPI05, diambil dari file harian di `rawdata/DailyRawdata_absen/` bulan berjalan. "
               "Ranking Interval, Hari Kerja & Recovery Rate = akumulasi dari tanggal 1 s/d file terakhir. Tanda “-” = agen tidak ada di file hari itu.")
    if not sorted_day_keys_all:
        st.info("Folder `rawdata/DailyRawdata_absen/` belum memiliki berkas harian bulan berjalan.")
    else:
        agent_matrix_rows, div_day_avgs = compute_daily_agent_matrix(tuple(sorted_day_keys_all))
        if not agent_matrix_rows:
            st.info("Belum ada data agen PMPI05 pada file harian bulan berjalan.")
        else:
            df_dam = pd.DataFrame(agent_matrix_rows).drop(columns=["_div_ord", "_rate_num"], errors="ignore")
            div_opts = ["Semua Divisi"] + [lbl for lbl, b_, p_ in TARGET_BUCKETS if b_]
            sel_div_dam = st.selectbox("Filter Divisi:", div_opts, key="sel_daily_agents_div")
            if sel_div_dam != "Semua Divisi":
                _b, _p = [(b_, p_) for lbl, b_, p_ in TARGET_BUCKETS if lbl == sel_div_dam][0]
                df_dam = df_dam[(df_dam["Bucket"] == _b) & (df_dam["Project"] == _p)]
            base_cols = ["Ranking Interval", "Project", "Bucket", "Nama TL", "ID Agent", "Nama Pengguna",
                         "Status Kerja", "Hari Kerja", "Recovery Rate"]
            n_cols = max(month_total_days, max(sorted_day_keys_all))
            day_cols = [f"Tgl {d}" for d in range(1, n_cols + 1)]
            for c in day_cols:
                if c not in df_dam.columns: df_dam[c] = "-"
            df_dam[day_cols] = df_dam[day_cols].fillna("-")
            df_show = pd.concat([translate_columns(df_dam[base_cols].reset_index(drop=True)),
                                 df_dam[day_cols].reset_index(drop=True)], axis=1)
            if sel_div_dam != "Semua Divisi":
                avg_row = {c: "" for c in df_show.columns}
                avg_row[df_show.columns[0]] = "AVG"
                avg_row[df_show.columns[3]] = "Rata-rata Divisi"
                for d_k, v_avg in div_day_avgs.get((_p, _b), {}).items():
                    if f"Tgl {d_k}" in avg_row: avg_row[f"Tgl {d_k}"] = f"{v_avg:.2f}%"
                for c in day_cols:
                    if avg_row.get(c, "") == "": avg_row[c] = "-"
                df_show = pd.concat([df_show, pd.DataFrame([avg_row])], ignore_index=True)
            st.caption(f"{len(df_show)} baris · {len(sorted_day_keys_all)} hari data (Tgl {min(sorted_day_keys_all)}–{max(sorted_day_keys_all)}). "
                       "Angka **merah** = recovery rate agen di hari itu di bawah rata-rata divisinya (rata-rata seluruh agen kompetisi di divisi yang sama).")
            display_full_table(df_show, highlight=False)

if ACTIVE_TAB == tab_agent_senior:
    st.caption("Performance Agent (>7 Hari Kerja) — Akumulasi MTD + Daily, Berkompetisi Penuh (出勤天数 > 7天坐席排行榜)")
    if df_agents_processed.empty:
        st.info("Belum ada data agen.")
    else:
        df_senior = df_agents_processed[
            (df_agents_processed["Apakah Ikut Berkompetisi"] == "Ya") & 
            (df_agents_processed["Hari Kerja Angka"] > 7)
        ].copy()
        render_agent_bucket_tabs(df_senior)

if ACTIVE_TAB == tab_agent_junior:
    st.caption("Performance Agent (<=7 Hari Kerja) — Masa Percobaan / Agen Baru (出勤天数 <= 7天坐席排行榜)")
    if df_agents_processed.empty:
        st.info("Belum ada data agen.")
    else:
        df_junior = df_agents_processed[
            (df_agents_processed["Hari Kerja Angka"] <= 7)
        ].copy()
        render_agent_bucket_tabs(df_junior)

if ACTIVE_TAB == tab_agent_comp:
    st.markdown("### 👥 **Komposisi Agent per Team (Khusus Tim Berkompetisi & Agent Aktif)**")
    st.caption("Hanya menghitung agen AKTIF. Menampilkan persentase Baru vs Lama dan sebaran ranking interval perorangan (Top 30%, Middle 30-70%, Bottom 30%).")

    df_comp_active_agents = df_agents_processed[
        (df_agents_processed["Apakah Ikut Berkompetisi"] == "Ya") &
        (df_agents_processed["Status Kerja"] == "Aktif")
    ].copy()

    if df_comp_active_agents.empty:
        st.info("Tidak ada data agen aktif yang terdaftar di Master Kompetisi.")
    else:
        comp_sub_tabs = st.tabs([label for label, _, _ in TARGET_BUCKETS])

        def render_consolidated_composition_block(df_target_comp, title_block=None):
            if title_block:
                st.markdown(f'<div class="clean-group-title">{title_block}</div>', unsafe_allow_html=True)

            if df_target_comp.empty:
                st.info("Tidak ada data tim kompetisi aktif pada divisi ini.")
                return

            rows_consolidated = []
            for (p_c, b_c, tl_c), grp in df_target_comp.groupby(["Project", "Bucket", "Nama TL"]):
                tot_ag = len(grp)
                grp_baru = grp[grp["Kategori Agent"] == "Agent Baru"]
                grp_lama = grp[grp["Kategori Agent"] == "Agent Lama"]

                tot_baru = len(grp_baru)
                tot_lama = len(grp_lama)

                pct_baru = (tot_baru / tot_ag * 100.0) if tot_ag > 0 else 0.0
                pct_lama = (tot_lama / tot_ag * 100.0) if tot_ag > 0 else 0.0
                c_name = grp.iloc[0].get("Perusahaan", "")

                baru_top30 = len(grp_baru[grp_baru["Ranking Interval 3Cat"] == "Top 30%"])
                baru_mid = len(grp_baru[grp_baru["Ranking Interval 3Cat"] == "Middle 30-70%"])
                baru_bot30 = len(grp_baru[grp_baru["Ranking Interval 3Cat"] == "Bottom 30%"])

                lama_top30 = len(grp_lama[grp_lama["Ranking Interval 3Cat"] == "Top 30%"])
                lama_mid = len(grp_lama[grp_lama["Ranking Interval 3Cat"] == "Middle 30-70%"])
                lama_bot30 = len(grp_lama[grp_lama["Ranking Interval 3Cat"] == "Bottom 30%"])

                rows_consolidated.append({
                    "Project": p_c,
                    "Bucket": b_c,
                    "Nama TL": tl_c,
                    "Perusahaan": c_name,
                    "Total Agent": tot_ag,
                    "% Agent Baru": f"{pct_baru:.1f}%",
                    "% Agent Lama": f"{pct_lama:.1f}%",
                    "Baru: Top 30%": baru_top30,
                    "Baru: Middle 30-70%": baru_mid,
                    "Baru: Bottom 30%": baru_bot30,
                    "Lama: Top 30%": lama_top30,
                    "Lama: Middle 30-70%": lama_mid,
                    "Lama: Bottom 30%": lama_bot30,
                })

            df_consolidated = pd.DataFrame(rows_consolidated)
            if not df_consolidated.empty:
                df_consolidated = df_consolidated.sort_values(by=["Project", "Bucket", "Nama TL"]).reset_index(drop=True)
                df_consolidated.insert(0, "No", range(1, len(df_consolidated) + 1))
                display_full_table(translate_columns(df_consolidated))

        for tab_c, (tab_label, b_filter, p_filter) in zip(comp_sub_tabs, TARGET_BUCKETS):
            with tab_c:
                if b_filter and p_filter:
                    view_c = df_comp_active_agents[
                        (df_comp_active_agents["Bucket"] == b_filter) & 
                        (df_comp_active_agents["Project"] == p_filter)
                    ]
                    render_consolidated_composition_block(view_c)
                else:
                    actual_divisions = [
                        ("S1 - SK", "S1", "SK"),
                        ("D0 - SK", "D0", "SK"),
                        ("S1 - LD", "S1", "LD"),
                        ("S1 - LD-BA", "S1", "LD-BA"),
                        ("S0 - LD", "S0", "LD"),
                        ("C - LD-C", "C", "LD-C"),
                    ]
                    for div_lbl, b_c, p_c in actual_divisions:
                        sub_view = df_comp_active_agents[
                            (df_comp_active_agents["Bucket"] == b_c) & 
                            (df_comp_active_agents["Project"] == p_c)
                        ]
                        if not sub_view.empty:
                            render_consolidated_composition_block(sub_view, f"Project: {p_c} &nbsp;|&nbsp; Bucket: {b_c} ({len(sub_view)} Agent Aktif)")

        with st.expander("🔍 **Detail Perorangan Agent Aktif (Hiredate, Kategori & Interval Ranking)**", expanded=False):
            cols_ag_detail = [
                "Rank MTD", "Ranking Interval", "Project", "Bucket", "Nama TL",
                "ID Agent", "Nama Pengguna", "Hiredate", "Kategori Agent",
                "Total Penambahan Hari Ini_Total", "Total Penerimaan Hari Ini_Total", "Recovery Rate Num"
            ]
            df_d_view = df_comp_active_agents[cols_ag_detail].copy()
            df_d_view = df_d_view.rename(columns={
                "Rank MTD": "Rank",
                "Total Penambahan Hari Ini_Total": "Total Penambahan (Monthly)",
                "Total Penerimaan Hari Ini_Total": "Total Penerimaan (Monthly)",
                "Recovery Rate Num": "Recovery Rate (%)"
            })
            df_d_view["Total Penambahan (Monthly)"] = df_d_view["Total Penambahan (Monthly)"].apply(lambda v: format_num(v, is_currency=True))
            df_d_view["Total Penerimaan (Monthly)"] = df_d_view["Total Penerimaan (Monthly)"].apply(lambda v: format_num(v, is_currency=True))
            df_d_view["Recovery Rate (%)"] = df_d_view["Recovery Rate (%)"].apply(lambda v: f"{v:.2f}%")
            display_full_table(translate_columns(df_d_view))

if ACTIVE_TAB == tab_training:
    st.markdown("### 📅 **Schedule Training Team Leader ke Agent (Khusus PMPI05)**")
    st.caption("Jadwal dan topik pembahasan training internal PMPI05. Dilengkapi proteksi password untuk edit/tambah jadwal.")

    persist_banner()

    def load_training_data():
        data = store_load("training_schedule.json", [])
        return data if isinstance(data, list) else []

    def save_training_data(data_list):
        return store_save("training_schedule.json", data_list)

    training_records = load_training_data()

    mpt05_tls_list = [
        "PMPI05-TL-001 (S1 - SK)",
        "PMPI05-TL-002 (S1 - SK)",
        "PMPI05-TL-003 (S1 - SK)",
        "PMPI05-TL-004 (S1 - SK)",
        "PMPI05-D0-TL-001 (D0 - SK)",
        "PMPI05-D0-TL-002 (D0 - SK)",
        "W-PMPI05 (S1 - LD)",
        "W-PMPI05-2 (S1 - LD)",
        "W-PMPI05-3 (S1 - LD)",
        "W-PMPI05-S0-01 (S0 - LD)",
        "W-PMPI05-S0-02 (S0 - LD)",
        "W-PMPI05-BA (S1 - LD-BA)",
        "W-PMPI05-C (C - LD-C)",
    ]

    TRAINING_ADMIN_PASSWORD = "mpt05training"

    if "training_edit_unlocked" not in st.session_state:
        st.session_state["training_edit_unlocked"] = False

    with st.expander("🔒 **Form Input / Edit Jadwal Training (Perlu Password)**", expanded=False):
        c_pwd, c_btn, _ = st.columns([2, 1.2, 3])
        with c_pwd:
            input_tr_pwd = st.text_input("Password TL / Admin:", type="password", key="input_tr_pwd")
        with c_btn:
            st.write("")
            if not st.session_state["training_edit_unlocked"]:
                if st.button("🔓 Buka Akses Edit", use_container_width=True, key="btn_unlock_tr"):
                    if input_tr_pwd in [TRAINING_ADMIN_PASSWORD, "mpt05admin"]:
                        st.session_state["training_edit_unlocked"] = True
                        st.success("Akses edit jadwal terbuka!")
                        st.rerun()
                    else:
                        st.error("Password salah!")
            else:
                if st.button("🔒 Kunci Akses", use_container_width=True, key="btn_lock_tr"):
                    st.session_state["training_edit_unlocked"] = False
                    st.rerun()

        if st.session_state["training_edit_unlocked"]:
            st.markdown("---")
            st.markdown("##### ✏️ **Tambah / Update Jadwal Training:**")
            col_f1, col_f2 = st.columns(2)
            with col_f1:
                sel_tl = st.selectbox("Pilih Team Leader:", mpt05_tls_list, key="sel_tr_tl")
                in_jadwal = st.text_input("Jadwal Training (Hari & Jam):", placeholder="Contoh: Setiap Rabu, 09:00 - 10:30 WIB", key="in_tr_jadwal")
            with col_f2:
                in_link = st.text_input("Link Gmeet / Zoom Meeting:", placeholder="https://meet.google.com/xxx-xxxx-xxx", key="in_tr_link")
                in_topik = st.text_area("Topic Pembahasan:", placeholder="Contoh: Teknik Negosiasi Nasabah Janji Bayar & Closing Penagihan", key="in_tr_topik", height=70)

            col_sub1, col_sub2 = st.columns([1.5, 4])
            with col_sub1:
                if st.button("💾 Simpan Jadwal Training", use_container_width=True, key="btn_save_tr"):
                    if not in_jadwal or not in_topik:
                        st.warning("Mohon lengkapi Jadwal dan Topic Pembahasan!")
                    else:
                        tl_name_clean = sel_tl.split(" (")[0]
                        existing_idx = next((i for i, r in enumerate(training_records) if r.get("Nama Team Leader") == tl_name_clean), -1)

                        new_entry = {
                            "Nama Team Leader": tl_name_clean,
                            "Divisi": sel_tl.split(" (")[1].replace(")", "") if " (" in sel_tl else "-",
                            "jadwal_training": in_jadwal,
                            "topic_pembahasan": in_topik,
                            "link_meeting": in_link if in_link else "-",
                            "last_updated": datetime.now().strftime("%Y-%m-%d %H:%M")
                        }

                        if existing_idx >= 0:
                            training_records[existing_idx] = new_entry
                        else:
                            training_records.append(new_entry)

                        ok_tr, msg_tr = save_training_data(training_records)
                        if ok_tr:
                            flash(f"Jadwal training untuk {tl_name_clean} berhasil disimpan! {msg_tr}", "success" if "SEMENTARA" not in msg_tr else "warning")
                            st.rerun()
                        else:
                            st.error(msg_tr)

    records_map = {r.get("Nama Team Leader"): r for r in training_records}
    final_tr_rows = []
    for tl_str in mpt05_tls_list:
        tl_n = tl_str.split(" (")[0]
        if tl_n in records_map:
            r_item = records_map[tl_n]
            final_tr_rows.append({
                "Nama Team Leader": tl_n,
                "jadwal_training": r_item.get("jadwal_training", "-"),
                "topic_pembahasan": r_item.get("topic_pembahasan", "-"),
                "link_meeting": r_item.get("link_meeting", "-"),
            })
        else:
            final_tr_rows.append({
                "Nama Team Leader": tl_n,
                "jadwal_training": "Belum Dijadwalkan",
                "topic_pembahasan": "Belum Diisi oleh TL",
                "link_meeting": "-",
            })

    df_tr_view = pd.DataFrame(final_tr_rows)
    df_tr_view.insert(0, "No", range(1, len(df_tr_view) + 1))
    display_full_table(translate_columns(df_tr_view))

if ACTIVE_TAB == tab_productivity:
    st.markdown("### 🎯 **Produktivitas Harian Agen PMPI05 (Agent Daily Productivity)**")
    st.caption("Monitoring performa operasional dan pencapaian target harian agen PMPI05 dari data daily terbaru.")

    TARGET_KEYS = ["D0 - SK", "S1 - SK", "S1 - LD", "S1 - LD-BA", "S0 - LD", "C - LD-C"]
    ADMIN_TARGET_PASSWORD = "mpt05admin"

    if "target_unlocked" not in st.session_state:
        st.session_state["target_unlocked"] = False

    persist_banner()
    with st.expander("🔒 **Pengaturan Target per Divisi / Bucket (Perlu Password untuk Mengubah)**", expanded=False):
        col_pwd, col_btn_lock, _ = st.columns([2, 1.2, 3])
        with col_pwd:
            input_pwd = st.text_input("Masukkan Password Admin:", type="password", key="input_target_pwd_prod")
        with col_btn_lock:
            st.write("")
            if not st.session_state["target_unlocked"]:
                if st.button("🔓 Buka Kunci Edit", use_container_width=True, key="btn_unlock_prod"):
                    if input_pwd == ADMIN_TARGET_PASSWORD:
                        st.session_state["target_unlocked"] = True
                        st.success("Akses edit terbuka!")
                        st.rerun()
                    else:
                        st.error("Password salah!")
            else:
                if st.button("🔒 Kunci Kembali", use_container_width=True, key="btn_lock_prod"):
                    st.session_state["target_unlocked"] = False
                    st.info("Pengaturan dikunci kembali.")
                    st.rerun()

        is_editable = st.session_state["target_unlocked"]
        DEFAULT_TARGET = {"call": 300, "work": 8.0, "sms": 75, "waba": 0, "rec_rate": 15.0}
        saved_targets = store_load("productivity_targets.json", {})
        if not isinstance(saved_targets, dict): saved_targets = {}
        tg_ver = hashlib.md5(json.dumps(saved_targets, sort_keys=True).encode()).hexdigest()[:6]
        target_configs = {}
        for b_name in TARGET_KEYS:
            sv = {**DEFAULT_TARGET, **(saved_targets.get(b_name) or {})}
            st.markdown(f"**Divisi: `{b_name}`**")
            c1, c2, c3, c4, c5 = st.columns(5)
            with c1:
                t_call = st.number_input("Target Call", min_value=0, value=int(sv["call"]), step=10, key=f"t_call_{b_name}_{tg_ver}", disabled=not is_editable)
            with c2:
                t_work = st.number_input("Waktu Kerja (Jam)", min_value=0.0, value=float(sv["work"]), step=0.5, key=f"t_work_{b_name}_{tg_ver}", disabled=not is_editable)
            with c3:
                t_sms = st.number_input("Target SMS", min_value=0, value=int(sv["sms"]), step=5, key=f"t_sms_{b_name}_{tg_ver}", disabled=not is_editable)
            with c4:
                t_waba = st.number_input("Target WABA", min_value=0, value=int(sv["waba"]), step=5, key=f"t_waba_{b_name}_{tg_ver}", disabled=not is_editable)
            with c5:
                t_rec = st.number_input("Target Rec Rate (%)", min_value=0.0, max_value=100.0, value=float(sv["rec_rate"]), step=1.0, key=f"t_rec_{b_name}_{tg_ver}", disabled=not is_editable)

            target_configs[b_name] = {
                "call": t_call,
                "work": t_work,
                "sms": t_sms,
                "waba": t_waba,
                "rec_rate": t_rec,
            }
            st.write("")

        if is_editable:
            if st.button("💾 Simpan Target (berlaku untuk semua pengguna)", key="btn_save_targets", type="primary"):
                ok_t, msg_t = store_save("productivity_targets.json", target_configs)
                if ok_t:
                    flash(f"Target per divisi berhasil disimpan! {msg_t}", "success" if "SEMENTARA" not in msg_t else "warning")
                    st.rerun()
                else:
                    st.error(msg_t)

    if not daily_files:
        st.warning("Belum ada file data harian (daily) di folder rawdata.")
    else:
        agent_productivity_list = compute_productivity_rows(tuple(daily_files))
        if agent_productivity_list is None:
            st.info("Tidak dapat memuat berkas daily.")
        else:
            df_prod_all = pd.DataFrame(agent_productivity_list)
            if df_prod_all.empty:
                st.info("Tidak ada agen PMPI05 yang ditemukan pada data harian hari ini.")
            else:
                for tl_team, group in df_prod_all.groupby("Nama TL"):
                    first_item = group.iloc[0]
                    p_code = first_item["Project"]
                    b_code = first_item["Bucket"]

                    div_key = f"{b_code} - {p_code}"
                    if div_key not in target_configs:
                        div_key = next((k for k in target_configs if b_code in k and p_code in k), TARGET_KEYS[0])

                    tg = target_configs.get(div_key, {"call": 300, "work": 8.0, "sms": 75, "waba": 0, "rec_rate": 15.0})

                    team_header = (
                        f'<div style="background-color: #064e3b; color: #ecfdf5; padding: 7px 14px; '
                        f'border-radius: 6px; font-weight: 700; font-size: 0.95rem; margin-top: 15px; margin-bottom: 8px;">'
                        f'👥 Team: {tl_team} &nbsp;|&nbsp; Divisi: {div_key} &nbsp;'
                        f'(Target Call: {tg["call"]} | Waktu: {tg["work"]} Jam | SMS: {tg["sms"]})'
                        f'</div>'
                    )
                    st.markdown(team_header, unsafe_allow_html=True)

                    html_tbl = [
                        '<div style="width: 100%; overflow-x: auto; margin-bottom: 1.2rem; border: 1.5px solid #94a3b8; border-radius: 4px; background-color: #ffffff;">'
                        '<table style="width: 100%; border-collapse: separate; border-spacing: 0; font-family: -apple-system, sans-serif; font-size: 0.82rem; text-align: center; background-color: #ffffff;">'
                        '<thead><tr>'
                        '<th style="background-color: #064e3b; color: #ecfdf5; padding: 8px 4px; border-right: 1px solid #047857;">No</th>'
                        '<th style="background-color: #064e3b; color: #ecfdf5; padding: 8px 4px; border-right: 1px solid #047857;">ID Agent</th>'
                        '<th style="background-color: #064e3b; color: #ecfdf5; padding: 8px 4px; border-right: 1px solid #047857;">Nama Agent</th>'
                        '<th style="background-color: #064e3b; color: #ecfdf5; padding: 8px 4px; border-right: 1px solid #047857;">Jumlah Total Data</th>'
                        '<th style="background-color: #064e3b; color: #ecfdf5; padding: 8px 4px; border-right: 1px solid #047857;">Jumlah Panggilan</th>'
                        '<th style="background-color: #064e3b; color: #ecfdf5; padding: 8px 4px; border-right: 1px solid #047857;">Connected Rate</th>'
                        '<th style="background-color: #064e3b; color: #ecfdf5; padding: 8px 4px; border-right: 1px solid #047857;">Waktu Kerja (Jam)</th>'
                        '<th style="background-color: #064e3b; color: #ecfdf5; padding: 8px 4px; border-right: 1px solid #047857;">Jumlah SMS</th>'
                        '<th style="background-color: #064e3b; color: #ecfdf5; padding: 8px 4px; border-right: 1px solid #047857;">Template WABA</th>'
                        '<th style="background-color: #064e3b; color: #ecfdf5; padding: 8px 4px; border-right: 1px solid #047857;">Penambahan</th>'
                        '<th style="background-color: #064e3b; color: #ecfdf5; padding: 8px 4px; border-right: 1px solid #047857;">Penerimaan</th>'
                        '<th style="background-color: #064e3b; color: #ecfdf5; padding: 8px 4px;">Recovery Rate</th>'
                        '</tr></thead><tbody>'
                    ]

                    group_sorted = group.sort_values(by="Rec_Rate", ascending=False).reset_index(drop=True)

                    for idx, row in group_sorted.iterrows():
                        c_call = "color: #dc2626; font-weight: 700;" if row["Calls"] < tg["call"] else "color: #0f172a;"
                        c_work = "color: #dc2626; font-weight: 700;" if row["Work_Time"] < tg["work"] else "color: #0f172a;"
                        c_sms = "color: #dc2626; font-weight: 700;" if row["SMS"] < tg["sms"] else "color: #0f172a;"
                        c_waba = "color: #dc2626; font-weight: 700;" if row["WABA"] < tg["waba"] else "color: #0f172a;"
                        c_rec = "color: #dc2626; font-weight: 700;" if row["Rec_Rate"] < tg["rec_rate"] else "color: #0f172a;"

                        row_html = (
                            f'<tr style="border-bottom: 1px solid #cbd5e1;">'
                            f'<td style="padding: 6px 4px; border-right: 1px solid #cbd5e1;">{idx+1}</td>'
                            f'<td style="padding: 6px 4px; border-right: 1px solid #cbd5e1; font-weight: 600;">{row["ID Agent"]}</td>'
                            f'<td style="padding: 6px 4px; border-right: 1px solid #cbd5e1;">{row["Nama Agent"]}</td>'
                            f'<td style="padding: 6px 4px; border-right: 1px solid #cbd5e1;">{int(row["Total_Data"]):,}</td>'
                            f'<td style="padding: 6px 4px; border-right: 1px solid #cbd5e1; {c_call}">{int(row["Calls"]):,}</td>'
                            f'<td style="padding: 6px 4px; border-right: 1px solid #cbd5e1;">{row["Connected_Rate"]:.2f}%</td>'
                            f'<td style="padding: 6px 4px; border-right: 1px solid #cbd5e1; {c_work}">{row["Work_Time"]:.2f}</td>'
                            f'<td style="padding: 6px 4px; border-right: 1px solid #cbd5e1; {c_sms}">{int(row["SMS"]):,}</td>'
                            f'<td style="padding: 6px 4px; border-right: 1px solid #cbd5e1; {c_waba}">{int(row["WABA"]):,}</td>'
                            f'<td style="padding: 6px 4px; border-right: 1px solid #cbd5e1;">{format_num(row["Penambahan"], is_currency=True)}</td>'
                            f'<td style="padding: 6px 4px; border-right: 1px solid #cbd5e1;">{format_num(row["Penerimaan"], is_currency=True)}</td>'
                            f'<td style="padding: 6px 4px; {c_rec}">{row["Rec_Rate"]:.2f}%</td>'
                            f'</tr>'
                        )
                        html_tbl.append(row_html)

                    tot_pen = group_sorted["Penambahan"].sum()
                    tot_rec = group_sorted["Penerimaan"].sum()
                    avg_rate = (tot_rec / tot_pen * 100.0) if tot_pen > 0 else 0.0
                    tot_data = group_sorted["Total_Data"].sum()
                    avg_calls = group_sorted["Calls"].mean()
                    tot_calls_succ = group_sorted["Calls_Success"].sum()
                    tot_calls_all = group_sorted["Calls"].sum()
                    avg_conn = group_sorted["Connected_Rate"].mean()  # rata-rata kolom Tingkat Keberhasilan Panggilan
                    avg_work = group_sorted["Work_Time"].mean()
                    tot_sms = group_sorted["SMS"].sum()
                    tot_waba = group_sorted["WABA"].sum()

                    total_html = (
                        f'<tr style="background-color: #064e3b; color: #ecfdf5; font-weight: bold; border-top: 2px solid #059669;">'
                        f'<td colspan="3" style="padding: 7px 4px; text-align: center; border-right: 1px solid #047857;">TOTAL / RATA-RATA TIM ({len(group_sorted)} AGENT)</td>'
                        f'<td style="padding: 7px 4px; border-right: 1px solid #047857;">{int(tot_data):,}</td>'
                        f'<td style="padding: 7px 4px; border-right: 1px solid #047857;">{int(avg_calls):,}</td>'
                        f'<td style="padding: 7px 4px; border-right: 1px solid #047857;">{avg_conn:.2f}%</td>'
                        f'<td style="padding: 7px 4px; border-right: 1px solid #047857;">{avg_work:.2f}</td>'
                        f'<td style="padding: 7px 4px; border-right: 1px solid #047857;">{int(tot_sms):,}</td>'
                        f'<td style="padding: 7px 4px; border-right: 1px solid #047857;">{int(tot_waba):,}</td>'
                        f'<td style="padding: 7px 4px; border-right: 1px solid #047857;">{format_num(tot_pen, is_currency=True)}</td>'
                        f'<td style="padding: 7px 4px; border-right: 1px solid #047857;">{format_num(tot_rec, is_currency=True)}</td>'
                        f'<td style="padding: 7px 4px;">{avg_rate:.2f}%</td>'
                        f'</tr>'
                    )
                    html_tbl.append(total_html)
                    html_tbl.append('</tbody></table></div>')
                    st.markdown("".join(html_tbl), unsafe_allow_html=True)

if ACTIVE_TAB == tab_wl:
    st.caption("Daftar Warning Letter untuk Agen dan Team Leader (警告信名单). Agen: Bottom 30% per periode mingguan begitu file tersedia. TL: evaluasi 2 mingguan (1-7 & 8-14, lalu 15-21 & 22-akhir bulan).")
    if not wl_dict:
        st.info("Belum ada file mingguan di folder `rawdata/WarningLetter/` (contoh: `1-7-SK.xlsx`, `8-14-LD.xlsx`, `15-21-SK.xlsx`).")
    else:
        wl_period_keys = sorted(wl_dict.keys(), key=lambda x: [int(n) for n in re.findall(r"\d+", x)] or [0])
        col_w1, col_w2, col_w3 = st.columns([2, 2.5, 1.5])
        with col_w1:
            selected_wl_period = st.selectbox("Pilih Periode Mingguan (Agent WL):", wl_period_keys, key="sel_wl_period")
        
        files_for_period = wl_dict.get(selected_wl_period, [])
        df_wl_raw = process_agent_performance_data(files_for_period, [])
        df_wl_ag, _ = calculate_warning_letter_data(df_wl_raw, f"Periode {selected_wl_period}")

        df_wl_tl = pd.DataFrame()
        wl_tl_pending_msg = None

        def _wl_start_day(key):
            nums = re.findall(r"\d+", str(key))
            return int(nums[0]) if nums else 0

        # TL dievaluasi 2 minggu sekali: (1-7 & 8-14) lalu (15-21 & 22-akhir bulan)
        sel_is_first_half = _wl_start_day(selected_wl_period) <= 14
        pair_keys = [k for k in wl_period_keys if (_wl_start_day(k) <= 14) == sel_is_first_half]
        pair_label_full = "1-7 & 8-14" if sel_is_first_half else "15-21 & 22-akhir bulan"

        if len(pair_keys) >= 2:
            combined_tl_files = []
            for pk in pair_keys: combined_tl_files.extend(wl_dict.get(pk, []))
            label_tl_period = " & ".join(pair_keys)
            with col_w2: st.info(f"Evaluasi TL 2 Mingguan: Periode **{label_tl_period}**")
            df_wl_tl_raw = process_agent_performance_data(combined_tl_files, [])
            _, df_wl_tl = calculate_warning_letter_data(df_wl_tl_raw, f"2-Minggu ({label_tl_period})")
        else:
            wl_tl_pending_msg = f"Evaluasi TL 2 mingguan ({pair_label_full}) menunggu kedua file periode tersedia."
            with col_w2: st.info(wl_tl_pending_msg)

        cols_display_ag = ["Project", "Bucket", "Rank", "ID Agent", "Nama Pengguna", "Nama TL", "Peringkat di Bucket", "Hari Kerja", "Total Penambahan (Periode)", "Total Penerimaan (Periode)", "Recovery Rate (%)", "Status WL"]
        cols_display_tl = ["Project", "Bucket", "Rank", "Nama TL", "Perusahaan", "Peringkat di Bucket", "Total Agent", "Total Penambahan (Periode)", "Total Penerimaan (Periode)", "Recovery Rate (%)", "Status WL"]

        df_export_ag = pd.DataFrame()
        if df_wl_ag is not None and not df_wl_ag.empty:
            df_export_ag = df_wl_ag[[c for c in cols_display_ag if c in df_wl_ag.columns]].rename(columns={"Peringkat di Bucket": "Rank / Total"})

        df_export_tl = pd.DataFrame()
        if df_wl_tl is not None and not df_wl_tl.empty:
            df_export_tl = df_wl_tl[[c for c in cols_display_tl if c in df_wl_tl.columns]].rename(columns={"Peringkat di Bucket": "Rank / Total"})

        excel_buffer = io.BytesIO()
        with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
            if not df_export_ag.empty:
                df_export_ag.to_excel(writer, sheet_name="WL_Agent_PMPI05", index=False)
            else:
                pd.DataFrame({"Keterangan": ["N/A"]}).to_excel(writer, sheet_name="WL_Agent_PMPI05", index=False)
            
            if not df_export_tl.empty:
                df_export_tl.to_excel(writer, sheet_name="WL_TL_PMPI05", index=False)
            else:
                pd.DataFrame({"Keterangan": ["N/A"]}).to_excel(writer, sheet_name="WL_TL_PMPI05", index=False)

        with col_w3:
            st.write("")
            st.download_button(
                label="Unduh Data WL (.xlsx)",
                data=excel_buffer.getvalue(),
                file_name=f"Warning_Letter_PMPI05_Periode_{selected_wl_period}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

        wl_sub_tabs = st.tabs([label for label, _, _ in TARGET_BUCKETS])
        def render_wl_tables(df_target_ag, df_target_tl, title_text=None):
            if title_text: st.markdown(f'<div class="clean-group-title">{title_text}</div>', unsafe_allow_html=True)
            col_l, col_r = st.columns([1, 1], gap="small")
            with col_l:
                st.markdown('<div class="section-banner-title">Warning Letter Agent (Bottom 30%)</div>', unsafe_allow_html=True)
                if df_target_ag is None or df_target_ag.empty: st.success("Tidak ada agen PMPI05 yang terkena Warning Letter di bucket ini.")
                else: display_full_table(translate_columns(df_target_ag[[c for c in cols_display_ag if c in df_target_ag.columns]]))
            with col_r:
                st.markdown('<div class="section-banner-title tl">Warning Letter TL (Evaluasi 2 Minggu)</div>', unsafe_allow_html=True)
                if wl_tl_pending_msg: st.info(wl_tl_pending_msg)
                elif df_target_tl is None or df_target_tl.empty: st.success("Tidak ada Team Leader PMPI05 yang terkena Warning Letter di bucket ini.")
                else: display_full_table(translate_columns(df_target_tl[[c for c in cols_display_tl if c in df_target_tl.columns]]))

        for tab_w, (w_label, b_filt, p_filt) in zip(wl_sub_tabs, TARGET_BUCKETS):
            with tab_w:
                if b_filt and p_filt:
                    ag_b = df_wl_ag[(df_wl_ag["Bucket"] == b_filt) & (df_wl_ag["Project"] == p_filt)] if df_wl_ag is not None and not df_wl_ag.empty else pd.DataFrame()
                    tl_b = df_wl_tl[(df_wl_tl["Bucket"] == b_filt) & (df_wl_tl["Project"] == p_filt)] if df_wl_tl is not None and not df_wl_tl.empty else pd.DataFrame()
                    render_wl_tables(ag_b, tl_b)
                else:
                    projects_ag = df_wl_ag["Project"].tolist() if df_wl_ag is not None and not df_wl_ag.empty else []
                    projects_tl = df_wl_tl["Project"].tolist() if df_wl_tl is not None and not df_wl_tl.empty else []
                    all_p = sorted(list(set(projects_ag + projects_tl)))
                    for p_item in all_p:
                        ag_p = df_wl_ag[df_wl_ag["Project"] == p_item] if df_wl_ag is not None and not df_wl_ag.empty else pd.DataFrame()
                        tl_p = df_wl_tl[df_wl_tl["Project"] == p_item] if df_wl_tl is not None and not df_wl_tl.empty else pd.DataFrame()
                        b_list_items = []
                        if not ag_p.empty and "Bucket" in ag_p.columns:
                            b_list_items.extend(ag_p["Bucket"].dropna().tolist())
                        if not tl_p.empty and "Bucket" in tl_p.columns:
                            b_list_items.extend(tl_p["Bucket"].dropna().tolist())
                        b_list = sorted(list(set(b_list_items)))
                        for b_item in b_list:
                            render_wl_tables(ag_p[ag_p["Bucket"] == b_item] if not ag_p.empty else pd.DataFrame(), tl_p[tl_p["Bucket"] == b_item] if not tl_p.empty else pd.DataFrame(), f"Project: {p_item} | Bucket: {b_item}")

if ACTIVE_TAB in (tab_track_agent, tab_track_tl, tab_track_comp):
    all_period_records = {}
    for p_code in sorted(track_agent_dict.keys()):
        df_p_proc = process_agent_performance_data(track_agent_dict[p_code], [])
        if not df_p_proc.empty:
            all_period_records[f"Bln {p_code[:2]}"] = df_p_proc[df_p_proc["Apakah Ikut Berkompetisi"] == "Ya"].copy()

    if not df_agents_processed.empty:
        cur_m_str = datetime.now().strftime("%m")
        all_period_records[f"Bln {cur_m_str} (MTD)"] = df_agents_processed[df_agents_processed["Apakah Ikut Berkompetisi"] == "Ya"].copy()

if ACTIVE_TAB == tab_track_agent:
    st.caption("Memantau rekam jejak historis agen PMPI05 lintas bulan dari folder `rawdata/TrackRecordAgent/` + MTD Berjalan.")
    if not all_period_records:
        st.info("Belum ada data historis di folder `rawdata/TrackRecordAgent/`.")
    else:
        mpt_agents_dict = {}
        for p_label, df_p in all_period_records.items():
            for (p, b), grp in df_p.groupby(["Project", "Bucket"]):
                grp_sorted = grp.copy()
                grp_sorted["_rate"] = (grp_sorted["Total Penambahan Hari Ini_Total"] > 0).astype(int) * (
                    grp_sorted["Total Penerimaan Hari Ini_Total"] / grp_sorted["Total Penambahan Hari Ini_Total"].replace(0, 1) * 100
                )
                grp_sorted = grp_sorted.sort_values(by="_rate", ascending=False).reset_index(drop=True)
                total_in_bucket = len(grp_sorted)

                for idx_rank, ag in grp_sorted.iterrows():
                    perush_name = str(ag.get("Perusahaan", "")).upper()
                    tl_name = str(ag.get("Nama TL", "")).upper()

                    if "PMPI05" in perush_name or "PMPI05" in tl_name:
                        id_ag = str(ag.get("ID Agent", "")).strip()
                        if id_ag not in mpt_agents_dict:
                            mpt_agents_dict[id_ag] = {
                                "ID Agent": id_ag, "Nama Pengguna": str(ag.get("Nama Pengguna", "")).strip(),
                                "Status Kerja": ag.get("Status Kerja", "Aktif"), "rates": [], "is_top_30_list": [], "is_bottom_30_list": [], "history": {},
                            }

                        rec_rate_val = ag["_rate"]
                        actual_rank = idx_rank + 1
                        pct_in_bucket = actual_rank / total_in_bucket if total_in_bucket > 0 else 1.0

                        mpt_agents_dict[id_ag]["rates"].append(rec_rate_val)
                        mpt_agents_dict[id_ag]["is_top_30_list"].append(pct_in_bucket <= 0.30)
                        mpt_agents_dict[id_ag]["is_bottom_30_list"].append(pct_in_bucket > 0.70)
                        mpt_agents_dict[id_ag]["history"][p_label] = f"{rec_rate_val:.2f}% (Rank #{actual_rank}/{total_in_bucket}) | {p}-{b}"

        history_rows = []
        p_columns = list(all_period_records.keys())
        for id_ag, data in mpt_agents_dict.items():
            avg_rate = sum(data["rates"]) / len(data["rates"]) if data["rates"] else 0.0
            tot_m = len(data["rates"])

            if tot_m <= 1: trend_label = "Data Baru 🆕"
            elif all(data["is_top_30_list"]): trend_label = "Konsisten TOP 🌟"
            elif all(data["is_bottom_30_list"]): trend_label = "Konsisten BOTTOM ⚠️"
            elif all(data["rates"][i] < data["rates"][i+1] for i in range(tot_m - 1)): trend_label = "Terus Meningkat 📈"
            elif all(data["rates"][i] > data["rates"][i+1] for i in range(tot_m - 1)): trend_label = "Terus Menurun 📉"
            else: trend_label = "Fluktuatif 🔄"

            is_resign_val = 1 if str(data["Status Kerja"]).strip().lower() == "resign" else 0

            row_item = {
                "ID Agent": data["ID Agent"], "Nama Pengguna": data["Nama Pengguna"], "Status Kerja": data["Status Kerja"],
                "Rata-rata Rate (All-Time)": f"{avg_rate:.2f}%", "Analisis Kinerja": trend_label,
                "_is_resign": is_resign_val,
                "_order_val": RANK_ORDER.get(trend_label, 9), "_avg_sort": avg_rate,
            }
            for p_col in p_columns: row_item[p_col] = data["history"].get(p_col, "-")
            history_rows.append(row_item)

        df_hist_ag = pd.DataFrame(history_rows)
        if df_hist_ag.empty: st.info("Tidak ada data agen PMPI05.")
        else:
            df_hist_ag = df_hist_ag.sort_values(
                by=["_is_resign", "_order_val", "_avg_sort"],
                ascending=[True, True, False]
            ).reset_index(drop=True)
            df_hist_ag.insert(0, "Ranking (Avg)", [f"#{i+1}" for i in range(len(df_hist_ag))])
            df_hist_ag.drop(columns=["_is_resign", "_order_val", "_avg_sort"], inplace=True)
            display_full_table(translate_columns(df_hist_ag))

if ACTIVE_TAB == tab_track_tl:
    st.caption("Memantau rekam jejak kinerja seluruh Team Leader PMPI05 lintas bulan dari folder `rawdata/Bulanan/`.")
    if not all_bulanan_dict:
        st.info("Belum ada data bulanan di folder `rawdata/Bulanan/`.")
    else:
        tl_period_records = {}
        for b_code in sorted(all_bulanan_dict.keys(), key=lambda k: month_order(int(k))):
            df_b_proc = process_department_weekly_data(all_bulanan_dict[b_code])
            if not df_b_proc.empty:
                tl_period_records[f"Bulan {b_code}"] = df_b_proc

        mpt_tl_dict = {}
        for p_label, df_p in tl_period_records.items():
            for (p, b), grp in df_p.groupby(["Project", "Bucket"]):
                tl_summary = []
                for tl_name, tl_grp in grp.groupby("Nama TL"):
                    pen = tl_grp["Total Penambahan"].sum()
                    rec = tl_grp["Total Penerimaan"].sum()
                    rate = (rec / pen * 100) if pen > 0 else 0.0
                    tl_summary.append({
                        "Nama TL": tl_name, "Perusahaan": tl_grp.iloc[0].get("Perusahaan", ""),
                        "rate": rate, "pen": pen, "rec": rec,
                    })

                df_tl_grp = pd.DataFrame(tl_summary).sort_values(by="rate", ascending=False).reset_index(drop=True)
                total_tls = len(df_tl_grp)

                for idx_rank, tl_r in df_tl_grp.iterrows():
                    tl_name = str(tl_r["Nama TL"]).strip()
                    perush_name = str(tl_r["Perusahaan"]).upper()

                    if "PMPI05" in tl_name.upper() or "PMPI05" in perush_name:
                        if tl_name not in mpt_tl_dict:
                            mpt_tl_dict[tl_name] = {"Nama TL": tl_name, "Status TL": "Aktif", "rates": [], "ranks_pct": [], "history": {}}

                        rec_rate_val = tl_r["rate"]
                        actual_rank = idx_rank + 1
                        mpt_tl_dict[tl_name]["rates"].append(rec_rate_val)
                        mpt_tl_dict[tl_name]["ranks_pct"].append(actual_rank / total_tls if total_tls > 0 else 1.0)
                        mpt_tl_dict[tl_name]["history"][p_label] = f"{rec_rate_val:.2f}% (Rank #{actual_rank}/{total_tls}) | {p}-{b}"

        tl_history_rows = []
        p_columns = list(tl_period_records.keys())
        for tl_name, data in mpt_tl_dict.items():
            avg_rate = sum(data["rates"]) / len(data["rates"]) if data["rates"] else 0.0
            tot_tl_m = len(data["rates"])

            if tot_tl_m <= 1: trend_label = "Data Baru 🆕"
            elif all(pct <= 0.30 for pct in data["ranks_pct"]): trend_label = "Konsisten TOP 🌟"
            elif all(pct >= 0.70 for pct in data["ranks_pct"]): trend_label = "Konsisten BOTTOM ⚠️"
            elif all(data["rates"][i] <= data["rates"][i+1] for i in range(tot_tl_m - 1)): trend_label = "Terus Meningkat 📈"
            elif all(data["rates"][i] >= data["rates"][i+1] for i in range(tot_tl_m - 1)): trend_label = "Terus Menurun 📉"
            else: trend_label = "Fluktuatif 🔄"

            row_item = {
                "Nama TL": data["Nama TL"], "Status TL": data["Status TL"],
                "Rata-rata Rate (All-Time)": f"{avg_rate:.2f}%", "Analisis Kinerja": trend_label,
                "_order_val": RANK_ORDER.get(trend_label, 9), "_avg_sort": avg_rate,
            }
            for p_col in p_columns: row_item[p_col] = data["history"].get(p_col, "-")
            tl_history_rows.append(row_item)

        df_hist_tl = pd.DataFrame(tl_history_rows)
        if df_hist_tl.empty: st.info("Tidak ada data TL PMPI05.")
        else:
            df_hist_tl = df_hist_tl.sort_values(by=["_order_val", "_avg_sort"], ascending=[True, False]).reset_index(drop=True)
            df_hist_tl.insert(0, "Ranking (Avg)", [f"#{i+1}" for i in range(len(df_hist_tl))])
            df_hist_tl.drop(columns=["_order_val", "_avg_sort"], inplace=True)
            display_full_table(translate_columns(df_hist_tl))

if ACTIVE_TAB == tab_track_comp:
    st.caption("Perbandingan Recovery Rate dan Ranking antar Perusahaan bersebelahan lintas bulan (Bulan Final + MTD Berjalan + Daily).")
    
    comp_period_data = {}
    sorted_all_months = sorted(all_bulanan_dict.keys(), key=lambda k: month_order(int(k)))
    past_month_keys = sorted_all_months[:-1] if len(sorted_all_months) > 1 else []

    for b_code in past_month_keys:
        df_b_p = process_department_weekly_data(all_bulanan_dict[b_code])
        if not df_b_p.empty:
            yr = datetime.now().year - (1 if int(b_code) > datetime.now().month else 0)
            comp_period_data[f"Bulan {b_code}/{yr} ({yr}年{int(b_code)}月份)"] = df_b_p

    if "Monthly" in weekly_dict:
        df_curr_m = process_department_weekly_data(weekly_dict["Monthly"])
        if not df_curr_m.empty:
            acc_rows = []
            for (p_c, b_c, comp_n), grp in df_curr_m.groupby(["Project", "Bucket", "Perusahaan"]):
                pen_f = grp["Total Penambahan"].sum()
                rec_f = grp["Total Penerimaan"].sum()

                d_val = daily_comp_map.get((p_c, b_c, comp_n), {"pen": 0.0, "rec": 0.0})
                pen_tot = pen_f + d_val["pen"]
                rec_tot = rec_f + d_val["rec"]

                acc_rows.append({
                    "Project": p_c,
                    "Bucket": b_c,
                    "Nama TL": grp.iloc[0]["Nama TL"],
                    "Perusahaan": comp_n,
                    "Total Penambahan": pen_tot,
                    "Total Penerimaan": rec_tot,
                })
            comp_period_data["MTD Berjalan (当月至今)"] = pd.DataFrame(acc_rows)

    if not comp_period_data:
        st.info("Belum ada data bulanan di folder `rawdata/Bulanan/`.")
    else:
        def get_compact_company_table(df_subset):
            rows = []
            for comp_name, grp in df_subset.groupby("Perusahaan"):
                pen = grp["Total Penambahan"].sum()
                rec = grp["Total Penerimaan"].sum()
                rate = (rec / pen * 100) if pen > 0 else 0.0
                first_r = grp.iloc[0]
                rows.append({
                    "Project": first_r.get("Project", ""),
                    "Bucket": first_r.get("Bucket", ""),
                    "Perusahaan": comp_name,
                    "_rate_num": rate,
                    "Recovery Rate": f"{rate:.2f}%",
                })
            df_res = pd.DataFrame(rows)
            if df_res.empty: return df_res
            df_res = df_res.sort_values(by="_rate_num", ascending=False).reset_index(drop=True)
            df_res["Ranking"] = [f"#{i+1}" for i in range(len(df_res))]
            return df_res[["Project", "Bucket", "Perusahaan", "Recovery Rate", "Ranking"]]

        target_groups = [("SK", "D0"), ("SK", "S1"), ("LD", "S0"), ("LD", "S1"), ("LD-BA", "S1"), ("LD-C", "C")]
        period_keys = list(comp_period_data.keys())

        for proj, buck in target_groups:
            has_data = any(
                not comp_period_data[k][(comp_period_data[k]["Project"] == proj) & (comp_period_data[k]["Bucket"] == buck)].empty
                for k in period_keys
            )
            if not has_data: continue

            st.markdown(f'<div class="clean-group-title">Project (项目): {proj} &nbsp;|&nbsp; Bucket (阶段): {buck}</div>', unsafe_allow_html=True)
            cols = st.columns(len(period_keys))
            for idx, p_label in enumerate(period_keys):
                with cols[idx]:
                    st.markdown(f'<div class="month-header-clean">{p_label}</div>', unsafe_allow_html=True)
                    df_period_all = comp_period_data[p_label]
                    df_p_b = df_period_all[(df_period_all["Project"] == proj) & (df_period_all["Bucket"] == buck)]
                    if df_p_b.empty:
                        st.caption("Tidak ada data (暂无数据)")
                    else:
                        tbl_comp = get_compact_company_table(df_p_b)
                        if not tbl_comp.empty:
                            display_full_table(translate_columns(tbl_comp))
            st.write("")

if ACTIVE_TAB == tab_template:
    TEMPLATE_FILE = os.path.join(BASE_DIR, "template_penagihan.json")
    TEMPLATE_PASSWORD = "mpt05template"

    if "template_unlocked" not in st.session_state:
        st.session_state["template_unlocked"] = False

    if not st.session_state["template_unlocked"]:
        st.warning("🔒 Menu ini dilindungi. Masukkan password Team Leader / Admin untuk mengakses.")
        c_p1, c_p2, _ = st.columns([2, 1, 3])
        with c_p1:
            input_pass = st.text_input("Password Menu Template:", type="password", key="input_tpl_pwd")
        with c_p2:
            st.write("")
            if st.button("🔓 Masuk", use_container_width=True):
                if input_pass == TEMPLATE_PASSWORD:
                    st.session_state["template_unlocked"] = True
                    st.success("Akses berhasil dibuka!")
                    st.rerun()
                else:
                    st.error("Password salah!")
    else:
        if st.button("🔒 Kunci Kembali Menu", key="lock_tpl_btn"):
            st.session_state["template_unlocked"] = False
            st.rerun()

        st.markdown("---")

        persist_banner()

        def load_templates():
            data = store_load("template_penagihan.json", [])
            return data if isinstance(data, list) else []

        def save_templates(data_list):
            return store_save("template_penagihan.json", data_list)

        templates_data = load_templates()

        sub_tpl_1, sub_tpl_2, sub_tpl_input = st.tabs(["📌 Template Normal", "📂 Template Lainnya", "➕ Input / Tambah Template (TL)"])

        with sub_tpl_input:
            st.markdown("##### ✏️ **Form Input Template Penagihan oleh TL:**")
            st.caption("Gunakan tombol 'Enter' untuk memberikan spasi dan jarak antar baris pada isi konten.")
            
            divisi_opts = ["S1 - SK", "D0 - SK", "S1 - LD", "S1 - LD-BA", "S0 - LD", "C - LD-C", "Semua Divisi"]
            waktu_opts = ["Pagi", "Siang", "Sore", "Malam"]
            kategori_opts = ["Normal", "Lainnya"]

            col_f1, col_f2 = st.columns(2)
            with col_f1:
                in_divisi = st.selectbox("Divisi:", divisi_opts, key="tpl_div")
                in_kategori = st.selectbox("Submenu Kategori:", kategori_opts, key="tpl_kat")
            with col_f2:
                in_waktu = st.selectbox("Ditagih di Waktu:", waktu_opts, key="tpl_waktu")
                in_pembuat = st.text_input("Nama / ID Team Leader:", placeholder="Contoh: PMPI05-TL-001", key="tpl_tl")

            in_konten = st.text_area(
                "Isi Kontent Template (Gunakan Spasi/Enter untuk mengatur jarak):", 
                placeholder="Selamat pagi {Customer}, Diharapkan pembayaran dapat diselesaikan hari ini.", 
                height=150, 
                key="tpl_konten"
            )

            if st.button("💾 Simpan Template Baru", use_container_width=True):
                if not in_konten or not in_pembuat:
                    st.warning("Mohon lengkapi Nama TL dan Isi Kontent Template!")
                else:
                    new_tpl = {
                        "divisi": in_divisi,
                        "kategori": in_kategori,
                        "waktu": in_waktu,
                        "pembuat": in_pembuat,
                        "kontent": in_konten,
                        "tanggal": datetime.now().strftime("%Y-%m-%d %H:%M")
                    }
                    templates_data.append(new_tpl)
                    ok_tp, msg_tp = save_templates(templates_data)
                    if ok_tp:
                        flash(f"Template berhasil disimpan! {msg_tp}", "success" if "SEMENTARA" not in msg_tp else "warning")
                        st.rerun()
                    else:
                        st.error(msg_tp)

        def render_template_list(target_kategori):
            filtered = [t for t in templates_data if t.get("kategori") == target_kategori]
            if not filtered:
                st.info(f"Belum ada data untuk kategori {target_kategori}.")
                return

            table_rows = []
            for idx, item in enumerate(filtered):
                konten_formatted = item.get("kontent", "").replace("\n", "<br>")
                table_rows.append({
                    "No": f"#{idx+1}",
                    "Divisi": item.get("divisi"),
                    "Waktu Penagihan": item.get("waktu"),
                    "Isi Konten": f'<div style="text-align: left; padding: 6px; line-height: 1.5; white-space: normal;">{konten_formatted}</div>',
                    "Dibuat Oleh": item.get("pembuat"),
                    "_raw_index": templates_data.index(item)
                })

            df_tpl = pd.DataFrame(table_rows)
            display_full_table(df_tpl.drop(columns=["_raw_index"]))

            st.markdown("---")
            st.markdown("##### 🗑️ **Hapus Template Terpilih:**")
            col_del1, col_del2, col_del3 = st.columns([2, 1.5, 2])
            with col_del1:
                del_num = st.selectbox(
                    "Pilih Nomor Template yang akan dihapus:", 
                    options=[r["No"] for r in table_rows],
                    key=f"sel_del_{target_kategori}"
                )
            with col_del2:
                del_pwd_input = st.text_input("Password Hapus:", type="password", key=f"pwd_del_{target_kategori}")
            with col_del3:
                st.write("")
                if st.button(f"🗑️ Hapus ({del_num})", key=f"btn_del_exec_{target_kategori}", use_container_width=True):
                    if del_pwd_input == TEMPLATE_PASSWORD:
                        target_row = next((r for r in table_rows if r["No"] == del_num), None)
                        if target_row:
                            original_idx = target_row["_raw_index"]
                            templates_data.pop(original_idx)
                            ok_tp, msg_tp = save_templates(templates_data)
                            if ok_tp:
                                flash(f"Template {del_num} berhasil dihapus! {msg_tp}", "success" if "SEMENTARA" not in msg_tp else "warning")
                                st.rerun()
                            else:
                                st.error(msg_tp)
                    else:
                        st.error("Password Hapus salah!")

        with sub_tpl_1:
            st.markdown("#### **Daftar Template Normal**")
            render_template_list("Normal")

        with sub_tpl_2:
            st.markdown("#### **Daftar Template Lainnya**")
            render_template_list("Lainnya")

if ACTIVE_TAB == tab_filter:
    st.markdown("### **Filter Data (Hapus yang tidak perlu)**")
    st.caption("copy dan paste hasil data yang sudah kalian cari di box dibawah ini, lalu klik tombol 'Proses & Filter'. Hasilnya akan muncul di bawahnya dan siap untuk dicopy.")

    st.session_state.setdefault("filter_run_count", 0)
    st.session_state.setdefault("filter_result_text", "")
    st.session_state.setdefault("filter_result_count", 0)

    raw_input = st.text_area(
        "Paste data di sini:",
        height=260,
        placeholder="Paste teks data Anda di sini...",
        key="filter_raw_input",
    )

    if st.button("Proses & Filter", type="primary"):
        if not raw_input.strip():
            st.warning("Silakan paste data terlebih dahulu.")
        else:
            def _clean_label_line(line):
                return re.sub(r"^[^\w]+", "", line).strip()

            lines = [ln.strip() for ln in raw_input.splitlines() if ln.strip()]
            entries = []
            current = {}
            in_alamat_block = False

            for ln in lines:
                if re.match(r"^(#\d+|👤\s*Anggota\s*\d+|---\s*KEPALA KELUARGA\s*---|---\s*ANGGOTA)", ln, re.I):
                    if current.get("nama") or current.get("hub") or current.get("kerja") or current.get("alamat_parts"):
                        entries.append(current)
                    current = {}
                    in_alamat_block = False
                    continue

                if re.match(r"^[═─\-]{5,}$", ln):
                    in_alamat_block = False
                    continue

                if "═══ ALAMAT ═══" in ln.upper():
                    in_alamat_block = True
                    continue

                clean_ln = _clean_label_line(ln)

                if in_alamat_block:
                    if ":" not in clean_ln:
                        current.setdefault("alamat_parts", []).append(ln)
                        continue
                    else:
                        in_alamat_block = False

                if ":" not in clean_ln:
                    continue

                key, val = clean_ln.split(":", 1)
                k = key.strip().upper()
                v = val.strip()

                if any(skip in k for skip in ["NIK", "NO KK", "NO. KK", "AGAMA", "DARAH", "TTL", "LAHIR", "DIDIK", "PENDIDIKAN", "STATUS", "NIKAH", "IBU", "AYAH", "JK", "JENIS KELAMIN", "JUMLAH ANGGOTA", "HALAMAN", "SUMBER"]):
                    continue

                if k == "NAMA":
                    if current.get("nama"):
                        entries.append(current)
                        current = {}
                        in_alamat_block = False
                    current["nama"] = v
                elif k in ("HUB", "HUB KELUARGA", "HUBUNGAN KELUARGA"):
                    current["hub"] = v
                elif k in ("KERJA", "PEKERJAAN"):
                    current["kerja"] = v
                elif k in ("ALAMAT LENGKAP", "ALAMAT", "KEL/KEC", "KOTA/PROV", "KECAMATAN", "KOTA", "PROVINSI"):
                    if v and v != "-":
                        current.setdefault("alamat_parts", []).append(v)

            if current.get("nama") or current.get("hub") or current.get("kerja") or current.get("alamat_parts"):
                entries.append(current)

            if not entries:
                st.session_state["filter_result_text"] = ""
                st.session_state["filter_result_count"] = 0
                st.info("Tidak ada data yang cocok ditemukan.")
            else:
                hasil_blocks = []
                for idx, e in enumerate(entries, 1):
                    alamat_str = ", ".join(dict.fromkeys(e.get("alamat_parts", []))) or "-"
                    block = (
                        f"Nama   : {e.get('nama', '-')}\n"
                        f"Hub    : {e.get('hub', '-')}\n"
                        f"Kerja  : {e.get('kerja', '-')}\n"
                        f"Alamat : {alamat_str}"
                    )
                    if len(entries) > 1:
                        block = f"#{idx}\n" + block
                    hasil_blocks.append(block)

                st.session_state["filter_result_text"] = "\n\n".join(hasil_blocks)
                st.session_state["filter_result_count"] = len(entries)
                st.session_state["filter_run_count"] += 1

    if st.session_state["filter_result_count"] > 0:
        import streamlit.components.v1 as components

        st.success(f"Berhasil memfilter {st.session_state['filter_result_count']} data.")
        st.text_area(
            "Hasil (siap copy):",
            value=st.session_state["filter_result_text"],
            height=280,
            key=f"filter_output_{st.session_state['filter_run_count']}",
        )

        payload_json = json.dumps(st.session_state["filter_result_text"])
        components.html(
            f"""
            <div style="display:flex;align-items:center;gap:10px;font-family:'Plus Jakarta Sans',sans-serif;">
                <button id="btnCopyFilter" onclick="copyFilterText()" style="
                    background:#0f172a;color:#ffffff;border:none;border-radius:6px;
                    padding:8px 16px;font-size:0.85rem;font-weight:600;cursor:pointer;">
                    📋 Copy Hasil
                </button>
                <span id="copyStatus" style="font-size:0.83rem;color:#059669;font-weight:600;"></span>
            </div>
            <script>
                const filterText = {payload_json};
                function copyFilterText() {{
                    const statusEl = document.getElementById("copyStatus");
                    if (navigator.clipboard && navigator.clipboard.writeText) {{
                        navigator.clipboard.writeText(filterText).then(() => {{
                            statusEl.textContent = "✅ Tersalin ke clipboard!";
                        }}).catch(() => fallbackCopy(statusEl));
                    }} else {{
                        fallbackCopy(statusEl);
                    }}
                }}
                function fallbackCopy(statusEl) {{
                    const ta = document.createElement("textarea");
                    ta.value = filterText;
                    document.body.appendChild(ta);
                    ta.select();
                    document.execCommand("copy");
                    document.body.removeChild(ta);
                    statusEl.textContent = "✅ Tersalin ke clipboard!";
                }}
            </script>
            """,
            height=46,
        )