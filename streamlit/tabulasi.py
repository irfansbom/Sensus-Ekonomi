import glob
import os

import pandas as pd
import streamlit as st

st.set_page_config(page_title="Viewer CSV", layout="wide")

# ====== KONFIGURASI ======
FOLDER_CSV = "/home/boms/Documents/share/Tabulasi Data SE"  # ganti ke folder CSV Anda
MAX_OPSI_DROPDOWN = 200  # kolom dengan unique <= ini dipakai multiselect
BARIS_PREVIEW = 1000  # batas baris yang ditampilkan di tabel
# =========================


@st.cache_data(ttl=30, show_spinner=False)  # cek ulang folder tiap 30 detik
def daftar_file(folder: str, _sig: float):
    path = glob.glob(os.path.join(folder, "**", "*.csv"), recursive=True)
    return sorted(path, key=lambda p: os.path.relpath(p, folder).lower())


@st.cache_data(show_spinner="Membaca CSV...")
def baca_csv(path: str, mtime: float) -> pd.DataFrame:
    for enc in ("utf-8", "utf-8-sig", "latin-1"):
        try:
            return pd.read_csv(path, dtype=str, encoding=enc, low_memory=False,delimiter="|")
        except UnicodeDecodeError:
            continue
        except pd.errors.ParserError:
            return pd.read_csv(path, dtype=str, encoding=enc, sep=None, engine="python")
    return pd.read_csv(path, dtype=str, encoding="latin-1", on_bad_lines="skip")


def tampilkan_filter(df: pd.DataFrame) -> pd.DataFrame:
    st.sidebar.subheader("Filter Kolom")

    kolom_dipilih = st.sidebar.multiselect(
        "Kolom yang dipakai untuk filter",
        options=list(df.columns),
        help="Pilih kolom yang ingin difilter. Kosongkan untuk tanpa filter.",
    )

    mask = pd.Series(True, index=df.index)

    for kol in kolom_dipilih:
        seri = df[kol]
        n_unik = seri.nunique(dropna=True)
        key = f"flt_{kol}"

        with st.sidebar.expander(f"{kol}  ({n_unik} unik)", expanded=True):
            if n_unik <= MAX_OPSI_DROPDOWN:
                opsi = sorted(seri.dropna().unique().tolist())
                if seri.isna().any():
                    opsi = ["(kosong)"] + opsi
                pilihan = st.multiselect("Nilai", opsi, key=key)
                if pilihan:
                    cocok = seri.isin(pilihan)
                    if "(kosong)" in pilihan:
                        cocok |= seri.isna()
                    mask &= cocok
            else:
                teks = st.text_input("Mengandung teks", key=key)
                if teks:
                    mask &= seri.fillna("").str.contains(teks, case=False, regex=False)

    return df[mask]


# ====== UI ======
st.title("📂 Viewer Data Mikro CSV")
sig = os.stat(FOLDER_CSV).st_mtime
files = daftar_file(FOLDER_CSV, sig)
if not files:
    st.warning(f"Tidak ada file CSV di folder: `{FOLDER_CSV}`")
    st.stop()

nama_tampil = {os.path.relpath(p, FOLDER_CSV): p for p in files}

st.sidebar.header("Pilih File")
if st.sidebar.button("🔄 Muat ulang daftar file"):
    daftar_file.clear()
    st.rerun()

cari = st.sidebar.text_input(
    "Cari nama file", placeholder="ketik untuk mempersempit..."
)
opsi_file = [n for n in nama_tampil if cari.lower() in n.lower()]
st.sidebar.caption(f"{len(opsi_file)} dari {len(nama_tampil)} file")

if not opsi_file:
    st.info("Tidak ada file yang cocok dengan pencarian.")
    st.stop()

pilihan_file = st.sidebar.selectbox("File CSV", opsi_file)

# reset filter saat ganti file
if st.session_state.get("file_aktif") != pilihan_file:
    for k in [k for k in st.session_state if k.startswith("flt_")]:
        del st.session_state[k]
    st.session_state["file_aktif"] = pilihan_file

df = baca_csv(nama_tampil[pilihan_file], os.path.getmtime(nama_tampil[pilihan_file]))
df_filter = tampilkan_filter(df)

c1, c2, c3 = st.columns(3)
c1.metric("Total baris", f"{len(df):,}")
c2.metric("Setelah filter", f"{len(df_filter):,}")
c3.metric("Jumlah kolom", len(df.columns))

st.subheader(pilihan_file)
st.dataframe(df_filter.head(BARIS_PREVIEW), use_container_width=True, height=500)
if len(df_filter) > BARIS_PREVIEW:
    st.caption(f"Menampilkan {BARIS_PREVIEW:,} baris pertama dari {len(df_filter):,}.")

st.download_button(
    "⬇️ Download hasil filter (CSV)",
    data=df_filter.to_csv(index=False).encode("utf-8-sig"),
    file_name=f"filter_{os.path.basename(pilihan_file)}",
    mime="text/csv",
)
