import streamlit as st

from cleaning_core import (CleaningError, cek_awal, daftar_sheet, jalankan_cleaning,
                           scan_header, status_cek)

st.set_page_config(page_title="Cleaning KK Movement Utang Klaim", page_icon="🧹", layout="wide",
                   initial_sidebar_state="expanded")

# ====================================================== LIQUID GLASS (CSS)
GLASS_CSS = """
<style>
:root{
  --g-bg: linear-gradient(135deg, rgba(255,255,255,.62), rgba(255,255,255,.26));
  --g-bg-soft: linear-gradient(135deg, rgba(255,255,255,.48), rgba(255,255,255,.18));
  --g-border: 1px solid rgba(255,255,255,.70);
  --g-shadow: 0 10px 36px rgba(70,80,170,.16), inset 0 1px 0 rgba(255,255,255,.95), inset 0 -1px 0 rgba(255,255,255,.30);
  --g-blur: blur(22px) saturate(180%);
  --g-radius: 22px;
}
html, body, .stApp, [data-testid="stAppViewContainer"]{
  font-family: -apple-system, BlinkMacSystemFont, "SF Pro Display", "Inter", "Segoe UI", sans-serif !important;
}
.stApp{
  background:
    radial-gradient(42rem 32rem at 8% 12%,  rgba(129,140,248,.55), transparent 62%),
    radial-gradient(38rem 30rem at 92% 8%,  rgba(244,114,182,.45), transparent 62%),
    radial-gradient(44rem 34rem at 78% 92%, rgba(56,189,248,.50),  transparent 62%),
    radial-gradient(36rem 28rem at 12% 88%, rgba(52,211,153,.38),  transparent 62%),
    linear-gradient(135deg, #eef2ff 0%, #fdf2f8 55%, #ecfeff 100%);
  background-attachment: fixed;
}
[data-testid="stHeader"]{ background: transparent !important; }
.block-container{ padding-top: 2.2rem; max-width: 1200px; }

/* sidebar */
[data-testid="stSidebar"]{
  background: var(--g-bg-soft) !important;
  backdrop-filter: var(--g-blur); -webkit-backdrop-filter: var(--g-blur);
  border-right: var(--g-border);
  box-shadow: 8px 0 40px rgba(70,80,170,.10), inset -1px 0 0 rgba(255,255,255,.7);
}
[data-testid="stSidebar"] h2{ font-size: 1.25rem; letter-spacing: -.01em; }

/* kartu / container bergaris */
[data-testid="stVerticalBlockBorderWrapper"], [class*="st-key-card"]{
  background: var(--g-bg);
  backdrop-filter: var(--g-blur); -webkit-backdrop-filter: var(--g-blur);
  border: var(--g-border) !important;
  border-radius: var(--g-radius) !important;
  box-shadow: var(--g-shadow);
}
/* jangan gandakan efek kaca pada container bersarang */
[data-testid="stVerticalBlockBorderWrapper"] [data-testid="stVerticalBlockBorderWrapper"]{
  background: transparent; box-shadow: none; backdrop-filter: none; border: none !important;
}

/* hero */
.hero{
  position: relative; overflow: hidden;
  padding: 1.6rem 1.9rem; margin-bottom: 1.1rem;
  background: var(--g-bg); backdrop-filter: var(--g-blur); -webkit-backdrop-filter: var(--g-blur);
  border: var(--g-border); border-radius: 28px; box-shadow: var(--g-shadow);
}
.hero::before{
  content:""; position:absolute; inset:0 0 55% 0;
  background: linear-gradient(180deg, rgba(255,255,255,.55), rgba(255,255,255,0));
  pointer-events:none;
}
.hero h1{
  margin:0; font-size: 2rem; font-weight: 700; letter-spacing: -.02em; padding:0;
  background: linear-gradient(90deg, #4f46e5, #0a84ff 55%, #06b6d4);
  -webkit-background-clip: text; background-clip: text; color: transparent;
}
.hero p{ margin:.35rem 0 0 0; color: rgba(29,29,31,.68); font-size: .98rem; }

/* input, select */
div[data-baseweb="select"] > div, div[data-baseweb="input"], [data-testid="stNumberInputContainer"]{
  background: rgba(255,255,255,.50) !important;
  border: 1px solid rgba(255,255,255,.80) !important;
  border-radius: 14px !important;
  box-shadow: inset 0 1px 0 rgba(255,255,255,.9), 0 2px 10px rgba(70,80,170,.07);
  backdrop-filter: blur(10px); -webkit-backdrop-filter: blur(10px);
}
div[data-baseweb="select"] > div:hover{ border-color: rgba(10,132,255,.45) !important; }
div[data-baseweb="popover"] > div, ul[data-baseweb="menu"]{
  background: rgba(255,255,255,.80) !important;
  backdrop-filter: var(--g-blur); -webkit-backdrop-filter: var(--g-blur);
  border: var(--g-border); border-radius: 16px !important;
  box-shadow: 0 16px 48px rgba(40,50,140,.22);
}
[data-testid="stCheckbox"] label{ font-size:.92rem; }

/* uploader */
[data-testid="stFileUploaderDropzone"]{
  background: var(--g-bg-soft) !important;
  border: 1.5px dashed rgba(10,132,255,.45) !important;
  border-radius: 18px !important;
  backdrop-filter: blur(12px); -webkit-backdrop-filter: blur(12px);
}
[data-testid="stFileUploaderDropzone"]:hover{ border-color: rgba(10,132,255,.9) !important; background: rgba(255,255,255,.55) !important; }
[data-testid="stFileUploaderFile"]{ border-radius: 12px; }

/* tombol */
[data-testid="stBaseButton-primary"], button[kind="primary"]{
  background: linear-gradient(135deg, rgba(10,132,255,.92), rgba(88,86,214,.88)) !important;
  color: #fff !important; border: 1px solid rgba(255,255,255,.55) !important;
  border-radius: 16px !important; padding: .55rem 1.3rem !important; font-weight: 600 !important;
  box-shadow: 0 8px 24px rgba(10,132,255,.35), inset 0 1px 0 rgba(255,255,255,.55);
  transition: transform .15s ease, box-shadow .15s ease, filter .15s ease;
}
[data-testid="stBaseButton-primary"]:hover, button[kind="primary"]:hover{
  transform: translateY(-1px); filter: brightness(1.06);
  box-shadow: 0 12px 30px rgba(10,132,255,.45), inset 0 1px 0 rgba(255,255,255,.65);
}
[data-testid="stBaseButton-primary"]:disabled, button[kind="primary"]:disabled{
  background: rgba(255,255,255,.40) !important; color: rgba(29,29,31,.38) !important;
  box-shadow: inset 0 1px 0 rgba(255,255,255,.8); transform:none; filter:none;
}
[data-testid="stBaseButton-secondary"], button[kind="secondary"]{
  background: var(--g-bg) !important; border: var(--g-border) !important; border-radius: 14px !important;
  box-shadow: var(--g-shadow); backdrop-filter: blur(12px);
}

/* metrik */
[data-testid="stMetric"]{
  position: relative; overflow: hidden;
  background: var(--g-bg); backdrop-filter: var(--g-blur); -webkit-backdrop-filter: var(--g-blur);
  border: var(--g-border); border-radius: 20px; box-shadow: var(--g-shadow);
  padding: .9rem 1.1rem;
}
[data-testid="stMetric"]::before{
  content:""; position:absolute; inset:0 0 60% 0;
  background: linear-gradient(180deg, rgba(255,255,255,.5), rgba(255,255,255,0)); pointer-events:none;
}
[data-testid="stMetricLabel"]{ color: rgba(29,29,31,.62); }
[data-testid="stMetricValue"]{ font-weight: 700; letter-spacing: -.02em; }

/* expander */
[data-testid="stExpander"]{
  background: var(--g-bg); backdrop-filter: var(--g-blur); -webkit-backdrop-filter: var(--g-blur);
  border: var(--g-border) !important; border-radius: 18px !important; box-shadow: var(--g-shadow);
}
[data-testid="stExpander"] details{ border: none !important; }

/* alert */
[data-testid="stAlert"]{
  border-radius: 18px; border: var(--g-border);
  backdrop-filter: blur(14px); -webkit-backdrop-filter: blur(14px);
  box-shadow: 0 6px 22px rgba(70,80,170,.10), inset 0 1px 0 rgba(255,255,255,.7);
}

/* tabel */
[data-testid="stDataFrame"], [data-testid="stTable"]{
  border-radius: 16px; overflow: hidden; border: var(--g-border);
  box-shadow: 0 6px 22px rgba(70,80,170,.10);
}
[data-testid="stTable"] table{ background: rgba(255,255,255,.55); }
pre, [data-testid="stCode"]{ border-radius: 14px !important; }
hr{ border-color: rgba(255,255,255,.7); }
</style>
"""
st.markdown(GLASS_CSS, unsafe_allow_html=True)
st.markdown(
    '<div class="hero"><h1>🧹 Cleaning KK Movement Utang Klaim</h1>'
    "<p>Pasangan saldo (nomor rekening + nilai absolut) • dicocokkan dengan file acuan Beban Klaim</p></div>",
    unsafe_allow_html=True,
)

fmt = {"Movement": "{:,.2f}", "Acuan": "{:,.2f}", "Selisih": "{:,.2f}"}


def df_show(obj):
    """st.dataframe lebar penuh, kompatibel dengan versi Streamlit lama & baru."""
    try:
        st.dataframe(obj, width="stretch", hide_index=True)
    except Exception:
        st.dataframe(obj, use_container_width=True, hide_index=True)


def short(label):
    return label.replace("TANGGAL ", "").replace(" KLAIM", "")


def contoh(p, smp):
    """Contoh isi baris data pertama dari kolom terpilih, mis. '15 · 7 · 2026'."""
    return " · ".join(str(smp[p[k]][0]) if smp[p[k]] else "-" for k in ("DATE", "MONTH", "YEAR"))


# ---- fungsi bantu ber-cache (supaya file tidak dibaca ulang tiap interaksi)
@st.cache_data(show_spinner=False)
def _sheets(b):
    return daftar_sheet(b)


@st.cache_data(show_spinner=False)
def _scan(b, sheet):
    return scan_header(b, sheet, auto_sheet=False)


@st.cache_data(show_spinner=False)
def _cek(mb, ab, sheet):
    return cek_awal(mb, ab, sheet)


# ====================================================== 1. UPLOAD
with st.container(border=True, key="card_upload"):
    c1, c2 = st.columns(2)
    with c1:
        f_mov = st.file_uploader("1. File KK Movement (.xlsx)", type=["xlsx"])
    with c2:
        f_acu = st.file_uploader("2. File Acuan Utang Klaim & Beban Klaim (.xlsx)", type=["xlsx"])

fid = f"{f_mov.name}_{f_mov.size}" if f_mov else "kosong"
mb = f_mov.getvalue() if f_mov else None
PH = "Upload file movement dulu"

sheet = None
setuju_date = None
banding_date = None
blok = False  # True = ada masalah yang harus dibereskan sebelum boleh proses

# ====================================================== 2. FILTER (SIDEBAR)
with st.sidebar:
    st.markdown("## 🎛️ Filter")
    st.caption("Kosong sampai file movement di-upload, lalu terisi otomatis dari header.")

    # --- sheet
    names, has, dflt_sheet = [], {}, None
    if f_mov:
        try:
            info_sheet, dflt_sheet = _sheets(mb)
            names = [i["name"] for i in info_sheet]
            has = {i["name"]: i["has_header"] for i in info_sheet}
        except Exception as e:
            st.error(f"File movement tidak bisa dibaca: {e}")
            blok = True
    sheet = st.selectbox(
        "Sheet yang diproses", names, index=names.index(dflt_sheet) if names else None,
        format_func=lambda n: n if has.get(n) else f"{n}  ⚠️ (header KANWIL tidak ada)",
        placeholder=PH, disabled=not names, key=f"sheet_{fid}")

    # --- scan header sheet terpilih
    idxs, lab, smp, dflt, dflt2 = [], {}, {}, {}, {}
    if f_mov and sheet and not blok:
        try:
            info = _scan(mb, sheet)
            idxs = [c["idx"] for c in info["columns"]]
            lab = {c["idx"]: short(c["label"]) for c in info["columns"]}
            smp = {c["idx"]: c["sample"] for c in info["columns"]}
            dflt, dflt2 = info["defaults"], info["defaults2"]
        except CleaningError as e:
            st.error(f"❌ {e}")
            blok = True
        except Exception as e:
            st.warning(f"Pilihan kolom tanggal tidak bisa dimuat ({e}). Proses memakai deteksi otomatis.")
    have = bool(idxs)

    def pick(nama, dd, key_prefix, enabled=True):
        out = {}
        for key, n in (("DATE", "Date"), ("MONTH", "Month"), ("YEAR", "Year")):
            ix = idxs.index(dd[key]) if have and key in dd and dd[key] in idxs else None
            out[key] = st.selectbox(
                f"{n}{nama}", idxs, index=ix, format_func=lambda i: lab[i], placeholder=PH if not have else "Pilih kolom",
                disabled=not (have and enabled), key=f"{key_prefix}_{fid}_{sheet}_{key}")
        return out

    # --- Opsi 1
    st.markdown("**📅 Opsi 1 — Tanggal Persetujuan Klaim**")
    pilih = pick("", dflt, "sel")
    if have and all(v is not None for v in pilih.values()):
        st.caption(f"Contoh baris 1: {contoh(pilih, smp)}")

    # --- Opsi 2
    st.markdown("**🔁 Opsi 2 — Tanggal pembanding**")
    pakai2 = st.checkbox("Cek tertukar: kalau Opsi 1 < Opsi 2, tanggal dibalik",
                         value=bool(dflt2) if have else False, disabled=not have, key=f"pakai2_{fid}_{sheet}")
    pilih2 = pick(" (pembanding)", dflt2, "sel2", enabled=pakai2)
    if have and pakai2 and all(v is not None for v in pilih2.values()):
        st.caption(f"Contoh baris 1: {contoh(pilih2, smp)}")

    # --- validasi pilihan kolom
    if have:
        if any(v is None for v in pilih.values()):
            st.warning("Pilih kolom Date, Month, dan Year untuk Opsi 1.")
            blok = True
        elif len(set(pilih.values())) < 3:
            st.error("Opsi 1: Date, Month, dan Year harus kolom yang berbeda.")
            blok = True
        else:
            setuju_date = pilih
            if pakai2:
                if any(v is None for v in pilih2.values()):
                    st.warning("Pilih kolom Date, Month, dan Year untuk Opsi 2.")
                    blok = True
                elif len(set(pilih.values()) | set(pilih2.values())) < 6:
                    st.error("Opsi 1 dan Opsi 2 harus memakai 6 kolom yang berbeda.")
                    blok = True
                else:
                    banding_date = pilih2

    # --- toleransi acuan
    st.markdown("**⚖️ Toleransi vs acuan**")
    toleransi = st.number_input(
        "Batas selisih (Rp)", min_value=0.0, value=100.0, step=10.0, key="toleransi",
        help="Selisih sum movement vs acuan yang masih dianggap cocok (≤ nilai ini).")

# ====================================================== 3. PENGECEKAN OTOMATIS VS ACUAN
cek_ok = False
with st.container(border=True, key="card_cek"):
    st.subheader("Pengecekan awal vs acuan")
    if not f_mov or not f_acu:
        st.info("Upload file movement dan file acuan untuk menjalankan pengecekan awal.")
    elif blok or not sheet:
        st.warning("Lengkapi dulu pilihan di panel Filter (sebelah kiri).")
    else:
        try:
            with st.spinner("Mencocokkan dengan file acuan..."):
                cek = _cek(mb, f_acu.getvalue(), sheet)
            tabel, cek_ok = status_cek(cek["cek_df"], toleransi)
            st.caption(f"Cabang: **{cek['cabang']}** • acuan: sheet '{cek['ac_sheet']}' baris {cek['ac_row']} "
                       f"• {cek['n_baris']:,} baris movement dibaca")
            df_show(tabel.style.format(fmt, na_rep="-"))
            if cek_ok:
                st.success(f"✅ Semua kolom cocok (selisih ≤ {toleransi:,.0f}). Silakan klik Proses.")
            else:
                st.error(f"❌ Ada kolom yang tidak cocok dengan acuan (toleransi {toleransi:,.0f}). "
                         "Periksa file / sheet yang dipilih, atau naikkan toleransi bila memang wajar.")
        except CleaningError as e:
            st.error(f"❌ {e}")
        except Exception as e:
            st.error("Terjadi error saat pengecekan awal.")
            st.exception(e)

# ====================================================== 4. PROSES
if st.button("🚀 Proses", type="primary", disabled=not cek_ok):
    try:
        with st.spinner("Memproses... (membaca file Excel butuh beberapa detik, tergantung ukuran file)"):
            st.session_state["hasil"] = jalankan_cleaning(
                mb, f_acu.getvalue(), movement_name=f_mov.name, source_sheet=sheet, auto_sheet=False,
                toleransi_acuan=toleransi, setuju_date=setuju_date, banding_date=banding_date,
            )
        st.session_state.pop("error", None)
    except Exception as e:
        st.session_state.pop("hasil", None)
        st.session_state["error"] = e

if "error" in st.session_state:
    e = st.session_state["error"]
    with st.container(border=True, key="card_error"):
        st.error(f"❌ {e}")
        if getattr(e, "detail", None) is not None:
            df_show(e.detail.style.format({k: v for k, v in fmt.items() if k in e.detail.columns}, na_rep="-"))
        if not isinstance(e, CleaningError):
            st.exception(e)

# ====================================================== 5. HASIL
if "hasil" in st.session_state:
    h = st.session_state["hasil"]
    with st.container(border=True, key="card_hasil"):
        st.success(f"✅ Selesai. Cabang: **{h['cabang']}** • sheet sumber: **{h['source_sheet']}**")

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Baris awal", f"{h['n_awal']:,}")
        m2.metric("Setelah hapus baris kosong", f"{h['n_setelah_kosong']:,}")
        m3.metric("Baris akhir", f"{h['n_akhir']:,}")
        ca = h["cek_akhir"]
        m4.metric("Total saldo hasil", f"{ca['total']:,.0f}", delta=f"selisih vs acuan {ca['selisih']:,.2f}",
                  delta_color="off")

        for w in h["warnings"]:
            st.warning(w)

        st.subheader("Ringkasan proses")
        st.table({"Keterangan": list(h["ringkasan"].keys()), "Jumlah": list(h["ringkasan"].values())})

        if not h["diubah"].empty:
            st.info(f"🔁 {len(h['diubah']):,} baris tanggalnya dibalik (Opsi 1 < Opsi 2). "
                    "Nilai yang dibalik ikut tertulis di file hasil.")
            with st.expander(f"Baris yang tanggalnya dibalik: {len(h['diubah']):,}", expanded=True):
                df_show(h["diubah"])

        if not h["dibuang"].empty:
            with st.expander(f"Baris yang dihapus (rekening/tanggal kosong): {len(h['dibuang']):,}"):
                df_show(h["dibuang"].style.format({"Saldo": "{:,.2f}"}))

        if not h["sama_tanda"].empty:
            with st.expander("Kelompok bertanda sama (cek manual)"):
                df_show(h["sama_tanda"])

        st.download_button(
            "⬇️ Download hasil (.xlsx)", data=h["output_bytes"], file_name=h["output_name"],
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary",
        )

        with st.expander("Pratinjau hasil olahan (kolom = huruf kolom Excel)"):
            df_show(h["preview"])
        with st.expander("Log detail"):
            st.code("\n".join(h["log"]))
