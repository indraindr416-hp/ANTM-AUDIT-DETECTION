
import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
from pathlib import Path

# ==========================================
# KONFIGURASI WEBSITE
# ==========================================

st.set_page_config(
    page_title="ANTM Bond & Financial Audit",
    page_icon="📊",
    layout="wide"
)

DEFAULT_FILE = Path(__file__).parent / "FinancialStatement-2025-II-ANTM.xlsx"


# ==========================================
# FUNGSI MEMBACA EXCEL
# ==========================================

def read_sheet(xls, sheet_name):
    try:
        return pd.read_excel(
            xls,
            sheet_name=sheet_name,
            header=None
        )
    except Exception:
        return pd.DataFrame()


def find_value(df, label, value_col=1):
    if df.empty:
        return None

    target = str(label).strip().casefold()

    for _, row in df.iterrows():
        first = row.iloc[0] if len(row) else None

        if pd.notna(first) and str(first).strip().casefold() == target:
            if value_col < len(row):
                value = pd.to_numeric(
                    row.iloc[value_col],
                    errors="coerce"
                )

                if pd.isna(value):
                    return None

                return float(value)

    return None


def fmt_num(x):
    if x is None or pd.isna(x):
        return "Tidak tersedia"

    return f"{x:,.0f}"


def fmt_ratio(x):
    if x is None or not np.isfinite(x):
        return "Tidak dapat dihitung"

    return f"{x:.2f}x"


def ratio(a, b):
    if a is None or b is None or b == 0:
        return None

    return a / b


# ==========================================
# EKSTRAKSI DATA LAPORAN KEUANGAN ANTM
# ==========================================

def extract_data(xls):

    bs = read_sheet(xls, "1210000")
    pl = read_sheet(xls, "1311000")
    cf = read_sheet(xls, "1510000")
    info = read_sheet(xls, "1000000")

    data = {

        "Kas dan setara kas":
            find_value(bs, "Kas dan setara kas"),

        "Aset lancar":
            find_value(bs, "Jumlah aset lancar"),

        "Persediaan":
            find_value(bs, "Persediaan"),

        "Total aset":
            find_value(bs, "Jumlah aset"),

        "Liabilitas lancar":
            find_value(bs, "Jumlah liabilitas jangka pendek"),

        "Total liabilitas":
            find_value(bs, "Jumlah liabilitas"),

        "Total ekuitas":
            find_value(bs, "Jumlah ekuitas"),

        "Utang bank jangka pendek":
            find_value(bs, "Utang bank jangka pendek"),

        "Utang obligasi lancar":
            find_value(
                bs,
                "Liabilitas jangka panjang yang jatuh tempo dalam satu tahun atas utang obligasi"
            ),

        "Utang obligasi jangka panjang":
            find_value(
                bs,
                "Liabilitas jangka panjang atas utang obligasi"
            ),

        "Penjualan":
            find_value(pl, "Penjualan dan pendapatan usaha"),

        "Laba bruto":
            find_value(pl, "Jumlah laba bruto"),

        "Laba sebelum pajak":
            find_value(
                pl,
                "Jumlah laba (rugi) sebelum pajak penghasilan"
            ),

        "Laba bersih":
            find_value(pl, "Jumlah laba (rugi)"),

        "Beban bunga dan keuangan":
            find_value(pl, "Beban bunga dan keuangan"),

        "Arus kas operasi":
            find_value(
                cf,
                "Jumlah arus kas bersih yang diperoleh dari (digunakan untuk) aktivitas operasi"
            ),

        "Penerimaan obligasi":
            find_value(cf, "Penerimaan dari penerbitan obligasi"),

        "Pembayaran obligasi":
            find_value(cf, "Pembayaran utang obligasi")
    }

    prior = {

        "Kas dan setara kas":
            find_value(bs, "Kas dan setara kas", 2),

        "Aset lancar":
            find_value(bs, "Jumlah aset lancar", 2),

        "Total aset":
            find_value(bs, "Jumlah aset", 2),

        "Liabilitas lancar":
            find_value(bs, "Jumlah liabilitas jangka pendek", 2),

        "Total liabilitas":
            find_value(bs, "Jumlah liabilitas", 2),

        "Total ekuitas":
            find_value(bs, "Jumlah ekuitas", 2),

        "Penjualan":
            find_value(pl, "Penjualan dan pendapatan usaha", 2),

        "Laba bersih":
            find_value(pl, "Jumlah laba (rugi)", 2),

        "Beban bunga dan keuangan":
            find_value(pl, "Beban bunga dan keuangan", 2)
    }

    # Membaca identitas perusahaan sebagai teks
    entity_name = None
    entity_code = "ANTM"

    for _, row in info.iterrows():

        if len(row) > 1 and pd.notna(row.iloc[0]):

            field = str(row.iloc[0]).strip().casefold()

            if field == "nama entitas" and pd.notna(row.iloc[1]):
                entity_name = str(row.iloc[1]).strip()

            elif field == "kode entitas" and pd.notna(row.iloc[1]):
                entity_code = str(row.iloc[1]).strip()

    return (
        data,
        prior,
        entity_name or "Aneka Tambang Tbk.",
        entity_code
    )


# ==========================================
# SISTEM DETEKSI RISIKO AUDIT
# ==========================================

def build_findings(data, ratios):

    findings = []

    def add(level, title, detail):
        findings.append({
            "Tingkat Risiko": level,
            "Temuan Audit": title,
            "Keterangan": detail
        })

    # Pemeriksaan persamaan akuntansi

    if all(data[x] is not None for x in [
        "Total aset",
        "Total liabilitas",
        "Total ekuitas"
    ]):

        difference = (
            data["Total aset"]
            - data["Total liabilitas"]
            - data["Total ekuitas"]
        )

        if abs(difference) > 1:

            add(
                "Tinggi",
                "Persamaan akuntansi tidak seimbang",
                f"Selisih sebesar {fmt_num(difference)}"
            )

        else:

            add(
                "Rendah",
                "Persamaan akuntansi seimbang",
                "Aset sama dengan liabilitas ditambah ekuitas."
            )

    else:

        add(
            "Perlu Data",
            "Persamaan akuntansi belum dapat diuji",
            "Data aset, liabilitas, atau ekuitas belum lengkap."
        )

    # Pemeriksaan likuiditas

    cr = ratios["current_ratio"]

    if cr is None:

        add(
            "Perlu Data",
            "Current ratio tidak dapat dihitung",
            "Data aset lancar atau liabilitas lancar tidak tersedia."
        )

    elif cr < 1:

        add(
            "Tinggi",
            "Risiko likuiditas",
            f"Current ratio sebesar {cr:.2f}x."
        )

    elif cr < 1.5:

        add(
            "Sedang",
            "Likuiditas perlu diperhatikan",
            f"Current ratio sebesar {cr:.2f}x."
        )

    else:

        add(
            "Rendah",
            "Likuiditas relatif memadai",
            f"Current ratio sebesar {cr:.2f}x."
        )

    # Pemeriksaan leverage

    de = ratios["debt_equity"]

    if de is None:

        add(
            "Perlu Data",
            "Debt to equity tidak dapat dihitung",
            "Data liabilitas atau ekuitas tidak tersedia."
        )

    elif de > 2:

        add(
            "Tinggi",
            "Leverage relatif tinggi",
            f"Debt to equity ratio sebesar {de:.2f}x."
        )

    elif de > 1:

        add(
            "Sedang",
            "Leverage perlu ditelaah",
            f"Debt to equity ratio sebesar {de:.2f}x."
        )

    else:

        add(
            "Rendah",
            "Leverage relatif rendah",
            f"Debt to equity ratio sebesar {de:.2f}x."
        )

    # Pemeriksaan arus kas operasi

    cashflow = data["Arus kas operasi"]

    if cashflow is None:

        add(
            "Perlu Data",
            "Arus kas operasi tidak tersedia",
            "Periksa laporan arus kas."
        )

    elif cashflow < 0:

        add(
            "Tinggi",
            "Arus kas operasi negatif",
            f"Arus kas operasi sebesar {fmt_num(cashflow)}."
        )

    else:

        add(
            "Rendah",
            "Arus kas operasi positif",
            f"Arus kas operasi sebesar {fmt_num(cashflow)}."
        )

    # Pemeriksaan obligasi

    bond_current = data["Utang obligasi lancar"]
    bond_long = data["Utang obligasi jangka panjang"]

    if bond_current is None and bond_long is None:

        add(
            "Perlu Verifikasi",
            "Saldo utang obligasi belum tersedia",
            "Periksa catatan atas laporan keuangan ANTM."
        )

    if (
        data["Penerimaan obligasi"] is None
        or data["Pembayaran obligasi"] is None
    ):

        add(
            "Perlu Verifikasi",
            "Arus kas obligasi belum tersedia",
            "Periksa penerbitan dan pembayaran obligasi."
        )

    return findings


# ==========================================
# HEADER WEBSITE
# ==========================================

st.title("📊 ANTM Bond & Financial Audit Detection")

st.caption(
    "Sistem analisis laporan keuangan dan deteksi indikasi risiko audit "
    "PT Aneka Tambang Tbk."
)


# ==========================================
# UPLOAD DATA
# ==========================================

with st.sidebar:

    st.header("📁 Sumber Data")

    uploaded = st.file_uploader(
        "Upload laporan keuangan ANTM",
        type=["xlsx"]
    )

    st.divider()

    st.info(
        "Gunakan laporan keuangan resmi "
        "dan pastikan periode serta satuannya benar."
    )


source = (
    uploaded
    if uploaded is not None
    else DEFAULT_FILE if DEFAULT_FILE.exists()
    else None
)

if source is None:

    st.warning(
        "Silakan upload file Excel laporan keuangan ANTM."
    )

    st.stop()


# ==========================================
# MEMBACA FILE EXCEL
# ==========================================

try:

    xls = pd.ExcelFile(source)

    data, prior, entity_name, entity_code = extract_data(xls)

except Exception as error:

    st.error(
        f"File gagal dibaca: {error}"
    )

    st.stop()


st.subheader(f"{entity_name} ({entity_code})")

st.caption(
    f"Jumlah worksheet: {len(xls.sheet_names)}"
)


# ==========================================
# PERHITUNGAN RASIO KEUANGAN
# ==========================================

current_ratio = ratio(
    data["Aset lancar"],
    data["Liabilitas lancar"]
)

quick_assets = None

if (
    data["Aset lancar"] is not None
    and data["Persediaan"] is not None
):

    quick_assets = (
        data["Aset lancar"]
        - data["Persediaan"]
    )

quick_ratio = ratio(
    quick_assets,
    data["Liabilitas lancar"]
)

debt_equity = ratio(
    data["Total liabilitas"],
    data["Total ekuitas"]
)

debt_asset = ratio(
    data["Total liabilitas"],
    data["Total aset"]
)

interest_coverage = None

if (
    data["Laba sebelum pajak"] is not None
    and data["Beban bunga dan keuangan"] not in (None, 0)
):

    interest_coverage = ratio(
        data["Laba sebelum pajak"]
        + data["Beban bunga dan keuangan"],
        data["Beban bunga dan keuangan"]
    )

ratios = {
    "current_ratio": current_ratio,
    "quick_ratio": quick_ratio,
    "debt_equity": debt_equity,
    "debt_asset": debt_asset,
    "interest_coverage": interest_coverage
}


# ==========================================
# KPI DASHBOARD
# ==========================================

st.divider()

k1, k2, k3, k4 = st.columns(4)

k1.metric(
    "Total Aset",
    fmt_num(data["Total aset"])
)

k2.metric(
    "Total Liabilitas",
    fmt_num(data["Total liabilitas"])
)

k3.metric(
    "Total Ekuitas",
    fmt_num(data["Total ekuitas"])
)

k4.metric(
    "Laba Bersih",
    fmt_num(data["Laba bersih"])
)


# ==========================================
# MENU WEBSITE
# ==========================================

tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "Dashboard",
    "Laporan Keuangan",
    "Analisis Obligasi",
    "Deteksi Audit",
    "Unduh Laporan"
])


# ==========================================
# TAB 1: DASHBOARD
# ==========================================

with tab1:

    st.subheader("📈 Ringkasan Rasio Keuangan")

    a, b, c, d, e = st.columns(5)

    a.metric("Current Ratio", fmt_ratio(current_ratio))
    b.metric("Quick Ratio", fmt_ratio(quick_ratio))
    c.metric("Debt to Equity", fmt_ratio(debt_equity))
    d.metric("Debt to Asset", fmt_ratio(debt_asset))
    e.metric("Interest Coverage", fmt_ratio(interest_coverage))

    st.info(
        "Rasio merupakan indikator penyaringan awal. "
        "Hasilnya bukan opini audit atau penilaian kredit."
    )

    chart_df = pd.DataFrame({
        "Komponen": [
            "Aset",
            "Liabilitas",
            "Ekuitas"
        ],
        "Nilai": [
            data["Total aset"],
            data["Total liabilitas"],
            data["Total ekuitas"]
        ]
    }).dropna()

    if not chart_df.empty:

        fig = px.bar(
            chart_df,
            x="Komponen",
            y="Nilai",
            title="Komposisi Posisi Keuangan ANTM",
            text_auto=True
        )

        st.plotly_chart(
            fig,
            use_container_width=True
        )


# ==========================================
# TAB 2: LAPORAN KEUANGAN
# ==========================================

with tab2:

    st.subheader("📑 Data Laporan Keuangan")

    current_df = pd.DataFrame({
        "Nama Akun": list(data.keys()),
        "Periode Berjalan": list(data.values())
    })

    st.dataframe(
        current_df,
        use_container_width=True,
        hide_index=True
    )

    st.subheader("Data Periode Pembanding")

    prior_df = pd.DataFrame({
        "Nama Akun": list(prior.keys()),
        "Periode Pembanding": list(prior.values())
    })

    st.dataframe(
        prior_df,
        use_container_width=True,
        hide_index=True
    )

    st.caption(
        "Nilai kosong ditampilkan sebagai tidak tersedia, "
        "bukan dianggap nol."
    )


# ==========================================
# TAB 3: ANALISIS OBLIGASI
# ==========================================

with tab3:

    st.subheader("💰 Pemeriksaan Akun Obligasi ANTM")

    bond_rows = [

        ("Utang obligasi lancar",
         data["Utang obligasi lancar"]),

        ("Utang obligasi jangka panjang",
         data["Utang obligasi jangka panjang"]),

        ("Penerimaan obligasi",
         data["Penerimaan obligasi"]),

        ("Pembayaran obligasi",
         data["Pembayaran obligasi"]),

        ("Beban bunga dan keuangan",
         data["Beban bunga dan keuangan"])

    ]

    bond_df = pd.DataFrame(
        bond_rows,
        columns=["Komponen Obligasi", "Nilai"]
    )

    st.dataframe(
        bond_df,
        use_container_width=True,
        hide_index=True
    )

    st.subheader("Prosedur Pemeriksaan Obligasi")

    st.markdown("""
    1. Memeriksa saldo utang obligasi.
    2. Memeriksa nilai pokok obligasi.
    3. Memeriksa tingkat kupon dan beban bunga.
    4. Memeriksa tanggal jatuh tempo.
    5. Memeriksa pembayaran pokok obligasi.
    6. Memeriksa kesesuaian saldo dengan catatan laporan keuangan.
    7. Memeriksa kepatuhan terhadap debt covenant.
    """)

    st.warning(
        "Analisis obligasi membutuhkan dokumen tambahan seperti "
        "prospektus, perjanjian obligasi, dan catatan atas laporan keuangan."
    )


# ==========================================
# TAB 4: DETEKSI AUDIT
# ==========================================

with tab4:

    st.subheader("🔍 Hasil Deteksi Indikasi Risiko Audit")

    findings = build_findings(data, ratios)

    findings_df = pd.DataFrame(findings)

    st.dataframe(
        findings_df,
        use_container_width=True,
        hide_index=True
    )

    st.subheader("Interpretasi Hasil")

    st.markdown("""
    - **Tinggi:** Memerlukan pemeriksaan lebih lanjut.
    - **Sedang:** Memerlukan evaluasi tambahan.
    - **Rendah:** Tidak ditemukan indikasi berdasarkan aturan screening ini.
    - **Perlu Data:** Data belum cukup untuk pengujian.
    - **Perlu Verifikasi:** Memerlukan dokumen pendukung.
    """)

    st.warning(
        "Hasil deteksi merupakan indikasi awal, bukan bukti fraud "
        "atau kesimpulan audit."
    )


# ==========================================
# TAB 5: UNDUH LAPORAN
# ==========================================

with tab5:

    st.subheader("📥 Download Hasil Analisis")

    findings = build_findings(data, ratios)

    export_df = pd.DataFrame(findings)

    csv_findings = export_df.to_csv(
        index=False
    ).encode("utf-8-sig")

    st.download_button(
        label="Download Hasil Deteksi Audit",
        data=csv_findings,
        file_name="hasil_deteksi_audit_ANTM.csv",
        mime="text/csv"
    )

    metrics_df = pd.DataFrame({

        "Nama Rasio": [
            "Current Ratio",
            "Quick Ratio",
            "Debt to Equity",
            "Debt to Asset",
            "Interest Coverage"
        ],

        "Nilai": [
            current_ratio,
            quick_ratio,
            debt_equity,
            debt_asset,
            interest_coverage
        ]

    })

    csv_metrics = metrics_df.to_csv(
        index=False
    ).encode("utf-8-sig")

    st.download_button(
        label="Download Rasio Keuangan",
        data=csv_metrics,
        file_name="rasio_keuangan_ANTM.csv",
        mime="text/csv"
    )


# ==========================================
# FOOTER
# ==========================================

st.divider()

st.caption(
    "ANTM Bond & Financial Audit Detection | "
    "Prototype analisis akademik. "
    "Seluruh hasil perlu diverifikasi menggunakan bukti audit "
    "dan dokumen laporan keuangan resmi."
)
