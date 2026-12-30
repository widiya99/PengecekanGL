import io

import pandas as pd
import streamlit as st

from checker import check_report, make_excel, read_report, summarize


st.set_page_config(
    page_title="Cek Rincian per Bank",
    page_icon="🧾",
    layout="wide",
)


@st.cache_data(show_spinner=False)
def process_file(file_bytes: bytes, mode: str) -> pd.DataFrame:
    return check_report(read_report(io.BytesIO(file_bytes), mode), mode)


def rupiah(value: float) -> str:
    return "Rp" + f"{value:,.0f}".replace(",", ".")


def show_rules(mode_label: str) -> None:
    with st.expander("Aturan pengecekan yang dipakai"):
        st.markdown(
            f"""
            **1. Kas/Bank vs Nama Departemen**

            - Ujung Kas/Bank diambil dari teks setelah tanda `-` terakhir.
            - Ujung tersebut harus sama dengan Nama Departemen.
            - `RAA1` dianggap sama dengan `RAA`.
            - Penyesuaian LTQ: Karamat = `LTQ1`, Jalur & Cibatu = `LTQ2`,
              Karang Tengah = `LTQ3`, Cikembar = `LTQ4`, Citamiang = `LTQ5`.
            - Jika ujung Kas/Bank adalah `Kantor Pusat`, Nama Departemen boleh
              apa saja dan dianggap sesuai terlebih dahulu.
            - Kas/Bank tanpa tanda `-` ditandai **Perlu ditinjau**.

            **2. Nama akun perkiraan vs Catatan/Keterangan**

            - Kolom **Nama** dicek relevansinya terhadap **Catatan**.
            - Jika Catatan kosong/kurang jelas, pengecekan memakai
              **Keterangan {mode_label}**.
            - Jika Catatan menyebut barang/hal tetapi konteks tujuannya belum
              jelas, Keterangan dipakai sebagai konteks tambahan.
            - Jika Catatan hanya referensi bank dan Keterangan hanya nama
              siswa/nomor induk untuk akun terkait siswa, statusnya **Sesuai**.
            - Nama orang/referensi lain yang tidak menunjukkan jenis transaksi
              statusnya **Belum dapat dipastikan** dengan prioritas rendah.
            - Status relevansi adalah alat bantu peninjauan berbasis kata kunci,
              bukan keputusan akuntansi final.
            """
        )


def show_menu(mode: str, mode_label: str) -> None:
    st.header(f"Cek Rincian {mode_label} per Bank")
    st.write(
        f"Upload file Excel **Rincian {mode_label} per Bank**. "
        "Pengecekan berjalan otomatis setelah file dipilih."
    )
    show_rules(mode_label)

    uploaded = st.file_uploader(
        f"File Rincian {mode_label} per Bank (.xlsx)",
        type=["xlsx"],
        key=f"upload_{mode}",
    )
    if uploaded is None:
        st.info("Belum ada file yang diupload pada menu ini.")
        return

    try:
        with st.spinner("Mengecek baris demi baris..."):
            df = process_file(uploaded.getvalue(), mode)
    except Exception as exc:
        st.error(str(exc))
        st.caption(
            "Pastikan file yang diupload sesuai menu ini: menu Pembayaran untuk "
            "Rincian Pembayaran per Bank, menu Penerimaan untuk Rincian Penerimaan per Bank."
        )
        return

    st.session_state[f"result_{mode}"] = df
    st.success(f"Selesai: {len(df):,} baris terbaca dari {uploaded.name}.".replace(",", "."))

    total = len(df)
    sesuai = int((df["Status Keseluruhan"] == "Sesuai").sum())
    tinggi = int((df["Prioritas Cek"] == "Tinggi").sum())
    sedang = int((df["Prioritas Cek"] == "Sedang").sum())
    rendah = int((df["Prioritas Cek"] == "Rendah").sum())

    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Total baris", f"{total:,}".replace(",", "."))
    c2.metric("Sesuai", f"{sesuai:,}".replace(",", "."))
    c3.metric("Prioritas tinggi", f"{tinggi:,}".replace(",", "."))
    c4.metric("Prioritas sedang", f"{sedang:,}".replace(",", "."))
    c5.metric("Prioritas rendah", f"{rendah:,}".replace(",", "."))
    st.caption(
        "Prioritas tinggi = tidak sesuai/kemungkinan tidak sesuai. "
        "Sedang = catatan jelas tetapi relevansi/format perlu ditinjau. "
        "Rendah = catatan/keterangan hanya nama orang atau referensi."
    )

    st.subheader("Ringkasan")
    summary = summarize(df)
    st.dataframe(
        summary.style.format({"Total Jumlah": lambda v: rupiah(v)}),
        use_container_width=True,
        hide_index=True,
    )

    st.subheader("Detail hasil")
    f1, f2, f3 = st.columns(3)
    priorities = f1.multiselect(
        "Prioritas Cek",
        ["Tinggi", "Sedang", "Rendah", "-"],
        default=["Tinggi", "Sedang"],
        key=f"priority_{mode}",
    )
    dept_statuses = f2.multiselect(
        "Status Kas/Bank vs Departemen",
        sorted(df["Status Kas/Bank vs Departemen"].unique()),
        key=f"dept_status_{mode}",
    )
    relevance_statuses = f3.multiselect(
        "Status Relevansi Akun",
        sorted(df["Status Relevansi Akun"].unique()),
        key=f"relevance_status_{mode}",
    )
    search = st.text_input(
        "Cari teks (akun, catatan, keterangan, Kas/Bank, departemen, nomor)",
        key=f"search_{mode}",
    )

    view = df.copy()
    if priorities:
        view = view[view["Prioritas Cek"].isin(priorities)]
    if dept_statuses:
        view = view[view["Status Kas/Bank vs Departemen"].isin(dept_statuses)]
    if relevance_statuses:
        view = view[view["Status Relevansi Akun"].isin(relevance_statuses)]
    if search.strip():
        needle = search.strip().lower()
        text_cols = [
            c for c in view.columns
            if view[c].dtype == object
        ]
        mask = view[text_cols].astype(str).apply(
            lambda col: col.str.lower().str.contains(needle, regex=False)
        ).any(axis=1)
        view = view[mask]

    priority_order = {"Tinggi": 0, "Sedang": 1, "Rendah": 2, "-": 3}
    view = view.assign(_urut=view["Prioritas Cek"].map(priority_order).fillna(9))
    view = view.sort_values(["_urut", "Tanggal", "Baris Excel"]).drop(columns=["_urut"])

    st.write(f"Menampilkan **{len(view):,} baris** senilai **{rupiah(view['Jumlah'].sum())}**.".replace(",", "."))
    st.dataframe(
        view.style.format({"Jumlah": lambda v: rupiah(v)}),
        use_container_width=True,
        hide_index=True,
        height=560,
    )

    st.subheader("Unduh hasil")
    excel_one = make_excel({mode_label: df})
    st.download_button(
        f"Unduh hasil cek {mode_label} (Excel)",
        data=excel_one,
        file_name=f"Hasil_Cek_Rincian_{mode_label}_Per_Bank.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=f"download_{mode}",
    )

    other_mode = "penerimaan" if mode == "pembayaran" else "pembayaran"
    other_label = "Penerimaan" if mode == "pembayaran" else "Pembayaran"
    other_df = st.session_state.get(f"result_{other_mode}")
    if other_df is not None:
        combined = {mode_label: df, other_label: other_df}
        # Urutan sheet tetap Pembayaran lalu Penerimaan.
        combined = {
            label: combined[label]
            for label in ["Pembayaran", "Penerimaan"]
            if label in combined
        }
        st.download_button(
            "Unduh hasil gabungan Pembayaran + Penerimaan (Excel)",
            data=make_excel(combined),
            file_name="Hasil_Cek_Rincian_Per_Bank_Gabungan.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=f"download_combined_{mode}",
        )
    else:
        st.caption(
            f"Upload juga file {other_label} pada menu sebelahnya bila ingin "
            "mengunduh hasil gabungan dalam satu Excel."
        )


st.title("🧾 Cek Rincian per Bank")
st.caption(
    "Menu Pembayaran dan Penerimaan dipisah. File diproses untuk pengecekan "
    "di sesi ini dan tidak disimpan ke dalam kode aplikasi."
)

menu = st.sidebar.radio(
    "Menu",
    ["Pembayaran per Bank", "Penerimaan per Bank"],
)
st.sidebar.markdown(
    """
    **Prioritas cek**

    - **Tinggi:** tidak sesuai / kemungkinan tidak sesuai
    - **Sedang:** perlu ditinjau
    - **Rendah:** belum dapat dipastikan dari nama/referensi
    """
)

if menu == "Pembayaran per Bank":
    show_menu("pembayaran", "Pembayaran")
else:
    show_menu("penerimaan", "Penerimaan")
