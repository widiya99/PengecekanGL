import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import io

import pandas as pd
from openpyxl import load_workbook

from checker import check_department, check_relevance, make_excel


def test_raa1_equals_raa():
    result = check_department("Kas Kecil - RAA", "RAA1")
    assert result.status == "Sesuai"
    assert result.suffix_normalized == "RAA"
    assert result.department_normalized == "RAA"


def test_kantor_pusat_exception():
    result = check_department("Kas Besar - Kantor pusat", "TK01")
    assert result.status == "Sesuai"


def test_ltq_aliases():
    cases = [
        ("Kas - LTQ Karamat", "LTQ1"),
        ("Kas - LTQ Jalur & Cibatu", "LTQ2"),
        ("Bank BSI 4748 - LTQ Karang tengah", "LTQ3"),
        ("Kas - LTQ Cikembar", "LTQ4"),
        ("Kas - LTQ Citamiang", "LTQ5"),
    ]
    for kas_bank, dept in cases:
        assert check_department(kas_bank, dept).status == "Sesuai"


def test_ltq_mismatch_and_no_hyphen():
    assert check_department("Kas - LTQ Karamat", "RAA1").status == "Tidak sesuai"
    assert check_department("Kas Penampungan Gaji", "Kantor Pusat").status == "Perlu ditinjau"


def test_relevance_uses_catatan_first():
    result = check_relevance("Beban ATK", "KERTAS F4 2 RIM", "KONSUMSI RAPAT")
    assert result.status == "Sesuai"
    assert result.source == "Catatan"


def test_relevance_falls_back_to_keterangan():
    result = check_relevance("Beban ATK", "", "PEMBELIAN KERTAS F4")
    assert result.status == "Sesuai"
    assert result.source == "Keterangan"


def test_student_name_only_is_sesuai():
    result = check_relevance(
        "Dana Titipan TP Forsat- SD01",
        "BSI SDIT - 7364770175, 01-09-2026",
        "Nama Siswa_240405003",
    )
    assert result.status == "Sesuai"

    result = check_relevance(
        "Infak Siswa",
        "BSI SPQ - 220 - 8964262220, 12-10-2026",
        "Haya zalfa taqiyyah yumna_240506008",
    )
    assert result.status == "Sesuai"


def test_donor_name_only_remains_belum_dapat_dipastikan():
    result = check_relevance(
        "Pendapatan Program Orang Tua Asuh - RAA",
        "BSI - RAA, 01-09-2026",
        "Afifah Widyadhari",
    )
    assert result.status == "Belum dapat dipastikan"


def test_bpjs_cross_mismatch():
    result = check_relevance(
        "Beban BPJS Ketenagakerjaan",
        "BPJS KESEHATAN SPQ BULAN NOVEMBER 2026",
        "",
    )
    assert result.status == "Kemungkinan tidak sesuai"
    assert result.suspected_category == "BPJS Kesehatan"


def test_excel_result_split_into_two_checks():
    df = pd.DataFrame([
        {
            "Baris Excel": 6,
            "Tanggal": "2026-07-01",
            "No Cek #": "",
            "Kode Perkiraan": "5101",
            "Nama (Akun Perkiraan)": "Beban ATK",
            "Keterangan Pembayaran": "KERTAS F4",
            "Jumlah": 100000,
            "Kas/Bank": "Kas - SD01",
            "Nama Departemen": "RAA1",
            "Catatan": "KERTAS F4",
            "Nomor # Pembayaran": "PAY-1",
            "Ujung Kas/Bank": "SD01",
            "Ujung Kas/Bank (penyesuaian)": "SD01",
            "Departemen (penyesuaian)": "RAA",
            "Status Kas/Bank vs Departemen": "Tidak sesuai",
            "Alasan Kas/Bank vs Departemen": "Ujung Kas/Bank SD01, departemen RAA.",
            "Status Relevansi Akun": "Sesuai",
            "Sumber Cek Relevansi": "Catatan",
            "Alasan Relevansi Akun": "Catatan relevan.",
            "Kata Kunci Cocok": "kertas",
            "Dugaan Kategori dari Catatan/Keterangan": "",
            "Status Keseluruhan": "Tidak sesuai / kemungkinan tidak sesuai",
            "Prioritas Cek": "Tinggi",
        }
    ])
    wb = load_workbook(io.BytesIO(make_excel({"Pembayaran": df})), read_only=True)
    assert wb.sheetnames == [
        "Ringkasan",
        "Pembayaran - Dept & KasBank",
        "Pembayaran - Akun & Catatan",
    ]
