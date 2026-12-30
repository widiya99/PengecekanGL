# Cek Rincian per Bank

Aplikasi Streamlit lokal untuk mengecek Rincian Pembayaran per Bank dan
Rincian Penerimaan per Bank. Kedua menu dipisah.

## Aturan

1. Ujung Kas/Bank setelah tanda `-` terakhir harus sama dengan Nama Departemen.
   - `RAA1` dianggap sama dengan `RAA`.
   - LTQ Karamat = `LTQ1`, LTQ Jalur & Cibatu = `LTQ2`,
     LTQ Karang Tengah = `LTQ3`, LTQ Cikembar = `LTQ4`,
     LTQ Citamiang = `LTQ5`.
   - Ujung `Kantor Pusat` boleh berpasangan dengan departemen apa saja.
   - Kas/Bank tanpa tanda `-` ditandai Perlu ditinjau.
2. Kolom Nama (akun perkiraan) dicek relevansinya terhadap Catatan.
   Jika Catatan kosong/kurang jelas, dipakai Keterangan Pembayaran/Penerimaan.
   Jika Catatan belum menunjukkan konteks tujuan, Keterangan dipakai sebagai
   konteks tambahan. Jika Catatan hanya referensi bank dan Keterangan hanya
   nama siswa/nomor induk untuk akun terkait siswa, statusnya Sesuai. Nama
   orang/referensi lain yang tidak menunjukkan jenis transaksi diberi status
   Belum dapat dipastikan (prioritas rendah).

Status relevansi berbasis kata kunci di `checker.py` dan merupakan alat bantu
peninjauan, bukan keputusan akuntansi final.

Hasil Excel akhir dipisah untuk tiap menu menjadi dua sheet pengecekan:
`Pembayaran/Penerimaan - Dept & KasBank` untuk departemen vs penggunaan
Kas/Bank, dan `Pembayaran/Penerimaan - Akun & Catatan` untuk Nama akun
perkiraan vs Catatan/Keterangan. Baris yang perlu dicek diletakkan paling atas.

## Menjalankan lokal

```bash
cd ~/workspace/cek-rincian-per-bank
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/streamlit run app.py
```

File yang diupload diproses di sesi Streamlit dan tidak disimpan ke dalam
kode aplikasi. Jangan commit file Excel laporan ke GitHub publik.
