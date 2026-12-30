"""Pengecekan rincian pembayaran/penerimaan per bank.

Aturan utama berasal dari permintaan pengguna:
1. Ujung Kas/Bank setelah tanda '-' harus sama dengan Nama Departemen,
   dengan penyesuaian RAA1=RAA, LTQ lokasi=LTQ1..LTQ5, dan pengecualian
   Kantor Pusat.
2. Nama akun perkiraan harus relevan dengan Catatan; bila Catatan kosong
   atau kurang jelas, gunakan Keterangan Pembayaran/Penerimaan.

Pengecekan relevansi bersifat berbasis kata kunci yang dapat dijelaskan.
Statusnya adalah alat bantu peninjauan, bukan keputusan akuntansi final.
"""

from __future__ import annotations

import io
import re
from dataclasses import dataclass
from datetime import date, datetime
from typing import BinaryIO

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


LTQ_ALIASES = [
    ("LTQ JALUR & CIBATU", "LTQ2"),
    ("LTQ JALUR CIBATU", "LTQ2"),
    ("LTQ KARAMAT", "LTQ1"),
    ("LTQ KARANG TENGAH", "LTQ3"),
    ("LTQ CIKEMBAR", "LTQ4"),
    ("LTQ CITAMIANG", "LTQ5"),
]

# Kata kunci per pola nama akun. Urutan penting: pola yang lebih khusus
# diletakkan sebelum pola umum.
ACCOUNT_RULES: list[tuple[str, list[str]]] = [
    ("asset wakaf", ["tanah", "wakaf", "cicilan tanah"]),
    ("bpjs kesehatan", ["bpjs kesehatan"]),
    ("bpjs ketenagakerjaan", ["bpjs ketenagakerjaan", "bpjs tk"]),
    ("administrasi bank", ["administrasi bank", "admin bank", "biaya admin", "beban admin"]),
    ("bunga bank", ["bunga bank", "pendapatan bunga", "jasa giro"]),
    ("pajak bumi", ["pajak bumi", "pbb"]),
    ("pajak kendaraan", ["pajak kendaraan", "pajak motor", "pajak mobil", "stnk"]),
    ("telekomunikasi", ["internet", "wifi", "wi-fi", "pulsa", "paket data", "telepon", "telekomunikasi"]),
    ("sewa software", ["zoom", "software", "aplikasi", "apk", "langganan aplikasi", "langganan software"]),
    ("sewa server", ["server", "sarpras"]),
    ("air, listrik", ["token", "listrik", "pdam", "pln", "gas", "air"]),
    ("fotocopy", ["fotocopy", "fotokopi", "photo copy", "penjilidan", "jilid"]),
    ("transportasi", ["transport", "gosend", "gojek", "grab", "bensin", "bbm", "tol", "parkir", "sppd", "perjalanan dinas", "ongkos", "jasa angkut", "tiket"]),
    ("konsumsi", ["konsumsi", "makan", "snack", "kopi", "teh", "galon", "air mineral", "suguhan", "nasi", "kue", "buah", "catering", "katering"]),
    ("catering siswa", ["catering", "katering", "sembako", "beras", "ayam", "telur", "ikan", "sayur", "dapur", "makan santri", "makan siswa", "galon", "gas"]),
    ("tunjangan catering anak", ["telur", "sembako", "ikan", "pisang", "beras", "ayam", "sayur", "buah", "catering", "katering", "makan anak", "kertas nasi"]),
    ("catering", ["catering", "katering", "dana makan", "makan", "potongan gaji catering"]),
    ("atk", ["kertas", "pulpen", "pensil", "spidol", "tinta", "tintan", "stempel", "stampel", "lakban", "cutter", "gunting", "map", "file", "nota", "kwitansi", "penghapus", "label", "baterai", "amplop", "lem", "stapler", "stampler", "paperline", "drawing pen", "tip x", "bussines file", "business file", "bukti penerimaan kas", "bukti pengeluaran", "buku tulis", "buku paperline", "buku sidu", "sampul", "kuas", "falet", "tali rapia", "atk"]),
    ("honorarium", ["honor", "lembur", "uang lembur"]),
    ("insentif", ["insentif", "bonus", "reward"]),
    ("jasa profesional", ["jasa profesional", "pendampingan", "konsultan", "audit", "notaris", "legal", "pendampingan pajak"]),
    ("iuran dan jasa kebersihan", ["kebersihan", "cleaning", "sampah", "iuran sampah", "jasa kebersihan", "tissue", "tisu", "sabun", "pembersih"]),
    ("perlengkapan kebersihan", ["porstex", "so klin", "soklin", "mama lemon", "hand soap", "tissue", "tisu", "sabun", "deterjen", "daia", "pembersih", "karbol", "wipol", "bayclin", "trash bag", "kebersihan"]),
    ("pengadaan alat kebersihan", ["trash bag", "sapu", "pel", "ember", "alat kebersihan", "tempat sampah", "kebersihan"]),
    ("kesehatan siswa", ["kesehatan", "obat", "minyak kayu putih", "minyak telon", "uks", "vitamin", "masker", "hand sanitizer", "air mineral"]),
    ("alat kesehatan", ["kesehatan", "obat", "minyak telon", "minyak kayu putih", "olahraga", "bola", "matras"]),
    ("pemeliharaan bangunan", ["pengecetan", "pengecatan", "cat", "bangunan", "tembok", "atap", "lantai", "renovasi", "gedung", "plester", "perbaikan ruang", "pemeliharaan bangunan"]),
    ("pemeliharaan kendaraan", ["kendaraan", "mobil", "motor", "oli", "servis kendaraan", "service kendaraan", "ban", "aki"]),
    ("pemeliharaan mebelair", ["mebel", "meja", "kursi", "loker", "lemari", "perbaikan loker"]),
    ("pemeliharaan peralatan", ["laptop", "komputer", "printer", "keyboard", "keybord", "hardware", "peralatan", "proyektor", "ink pad", "konektor", "casan", "perbaikan laptop", "perbaikan printer"]),
    ("pemeliharaan sarana", ["laundry", "luandry", "mukena", "karpet", "sarana", "prasarana", "sarpras", "tralis", "lampu", "kran", "instalasi listrik", "pemeliharaan", "perbaikan"]),
    ("alat peraga", ["ayunan", "papan tulis", "alat peraga", "mainan edukatif", "balok", "puzzle", "peraga edukatif"]),
    ("bahan ajar", ["bahan ajar", "poster", "media pembelajaran", "flashcard", "alat peraga", "banner", "plang"]),
    ("buku pembelajaran", ["buku", "juz amma", "mutabaah", "iqra", "kartu infak", "buku pintar", "buku sidu"]),
    ("perlengkapan", ["perlengkapan", "peralatan", "kipas", "baterai", "jam dinding", "dispenser", "tissue", "tisu"]),
    ("rumah tangga kantor", ["rumah tangga", "tali rapia", "galon", "dapur", "gas", "sabun", "tissue", "tisu", "lampu", "baterai", "kebutuhan kantor"]),
    ("rapat sekolah", ["rapat", "konsumsi rapat", "snack rapat", "dph"]),
    ("kegiatan ekstrakurikuler", ["ekskul", "ekstrakurikuler", "memanah", "futsal", "renang", "klub", "club"]),
    ("ppdb", ["ppdb", "mpls", "banner ppdb", "penerimaan siswa", "promosi sekolah"]),
    ("kegiatan siswa tahunan", ["souvenir", "wisuda", "perpisahan", "lomba", "pentas", "karya wisata", "tumbler", "kegiatan siswa"]),
    ("kegiatan yayasan", ["yayasan", "evaluasi akhir tahun", "rapat yayasan", "milad", "kegiatan yayasan"]),
    ("kegiatan di mitra", ["mitra", "protasis", "smpn", "fotocopy", "fotokopi"]),
    ("kegiatan kedinasan", ["akreditasi", "banner", "poster", "plang", "kedinasan", "dinas", "meja guru", "kursi guru", "papan nama"]),
    ("pelatihan", ["pelatihan", "workshop", "training", "seminar", "pekan olahraga", "pengembangan pegawai", "pengembangan lembaga"]),
    ("penyelenggaraan tes", ["tes", "ujian", "asts", "asesmen", "supervisi", "insentif asts", "soal"]),
    ("beasiswa", ["beasiswa", "spp sahabat", "spp ota", "sahabat quran", "sahabat yatim", "subsidi spp"]),
    ("bagi hasil", ["bagi hasil", "hasil usaha", "sewa bangunan"]),
    ("dana bos", ["bos", "dana bos", "bingkisan", "parkir", "internet", "map kertas", "transport dinas", "listrik", "galon"]),
    ("sumbangan", ["sumbangan", "infak", "infaq", "donasi", "bingkisan kunjungan", "santunan"]),
    ("seragam pegawai", ["seragam pegawai", "kaos polo", "kaos", "polo"]),
    ("beban seragam", ["seragam", "akrilik merk seragam"]),
    ("program at-tartil berbagi", ["berbagi", "donasi", "bantuan", "santunan", "infak", "sedekah"]),
    ("program dana infak", ["infak", "proposal raa", "fundriser", "fundraiser", "cetak proposal", "donasi", "sedekah"]),
    ("program infak sedekah", ["infak", "sedekah", "jenguk", "santunan", "donasi", "bantuan"]),
    ("program infak dari spp", ["infak", "spp", "donasi", "masjid", "pinalty", "penalty", "denda"]),
    ("orang tua asuh", ["orang tua asuh", "ota", "donatur", "subsidi", "bantuan", "beasiswa", "perbaikan agq"]),
    ("sahabat quran", ["sahabat quran", "beasiswa", "infak pegawai", "kafalah", "donatur"]),
    ("sahabat yatim", ["sahabat yatim", "yatim", "infak pegawai", "kafalah", "donatur"]),
    ("wakaf meja", ["wakaf meja", "meja quran", "infak pegawai", "kafalah", "donatur"]),
    ("wakaf qur'an", ["wakaf quran", "wakaf qur'an", "iqra", "mushaf", "infak pegawai", "kafalah", "donatur"]),
    ("wakaf tanah", ["wakaf tanah", "wakaf pegawai", "donatur", "zis", "hamba allah", "pembebasan lahan", "tanah"]),
    ("karya wisata", ["karya wisata", "wisata", "dana wisata"]),
    ("kelebihan transfer", ["kelebihan transfer", "kelebihan tf", "pengembalian lebih", "pengembalian dana kelebihan", "lebih transfer"]),
    ("tht karyawan", ["tht", "pesangon", "dana titipan tht"]),
    ("tp buku", ["buku", "setor buku", "dana titipan buku", "titipan dana buku", "claim dana tf buku", "klaim dana buku"]),
    ("tp forsat", ["forsat"]),
    ("tp seragam", ["seragam"]),
    ("tabungan siswa", ["tabungan"]),
    ("uang lomba", ["uang lomba", "lomba"]),
    ("uang saku", ["uang saku"]),
    ("pendapatan buku", ["buku", "refund du", "daftar ulang"]),
    ("pendapatan dks", ["dks", "refund du", "daftar ulang"]),
    ("infak pembangunan", ["infak pembangunan", "refund du", "daftar ulang"]),
    ("pendapatan pkbm", ["pkbm", "refund du", "daftar ulang"]),
    ("pendapatan spp", ["spp", "refund du", "daftar ulang"]),
    ("dari mitra", ["mitra", "bagi hasil", "protasis", "ptq"]),
    ("rak beban infak dari spp", ["infak siswa", "setor raa", "infak dari spp", "infak"]),
    ("rak pendapatan infak dari spp", ["infak siswa", "setoran raa", "infak dari spp", "infak"]),
    ("pengembangan yayasan dari lembaga", ["pengembangan lembaga", "pengembangan yayasan", "dana pengembangan"]),
    ("talangan pembayaran gaji", ["gaji", "uang makan", "ekraf", "pembayaran gaji"]),
    ("uang muka belanja sarpras", ["sarpras", "server sarpras", "dibayar dimuka", "admin bank", "ppn"]),
    ("uang muka pembelian aset", ["aset", "kursi", "meja", "pembelian aset", "double klaim", "pengembalian double klaim"]),
    ("uang muka pembelian asset", ["aset", "asset", "kursi", "meja", "double klaim"]),
    ("asset wakaf", ["tanah", "wakaf", "cicilan tanah"]),
    ("infak siswa", ["infak siswa", "infak", "infaq"]),
    ("infak dan sumbangan", ["infak", "infaq", "sumbangan", "donasi"]),
    ("infak kelas", ["infak kelas", "infaq kelas"]),
    ("dana ekskul", ["ekskul", "ekstrakurikuler"]),
    ("murottal box", ["murottal", "memori murottal"]),
    ("psikotes", ["psikotes", "psikotest"]),
    ("sertifikat", ["sertifikat", "sertifikasi"]),
    ("wisuda", ["wisuda"]),
    ("operasional lainnya", []),
    ("dana lainnya", []),
]

# Kata kunci tambahan dari pola catatan yang lazim pada laporan per bank.
# Dipisah agar kamus utama tetap mudah dibaca dan ditambah.
EXTRA_ACCOUNT_KEYWORDS: list[tuple[str, list[str]]] = [
    ("atk", ["clip", "binder", "double tap", "double tape", "solatip", "sticker", "stiker", "materai", "sticky note", "stiky note", "penggaris", "hekter", "steples", "stepler", "staples", "paper clip", "trigonal", "triginal", "hvs", "folio", "karton", "pita", "struk", "kartu infak", "dokumen bag", "joyco double", "joyko double"]),
    ("administrasi bank", ["admin transfer", "admin tf", "biaya beda bank", "biaya trx", "payroll", "cetak rekening koran", "rekening koran"]),
    ("catering siswa", ["bahan makanan", "bawang", "gula", "minyak", "telor", "cabe", "skm", "rempah", "kacang", "garam", "tongkol", "lumpia", "popcorn", "sosis", "sledri", "seledri", "sania", "bengkuang"]),
    ("fotocopy", ["print", "laminating", "fotocoy", "fc matan", "spiral", "cetak", "penjulidan"]),
    ("honorarium", ["kafalah", "kasbon", "fee", "mukafaah", "mukafalah", "khatib", "satpam", "supir", "binpres"]),
    ("iuran dan jasa kebersihan", ["stella", "trash bag", "mama lemon", "hand soap", "handsoap", "so klin", "soklin", "keset", "lap pel", "lap serat", "hit", "wipol", "porstex", "porstek", "kamper", "daia", "softener", "pocket bathroom", "kresek", "topron", "nuvo", "cling", "super pel", "sapu", "sikat", "serokan", "canebo", "kanebo", "serbet", "kemoceng"]),
    ("jasa profesional", ["jasa", "pemateri", "fee", "pemasangan", "teknisi", "instalasi", "psikolog", "pengamanan"]),
    ("kegiatan kedinasan", ["iuran", "igtki", "kkg", "kemenag", "pengawas", "bop", "kontribusi", "fee", "bingkisan", "makan malam ustadzah", "snack ustadzah", "buah", "kue", "nasi padang", "teh poci", "kerupuk"]),
    ("ppdb", ["banner", "brosur", "spmb", "sosialisasi", "balon", "tali kur", "origami", "puzzle", "mainan edukasi", "panitia", "konsumsi", "snack", "parkir", "karton", "kertas", "pensil", "spidol", "solatip", "plastik", "pita", "kain planel", "kancing"]),
    ("kegiatan siswa tahunan", ["transport", "konsumsi", "fee", "snack", "insentif", "hadiah", "banner", "tiket", "makan", "renang", "berenang", "kegiatan", "bendera", "panitia", "piala", "reward", "doorprize", "maulid", "seminar", "sosialisasi", "sewa", "angkot", "hut", "jagung", "buah", "kerupuk", "plastik", "pita", "pensil", "perlengkapan", "lomba", "wisuda", "perpisahan", "souvenir", "tumbler"]),
    ("kegiatan yayasan", ["attartil", "ypi", "acara", "bonding", "study banding", "taklim", "hgn", "capacity building", "insentif panitia", "penguji", "bantal leher", "thumbler", "tumbler", "tas attartil", "buku custom"]),
    ("kesehatan siswa", ["pijat", "urut", "antimo", "habba syifa", "jenguk santri sakit", "minyak kayu puitih"]),
    ("konsumsi", ["aquviva", "aqua", "cleo", "good day", "chocolatos", "kacang", "indomie", "guribee", "rumput laut", "moccacino", "dua kelinci", "energen", "permen", "wafer", "tango", "roma", "nutrisari", "mentos", "mangga", "buah", "donat", "bolu", "kue", "teh poci", "kerupuk", "nasi padang"]),
    ("pelatihan", ["upgrading", "uprading", "raker", "pembinaan", "pemateri", "study banding", "kelas editing", "akomodasi", "penginapan", "konsumsi raker", "snack box upgrading", "olahraga"]),
    ("pemeliharaan bangunan", ["material", "perbaikan", "kunci", "pintu", "bocor", "rumput", "kaso", "keramik", "wudhu", "tangga", "besi", "kran", "pipa", "sekat", "tralis", "bongkar", "pembuatan ruang", "pembuatan tempat", "penggantian", "gagang", "wc", "aula", "kelas", "mesin potong rumput"]),
    ("pemeliharaan sarana", ["perosotan", "gorden", "spull", "toa", "service", "pemasangan ac", "gembok", "kapasitor", "filetr air", "filter air", "gerbang", "pengecetan lapang", "perapihan", "kursi tunggu"]),
    ("pengadaan alat kebersihan", ["lap", "sikat", "serokan", "canebo", "kanebo", "serbet", "keset", "toilet", "spons", "kemoceng", "plastik sampah", "kresek", "hanger", "sendal"]),
    ("alat peraga", ["sbdp", "mainan", "bola futsal", "jungkat jungkit", "hulahop", "dokter set", "masak-masakan", "perlengkapan ekskul"]),
    ("bahan ajar", ["lka", "origami", "sertifikat", "rapot", "hadiah", "keranjang", "stik", "karton", "pensil", "penghapus", "serutan", "kertas", "cat", "kapas", "map", "gunting", "kuas", "falet", "cutton", "cotton", "zipper", "dokumen bag", "sticker", "stiker", "lem", "plastik"]),
    ("buku pembelajaran", ["iqro", "metode kunci", "risalah", "al-matsurat", "mushaf", "sampul tabungan", "sampul rapot", "kertas buram"]),
    ("perlengkapan", ["laptop", "kabel", "mouse", "meja", "terminal", "casan", "charger", "banner", "lekker", "mic", "wireless", "pigura", "konektor", "casing", "rak", "kartu perdana", "gunting kuku", "kursi", "memory", "cctv", "flashdisk", "speaker", "cermin", "tripod", "lighting", "ink pad", "printer", "projektor", "proyektor"]),
    ("perlengkapan kebersihan", ["stella", "handsoap", "pocket bathroom", "kresek", "kamper", "porstek", "topron", "nuvo", "hit", "dahlia", "sapu", "super pel", "cling", "mama lemon", "so klin", "wipol", "trash bag", "keset", "lap", "sikat", "serokan"]),
    ("program infak sedekah", ["takziah", "takziyah", "biaya listrik agq", "biaya pdam agq", "perbaikan lantai agq", "perbaikan asrama", "bingkisan bayi", "lahiran", "pernikahan", "umroh", "partisipasi", "sumbangan acara", "alat kebersihan agq", "jasa potong rumput", "admin bank"]),
    ("program infak dari spp", ["beasiswa", "dukungan program dakwah", "dakwah"]),
    ("sahabat qur'an", ["kafalah", "halaqah tahfidz", "musyrifah", "tahsin", "sertifikasi siswa", "beasiswa", "infak pegawai"]),
    ("rapat sekolah", ["aice", "ice cream", "konsumsi guru", "aquviva", "jeruk", "simping", "snack", "makan"]),
    ("rumah tangga kantor", ["plastik", "pelastik", "palstik", "gelas", "kertas nasi", "kresek", "kantong", "playmate bayi", "terminal kabel", "karet gelang", "selang", "dispenser", "payung", "karpet", "gorden", "piring", "ember", "parang"]),
    ("alat kesehatan", ["hansaplast", "handy container", "timbangan", "panahan", "minyak herba", "pengukur tinggi badan", "perban", "fever free", "thrombophop", "thermometer", "herocyn", "p3k", "anti septik"]),
    ("sumbangan", ["jenguk", "menjenguk", "menengok", "takziyah", "takziah", "kado", "bingkisan", "mainan", "perpisahan", "iuran", "melahirkan", "lahiran", "pernikahan", "undangan", "lunch box", "donat", "kertas kado"]),
    ("telekomunikasi", ["kuota", "indihome", "sim card", "anti gores", "casing hp", "gantungan hp"]),
    ("transportasi", ["operasional supir", "antar", "sewa mobil", "fee driver", "fee dirver", "ongkir", "pengiriman", "kirim barang", "angkut", "tebar surat", "tranportasi", "tranport", "trasnport", "transpot", "cek aplikasi isma ke"]),
    ("sewa software", ["accurate", "canva", "capcut", "lisensi", "office", "windows", "shopee vip", "server", "web", "template canva", "google drive", "isma", "upgrade langganan", "apliaksi"]),
    ("wakaf tanah", ["wakaf pembangunan", "wakaf lahan", "dana wakaf", "infak pegawai", "kafalah"]),
    ("orang tua asuh", ["infak pegawai", "kafalah"]),
    ("sahabat yatim", ["infak pegawai", "kafalah"]),
    ("wakaf meja", ["infak pegawai", "kafalah"]),
    ("wakaf qur'an", ["infak pegawai", "kafalah"]),
    ("tp buku", ["pustaka", "setor raa-ltq", "setor raa ltq"]),
    ("rak beban infak dari spp", ["setoran raa-spp", "setoran raa spp", "spp ltq"]),
    ("rak pendapatan infak dari spp", ["setoran raa-spp", "setoran raa spp", "spp ltq"]),
    ("program infak sedekah", ["celengan subuh", "perbaikan saluran air asrama", "perbaikan plafon agq", "perbaikan bocor asrama", "support kegiatan", "snack rapat orang tua sahabat", "gosend proposal raa", "wakaf meja quran", "perbaikan ltq"]),
    ("sahabat qur'an", ["subsidi pembayaran wisuda", "wisuda qur'an santri"]),
    ("pemeliharaan bangunan", ["pemasangan jendela", "talang air", "saluran air", "spandek", "potong tumput", "potong rumput", "instalasi listrik", "intsalasi listrik"]),
    ("pemeliharaan peralatan", ["service ac", "servis ac"]),
    ("perlengkapan", ["tas penyimpanan uang", "selang", "semprotan air", "karpet", "nomor pintu", "router wifi", "papan nama akrilik"]),
    ("atk", ["karet gelang", "batre kancing", "baterai kancing", "mika film", "pocket bantex", "bantex"]),
    ("bahan ajar", ["spidol"]),
    ("sertifikat", ["sertifiaksi"]),
    ("dari mitra", ["leadership camp", "tahfidz camp"]),
    ("perlengkapan kebersihan", ["biore"]),
]

# Kata yang cukup khas untuk menduga catatan sebenarnya mengarah ke kategori lain.
STRONG_SIGNALS: list[tuple[str, list[str]]] = [
    ("BPJS", ["bpjs"]),
    ("Administrasi bank", ["administrasi bank", "admin bank"]),
    ("Fotocopy/penjilidan", ["fotocopy", "fotokopi", "penjilidan"]),
    ("Internet/telekomunikasi", ["internet", "wifi", "paket data"]),
    ("Listrik/air/gas", ["token listrik", "listrik", "pdam"]),
    ("Transportasi", ["transportasi", "gosend", "bensin", "sppd"]),
    ("Konsumsi/catering", ["konsumsi", "catering", "katering", "snack rapat"]),
    ("Seragam", ["seragam"]),
    ("Forsat", ["forsat"]),
    ("Tabungan siswa", ["tabungan siswa", "pengambilan tabungan"]),
    ("Karya wisata", ["karya wisata", "dana wisata"]),
    ("Uang saku", ["uang saku"]),
    ("Uang lomba", ["uang lomba"]),
    ("Infak kelas", ["infak kelas"]),
    ("Wakaf tanah", ["wakaf tanah", "dana titipan wakaf", "infak tanah"]),
    ("Infak", ["dana infak", "dana infaq"]),
    ("SPP", ["spp"]),
    ("Gaji", ["gaji", "uang makan"]),
    ("Pajak", ["pajak bumi", "pajak kendaraan", "pajak motor", "pbb"]),
    ("Buku pembelajaran/titipan buku", ["setor buku", "dana titipan buku", "titipan dana buku", "buku pintar", "buku pembelajaran"]),
    ("ATK", ["kertas f4", "kertas a4", "pulpen", "spidol", "lakban", "stempel", "stampel"]),
    ("Pemeliharaan bangunan", ["pengecetan", "pengecatan", "renovasi bangunan"]),
    ("Software/langganan aplikasi", ["zoom", "langganan aplikasi", "sewa software"]),
]

GENERIC_ACCOUNT_WORDS = {
    "beban", "pendapatan", "dana", "titipan", "tp", "rak", "program", "dari",
    "dan", "di", "ke", "untuk", "lainnya", "umum", "kantor", "pusat",
    "tk01", "tk02", "sd01", "td01", "spq1", "kc01", "agq1", "raa", "raa1",
    "ltq", "karamat", "cibatu", "jalur", "karang", "tengah", "cikembar",
    "citamiang",
}

UNCLEAR_PATTERNS = [
    re.compile(r"^[\s\-–—,.;:/()0-9]+$"),
    re.compile(r"^(bsi|bank|muamalat|bjb|bca|bri|mandiri)([\s\-–—0-9a-z]{0,35})$", re.I),
    re.compile(r"^(pembayaran|penerimaan|transfer|tf|tunai|setoran|pengambilan|dana|biaya|beban)$", re.I),
]


def clean(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and pd.isna(value):
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def normalize_text(value) -> str:
    text = clean(value).lower()
    text = text.replace("qur’an", "qur'an").replace("quran", "qur'an")
    text = re.sub(r"[^a-z0-9'&/ -]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def contains_keyword(text: str, keyword: str) -> bool:
    text_n = normalize_text(text)
    key_n = normalize_text(keyword)
    if not key_n:
        return False
    # Kata pendek seperti "air", "gas", "map", "cat" harus berdiri sendiri
    # agar tidak cocok di tengah kata lain.
    if len(key_n) <= 3 and " " not in key_n:
        return re.search(rf"(?<![a-z0-9]){re.escape(key_n)}(?![a-z0-9])", text_n) is not None
    return key_n in text_n


def kas_bank_suffix(kas_bank: str) -> str | None:
    value = clean(kas_bank)
    if "-" not in value:
        return None
    return clean(value.rsplit("-", 1)[1])


def normalize_department(value: str) -> str:
    dept = clean(value).upper()
    dept = re.sub(r"\s+", " ", dept)
    if dept == "RAA1":
        return "RAA"
    return dept


def normalize_kas_suffix(suffix: str | None) -> str | None:
    if suffix is None:
        return None
    value = clean(suffix).upper()
    value = re.sub(r"\s+", " ", value)
    for phrase, code in LTQ_ALIASES:
        if phrase in value:
            return code
    if value == "RAA1":
        return "RAA"
    return value


@dataclass
class DepartmentCheck:
    suffix_raw: str
    suffix_normalized: str
    department_normalized: str
    status: str
    reason: str


def check_department(kas_bank: str, department: str) -> DepartmentCheck:
    suffix_raw = kas_bank_suffix(kas_bank)
    suffix_norm = normalize_kas_suffix(suffix_raw)
    dept_norm = normalize_department(department)

    if suffix_raw is None or suffix_norm == "":
        return DepartmentCheck(
            suffix_raw or "",
            suffix_norm or "",
            dept_norm,
            "Perlu ditinjau",
            "Kas/Bank tidak mempunyai tanda '-' sehingga ujung departemennya tidak dapat dibaca.",
        )
    if suffix_norm == "KANTOR PUSAT":
        return DepartmentCheck(
            suffix_raw,
            suffix_norm,
            dept_norm,
            "Sesuai",
            "Pengecualian Kantor Pusat: nama departemen boleh apa saja.",
        )
    if suffix_norm == dept_norm:
        reason = "Ujung Kas/Bank sama dengan Nama Departemen."
        if clean(suffix_raw).upper() != suffix_norm or clean(department).upper() != dept_norm:
            reason += f" Setelah penyesuaian: {suffix_norm} = {dept_norm}."
        return DepartmentCheck(suffix_raw, suffix_norm, dept_norm, "Sesuai", reason)
    return DepartmentCheck(
        suffix_raw,
        suffix_norm,
        dept_norm,
        "Tidak sesuai",
        f"Ujung Kas/Bank terbaca {suffix_norm}, sedangkan Nama Departemen {dept_norm}.",
    )


def account_keywords(account: str) -> tuple[list[str], bool]:
    """Return (keywords, is_broad_account)."""
    account_n = normalize_text(account)
    for pattern, keywords in ACCOUNT_RULES:
        if normalize_text(pattern) in account_n:
            extra = []
            for extra_pattern, extra_keywords in EXTRA_ACCOUNT_KEYWORDS:
                if normalize_text(extra_pattern) in account_n:
                    extra.extend(extra_keywords)
            merged = list(dict.fromkeys([*keywords, *extra]))
            return merged, len(merged) == 0

    words = [
        w for w in re.findall(r"[a-z0-9']+", account_n)
        if w not in GENERIC_ACCOUNT_WORDS and len(w) > 2
    ]
    return words, False


def is_unclear(text: str) -> bool:
    value = clean(text)
    if not value:
        return True
    if any(p.match(value) for p in UNCLEAR_PATTERNS):
        return True
    # Referensi bank, misalnya "BSI SDIT - 7364770175, 01-09-2026".
    if re.match(r"^(bsi|bank|muamalat|bjb|bca|bri|mandiri)\b", value, re.I) and re.search(r"\d{6,}", value):
        return True
    # Nama siswa + nomor induk, misalnya "Nama Siswa_240405003".
    if re.search(r"_[0-9]{6,}\s*$", value):
        return True
    words = re.findall(r"[A-Za-z]{3,}", value)
    if len(words) <= 1 and re.search(r"\d{4,}", value):
        return True
    return False


def is_identity_like(text: str) -> bool:
    """Teks hanya berisi nama orang/referensi, tanpa kata jenis transaksi."""
    value = clean(text)
    if not value or is_unclear(value):
        return True
    # Daftar nama bernomor pada Keterangan Penerimaan.
    if re.match(r"^1\s*[.)]", value) and not any(
        contains_keyword(value, signal)
        for _, signals in STRONG_SIGNALS
        for signal in signals
    ):
        return True
    words = re.findall(r"[A-Za-z]{2,}", value)
    if len(words) <= 6 and not any(
        contains_keyword(value, signal)
        for _, signals in STRONG_SIGNALS
        for signal in signals
    ):
        # Nama orang biasanya 1-5 kata dan tidak memuat kata transaksi.
        transaction_words = {
            "pembayaran", "penerimaan", "setor", "setoran", "pengambilan",
            "pembelian", "biaya", "beban", "dana", "infak", "infaq",
            "wakaf", "seragam", "buku", "spp", "gaji", "transport",
            "konsumsi", "catering", "katering", "sewa", "jasa", "rapat",
            "kegiatan", "pelatihan", "pemeliharaan", "perbaikan",
        }
        if not {w.lower() for w in words} & transaction_words:
            return True
    return False


@dataclass
class RelevanceCheck:
    status: str
    source: str
    reason: str
    matched_keywords: str
    suspected_category: str


def evaluate_relevance(account: str, text: str, source: str) -> RelevanceCheck:
    keywords, broad = account_keywords(account)
    account_n = normalize_text(account)
    if "bpjs ketenagakerjaan" in account_n and contains_keyword(text, "bpjs kesehatan"):
        return RelevanceCheck("Kemungkinan tidak sesuai", source,
            f"Akun BPJS Ketenagakerjaan, tetapi {source} menyebut BPJS Kesehatan.", "", "BPJS Kesehatan")
    if "bpjs kesehatan" in account_n and contains_keyword(text, "bpjs ketenagakerjaan"):
        return RelevanceCheck("Kemungkinan tidak sesuai", source,
            f"Akun BPJS Kesehatan, tetapi {source} menyebut BPJS Ketenagakerjaan.", "", "BPJS Ketenagakerjaan")
    matched = [kw for kw in keywords if contains_keyword(text, kw)]

    if matched:
        return RelevanceCheck(
            "Sesuai",
            source,
            f"Kata kunci akun ditemukan pada {source}: {', '.join(matched[:5])}.",
            ", ".join(matched),
            "",
        )

    suspected = []
    for label, signals in STRONG_SIGNALS:
        hits = [s for s in signals if contains_keyword(text, s)]
        if hits:
            # Jangan menuduh kategori yang sebenarnya bagian dari nama akun.
            if normalize_text(label).split("/")[0] not in normalize_text(account):
                suspected.append(label)

    if broad:
        return RelevanceCheck(
            "Perlu ditinjau",
            source,
            "Akun ini bersifat umum, sehingga relevansinya tidak dapat dipastikan hanya dari kata kunci.",
            "",
            ", ".join(dict.fromkeys(suspected)),
        )
    if suspected:
        return RelevanceCheck(
            "Kemungkinan tidak sesuai",
            source,
            f"Tidak ditemukan kata kunci akun pada {source}, tetapi ditemukan tanda kategori lain.",
            "",
            ", ".join(dict.fromkeys(suspected)),
        )
    return RelevanceCheck(
        "Perlu ditinjau",
        source,
        f"Tidak ditemukan kata kunci yang cukup untuk memastikan akun relevan dengan {source}.",
        "",
        "",
    )


def _check_relevance_base(account: str, catatan: str, keterangan: str, nomor: str = "") -> RelevanceCheck:
    catatan = clean(catatan)
    keterangan = clean(keterangan)

    if catatan and not is_unclear(catatan):
        result = evaluate_relevance(account, catatan, "Catatan")
        if result.status == "Sesuai":
            return result
        if result.status == "Kemungkinan tidak sesuai":
            if keterangan and not is_unclear(keterangan):
                context = evaluate_relevance(account, keterangan, "Keterangan")
                if context.status == "Sesuai":
                    return RelevanceCheck(
                        "Perlu ditinjau",
                        "Catatan + Keterangan",
                        "Catatan mengarah ke kategori lain, tetapi Keterangan memberi konteks yang relevan dengan akun. Perlu dipastikan alokasi barisnya.",
                        context.matched_keywords,
                        result.suspected_category,
                    )
            return result
        # Catatan menyebut barang/hal, tetapi konteks tujuannya belum jelas.
        # Keterangan dipakai sebagai konteks tambahan sebelum menandai baris.
        if keterangan and not is_unclear(keterangan):
            context = evaluate_relevance(account, keterangan, "Keterangan")
            if context.status == "Sesuai":
                context.source = "Catatan + Keterangan"
                context.reason = (
                    "Catatan belum cukup menunjukkan relevansi akun. "
                    + context.reason
                )
                return context
        if is_identity_like(catatan) and is_identity_like(keterangan):
            return RelevanceCheck(
                "Belum dapat dipastikan",
                "Catatan & Keterangan",
                "Catatan/Keterangan hanya berisi nama orang atau referensi, sehingga jenis transaksi tidak dapat dipastikan dari teksnya.",
                "",
                "",
            )
        return result

    if keterangan and not is_unclear(keterangan):
        result = evaluate_relevance(account, keterangan, "Keterangan")
        if result.status == "Perlu ditinjau" and is_identity_like(keterangan):
            return RelevanceCheck(
                "Belum dapat dipastikan",
                "Keterangan",
                "Catatan kosong/kurang jelas dan Keterangan hanya berisi nama orang atau referensi, sehingga jenis transaksi tidak dapat dipastikan dari teksnya.",
                "",
                "",
            )
        result.reason = "Catatan kosong/kurang jelas. " + result.reason
        return result

    # Cadangan terakhir: nomor transaksi ISMA kadang menyebut jenis dananya
    # secara eksplisit, misalnya ISMA-CASH-Dana Forsat-SD01-...
    if nomor and re.search(r"forsat|seragam|tabungan|spp|buku|wisata|lomba|uang saku", nomor, re.I):
        result = evaluate_relevance(account, nomor.replace("-", " "), "Nomor transaksi")
        if result.status == "Sesuai":
            result.reason = "Catatan dan Keterangan kosong/kurang jelas. " + result.reason
            return result

    if catatan or keterangan:
        return RelevanceCheck(
            "Belum dapat dipastikan",
            "Catatan & Keterangan",
            "Catatan dan Keterangan hanya berisi nama orang/referensi atau kurang jelas, sehingga relevansi akun belum dapat dipastikan dari teksnya.",
            "",
            "",
        )
    return RelevanceCheck(
        "Tidak cukup keterangan",
        "Catatan & Keterangan",
        "Catatan dan Keterangan kosong, sehingga relevansi akun belum dapat dipastikan.",
        "",
        "",
    )


STUDENT_ACCOUNT_PATTERNS = [
    "infak siswa",
    "infak kelas",
    "dana titipan tp forsat",
    "dana titipan uang lomba",
    "pendapatan psikotes",
    "pendapatan dana ekskul",
    "dana titipan tp seragam",
    "dana titipan tp buku",
    "dana titipan karya wisata",
    "dana titipan uang saku",
    "dana titipan tabungan siswa",
]


def is_student_name_only(account: str, keterangan: str) -> bool:
    """Nama siswa/nomor induk saja dianggap sesuai untuk akun terkait siswa.

    Aturan Nenden 2026-12-30. Hanya berlaku bila Keterangan berbentuk nama
    siswa (umumnya Nama_NomorInduk, NomorInduk - Nama_, Nama_, atau menyebut
    kelas) dan akunnya memang akun terkait siswa. Nama donatur pada program
    RAA, misalnya Orang Tua Asuh, tidak ikut dianggap sesuai oleh aturan ini.
    """
    account_n = normalize_text(account)
    if not any(pattern in account_n for pattern in STUDENT_ACCOUNT_PATTERNS):
        return False
    text = clean(keterangan)
    if not text:
        return False
    if re.search(r"_\d{6,}", text):
        return True
    if re.search(r"^\d{6,}\s*-\s*[A-Za-z]", text):
        return True
    if text.rstrip().endswith("_") and re.search(r"[A-Za-z]{3,}", text):
        return True
    if re.search(r"\(kelas\s*:", text, re.I):
        return True
    if re.search(r"^nama siswa\b", text, re.I):
        return True
    return False


def check_relevance(account: str, catatan: str, keterangan: str, nomor: str = "") -> RelevanceCheck:
    result = _check_relevance_base(account, catatan, keterangan, nomor)
    if result.status == "Belum dapat dipastikan" and is_student_name_only(account, keterangan):
        return RelevanceCheck(
            "Sesuai",
            "Keterangan",
            "Catatan hanya referensi bank/kurang jelas dan Keterangan hanya nama siswa/nomor induk. Nama siswa saja dianggap sesuai untuk akun terkait siswa.",
            "nama siswa",
            "",
        )
    return result


def find_header(rows: list[tuple], mode: str) -> tuple[int, dict[str, int]]:
    keterangan = "Keterangan Pembayaran" if mode == "pembayaran" else "Keterangan Penerimaan"
    required = {"Tanggal", "Nama", "Kas/Bank", "Nama Departemen", "Catatan", keterangan}
    for idx, row in enumerate(rows[:30]):
        headers = {clean(v): i for i, v in enumerate(row) if clean(v)}
        if required.issubset(headers):
            return idx, headers
    raise ValueError(
        "Header tidak ditemukan. Pastikan file adalah Rincian "
        + ("Pembayaran" if mode == "pembayaran" else "Penerimaan")
        + " per Bank dengan kolom Tanggal, Nama, Kas/Bank, Nama Departemen, Catatan, dan "
        + keterangan
        + "."
    )


def read_report(file: BinaryIO | str, mode: str) -> pd.DataFrame:
    wb = load_workbook(file, read_only=True, data_only=True)
    errors = []
    for ws in wb.worksheets:
        try:
            ws.reset_dimensions()
        except Exception:
            pass
        rows = list(ws.iter_rows(values_only=True))
        try:
            header_idx, cols = find_header(rows, mode)
        except ValueError as exc:
            errors.append(str(exc))
            continue

        keterangan_col = "Keterangan Pembayaran" if mode == "pembayaran" else "Keterangan Penerimaan"
        nomor_col = "Nomor # Pembayaran" if mode == "pembayaran" else "Nomor # Penerimaan"
        records = []
        for offset, row in enumerate(rows[header_idx + 1 :], start=header_idx + 2):
            def val(name: str):
                i = cols.get(name)
                return row[i] if i is not None and i < len(row) else None

            tanggal = val("Tanggal")
            nama = clean(val("Nama"))
            if tanggal in (None, "") or not nama:
                continue
            # Lewati baris total/ringkasan bila ikut terbaca.
            if nama.lower().startswith(("total", "jumlah total", "grand total")):
                continue
            jumlah = val("Jumlah")
            try:
                jumlah_num = float(jumlah) if jumlah not in (None, "") else 0.0
            except (TypeError, ValueError):
                jumlah_num = 0.0
            records.append(
                {
                    "Baris Excel": offset,
                    "Tanggal": tanggal,
                    "No Cek #": clean(val("No Cek #")),
                    "Kode Perkiraan": clean(val("Kode Perkiraan")),
                    "Nama (Akun Perkiraan)": nama,
                    keterangan_col: clean(val(keterangan_col)),
                    "Jumlah": jumlah_num,
                    "Kas/Bank": clean(val("Kas/Bank")),
                    "Nama Departemen": clean(val("Nama Departemen")),
                    "Catatan": clean(val("Catatan")),
                    nomor_col: clean(val(nomor_col)),
                }
            )
        if records:
            return pd.DataFrame(records)
    raise ValueError(errors[0] if errors else "Tidak ada data yang dapat dibaca dari file.")


def check_report(df: pd.DataFrame, mode: str) -> pd.DataFrame:
    keterangan_col = "Keterangan Pembayaran" if mode == "pembayaran" else "Keterangan Penerimaan"
    nomor_col = "Nomor # Pembayaran" if mode == "pembayaran" else "Nomor # Penerimaan"
    out = df.copy()

    dept_results = [check_department(r["Kas/Bank"], r["Nama Departemen"]) for _, r in out.iterrows()]
    out["Ujung Kas/Bank"] = [r.suffix_raw for r in dept_results]
    out["Ujung Kas/Bank (penyesuaian)"] = [r.suffix_normalized for r in dept_results]
    out["Departemen (penyesuaian)"] = [r.department_normalized for r in dept_results]
    out["Status Kas/Bank vs Departemen"] = [r.status for r in dept_results]
    out["Alasan Kas/Bank vs Departemen"] = [r.reason for r in dept_results]

    relevance = [
        check_relevance(
            r["Nama (Akun Perkiraan)"],
            r["Catatan"],
            r[keterangan_col],
            r.get(nomor_col, ""),
        )
        for _, r in out.iterrows()
    ]
    out["Status Relevansi Akun"] = [r.status for r in relevance]
    out["Sumber Cek Relevansi"] = [r.source for r in relevance]
    out["Alasan Relevansi Akun"] = [r.reason for r in relevance]
    out["Kata Kunci Cocok"] = [r.matched_keywords for r in relevance]
    out["Dugaan Kategori dari Catatan/Keterangan"] = [r.suspected_category for r in relevance]

    def overall(row) -> str:
        statuses = [row["Status Kas/Bank vs Departemen"], row["Status Relevansi Akun"]]
        if "Tidak sesuai" in statuses or "Kemungkinan tidak sesuai" in statuses:
            return "Tidak sesuai / kemungkinan tidak sesuai"
        if all(s == "Sesuai" for s in statuses):
            return "Sesuai"
        return "Perlu ditinjau"

    out["Status Keseluruhan"] = out.apply(overall, axis=1)

    def priority(row) -> str:
        if row["Status Keseluruhan"] == "Sesuai":
            return "-"
        if row["Status Keseluruhan"].startswith("Tidak sesuai"):
            return "Tinggi"
        if row["Status Relevansi Akun"] in ("Belum dapat dipastikan", "Tidak cukup keterangan") and row["Status Kas/Bank vs Departemen"] == "Sesuai":
            return "Rendah"
        return "Sedang"

    out["Prioritas Cek"] = out.apply(priority, axis=1)
    return out


def summarize(df: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for col in ["Status Kas/Bank vs Departemen", "Status Relevansi Akun", "Status Keseluruhan", "Prioritas Cek"]:
        counts = df[col].value_counts(dropna=False)
        amounts = df.groupby(col)["Jumlah"].sum()
        for status, count in counts.items():
            rows.append(
                {
                    "Pengecekan": col,
                    "Status": status,
                    "Jumlah Baris": int(count),
                    "Total Jumlah": float(amounts.get(status, 0)),
                }
            )
    return pd.DataFrame(rows)


def _format_sheet(ws, df: pd.DataFrame) -> None:
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(color="FFFFFF", bold=True)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 34
    for idx, col in enumerate(df.columns, start=1):
        letter = get_column_letter(idx)
        max_len = max([len(str(col))] + [len(str(v)) for v in df[col].head(300).fillna("")])
        ws.column_dimensions[letter].width = min(max(12, max_len + 2), 55)
        if col == "Jumlah" or col == "Total Jumlah":
            for cell in ws[letter][1:]:
                cell.number_format = '#,##0'
        if col == "Tanggal":
            for cell in ws[letter][1:]:
                if isinstance(cell.value, (datetime, date)):
                    cell.number_format = "yyyy-mm-dd"
        if col.startswith("Status"):
            fills = {
                "Sesuai": "C6EFCE",
                "Tidak sesuai": "FFC7CE",
                "Kemungkinan tidak sesuai": "FFC7CE",
                "Perlu ditinjau": "FFEB9C",
                "Tidak cukup keterangan": "FFEB9C",
                "Belum dapat dipastikan": "D9E2F3",
            }
            for cell in ws[letter][1:]:
                color = fills.get(str(cell.value))
                if color:
                    cell.fill = PatternFill("solid", fgColor=color)


def department_view(df: pd.DataFrame, label: str) -> pd.DataFrame:
    """Hasil pengecekan 1: departemen vs penggunaan Kas/Bank."""
    number_col = f"Nomor # {label}"
    priority = {
        "Tidak sesuai": "Tinggi",
        "Perlu ditinjau": "Sedang",
        "Sesuai": "-",
    }
    view = df.copy()
    view["Prioritas Cek Departemen"] = view["Status Kas/Bank vs Departemen"].map(priority).fillna("Sedang")
    cols = [
        "Prioritas Cek Departemen",
        "Status Kas/Bank vs Departemen",
        "Baris Excel",
        "Tanggal",
        number_col,
        "Kas/Bank",
        "Ujung Kas/Bank",
        "Ujung Kas/Bank (penyesuaian)",
        "Nama Departemen",
        "Departemen (penyesuaian)",
        "Alasan Kas/Bank vs Departemen",
        "Nama (Akun Perkiraan)",
        "Jumlah",
    ]
    view = view[[c for c in cols if c in view.columns]]
    order = {"Tidak sesuai": 0, "Perlu ditinjau": 1, "Sesuai": 2}
    view["_urut"] = view["Status Kas/Bank vs Departemen"].map(order).fillna(9)
    return view.sort_values(["_urut", "Tanggal", "Baris Excel"]).drop(columns=["_urut"])


def account_view(df: pd.DataFrame, label: str) -> pd.DataFrame:
    """Hasil pengecekan 2: Nama akun perkiraan vs Catatan/Keterangan."""
    number_col = f"Nomor # {label}"
    keterangan_col = f"Keterangan {label}"
    priority = {
        "Kemungkinan tidak sesuai": "Tinggi",
        "Perlu ditinjau": "Sedang",
        "Tidak cukup keterangan": "Sedang",
        "Belum dapat dipastikan": "Rendah",
        "Sesuai": "-",
    }
    view = df.copy()
    view["Prioritas Cek Akun"] = view["Status Relevansi Akun"].map(priority).fillna("Sedang")
    cols = [
        "Prioritas Cek Akun",
        "Status Relevansi Akun",
        "Baris Excel",
        "Tanggal",
        number_col,
        "Kode Perkiraan",
        "Nama (Akun Perkiraan)",
        "Catatan",
        keterangan_col,
        "Sumber Cek Relevansi",
        "Kata Kunci Cocok",
        "Dugaan Kategori dari Catatan/Keterangan",
        "Alasan Relevansi Akun",
        "Kas/Bank",
        "Nama Departemen",
        "Jumlah",
    ]
    view = view[[c for c in cols if c in view.columns]]
    order = {
        "Kemungkinan tidak sesuai": 0,
        "Perlu ditinjau": 1,
        "Tidak cukup keterangan": 2,
        "Belum dapat dipastikan": 3,
        "Sesuai": 4,
    }
    view["_urut"] = view["Status Relevansi Akun"].map(order).fillna(9)
    return view.sort_values(["_urut", "Tanggal", "Baris Excel"]).drop(columns=["_urut"])


def make_excel(results: dict[str, pd.DataFrame]) -> bytes:
    """results: {'Pembayaran': df, 'Penerimaan': df} (salah satu boleh ada)."""
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        summary_frames = []
        for label, df in results.items():
            s = summarize(df)
            s.insert(0, "Menu", label)
            summary_frames.append(s)
        summary = pd.concat(summary_frames, ignore_index=True) if summary_frames else pd.DataFrame()
        summary.to_excel(writer, sheet_name="Ringkasan", index=False)
        _format_sheet(writer.book["Ringkasan"], summary)

        for label, df in results.items():
            # Hasil akhir dipisah menjadi dua pengecekan untuk tiap menu:
            # 1) Departemen vs penggunaan Kas/Bank
            # 2) Nama akun perkiraan vs Catatan/Keterangan
            dept = department_view(df, label)
            dept_sheet = f"{label} - Dept & KasBank"[:31]
            dept.to_excel(writer, sheet_name=dept_sheet, index=False)
            _format_sheet(writer.book[dept_sheet], dept)

            account = account_view(df, label)
            account_sheet = f"{label} - Akun & Catatan"[:31]
            account.to_excel(writer, sheet_name=account_sheet, index=False)
            _format_sheet(writer.book[account_sheet], account)
    return output.getvalue()
