# Hackathon DQLab - Retail Crisis & Recovery Visualization Challenge

Repositori ini berisi solusi saya untuk hackathon DQLab bertema **Retail Crisis & Recovery Visualization Challenge using Python**. Fokus utama proyek ini adalah membangun analisis produk **Rising Star** dan **Potential Packaging** dari data transaksi retail, lalu mengekspor hasilnya ke Excel dan visualisasi siap presentasi.

## Ringkasan Pencapaian

- **Kompetisi**: DQLab Hackathon - Retail Crisis & Recovery Visualization Challenge using Python
- **Peringkat sertifikat**: **Rank #47 out of 464 participants**
- **Status**: **Top 100 Finalist**
- **Tanggal sertifikat**: **9 May 2026**
- **Certificate ID**: **#DQLABHCK100V2UALGOQ**

Sertifikat tersebut diterbitkan oleh DQLab, dengan dukungan kolaborasi branding yang terlihat pada sertifikat dari **DQLab Better Training** dan **UjiKompetensi.com**.

## Tentang Proyek

Tujuan utama skrip ini adalah mengolah transaksi penjualan retail untuk menghasilkan dua output bisnis:

1. **Rising Star**
   - Mengidentifikasi produk yang menunjukkan pertumbuhan konsisten.
   - Menggunakan moving average harian dan sesi kenaikan terpanjang.
   - Memberikan ringkasan produk dengan growth percentage dan total penjualan.

2. **Potential Packaging**
   - Mencari association rules yang berkaitan dengan produk Rising Star.
   - Menyusun peluang bundling / cross-sell berbasis lift, support, dan confidence.
   - Menyimpan hasil dalam format yang siap dibaca oleh tim bisnis.

## Kenapa Repositori Ini Dibuat

Repositori ini saya susun sebagai dokumentasi yang rapi dan profesional agar teman-teman bisa melihat implementasi aktual yang dipakai, bukan hanya output akhirnya. Karena itu, versi kode utama saya tempatkan di folder:

- [Rank1_solusi-retail/solusi-retail.py](Rank1_solusi-retail/solusi-retail.py)

Folder tersebut saya jadikan referensi utama agar struktur solusinya tetap jelas dan mudah diikuti.

## Struktur Repository

```text
.
├── README.md
├── solusi-retail.py
├── data_penjualan.xlsx
├── certificate-kevin-rank47-of-464.pdf
├── SOAL-HACKATHON.pdf
├── retail_insight.xlsx
├── rising_star_index.png
├── rising_star_actual.png
└── Rank1_solusi-retail/
    └── solusi-retail.py
```

## Fitur Utama Script

- Pembersihan data transaksi retail
- Agregasi penjualan harian per produk
- Moving average untuk deteksi tren naik
- Identifikasi sesi pertumbuhan terpanjang
- Association rules dengan Apriori
- Ekspor hasil ke Excel dengan formatting
- Visualisasi dua grafik:
  - indeks pertumbuhan relatif
  - nilai penjualan asli

## Cara Menjalankan

Pastikan file dataset tersedia di folder yang sama dengan script utama.

```bash
python solusi-retail.py
```

Output yang dihasilkan:

- `retail_insight.xlsx`
- `rising_star_index.png`
- `rising_star_actual.png`

## Catatan Implementasi

Script sudah dibuat dengan fallback agar tetap bisa dijalankan meskipun paket `mlxtend` belum tersedia. Ini membuat solusi tetap lebih aman untuk lingkungan yang berbeda.

## Acknowledgements

Terima kasih kepada **DQLab** atas penyelenggaraan hackathon dan materi tantangan yang sangat menarik. Proyek ini saya dokumentasikan sebagai bagian dari hasil pembelajaran dan kompetisi saya di bidang data analysis dan retail analytics.
