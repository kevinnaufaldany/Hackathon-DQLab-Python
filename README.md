# Hackathon DQLab - Retail Crisis & Recovery Visualization Challenge

[![DQLab Hackathon](https://img.shields.io/badge/DQLab-Hackathon%20Challenge-0f8b4c?style=for-the-badge&logo=github)](https://github.com/kevinnaufaldany/Hackathon-DQLab-Python)
[![Rank 47](https://img.shields.io/badge/Certificate-Rank%20%2347%20of%20464-1f6feb?style=for-the-badge)](certificate-kevin-rank47-of-464.pdf)
[![Top 100 Finalist](https://img.shields.io/badge/Status-Top%20100%20Finalist-ffb703?style=for-the-badge)](certificate-kevin-rank47-of-464.pdf)

Repositori ini mendokumentasikan solusi saya untuk hackathon DQLab bertema **Retail Crisis & Recovery Visualization Challenge using Python**. Fokus utamanya adalah membangun analisis **Rising Star** dan **Potential Packaging** dari transaksi retail, lalu mengubahnya menjadi output yang siap dipresentasikan dalam bentuk Excel dan visualisasi.

## Snapshot Pencapaian

**Certificate Highlights**

- **Peringkat**: **#47 dari 464 peserta**
- **Status**: **Top 100 Finalist**
- **Tanggal sertifikat**: **9 May 2026**
- **Certificate ID**: **#DQLABHCK100V2UALGOQ**

Sertifikat ini menunjukkan hasil kompetitif saya pada challenge tersebut, dengan dukungan branding DQLab, Better Training, dan UjiKompetensi.com yang terlihat pada dokumen sertifikat.

## Preview Hasil

![Rising Star Index](rising_star_index.png)

![Rising Star Actual](rising_star_actual.png)

## Project Overview

Solusi ini mengolah data transaksi retail untuk menghasilkan dua keluaran bisnis utama:

### 1. Rising Star Analysis

- Mengidentifikasi produk dengan pertumbuhan konsisten.
- Menggunakan moving average harian untuk membaca tren.
- Menentukan sesi kenaikan terpanjang per produk.
- Menyajikan growth percentage dan total penjualan.

### 2. Potential Packaging Analysis

- Membangun association rules berbasis Apriori.
- Menyeleksi rule yang terkait dengan produk Rising Star.
- Memfokuskan hasil pada peluang bundling dan cross-sell.
- Mengekspor rule yang paling relevan untuk pembaca bisnis.

## Repository Layout

```text
.
├── README.md
├── rank47_retail_solution.py
├── data_penjualan.xlsx
├── certificate-kevin-rank47-of-464.pdf
├── SOAL-HACKATHON.pdf
├── retail_insight.xlsx
├── rising_star_index.png
├── rising_star_actual.png
└── reference-rank1/
      ├── README.md
      └── solusi-retail.py
```

## File Highlights

- [rank47_retail_solution.py](rank47_retail_solution.py): implementasi solusi utama milik saya
- [reference-rank1/solusi-retail.py](reference-rank1/solusi-retail.py): referensi pembanding dari peringkat 1
- [reference-rank1/README.md](reference-rank1/README.md): penjelasan kenapa folder tersebut dijadikan acuan pembanding

## Why This Repository Exists

Repositori ini dibuat sebagai portofolio teknis yang rapi. Solusi utama saya berada di level peringkat 47, sementara folder `reference-rank1` saya pertahankan sebagai pembanding agar pembaca bisa melihat bagaimana pendekatan rank 1 dikurasi sebagai acuan, bukan sebagai hasil saya.

## Main Features

- Data cleansing transaksi retail
- Agregasi penjualan harian per produk
- Moving average untuk deteksi tren naik
- Identifikasi pertumbuhan beruntun terpanjang
- Apriori association rules untuk packaging insight
- Export Excel dengan formatting profesional
- Dua visualisasi utama untuk presentasi

## How to Run

Pastikan file data tersedia di folder repository, lalu jalankan:

```bash
python rank47_retail_solution.py
```

Output yang akan dibuat:

- `retail_insight.xlsx`
- `rising_star_index.png`
- `rising_star_actual.png`

## Implementation Notes

Script ini memiliki fallback untuk environment yang belum memasang `mlxtend`, sehingga solusi tetap bisa dijalankan di berbagai mesin pengembangan.

## Acknowledgements

Terima kasih kepada **DQLab** atas penyelenggaraan hackathon dan materi tantangan yang sangat menarik. Proyek ini saya dokumentasikan sebagai bagian dari portofolio analisis data retail dan pembelajaran end-to-end dari proses cleansing sampai visualisasi.
