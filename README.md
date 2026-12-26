# Dashboard Shopee

## Fitur 1: Analisa iklan Shopee

Membandingkan klaim laporan iklan dengan pesanan siap dikirim: selisih pcs, omzet, ROAS, CPR,
ROAS BEP, status untung rugi, rincian item grup/iklan otomatis, dan laporan untuk AI agent.

File yang diunggah:
1. Data Keseluruhan Iklan Shopee (.csv), wajib
2. parentskudetail (.xlsx), wajib
3. Rincian Data Iklan Produk Otomatis (.csv)
4. Semua Data Grup Iklan Shopee (.csv)

File diproses di browser. HPP, potongan, tema, dan kaitan produk disimpan di localStorage browser.

## Menjalankan di komputer (Node.js 20 atau lebih baru)

    npm install
    npm start

## Upload ke GitHub

    git init
    git add .
    git commit -m "Fitur 1: analisa iklan Shopee"
    git branch -M main
    git remote add origin https://github.com/USERNAME/NAMA-REPO.git
    git push -u origin main

## Deploy ke Vercel

Vercel > Add New > Project > pilih repo > Deploy. Pengaturan build sudah ada di `vercel.json`.

## Struktur

    src/features/analisa-iklan-shopee/App.tsx   kode fitur 1
    src/ui/                                     komponen coss ui (MIT, lihat src/ui/LICENSE)
    scripts/build.mjs                           proses build ke folder dist/

## Catatan

- Jangan commit file laporan toko. `.gitignore` sudah mengecualikan .csv dan .xlsx.
- Paket `xlsx` 0.18.5 di npm punya peringatan keamanan. Unggah hanya file dari Shopee Anda sendiri.
