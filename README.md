# Pengurusan Murid SMK Baling (PWA)

Aplikasi web setempat untuk iPhone. Tiada login, Google Sheets atau backend.
Data disimpan dalam IndexedDB pada browser/peranti yang memasang aplikasi.

## Fungsi
- Import fail XLSX/XLS/CSV; aplikasi mengesan baris tajuk yang mengandungi `ID MURID` dan `NAMA`.
- Upsert berdasarkan `ID MURID`: rekod baharu ditambah, rekod sedia ada dikemas kini.
- Rekod yang tiada dalam fail import baharu tidak dipadam secara automatik.
- Carian nama/ID, penapis tingkatan, profil, statistik, backup JSON, restore dan eksport CSV.

## Penting untuk iPhone
Service Worker dan pemasangan PWA memerlukan laman HTTPS. Fail ini ialah pakej sumber untuk dihoskan pada static hosting HTTPS. Buka URL hosting dalam Safari, pilih Share > Add to Home Screen. Buka aplikasi sekali semasa online supaya komponen XLSX dan app shell dicache. Selepas itu aplikasi boleh dibuka offline.

Pembangunan/hosting awal memerlukan internet. Penggunaan seterusnya boleh offline. Jangan padam data Safari atau website data untuk origin ini kerana ia boleh memadam database IndexedDB.

## Keselamatan
Fail sumber tidak mengandungi data murid. Import fail Excel asal secara manual pada iPhone. Tiada data dihantar ke server oleh kod aplikasi. Walau bagaimanapun, hosting menyajikan fail aplikasi sahaja; data murid kekal dalam storan browser. Gunakan kod laluan iPhone, jangan kongsi peranti, dan simpan backup JSON di lokasi yang dilindungi. Backup mengandungi data peribadi murid.

## Import Excel
Aplikasi membaca helaian pertama dan mencari baris tajuk dalam 30 baris pertama yang mempunyai kedua-dua `ID MURID` dan `NAMA`. Ia mengimport semua lajur dengan nilai. Import menyimpan semua medan asal sebagai teks. Semak data selepas import. Format `.xlsx` disyorkan.

## Had semasa
- Ini versi asas (prototype), belum diuji pada semua versi iOS.
- Data berada pada satu browser/peranti sahaja dan tidak disegerakkan.
- Fail Excel sumber tidak dimasukkan ke dalam pakej; import sendiri pada peranti.
- Untuk keselamatan, tiada pengesahan akaun kerana aplikasi direka untuk seorang pengguna pada satu peranti.
