# SheetMatch — Pencocok Data Excel Lokal

Aplikasi web statis untuk membandingkan dua file spreadsheet (`.xlsx`, `.xls`, `.csv`, `.ods`) langsung di browser tanpa mengunggah data ke server.

**Live Demo:** https://kaizercodex.github.io/SheetMatch/

## Struktur Folder

```text
SheetMatch/
├── index.html          # Halaman utama aplikasi
├── README.md           # Dokumentasi proyek
└── src/
    ├── css/
    │   └── styles.css  # Gaya tambahan di luar Tailwind CSS
    └── js/
        ├── matcher.js  # Logika inti pencocokan, normalisasi, deteksi header, & lebar kolom
        └── app.js      # Pengelolaan state, UI, preview, tabel, & ekspor
```

## Cara Menjalankan

- **Online (GitHub Pages)**: buka [https://kaizercodex.github.io/SheetMatch/](https://kaizercodex.github.io/SheetMatch/).
- **Langsung di browser (`file://`)**: buka `index.html` dua kali klik di browser modern.
- **Via server lokal** (opsional): jalankan `python3 -m http.server 8080` di folder ini lalu buka `http://localhost:8080`.

> Catatan: Aplikasi memuat Tailwind CSS dan SheetJS (`xlsx`) dari CDN, sehingga membutuhkan koneksi internet saat membuka halaman (data file tetap diproses 100% secara lokal di browser).

## Fitur Utama

- Unggah dua file via klik atau drag-and-drop (`.xlsx`, `.xls`, `.csv`, `.ods`), serta tombol **Tukar 1 ↔ 2**.
- Deteksi otomatis baris header universal, preview 5 baris awal, pilihan sheet, dan dukungan **kunci gabungan hingga 2 kolom**.
- Mode pencocokan **Persis** atau **Mengandung kata (Parsial)** dengan opsi normalisasi: abaikan huruf besar/kecil, spasi berlebih, tanda baca/simbol, dan nol di depan angka.
- Penggabungan kolom File 2 berdampingan pada tab *Persamaan* (*VLOOKUP-style*) dan **deteksi duplikat kunci**.
- Pembanding kolom nilai opsional (mendeteksi nilai `Sama` / `Berbeda` dan menghitung selisih numerik).
- Ringkasan KPI, tab hasil (*Persamaan*, *Hanya File 1*, *Hanya File 2*), pencarian tabel, filter cepat nilai berbeda, dan paginasi.
- Ekspor hasil ke Excel (`.xlsx`) lengkap dengan sheet `Ringkasan` dan lebar kolom otomatis, serta ekspor CSV (`.csv`).
