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
        └── app.js      # Logika pembacaan file, pencocokan, tabel, dan ekspor
```

## Cara Menjalankan

- **Online (GitHub Pages)**: buka [https://kaizercodex.github.io/SheetMatch/](https://kaizercodex.github.io/SheetMatch/).
- **Langsung di browser (`file://`)**: buka `index.html` dua kali klik di browser modern.
- **Via server lokal** (opsional): jalankan `python3 -m http.server 8080` di folder ini lalu buka `http://localhost:8080`.

> Catatan: Aplikasi memuat Tailwind CSS dan SheetJS (`xlsx`) dari CDN, sehingga membutuhkan koneksi internet saat membuka halaman (data file tetap diproses 100% secara lokal di browser).

## Fitur Utama

- Unggah dua file via klik atau drag-and-drop (`.xlsx`, `.xls`, `.csv`, `.ods`).
- Deteksi otomatis baris header serta pilihan sheet dan kolom kunci per file.
- Mode pencocokan **Persis** atau **Mengandung kata (Parsial)** dengan opsi abaikan huruf besar/kecil dan spasi berlebih.
- Ringkasan KPI, tab hasil (*Persamaan*, *Hanya File 1*, *Hanya File 2*), pencarian tabel, dan paginasi.
- Ekspor hasil ke format Excel (`.xlsx`) dan CSV (`.csv`).
