# Perpustakaan Pribadi

Buku, artikel, ceramah, dan khotbah dari file Word (.docx) yang tampil seperti website, nyaman dibaca di HP, bisa dipasang sebagai ikon di layar HP, dan tetap bisa dibaca tanpa internet.

## Menambah buku

1. Buka folder **`buku/`** di GitHub, lalu **Add file → Upload files**.
2. Seret folder buku dari komputer (misalnya `Tafsir Juz Amma`). Satu folder = satu buku, satu file Word = satu bagian.
3. Klik **Commit changes**. Sekitar 1–2 menit kemudian buku muncul di aplikasi.

Alamat upload langsung ke sebuah folder buku:
`https://github.com/syahrulq78/perpustakaan-pribadi/upload/main/buku/NAMA-BUKU`

### Aturan susunan

| Yang di-upload | Hasilnya |
|---|---|
| `buku/Nama Buku/Pertemuan 1.docx`, `Pertemuan 2.docx`, … | Satu buku, bagian diurutkan menurut angka di nama file |
| `buku/Nama Buku/1 Tema Pertama/…docx`, `buku/Nama Buku/2 Tema Kedua/…docx` | Daftar isi dikelompokkan per tema; angka di depan nama folder hanya untuk urutan |
| Satu file Word berisi satu buku utuh (bab memakai gaya **Heading 1**) | Otomatis dipecah per bab; paragraf "Bagian I: …" menjadi kelompok; sampul (gambar pertama) tampil di rak |
| File yang isinya sama persis | Otomatis dilewati, hanya satu yang tampil |

### Pengaturan tambahan (opsional): `info.json`

Taruh file `info.json` di folder buku bila ingin mengubah judul, warna, atau judul tiap bagian:

```json
{
  "judul": "Materi Ta'rif II",
  "subjudul": "Bahan halaqah",
  "warna": "#0F6E56",
  "label": "Pertemuan",
  "judulBagian": {
    "Pertemuan 1.docx": "Kebutuhan Manusia terhadap Kitab-kitab Allah",
    "As-Sunnah/PERTEMUAN 2.docx": "Kedudukan As-Sunnah"
  },
  "lewati": ["transkrip rekaman.docx"]
}
```

Tanpa `info.json`, judul buku diambil dari nama folder dan judul bagian dari nama file.

## Menambah artikel, ceramah, dan khotbah

Taruh di folder **`artikel/`**. Satu folder = satu kumpulan, satu file Word = satu artikel.

| Yang di-upload | Hasilnya |
|---|---|
| `artikel/Khotbah Jumat/Bahaya Lisan.docx`, `Menjaga Amanah.docx`, … | Kumpulan "Khotbah Jumat", judul tiap khotbah dari nama file |
| `artikel/Ceramah Tarawih/Ramadan 1446 H/Malam 1 ….docx` | Kumpulan "Ceramah Tarawih", dikelompokkan per tahun |

Alamat upload langsung:
- Khotbah Jumat: `https://github.com/syahrulq78/perpustakaan-pribadi/upload/main/artikel/Khotbah%20Jumat`
- Ceramah Tarawih: `https://github.com/syahrulq78/perpustakaan-pribadi/upload/main/artikel/Ceramah%20Tarawih`

Jenis baru (kultum, kajian, dll.) cukup dibuat folder baru di `artikel/`, tanpa mengubah kode. Label "Khotbah"/"Ceramah"/"Artikel" dipilih otomatis dari nama folder, bisa diganti lewat `"label"` di `info.json`.

## Cara kerja

Setiap ada perubahan di `main`, GitHub Actions (`.github/workflows/terbitkan.yml`) menjalankan `npm run build`, menyusun halaman ke `dist/`, lalu menerbitkannya ke GitHub Pages. Halaman hasil tidak disimpan di repo.

Menjalankan sendiri di komputer: `npm install` lalu `npm run build`, hasilnya di folder `dist/`.
