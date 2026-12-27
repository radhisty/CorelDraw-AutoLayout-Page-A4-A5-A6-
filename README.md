# AutoLayoutKertas

Macro CorelDRAW (VBA) untuk menyusun otomatis desain ukuran **A4, A5, dan A6** di lembar **A3+ (325 × 485 mm)**, lengkap dengan bleed dan garis potong.

## Fitur

- Auto layout A4, A5, dan A6 dengan posisi di tengah kertas
- Desain diputar otomatis bila arahnya tidak sesuai susunan
- Jarak antar desain bisa diatur (0–30 mm)
- Bleed dari pantulan tepi desain (0–5 mm) memakai PowerClip
- Garis potong otomatis (0,5 pt, K100)
- Tombol terpisah untuk menambah bleed saja atau garis potong saja

## Hasil Susunan

Dengan pengaturan bawaan (jarak 10 mm):

| Ukuran | Dimensi (mm) | Susunan (kolom × baris) | Jumlah |
|--------|--------------|-------------------------|--------|
| A4 | 210 × 297 | 1 × 2 | 2 pcs |
| A5 | 148 × 210 | 2 × 2 | 4 pcs |
| A6 | 105 × 148 | 2 × 4 | 8 pcs |

A6 dengan jarak 0 mm menghasilkan 9 pcs (3 × 3), tanpa bleed.

## Isi Repository

| File | Keterangan |
|------|------------|
| `modLayoutKertas.txt` | Kode module (logika layout, bleed, garis potong) |
| `frmLayoutKertas.txt` | Kode UserForm (popup) |

## Instalasi

1. Buka CorelDRAW, tekan **Alt + F11**, lalu pilih project **GlobalMacros**.
2. **Insert → Module**, lalu tempel isi `modLayoutKertas.txt`.
3. **Insert → UserForm**, lalu di Properties (F4) ubah **(Name)** menjadi `frmLayoutKertas`.
4. Klik kanan form → **View Code**, hapus isinya, lalu tempel isi `frmLayoutKertas.txt`.
5. Simpan.

Form dibiarkan kosong. Tombol dan pilihan dibuat otomatis saat macro dijalankan.

## Cara Pakai

1. Pilih desain di halaman.
2. Jalankan macro **AutoLayoutKertas**.
3. Pilih ukuran, atur jarak dan bleed (bawaan 4 mm).
4. Klik **PROSES LAYOUT**.


## Cara Pakai Untuk Ukuran Lain (Menambahkan Bleed & Garis Potong Saja)

1. Layout manual sesuai ukuran yang diinginkan untuk ukuran page 325 mm x 485 mm
2. Jalankan macro **AutoLayoutKertas**.
3. Atur jarak menjadi 0 dan bleed (bawaan 4 mm).
4. Unceklist Paskan ukuran & Buat Garis Potong (Hanya berlaku untuk ukuran A4, A5, A6)
5. Klik **Tambahkan Bleed**, Kemudian ulangi dari awal tapi yang kedua klik **Garis Potong Saja**
6. Klik **PROSES LAYOUT**.

| Opsi | Fungsi |
|------|--------|
| Paskan ukuran desain | Mengubah desain ke ukuran kertas yang dipilih |
| Buat garis potong | Menambahkan garis potong di sekeliling susunan |
| Tambah Bleed Saja | Memberi bleed pada desain terpilih tanpa layout |
| Garis Potong Saja | Membuat garis potong untuk layout yang sudah ada |

## Catatan

- Halaman aktif otomatis diubah menjadi 325 × 485 mm.
- Untuk **Tambah Bleed Saja** dan **Garis Potong Saja**, setiap desain harus sudah di-UnGroup.
- Bleed dibatasi setengah dari jarak antar desain pada auto layout.
- Bleed memperbesar ukuran file karena desain diduplikat.
- Coba dulu di file salinan sebelum dipakai untuk produksi.
