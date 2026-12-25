# Data contoh

Seluruh isi folder ini **fiktif**. Tidak ada satu pun nama, NIK, NPWP, alamat,
nomor akta, atau nomor sertipikat di sini yang merujuk orang atau badan hukum
yang sungguh ada.

Folder ini ada supaya otomasinya bisa dijalankan dan diuji tanpa menyentuh data
klien. Data yang sebenarnya tidak pernah masuk repositori — lihat `.gitignore`.

## Cara memakainya

Dari akar proyek:

```powershell
Copy-Item "05_Contoh\01_Master-Data" "01_Master-Data" -Recurse
Copy-Item "05_Contoh\02_Berkas"      "02_Berkas"      -Recurse
```

Lalu jalankan seperti biasa:

```powershell
cd 04_Script
.\Test-DataAkta.ps1 -Berkas "..\02_Berkas\2026\2026-0001_SITI-AMINAH_ContohResidence-A01"
.\New-Akta.ps1      -Berkas "..\02_Berkas\2026\2026-0001_SITI-AMINAH_ContohResidence-A01"
```

Berkas contoh sengaja dibuat **lolos tanpa satu pun temuan** — `Test-DataAkta.ps1`
akan melaporkan "0 fatal, 0 peringatan, 0 info" dan keluar dengan exit code 0.
Kalau hasilnya berbeda, berarti ada yang salah pada pemasangan, bukan pada datanya.

## Isi

| Berkas | Keterangan |
|---|---|
| `01_Master-Data/ppat.json` | Profil PPAT |
| `01_Master-Data/saksi.json` | Dua saksi tetap kantor |
| `01_Master-Data/referensi.json` | Pengadilan, kantor pertanahan, tarif pajak, rasio hak tanggungan |
| `01_Master-Data/developer.json` | **Dua pola penjual badan hukum** — lihat di bawah |
| `01_Master-Data/bank.json` | Satu kreditor beserta pejabatnya |
| `02_Berkas/2026/2026-0001_.../00_data.json` | Satu transaksi lengkap |

## Dua pola penjual badan hukum

`developer.json` memuat keduanya supaya kedua template terdokumentasi:

- **`CONTOHDEV`** — penjual diwakili **satu** orang yang bertindak dalam
  jabatannya. Dipakai template `AJB`. Ini pola yang umum.
- **`CONTOHDEV2`** — penjual diwakili **dua penghadap**: seorang Direktur Utama
  yang hadir sendiri, ditambah penerima kuasa yang mewakili Direktur lain.
  Dipakai template `AJB-PODOMORO`, yang membaca array `penghadap`.

Untuk mencoba pola kedua, pada `00_data.json` ubah `berkas.template` menjadi
`"AJB-PODOMORO"`, `penjual.ref_developer` menjadi `"CONTOHDEV2"`, dan
`objek.tertulis_atas_nama` menjadi nama perseroan CONTOHDEV2.

## Catatan tentang NIK contoh

NIK di sini bukan angka asal. `Test-DataAkta.ps1` memeriksa silang **tanggal
lahir dan jenis kelamin yang tertanam di dalam NIK** (digit 7–12 = DDMMYY,
dengan tanggal ditambah 40 untuk perempuan), jadi NIK contoh dibuat konsisten
dengan tanggal lahir dan sebutan masing-masing orang. Kalau Anda mengubah
tanggal lahir seseorang, NIK-nya ikut harus diubah atau pemeriksaan akan gagal —
dan itu memang gunanya.
