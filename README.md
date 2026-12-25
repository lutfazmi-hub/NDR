# Otomasi Akta PPAT

Satu berkas data → akta jadi. Satu-satunya tempat mengetik adalah
`00_data.json`; seluruh akta digenerate dari sana. Tahap yang sudah jalan:
**AJB**.

Ditulis untuk Windows + Microsoft Word, dijalankan dengan PowerShell 5.1.

> **Repositori ini tidak memuat data klien.** Seluruh berkas transaksi, master
> data asli, dan dokumen sumber dikunci oleh `.gitignore`. Yang ada di sini
> hanya kode, template ber-placeholder, dan data contoh yang sepenuhnya fiktif.

## Mulai cepat

```powershell
# 1. pasang data contoh (hasil clone belum punya master data)
Copy-Item "05_Contoh\01_Master-Data" "01_Master-Data" -Recurse
Copy-Item "05_Contoh\02_Berkas"      "02_Berkas"      -Recurse

cd 04_Script
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass   # kalau skrip ditolak

# 2. periksa data dulu — wajib
.\Test-DataAkta.ps1

# 3. kalau bersih, buat draft
.\New-Akta.ps1
.\New-Akta.ps1 -Pdf
```

Tanpa `-Berkas`, skrip memakai berkas yang **terakhir diubah** dan mencetak
pilihannya. Untuk menunjuk berkas lain:

```powershell
.\Test-DataAkta.ps1 -Berkas "..\02_Berkas\2026\2026-0001_SITI-AMINAH_ContohResidence-A01"
```

Data contoh sengaja dibuat lolos tanpa satu pun temuan — hasilnya
"0 fatal, 0 peringatan, 0 info". Kalau berbeda, pemasangannya yang bermasalah.

## Struktur

```
00_Template/     template master ber-placeholder {{...}}
01_Master-Data/  data yang jarang berubah (PPAT, saksi, bank, developer, referensi)
02_Berkas/       satu folder per transaksi
03_Buku/         buku daftar akta, laporan bulanan
04_Script/       kode
05_Contoh/       data contoh fiktif — lihat 05_Contoh/README.md
```

Satu berkas transaksi:

```
02_Berkas/2026/2026-0001_NAMA_Proyek/
├─ 00_data.json          <- SATU-SATUNYA tempat input
├─ 01_Sumber/            scan dokumen asli (jangan pernah diubah)
├─ 02_Draft/             hasil generate
├─ 03_Final/             minuta & salinan yang sudah ditandatangani
├─ 04_Pajak-Pendaftaran/ SSP PPh, SSB BPHTB, tanda terima BPN
└─ 05_Warkah/            berkas yang dilekatkan pada minuta
```

## Isi `04_Script/`

| Berkas | Fungsi |
|---|---|
| `Lib-Terbilang.ps1` | angka & tanggal → terbilang gaya akta |
| `Lib-Word.ps1` | pembungkus Word COM (lihat catatan di bawah) |
| `Lib-Berkas.ps1` | memilih berkas kerja kalau `-Berkas` tidak disebut |
| `New-Akta.ps1` | generator draft akta |
| `Test-DataAkta.ps1` | pemeriksa silang data (tidak butuh Word) |
| `Repair-FormatAkta.ps1` | menyeragamkan font/ukuran/indentasi badan akta |

Skrip pembangun template (`Build-Template*.ps1`) **sengaja tidak ada di
repositori**: cara kerjanya mengganti teks akta sumber satu per satu, sehingga
peta penggantiannya memuat identitas orang sungguhan. Skrip itu juga tidak
berguna di hasil clone karena akta sumbernya tidak ikut.

## Aturan paling penting

**Jangan pernah memperbaiki hasil di `02_Draft/`.** Perbaiki `00_data.json`,
lalu generate ulang. Kalau tidak, data antar akta mulai saling bertentangan —
dan itu persis masalah yang ingin dihilangkan otomasi ini.

## Dua template

| Template | Dipakai untuk |
|---|---|
| `AJB.doc` | penjual badan hukum diwakili **satu** orang yang bertindak dalam jabatannya |
| `AJB-PODOMORO.doc` | penjual diwakili **dua penghadap**: Direktur Utama hadir sendiri plus penerima kuasa yang mewakili Direktur lain |

Berkas memilih templatenya lewat `berkas.template` di `00_data.json`; kosong
berarti `AJB`. Keduanya memakai kertas, margin, dan kop yang berbeda karena
diturunkan dari akta sumber yang berbeda.

Kata **Desa** atau **Kelurahan** dipilih otomatis dari kolom `kabupaten` orang
yang bersangkutan — "Kota …" jadi Kelurahan, selain itu Desa. Bisa ditimpa
dengan field `wilayah_sebutan`.

## Draft yang datanya belum lengkap

Draft sering dibuat sebelum nomor/tanggal akta ditetapkan atau sebelum data
perseroan lengkap. Field yang kosong **tidak** dibiarkan jadi ruang kosong
diam-diam, melainkan diisi penanda `<<ISI: ...>>`, dan `New-Akta.ps1` mendaftar
semuanya di akhir. Berkas keluaran diberi nama `TANPA-NOMOR_...` selama nomor
akta belum ada.

## Yang diperiksa `Test-DataAkta.ps1`

1. NIK 16 digit, dan **tanggal lahir + jenis kelamin di dalam NIK** cocok
   dengan data (digit 7–12; tanggal +40 untuk perempuan)
2. Jenis hak dikenal, dan nama di sertipikat memuat nama penjual
3. Luas wajar, blok konsisten dengan uraian turutan
4. **Plafon kredit tidak melebihi harga jual**
5. Nilai tanggungan > plafon, dan rasionya sesuai kebiasaan bank itu
6. **Dasar pengenaan BPHTB dan PPh sama dengan harga di AJB** — kalau berbeda,
   selisih pajaknya dihitung dan dilaporkan sebagai FATAL
7. **Hak tanggungan lama yang masih melekat di sertipikat** (harus diroya dulu)
8. Urutan tanggal AJB → SKMHT → APHAT, jarak SKMHT→APHAT (Pasal 15 UUHT)
9. SKMHT lama yang sudah gugur dan digantikan SKMHT baru
10. Kelengkapan nomor akta, domisili, dan rujukan pengadilan negeri
11. Mesin terbilang masih menghasilkan ejaan yang benar

Exit code 1 bila ada temuan FATAL.

## Mesin terbilang

Kaidah ejaan diturunkan dari akta kantor dan diuji ulang tiap kali
`Test-DataAkta.ps1` dijalankan:

| Rangkai | Pisah |
|---|---|
| puluh, belas, ratus → `tujuhpuluh dua`, `sembilanratus` | juta, milyar → `duaratus juta` |
| ribu bila 1–9 → `seribu`, `duaribu` | ribu bila majemuk → `limaratus ribu` |

Rasio nilai tanggungan **berbeda tiap bank** — dari berkas nyata: 1,5 / 1,25 /
1,1. Angkanya disimpan per bank di `bank.json`; `referensi.json` hanya cadangan.

## Catatan teknis: jebakan Word

Muncul sebagai **skrip diam berjam-jam tanpa pesan error**, bukan error biasa.
`Lib-Word.ps1` sudah menanganinya — jangan diubah tanpa membaca ini.

**`SaveAs` / `SaveAs2` menggantung.** Menyimpan dokumen hasil `Open()` ke path
*baru* selalu menggantung. Yang berhasil hanya `Save()` ke berkas yang sedang
dibuka itu sendiri. Terukur pada dokumen yang sama: `SaveAs` menggantung tanpa
batas, `Save()` berhasil dalam 688 ms. `ExportAsFixedFormat` (opsi `-Pdf`) juga
pernah menggantung.

**Jangan taruh proyek di dalam folder OneDrive.** Di sana `Documents.Open`
sering ikut menggantung karena Protected View dan sinkronisasi.

Karena itu polanya selalu:

1. salin sumber ke `%TEMP%\ppat-kerja\<nama berkas tujuan>`
2. buka salinan itu, ubah isinya, lalu `Save()`
3. salin hasilnya ke folder tujuan (penyalinan berkas biasa, tanpa Word)

Konsekuensinya format tidak bisa diubah saat menyimpan, sehingga template dan
hasil generate sama-sama `.doc` mengikuti sumbernya.

Kalau skrip terasa diam lama, periksa proses `WINWORD` tanpa jendela yang
menumpuk — tutup lewat Task Manager, lalu jalankan ulang.

## Belum dikerjakan

- Template & generator **SKMHT** dan **APHAT** (model datanya sudah siap)
- OCR dokumen sumber (KTP, KK, sertipikat, SP3K) → pengisian otomatis
- Penomoran akta otomatis + buku daftar akta
- Hitung PPh & BPHTB beserta dokumen turunannya

## Privasi

Berkas di `01_Sumber/` memuat data pribadi (NIK, KK, buku nikah, data kredit).
Kalau nanti dipakai OCR atau AI berbasis cloud, data itu keluar dari komputer
ini. Pertimbangkan pemrosesan lokal.

Sebelum commit pertama, periksa `git status` dan pastikan tidak ada folder
klien yang ikut. **Sekali data pribadi masuk riwayat Git, menghapus berkasnya
tidak cukup** — salinannya tetap ada di commit sebelumnya. Jangan pernah
memakai `git add -f` pada folder yang terkunci di `.gitignore`.
