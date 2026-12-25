<#
    Test-DataAkta.ps1
    Pemeriksaan silang data sebelum akta dicetak. Tidak memerlukan Word.

    CONTOH PAKAI
      .\Test-DataAkta.ps1
      .\Test-DataAkta.ps1 -Berkas "..\02_Berkas\2026\2026-0001_NAMA_Proyek"

    Keluaran: daftar temuan dengan tingkat FATAL / PERINGATAN / INFO.
    Exit code 1 bila ada temuan FATAL.
#>

[CmdletBinding()]
param([string]$Berkas)

$ErrorActionPreference = "Stop"
. (Join-Path $PSScriptRoot "Lib-Terbilang.ps1")

$root = Split-Path $PSScriptRoot -Parent
. (Join-Path $PSScriptRoot "Lib-Berkas.ps1")
if (-not $Berkas) { $Berkas = Get-BerkasTerakhir -Root $root }
$Berkas = (Resolve-Path $Berkas).Path

function Read-Json([string]$Path) { Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json }

$data   = Read-Json (Join-Path $Berkas "00_data.json")
$saksiM = Read-Json (Join-Path $root "01_Master-Data\saksi.json")
$devM   = Read-Json (Join-Path $root "01_Master-Data\developer.json")
$refM   = Read-Json (Join-Path $root "01_Master-Data\referensi.json")
$bankM  = Read-Json (Join-Path $root "01_Master-Data\bank.json")

$temuan = New-Object System.Collections.Generic.List[object]
function Add-Temuan($tingkat, $bidang, $pesan) {
    $temuan.Add([pscustomobject]@{ Tingkat = $tingkat; Bidang = $bidang; Pesan = $pesan })
}

# --- 1. NIK: panjang, angka, dan kecocokan tanggal lahir + jenis kelamin ----
function Test-Nik {
    param([string]$Nik, [string]$TglLahir, [string]$Sebutan, [string]$Bidang)

    if ($Nik -notmatch '^\d{16}$') {
        Add-Temuan 'FATAL' $Bidang "NIK '$Nik' tidak 16 digit angka."
        return
    }
    if (-not $TglLahir) { return }

    $d  = [datetime]::ParseExact($TglLahir, 'yyyy-MM-dd', [cultureinfo]::InvariantCulture)
    $dd = [int]$Nik.Substring(6,2)
    $mm = [int]$Nik.Substring(8,2)
    $yy = [int]$Nik.Substring(10,2)

    $perempuan = $dd -gt 40
    $tglNik    = if ($perempuan) { $dd - 40 } else { $dd }

    if ($tglNik -ne $d.Day -or $mm -ne $d.Month -or $yy -ne ($d.Year % 100)) {
        Add-Temuan 'FATAL' $Bidang ("Tanggal lahir di NIK ({0:00}-{1:00}-{2:00}) tidak cocok dengan data ({3:dd-MM-yy})." -f $tglNik, $mm, $yy, $d)
    }

    if ($Sebutan) {
        $sebutanPerempuan = $Sebutan -match '^(Nyonya|Nona)$'
        if ($perempuan -ne $sebutanPerempuan) {
            $kelaminNik = if ($perempuan) { 'perempuan' } else { 'laki-laki' }
            Add-Temuan 'FATAL' $Bidang "NIK menunjukkan $kelaminNik, tetapi sebutan '$Sebutan'."
        }
    }
}

Test-Nik -Nik $data.pembeli.nik -TglLahir $data.pembeli.tgl_lahir -Sebutan $data.pembeli.sebutan -Bidang 'pembeli'
if ($data.pembeli.pasangan.ada) {
    Test-Nik -Nik $data.pembeli.pasangan.nik -TglLahir $data.pembeli.pasangan.tgl_lahir -Sebutan $data.pembeli.pasangan.sebutan -Bidang 'pasangan pembeli'
}
$wakil = $devM.($data.penjual.ref_developer).wakil
if ($wakil) { Test-Nik -Nik $wakil.nik -TglLahir $wakil.tgl_lahir -Sebutan $wakil.sebutan -Bidang 'wakil penjual' }

foreach ($kode in $data.saksi) {
    $s = $saksiM.$kode
    if (-not $s) { Add-Temuan 'FATAL' 'saksi' "Kode saksi '$kode' tidak ada di saksi.json."; continue }
    Test-Nik -Nik $s.nik -TglLahir $s.tgl_lahir -Sebutan $s.sebutan -Bidang "saksi $kode"
    if ($s._peringatan) { Add-Temuan 'PERINGATAN' "saksi $kode" $s._peringatan }
}

# --- 2. objek: jenis hak, nama tertulis, luas -------------------------------
if ($refM.jenis_hak -notcontains $data.objek.jenis_hak) {
    Add-Temuan 'FATAL' 'objek' "Jenis hak '$($data.objek.jenis_hak)' bukan jenis hak yang dikenal."
}
# Sebagian sertipikat menulis "PT. X", sebagian "PERSEROAN TERBATAS X".
# Dicocokkan ke nama_pt_sertipikat kalau ada, kalau tidak ke nama_pt.
$devData = $devM.($data.penjual.ref_developer)
$namaCocok = if ($devData.nama_pt_sertipikat) { $devData.nama_pt_sertipikat } else { $devData.nama_pt }
# kalau nilainya masih penanda <<ISI: ...>>, tidak ada yang bisa dibandingkan
if ($namaCocok -like '*<<ISI:*') { $namaCocok = $null }
if ($namaCocok -and $data.penjual.tipe -eq 'badan_hukum' -and $data.objek.tertulis_atas_nama -notlike "*$namaCocok*") {
    Add-Temuan 'FATAL' 'objek' "Sertipikat tertulis atas nama '$($data.objek.tertulis_atas_nama)' - tidak cocok dengan nama penjual '$namaCocok'."
}
if ([int]$data.objek.luas_m2 -le 0) { Add-Temuan 'FATAL' 'objek' "Luas tanah tidak wajar: $($data.objek.luas_m2) m2." }

$blok = $data.objek.letak.blok
if ($data.objek.turutan -and $data.objek.turutan -notlike "*$blok*") {
    Add-Temuan 'PERINGATAN' 'objek' "Blok '$blok' tidak disebut dalam uraian turutan - periksa kecocokannya."
}

# --- 3. harga vs plafon kredit ---------------------------------------------
$harga  = [long]$data.transaksi.harga
$plafon = if ($data.kredit.plafon) { [long]$data.kredit.plafon } else { 0 }

if ($harga -le 0) { Add-Temuan 'FATAL' 'transaksi' "Harga jual belum diisi." }
# perbandingan plafon hanya berarti kalau harganya sudah ada
if ($harga -gt 0 -and $plafon -gt 0 -and $plafon -gt $harga) {
    Add-Temuan 'FATAL' 'transaksi' ("Plafon kredit {0} LEBIH BESAR dari harga jual {1} di AJB. Secara ekonomi tidak mungkin dan berisiko pajak." -f (Format-Rupiah $plafon), (Format-Rupiah $harga))
}

# --- 4. nilai tanggungan vs plafon -----------------------------------------
if ($plafon -gt 0 -and $data.kredit.nilai_tanggungan) {
    $nt    = [long]$data.kredit.nilai_tanggungan
    $rasio = [math]::Round($nt / $plafon, 3)

    # Rasio berbeda tiap bank (BTN 1,5 / CIMB 1,25). Pakai rasio bank yang
    # bersangkutan; angka di referensi.json hanya cadangan.
    $bank  = $bankM.($data.kredit.ref_bank)
    $baku  = if ($bank -and $bank.rasio_nilai_tanggungan) { $bank.rasio_nilai_tanggungan }
             else { $refM.hak_tanggungan.rasio_nilai_tanggungan_default }
    $asal  = if ($bank -and $bank.rasio_nilai_tanggungan) { "kebiasaan $($data.kredit.ref_bank)" } else { "angka cadangan" }

    if ($nt -le $plafon) {
        Add-Temuan 'FATAL' 'kredit' ("Nilai tanggungan {0} tidak boleh lebih kecil atau sama dengan plafon {1}." -f (Format-Rupiah $nt), (Format-Rupiah $plafon))
    } elseif ([math]::Abs($rasio - $baku) -gt 0.001) {
        Add-Temuan 'INFO' 'kredit' "Rasio nilai tanggungan terhadap plafon = $rasio ($asal $baku). Pastikan sesuai SP3K atau Perjanjian Kredit."
    }
}

# --- 4b. dasar pengenaan BPHTB vs PPh vs harga AJB --------------------------
# Keduanya harus memakai angka yang sama, yaitu harga di AJB. Kalau tidak,
# salah satu kurang bayar dan dapat ditagih.
if ($data.pajak) {
    $tarifBphtb = $refM.pajak.bphtb_persen / 100
    $npop = if ($data.pajak.bphtb.npop) { [long]$data.pajak.bphtb.npop } else { 0 }

    if ($npop -gt 0 -and $npop -ne $harga) {
        $kurang = [math]::Round(($harga - $npop) * $tarifBphtb)
        Add-Temuan 'FATAL' 'pajak' ("Dasar BPHTB {0} tidak sama dengan harga di AJB {1}. Selisih BPHTB {2}." -f (Format-Rupiah $npop), (Format-Rupiah $harga), (Format-Rupiah $kurang))
    }

    $pphSeharusnya = [math]::Round($harga * ($refM.pajak.pph_final_persen / 100))
    $pphDibayar    = if ($data.pajak.pph.total_dibayar) { [long]$data.pajak.pph.total_dibayar } else { 0 }
    if ($pphDibayar -gt 0 -and $pphDibayar -ne $pphSeharusnya) {
        Add-Temuan 'FATAL' 'pajak' ("PPh dibayar {0}, seharusnya {1} ({2}% x harga AJB)." -f (Format-Rupiah $pphDibayar), (Format-Rupiah $pphSeharusnya), $refM.pajak.pph_final_persen)
    }

    if ($data.pajak._peringatan_selisih) { Add-Temuan 'PERINGATAN' 'pajak' $data.pajak._peringatan_selisih }
}

# --- 4c. hak tanggungan lama yang masih melekat di sertipikat ---------------
if ($data.objek.hak_tanggungan_melekat.ada) {
    $ht = $data.objek.hak_tanggungan_melekat
    Add-Temuan 'PERINGATAN' 'objek' ("Sertipikat masih dibebani Hak Tanggungan Nomor {0} peringkat {1} (APHT {2} tanggal {3}). Harus diroya dulu, kalau tidak hak tanggungan pembeli tidak bisa peringkat I." -f $ht.nomor, $ht.peringkat, $ht.dasar_apht_nomor, $ht.dasar_apht_tanggal)
}

# --- 5. urutan tanggal akta -------------------------------------------------
function Get-Tgl($s) { if ($s) { [datetime]::ParseExact($s, 'yyyy-MM-dd', [cultureinfo]::InvariantCulture) } else { $null } }
$tAJB   = Get-Tgl $data.akta.AJB.tanggal
$tSKMHT = Get-Tgl $data.akta.SKMHT.tanggal
$tAPHAT = Get-Tgl $data.akta.APHAT.tanggal
$tPK    = Get-Tgl $data.kredit.perjanjian_kredit.tanggal

# SKMHT lama yang sudah digantikan: diperiksa terpisah, tidak dipakai APHAT
$tSKMHTlama = Get-Tgl $data.akta.SKMHT_lama.tanggal
if ($tSKMHTlama -and $tAJB -and $tSKMHTlama -lt $tAJB) {
    Add-Temuan 'INFO' 'tanggal' ("SKMHT lama {0} ({1:dd-MM-yyyy}) mendahului AJB dan sudah gugur; digantikan SKMHT {2}. Pastikan tidak ikut terdaftar." -f $data.akta.SKMHT_lama.nomor, $tSKMHTlama, $data.akta.SKMHT.nomor)
}

if ($tAJB -and $tSKMHT -and $tSKMHT -lt $tAJB) {
    Add-Temuan 'FATAL' 'tanggal' ("SKMHT ({0:dd-MM-yyyy}) dibuat SEBELUM AJB ({1:dd-MM-yyyy}). Pemberi hak tanggungan belum menjadi pemilik saat SKMHT dibuat." -f $tSKMHT, $tAJB)
}
if ($tSKMHT -and $tAPHAT -and $tAPHAT -lt $tSKMHT) {
    Add-Temuan 'FATAL' 'tanggal' "APHAT dibuat sebelum SKMHT."
}
if ($tSKMHT -and $tAPHAT) {
    $hari = ($tAPHAT - $tSKMHT).Days
    if ($hari -gt 31) {
        Add-Temuan 'PERINGATAN' 'tanggal' "Jarak SKMHT ke APHAT $hari hari. Untuk kredit non-KPR, SKMHT gugur setelah 1 bulan (Pasal 15 UUHT). Pastikan ini kredit yang dikecualikan."
    }
}
if ($tPK -and $tSKMHT -and $tSKMHT -lt $tPK) {
    Add-Temuan 'PERINGATAN' 'tanggal' "SKMHT mendahului Perjanjian Kredit yang dijamin."
}
if ($tAJB -and $tAJB -gt (Get-Date)) {
    Add-Temuan 'PERINGATAN' 'tanggal' ("Tanggal AJB ({0:dd-MM-yyyy}) di masa depan." -f $tAJB)
}

# --- 6. rujukan silang nomor akta ------------------------------------------
if (-not $data.akta.AJB.nomor)   { Add-Temuan 'FATAL' 'akta' "Nomor AJB belum diisi." }
if (-not $data.domisili)         { Add-Temuan 'FATAL' 'akta' "Domisili belum diisi." }
if (-not $refM.pengadilan_negeri.($data.domisili)) {
    Add-Temuan 'FATAL' 'akta' "Pengadilan negeri untuk domisili '$($data.domisili)' belum terdaftar di referensi.json."
}

# --- 7. catatan peringatan yang sengaja ditulis di data ---------------------
foreach ($blokData in @(
        @{ n = 'transaksi'; v = $data.transaksi._peringatan },
        @{ n = 'pasangan';  v = $data.pembeli.pasangan._sumber })) {
    if ($blokData.v) { Add-Temuan 'INFO' $blokData.n $blokData.v }
}

# daftar kekurangan yang sengaja dicatat di berkas
foreach ($k in $data._yang_belum_ada) { Add-Temuan 'PERINGATAN' 'belum ada' $k }

# --- 8. uji ulang mesin terbilang ------------------------------------------
$ujiTerbilang = @{
    72          = 'tujuhpuluh dua'
    2025        = 'duaribu duapuluh lima'
    200000000   = 'duaratus juta'
    391500000   = 'tigaratus sembilanpuluh satu juta limaratus ribu'
}
foreach ($k in $ujiTerbilang.Keys) {
    $hasil = ConvertTo-Terbilang -Angka ([long]$k)
    if ($hasil -ne $ujiTerbilang[$k]) {
        Add-Temuan 'FATAL' 'mesin terbilang' "Terbilang $k menghasilkan '$hasil', seharusnya '$($ujiTerbilang[$k])'."
    }
}

# ------------------------------------------------------------------ laporan
Write-Host ""
Write-Host "PEMERIKSAAN BERKAS : $($data.berkas.nama)"
Write-Host "Folder             : $Berkas"
Write-Host ("-" * 78)

if ($temuan.Count -eq 0) {
    Write-Host "Tidak ada temuan. Data siap dicetak."
} else {
    foreach ($t in ($temuan | Sort-Object @{E={ switch ($_.Tingkat) { 'FATAL' {0} 'PERINGATAN' {1} default {2} } }})) {
        $warna = switch ($t.Tingkat) { 'FATAL' { 'Red' } 'PERINGATAN' { 'Yellow' } default { 'Gray' } }
        Write-Host ("[{0,-10}] {1,-16} {2}" -f $t.Tingkat, $t.Bidang, $t.Pesan) -ForegroundColor $warna
    }
}

# @() wajib: kalau hanya satu temuan, Where-Object mengembalikan skalar dan
# .Count-nya kosong, sehingga ringkasan tercetak tanpa angka.
$fatal      = @($temuan | Where-Object Tingkat -eq 'FATAL').Count
$peringatan = @($temuan | Where-Object Tingkat -eq 'PERINGATAN').Count
$info       = @($temuan | Where-Object Tingkat -eq 'INFO').Count
Write-Host ("-" * 78)
Write-Host "Ringkasan: $fatal fatal, $peringatan peringatan, $info info."

if ($fatal -gt 0) {
    Write-Host "AKTA JANGAN DICETAK sebelum temuan FATAL diperbaiki." -ForegroundColor Red
    exit 1
}
exit 0
