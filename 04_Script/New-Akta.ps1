<#
    New-Akta.ps1
    Membuat draft akta dari 00_data.json + master data + template.

    CONTOH PAKAI
      .\New-Akta.ps1
      .\New-Akta.ps1 -Berkas "..\02_Berkas\2026\2026-0001_NAMA_Proyek" -Jenis AJB
      .\New-Akta.ps1 -Pdf

    Hasil masuk ke <folder berkas>\02_Draft\
    Jangan pernah mengedit hasil di 02_Draft - perbaiki 00_data.json lalu jalankan ulang.
#>

[CmdletBinding()]
param(
    [string]$Berkas,
    [ValidateSet('AJB', 'AJB-PODOMORO')][string]$Jenis,
    [switch]$Pdf
)

$ErrorActionPreference = "Stop"
. (Join-Path $PSScriptRoot "Lib-Terbilang.ps1")
. (Join-Path $PSScriptRoot "Lib-Word.ps1")

$root = Split-Path $PSScriptRoot -Parent
. (Join-Path $PSScriptRoot "Lib-Berkas.ps1")
if (-not $Berkas) { $Berkas = Get-BerkasTerakhir -Root $root }
$Berkas = (Resolve-Path $Berkas).Path

function Read-Json([string]$Path) {
    if (-not (Test-Path $Path)) { throw "Tidak ditemukan: $Path" }
    return (Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json)
}

<#
    Draft biasanya dibuat sebelum nomor dan tanggal akta ditetapkan, dan
    kadang sebelum data perseroan lengkap. Daripada skrip berhenti, bagian
    yang belum ada diisi penanda <<ISI: ...>> yang mustahil terbaca sebagai
    nilai sungguhan, lalu didaftar ulang di akhir.
#>
function Get-Penanda([string]$Apa) { "<<ISI: $Apa>>" }

<#
    Wilayah di kabupaten disebut "Desa", di kota disebut "Kelurahan".
    Diturunkan dari kolom kabupaten orangnya, bisa ditimpa lewat field
    'wilayah_sebutan' di data kalau ada kekecualian.
#>
function Get-SebutanWilayah($Orang) {
    if ($Orang.wilayah_sebutan) { return $Orang.wilayah_sebutan }
    if ([string]$Orang.kabupaten -match '^\s*Kota\b') { return 'Kelurahan' }
    return 'Desa'
}

function ConvertTo-TanggalAktaAman {
    param([string]$Tanggal, [Parameter(Mandatory)][string]$Apa)
    if ($Tanggal) { return ConvertTo-TanggalAkta $Tanggal }
    $p = Get-Penanda $Apa
    return [pscustomobject]@{
        angka = $p; terbilang = $p; penuh = $p; hari = $p
        tgl = $p; tgl_kata = $p; bulan = $p; tahun = $p; tahun_kata = $p
    }
}

$master = @{
    ppat      = Read-Json (Join-Path $root "01_Master-Data\ppat.json")
    saksi     = Read-Json (Join-Path $root "01_Master-Data\saksi.json")
    developer = Read-Json (Join-Path $root "01_Master-Data\developer.json")
    bank      = Read-Json (Join-Path $root "01_Master-Data\bank.json")
    referensi = Read-Json (Join-Path $root "01_Master-Data\referensi.json")
}
$data = Read-Json (Join-Path $Berkas "00_data.json")

# Template bisa ditentukan per berkas lewat berkas.template, misalnya
# "AJB-PODOMORO" yang komparisi penjualnya memuat dua penghadap.
if (-not $Jenis) {
    $Jenis = if ($data.berkas.template) { $data.berkas.template } else { 'AJB' }
}

# ---------------------------------------------------------------- peta nilai
function Get-PetaNilaiAJB {
    param($data, $master)

    $p   = $master.ppat
    $dev = $master.developer.($data.penjual.ref_developer)
    if (-not $dev) { throw "ref_developer '$($data.penjual.ref_developer)' tidak ada di developer.json" }
    $w   = $dev.wakil
    $b   = $data.pembeli
    $o   = $data.objek
    $a   = $data.akta.AJB

    $s1 = $master.saksi.($data.saksi[0]); if (-not $s1) { throw "Saksi '$($data.saksi[0])' tidak ada di saksi.json" }
    $s2 = $master.saksi.($data.saksi[1]); if (-not $s2) { throw "Saksi '$($data.saksi[1])' tidak ada di saksi.json" }

    $tAkta = ConvertTo-TanggalAktaAman $a.tanggal -Apa "tanggal akta"
    $pn    = $master.referensi.pengadilan_negeri.($data.domisili)
    if (-not $pn) { throw "Pengadilan negeri untuk '$($data.domisili)' belum ada di referensi.json" }
    $kp    = $master.referensi.kantor_pertanahan.($data.domisili)

    $peta = [ordered]@{
        # PPAT
        ppat_nama                 = $p.nama
        ppat_nama_singkat         = $p.nama_singkat
        ppat_gelar_panjang        = $p.gelar_panjang
        ppat_daerah_kerja         = $p.daerah_kerja
        ppat_daerah_kerja_upper   = $p.daerah_kerja.ToUpper()
        ppat_sk_nomor             = $p.sk_nomor
        ppat_sk_tanggal_panjang   = ConvertTo-TanggalPanjang $p.sk_tanggal
        ppat_alamat_kantor        = $p.alamat_kantor
        ppat_telepon              = $p.telepon
        ppat_faksimile            = $p.faksimile
        ppat_email                = $p.email

        # akta
        akta_nomor                = if ($a.nomor) { $a.nomor } else { Get-Penanda "nomor akta" }
        akta_lembar               = $a.lembar
        akta_hari                 = $tAkta.hari
        akta_tgl                  = $tAkta.tgl
        akta_tgl_kata             = $tAkta.tgl_kata
        akta_bulan                = $tAkta.bulan
        akta_tahun                = $tAkta.tahun
        akta_tahun_kata           = $tAkta.tahun_kata

        # penjual - wakil
        penjual_wakil_sebutan     = $w.sebutan
        penjual_wakil_nama        = $w.nama
        penjual_wakil_gelar       = $w.gelar
        penjual_wakil_gelar_singkat = $w.gelar_singkat
        penjual_wakil_jabatan     = $w.jabatan
        penjual_wakil_tempat_lahir= $w.tempat_lahir
        penjual_wakil_tgl_lahir   = (ConvertTo-TanggalAktaAman $w.tgl_lahir -Apa "tanggal lahir wakil penjual").penuh
        penjual_wakil_pekerjaan   = $w.pekerjaan
        penjual_wakil_kabupaten   = $w.kabupaten
        penjual_wakil_alamat      = $w.alamat
        penjual_wakil_rt          = $w.rt
        penjual_wakil_rw          = $w.rw
        penjual_wakil_desa        = $w.desa
        penjual_wakil_wilayah_sebutan = Get-SebutanWilayah $w
        penjual_wakil_kecamatan   = $w.kecamatan
        penjual_wakil_nik         = $w.nik

        # penjual - badan hukum
        penjual_nama_pt           = $dev.nama_pt
        penjual_kedudukan         = $dev.kedudukan
        penjual_pendirian_tanggal = (ConvertTo-TanggalAktaAman $dev.akta_pendirian.tanggal -Apa "tanggal akta pendirian").penuh
        penjual_pendirian_nomor   = $dev.akta_pendirian.nomor
        penjual_pendirian_notaris = $dev.akta_pendirian.notaris
        penjual_pendirian_gelar_notaris     = $dev.akta_pendirian.gelar_notaris
        penjual_pendirian_kedudukan_notaris = $dev.akta_pendirian.kedudukan_notaris
        penjual_perubahan_jenis   = $dev.perubahan_terakhir.jenis
        penjual_perubahan_tanggal = (ConvertTo-TanggalAktaAman $dev.perubahan_terakhir.tanggal -Apa "tanggal akta perubahan").penuh
        penjual_perubahan_nomor   = $dev.perubahan_terakhir.nomor
        penjual_perubahan_notaris = $dev.perubahan_terakhir.notaris
        penjual_perubahan_gelar_notaris     = $dev.perubahan_terakhir.gelar_notaris
        penjual_perubahan_kedudukan_notaris = $dev.perubahan_terakhir.kedudukan_notaris
        penjual_status_sk         = $dev.perubahan_terakhir.status_sk

        # pembeli
        pembeli_sebutan           = $b.sebutan
        pembeli_nama              = $b.nama
        pembeli_tempat_lahir      = $b.tempat_lahir
        pembeli_tgl_lahir         = (ConvertTo-TanggalAktaAman $b.tgl_lahir -Apa "tanggal lahir pembeli").penuh
        pembeli_pekerjaan         = $b.pekerjaan
        pembeli_kabupaten         = $b.kabupaten
        pembeli_alamat            = $b.alamat
        pembeli_rt                = $b.rt
        pembeli_rw                = $b.rw
        pembeli_desa              = $b.desa
        pembeli_wilayah_sebutan   = Get-SebutanWilayah $b
        pembeli_kecamatan         = $b.kecamatan
        pembeli_nik               = $b.nik

        # objek
        objek_jenis_hak           = $o.jenis_hak
        objek_nib                 = $o.nib
        objek_luas                = [string]$o.luas_m2
        objek_luas_kata           = ConvertTo-Terbilang -Angka ([long]$o.luas_m2)
        objek_nop                 = $o.nop_sppt
        objek_atas_nama           = $o.tertulis_atas_nama
        objek_provinsi            = $o.letak.provinsi
        objek_kabupaten           = $o.letak.kabupaten
        objek_kecamatan           = $o.letak.kecamatan
        objek_desa                = $o.letak.desa
        objek_blok                = $o.letak.blok
        objek_turutan             = $o.turutan
        # sertipikat elektronik memuat keterangan edisi, yang kertas tidak
        objek_edisi               = $o.edisi
        objek_wilayah_sebutan     = if ($o.letak.wilayah_sebutan) { $o.letak.wilayah_sebutan }
                                    elseif ([string]$o.letak.kabupaten -match '^\s*Kota\b') { 'Kelurahan' }
                                    else { 'Desa' }

        # transaksi - harga 0/kosong JANGAN dicetak sebagai "Rp.0,-"
        transaksi_harga           = if ([long]$data.transaksi.harga -gt 0) { Format-Rupiah ([long]$data.transaksi.harga) }
                                    else { Get-Penanda "harga jual" }
        transaksi_harga_kata      = if ([long]$data.transaksi.harga -gt 0) { ConvertTo-TerbilangRupiah ([long]$data.transaksi.harga) }
                                    else { Get-Penanda "harga jual terbilang" }

        # lain-lain
        domisili_pn               = $pn
        domisili_wilayah          = $data.domisili
        kantor_pertanahan         = $kp
        penanggung_biaya          = $a.penanggung_biaya

        # saksi
        saksi1_sebutan            = $s1.sebutan
        saksi1_nama               = $s1.nama
        saksi1_tempat_lahir       = $s1.tempat_lahir
        saksi1_tgl_lahir          = (ConvertTo-TanggalAktaAman $s1.tgl_lahir -Apa "tanggal lahir saksi 1").penuh
        saksi1_kota               = $s1.kota
        saksi1_alamat             = $s1.alamat
        saksi1_rt                 = $s1.rt
        saksi1_rw                 = $s1.rw
        saksi1_kelurahan          = $s1.kelurahan
        saksi1_kecamatan          = $s1.kecamatan
        saksi1_nik                = $s1.nik

        saksi2_sebutan            = $s2.sebutan
        saksi2_nama               = $s2.nama
        saksi2_tempat_lahir       = $s2.tempat_lahir
        saksi2_tgl_lahir          = (ConvertTo-TanggalAktaAman $s2.tgl_lahir -Apa "tanggal lahir saksi 2").penuh
        saksi2_kota               = $s2.kota
        saksi2_alamat             = $s2.alamat
        saksi2_rt                 = $s2.rt
        saksi2_rw                 = $s2.rw
        saksi2_kelurahan          = $s2.kelurahan
        saksi2_kecamatan          = $s2.kecamatan
        saksi2_nik                = $s2.nik
    }

    <#
        Penjual badan hukum yang diwakili DUA penghadap (template
        AJB-PODOMORO). Field ini diabaikan oleh template AJB biasa.
    #>
    if ($dev.penghadap) {
        function Add-Orang {
            param($Peta, [string]$Awalan, $Orang, [string]$Jabatan)
            $Peta["${Awalan}_sebutan"]          = $Orang.sebutan
            $Peta["${Awalan}_nama"]             = $Orang.nama
            $Peta["${Awalan}_tempat_lahir"]     = $Orang.tempat_lahir
            $Peta["${Awalan}_tgl_lahir"]        = (ConvertTo-TanggalAktaAman $Orang.tgl_lahir -Apa "tanggal lahir $Awalan").penuh
            $Peta["${Awalan}_pekerjaan"]        = $Orang.pekerjaan
            $Peta["${Awalan}_kabupaten"]        = $Orang.kabupaten
            $Peta["${Awalan}_alamat"]           = $Orang.alamat
            $Peta["${Awalan}_rt"]               = $Orang.rt
            $Peta["${Awalan}_rw"]               = $Orang.rw
            $Peta["${Awalan}_wilayah_sebutan"]  = Get-SebutanWilayah $Orang
            $Peta["${Awalan}_desa"]             = $Orang.desa
            $Peta["${Awalan}_kecamatan"]        = $Orang.kecamatan
            $Peta["${Awalan}_nik"]              = $Orang.nik
            if ($Jabatan) { $Peta["${Awalan}_jabatan"] = $Jabatan }
        }

        $h1 = $dev.penghadap[0]
        $h2 = $dev.penghadap[1]
        if (-not $h2) { throw "developer '$($data.penjual.ref_developer)' punya 'penghadap' tetapi hanya satu orang - template AJB-PODOMORO perlu dua." }

        Add-Orang $peta 'penjual_p1' $h1.orang $h1.jabatan
        Add-Orang $peta 'penjual_p2' $h2.orang $null
        Add-Orang $peta 'penjual_p2_pemberi' $h2.pemberi $h2.pemberi.jabatan

        $k = $h2.kuasa
        $peta['penjual_p2_kuasa_tanggal']           = (ConvertTo-TanggalAktaAman $k.tanggal -Apa "tanggal akta kuasa").penuh
        $peta['penjual_p2_kuasa_nomor']             = $k.nomor
        $peta['penjual_p2_kuasa_notaris']           = $k.notaris
        $peta['penjual_p2_kuasa_gelar_notaris']     = $k.gelar_notaris
        $peta['penjual_p2_kuasa_kedudukan_notaris'] = $k.kedudukan_notaris

        $peta['penjual_pengesahan_tanggal']  = (ConvertTo-TanggalAktaAman $dev.akta_pendirian.sk_pengesahan_tanggal -Apa "tanggal pengesahan badan hukum").penuh
        $peta['penjual_pengesahan_nomor']    = $dev.akta_pendirian.sk_pengesahan_nomor
        $peta['penjual_perubahan_sk_nomor']  = $dev.perubahan_terakhir.sk_kemenkum_nomor
        $peta['penjual_perubahan_sk_tanggal']= (ConvertTo-TanggalAktaAman $dev.perubahan_terakhir.sk_kemenkum_tanggal -Apa "tanggal SK perubahan").penuh

        $peta['domisili_sementara'] = if ($data.domisili_sementara) { $data.domisili_sementara } else { $data.domisili }
    }

    return $peta
}

# --------------------------------------------------------------------- jalan
$peta = Get-PetaNilaiAJB -data $data -master $master

<#
    Field yang kosong di sini akan jadi ruang kosong tak terlihat di akta -
    jauh lebih berbahaya daripada penanda yang mencolok. Daftar ini berisi
    field yang MUSTAHIL benar kalau kosong. Yang boleh kosong (gelar, misalnya)
    sengaja tidak didaftar.
#>
$wajibIsi = @(
    'akta_nomor', 'akta_lembar', 'penanggung_biaya',
    'pembeli_sebutan', 'pembeli_nama', 'pembeli_tempat_lahir', 'pembeli_pekerjaan',
    'pembeli_kabupaten', 'pembeli_alamat', 'pembeli_rt', 'pembeli_rw',
    'pembeli_desa', 'pembeli_kecamatan', 'pembeli_nik',
    'penjual_nama_pt', 'penjual_kedudukan',
    'penjual_wakil_sebutan', 'penjual_wakil_nama', 'penjual_wakil_jabatan',
    'penjual_wakil_tempat_lahir', 'penjual_wakil_pekerjaan', 'penjual_wakil_kabupaten',
    'penjual_wakil_alamat', 'penjual_wakil_rt', 'penjual_wakil_rw',
    'penjual_wakil_desa', 'penjual_wakil_kecamatan', 'penjual_wakil_nik',
    'objek_jenis_hak', 'objek_nib', 'objek_luas', 'objek_luas_kata', 'objek_nop',
    'objek_atas_nama', 'objek_provinsi', 'objek_kabupaten', 'objek_kecamatan',
    'objek_desa', 'objek_blok', 'objek_turutan',
    'transaksi_harga', 'transaksi_harga_kata',
    'domisili_pn', 'saksi1_nama', 'saksi2_nama'
)
foreach ($k in $wajibIsi) {
    if (-not ([string]$peta[$k]).Trim()) { $peta[$k] = Get-Penanda $k }
}

$template = $null
foreach ($ext in '.docx', '.doc') {
    $cand = Join-Path $root "00_Template\$Jenis$ext"
    if (Test-Path $cand) { $template = $cand; break }
}
if (-not $template) { throw "Template $Jenis tidak ditemukan di 00_Template\. Jalankan Build-Template$Jenis.ps1 dulu." }

# "AJB-PODOMORO" tetap akta AJB - yang berbeda hanya templatenya.
$kunciAkta = ($Jenis -split '-')[0]
$nomorAman = if ($data.akta.$kunciAkta.nomor) { $data.akta.$kunciAkta.nomor -replace '[\\/:*?"<>|]', '-' }
             else { "TANPA-NOMOR" }
$namaKeluar = "$nomorAman`_$kunciAkta`_draft" + [System.IO.Path]::GetExtension($template)
$keluar = Join-Path $Berkas "02_Draft\$namaKeluar"

Write-Host "Template : $template"
Write-Host "Berkas   : $Berkas"
Write-Host "Nilai    : $($peta.Count) field"

$ruang = New-RuangKerja
$word  = New-WordApp
try {
    $kerja = Open-DokumenKerja -Word $word -Sumber $template -Tujuan $keluar -RuangKerja $ruang
    $doc   = $kerja.doc

    $terpakai = 0
    foreach ($k in $peta.Keys) {
        $nilai = [string]$peta[$k]
        if ($nilai.Length -gt 255) { Write-Warning "Nilai '$k' lebih dari 255 karakter, Word akan memotongnya." }
        if (Invoke-GantiTeks -Range $doc.Content -Cari ("{{" + $k + "}}") -Ganti $nilai) { $terpakai++ }
        Invoke-GantiTeks -Range $doc.Sections.Item(1).Footers.Item(1).Range -Cari ("{{" + $k + "}}") -Ganti $nilai | Out-Null
    }

    <#
        Template menulis "{{nama}}, {{gelar}}, lahir di ..." dan "({{nama}}, {{gelar_singkat}})".
        Kalau orangnya tidak bergelar, sisa tanda bacanya jadi ", ," dan ", )".
        Dibersihkan di sini supaya tidak perlu mengubah template.
    #>
    $rapikan = @(
        @(', ,', ','),
        @(', )', ')')
    )
    foreach ($r in $rapikan) {
        Invoke-GantiTeks -Range $doc.Content -Cari $r[0] -Ganti $r[1] | Out-Null
    }

    $doc.Repaginate()
    $doc.Fields.Update() | Out-Null
    # Fields.Update() hanya menyentuh badan dokumen. Nomor halaman ada di
    # footer, yang merupakan story terpisah - kalau tidak diperbarui, hasilnya
    # tercetak "Halaman 0".
    foreach ($sec in $doc.Sections) {
        foreach ($ftr in $sec.Footers) { $ftr.Range.Fields.Update() | Out-Null }
        foreach ($hdr in $sec.Headers) { $hdr.Range.Fields.Update() | Out-Null }
    }
    $doc.Repaginate()

    $sisa    = [regex]::Matches($doc.Content.Text, "\{\{[a-z0-9_]+\}\}") | ForEach-Object { $_.Value } | Sort-Object -Unique
    $halaman = $doc.ComputeStatistics(2)

    if ($Pdf) {
        Export-DokumenPdf -Doc $doc -Tujuan ([System.IO.Path]::ChangeExtension($keluar, '.pdf')) -RuangKerja $ruang | Out-Null
    }

    Save-DokumenKerja -Doc $doc -Lokal $kerja.lokal -Tujuan $keluar | Out-Null

    # field yang terisi penanda <<ISI: ...>> - harus dilengkapi sebelum cetak
    $belum = $peta.Keys | Where-Object { ([string]$peta[$_]) -like '*<<ISI:*' }

    Write-Host ""
    Write-Host "SELESAI  : $keluar"
    Write-Host "Halaman  : $halaman"
    Write-Host "Terisi   : $terpakai dari $($peta.Count) field"
    if ($sisa) {
        Write-Host ""
        Write-Warning "Masih ada placeholder yang belum terisi:"
        $sisa | ForEach-Object { Write-Host "  $_" }
    }
    if ($belum) {
        Write-Host ""
        Write-Warning "DRAFT BELUM LENGKAP - $($belum.Count) field masih bertanda <<ISI: ...>>:"
        $belum | ForEach-Object { Write-Host ("  {0,-28} {1}" -f $_, $peta[$_]) }
        Write-Host ""
        Write-Host "Lengkapi di 00_data.json atau 01_Master-Data, lalu jalankan ulang." -ForegroundColor Yellow
    }
} finally {
    Close-WordApp $word
}
