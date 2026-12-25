<#
    Repair-FormatAkta.ps1
    Menyeragamkan format badan akta: font, ukuran, dan indentasi yang
    menyimpang dari pola halaman-halaman akta.

    LATAR BELAKANG
      "Contoh DOkumen\AJB - Revisi.doc" mewarisi beberapa potongan yang
      diketik ulang di Word dengan font bawaan (Calibri 11) dan beberapa
      garis pengisi berukuran 14 pt. Karena Build-TemplateAJB.ps1 hanya
      mengganti teks dan tidak menyentuh format, cacat itu ikut pindah ke
      00_Template\AJB.doc lalu ke setiap draft.

    YANG DIPERBAIKI
      1. Font badan akta  -> Bookman Old Style 12 pt
         Font lambang butir (Symbol, Wingdings, Verdana) DIBIARKAN - itu
         memang dipakai sebagai karakter butir di seluruh akta.
      2. Ukuran menyimpang (11 / 14 pt) pada badan akta -> 12 pt
      3. Indentasi kanan negatif -> $IndenKananBaku (teks keluar margin)
      4. Tanda paragraf yang tebal padahal teksnya tidak -> normal

    YANG TIDAK DISENTUH
      - Kop akta (paragraf 1-9): ukuran 18/12/11 memang berbeda
      - Spasi blok tanda tangan: tidak ada padanannya di halaman lain
      - Margin: dokumen hanya punya satu section, jadi sudah seragam

    CONTOH PAKAI
      .\Repair-FormatAkta.ps1 -LaporanSaja          # periksa, tanpa mengubah
      .\Repair-FormatAkta.ps1 -Halaman 5            # perbaiki halaman 5 saja
      .\Repair-FormatAkta.ps1                       # seluruh badan akta
      .\Repair-FormatAkta.ps1 -Dokumen "..\02_Berkas\...\02_Draft\x.doc"

    Salinan cadangan dibuat di samping berkas asli sebelum diubah.
#>

[CmdletBinding()]
param(
    [string]$Dokumen,
    [int]$Halaman = 0,
    [int]$MulaiParagraf = 10,
    [string]$FontBadan = 'Bookman Old Style',
    [double]$UkuranBadan = 12,
    [double]$IndenKananBaku = 2.4,
    [switch]$LaporanSaja
)

$ErrorActionPreference = "Stop"
. (Join-Path $PSScriptRoot "Lib-Word.ps1")

$root = Split-Path $PSScriptRoot -Parent
if (-not $Dokumen) { $Dokumen = Join-Path $root "00_Template\AJB.doc" }
$Dokumen = (Resolve-Path $Dokumen).Path

# font yang dipakai sebagai karakter butir - jangan diganti
$fontButir = @('Symbol', 'Wingdings', 'Wingdings 2', 'Wingdings 3', 'Verdana')

$wdActiveEndPageNumber = 3
$wdUndefined           = 9999999

$catatan = New-Object System.Collections.Generic.List[string]
function Add-Catatan([int]$Par, [int]$Hal, [string]$Pesan) {
    $catatan.Add(("hal {0}  par {1,3}  {2}" -f $Hal, $Par, $Pesan))
}

# --------------------------------------------------------------- satu paragraf
function Repair-Paragraf {
    param($Par, [int]$Nomor, [int]$Hal, [bool]$Terapkan)

    $r = $Par.Range

    # --- indentasi kanan negatif -------------------------------------------
    if ($r.ParagraphFormat.RightIndent -lt 0) {
        Add-Catatan $Nomor $Hal ("inden kanan {0} -> {1}" -f $r.ParagraphFormat.RightIndent, $IndenKananBaku)
        if ($Terapkan) { $r.ParagraphFormat.RightIndent = $IndenKananBaku }
    }

    # --- font & ukuran ------------------------------------------------------
    $nama   = $r.Font.Name
    $ukuran = $r.Font.Size

    $seragam = ($nama -ne '' -and $nama -ne $null -and $ukuran -ne $wdUndefined)

    if ($seragam) {
        # satu panggilan untuk seluruh paragraf
        if ($nama -notin $fontButir -and $nama -ne $FontBadan) {
            Add-Catatan $Nomor $Hal ("font '{0}' -> '{1}'" -f $nama, $FontBadan)
            if ($Terapkan) { $r.Font.Name = $FontBadan }
        }
        if ($ukuran -ne $UkuranBadan) {
            Add-Catatan $Nomor $Hal ("ukuran {0} -> {1}" -f $ukuran, $UkuranBadan)
            if ($Terapkan) { $r.Font.Size = $UkuranBadan }
        }
    } else {
        # format campuran: telusuri per karakter, lambang butir dilewati
        $n = $r.Characters.Count
        $ubahFont = 0; $ubahUkuran = 0
        for ($c = 1; $c -le $n; $c++) {
            $ch = $r.Characters.Item($c)
            $f  = $ch.Font
            if ($f.Name -notin $fontButir) {
                if ($f.Name -ne $FontBadan) { if ($Terapkan) { $f.Name = $FontBadan }; $ubahFont++ }
                if ($f.Size -ne $UkuranBadan) { if ($Terapkan) { $f.Size = $UkuranBadan }; $ubahUkuran++ }
            }
        }
        if ($ubahFont)   { Add-Catatan $Nomor $Hal ("$ubahFont karakter: font -> '$FontBadan' (paragraf campuran)") }
        if ($ubahUkuran) { Add-Catatan $Nomor $Hal ("$ubahUkuran karakter: ukuran -> $UkuranBadan pt (paragraf campuran)") }
    }

    # --- tanda paragraf tebal padahal teksnya tidak -------------------------
    $n = $r.Characters.Count
    if ($n -ge 2) {
        $tanda   = $r.Characters.Item($n)
        $terakhir= $r.Characters.Item($n - 1)
        if ($tanda.Font.Bold -ne 0 -and $terakhir.Font.Bold -eq 0) {
            Add-Catatan $Nomor $Hal "tanda paragraf tebal -> normal"
            if ($Terapkan) { $tanda.Font.Bold = 0 }
        }
    }
}

# ---------------------------------------------------------------------- jalan
Write-Host "Dokumen   : $Dokumen"
Write-Host ("Lingkup   : {0}, mulai paragraf {1}" -f ($(if ($Halaman -gt 0) { "halaman $Halaman" } else { "seluruh badan akta" })), $MulaiParagraf)
Write-Host ("Mode      : {0}" -f ($(if ($LaporanSaja) { "LAPORAN SAJA - berkas tidak diubah" } else { "PERBAIKI" })))
Write-Host ""

$ruang = New-RuangKerja
$word  = New-WordApp
try {
    $kerja = Open-DokumenKerja -Word $word -Sumber $Dokumen -Tujuan $Dokumen -RuangKerja $ruang
    $doc   = $kerja.doc

    $halamanAwal = $doc.ComputeStatistics(2)
    $terapkan    = -not $LaporanSaja

    for ($i = $MulaiParagraf; $i -le $doc.Paragraphs.Count; $i++) {
        $p   = $doc.Paragraphs.Item($i)
        $hal = $p.Range.Information($wdActiveEndPageNumber)
        if ($Halaman -gt 0 -and $hal -ne $Halaman) { continue }
        Repair-Paragraf -Par $p -Nomor $i -Hal $hal -Terapkan $terapkan
    }

    if ($catatan.Count -eq 0) {
        Write-Host "Tidak ada penyimpangan format. Tidak ada yang diubah."
        $doc.Close($false)
        return
    }

    Write-Host "TEMUAN ($($catatan.Count)):"
    $catatan | ForEach-Object { Write-Host "  $_" }
    Write-Host ""

    if ($LaporanSaja) {
        Write-Host "Tidak ada yang disimpan (-LaporanSaja)."
        $doc.Close($false)
        return
    }

    $doc.Repaginate()
    $halamanAkhir = $doc.ComputeStatistics(2)

    $cadangan = "{0}.{1:yyyyMMdd-HHmmss}.bak" -f $Dokumen, (Get-Date)
    Copy-Item -LiteralPath $Dokumen -Destination $cadangan -Force

    Save-DokumenKerja -Doc $doc -Lokal $kerja.lokal -Tujuan $Dokumen | Out-Null

    Write-Host "Cadangan  : $cadangan"
    Write-Host "Disimpan  : $Dokumen"
    Write-Host ("Halaman   : {0} -> {1}" -f $halamanAwal, $halamanAkhir)
} finally {
    Close-WordApp $word
}
