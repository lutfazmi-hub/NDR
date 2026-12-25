<#
    Lib-Word.ps1
    Pembungkus Word COM.

    DUA MASALAH LINGKUNGAN YANG DITANGANI FILE INI
    (keduanya muncul sebagai "skrip diam tanpa pesan error", bukan error biasa)

    1. OneDrive.
       Folder proyek ada di dalam OneDrive. Documents.Open terhadap file di
       folder OneDrive bisa menggantung (Protected View + sinkronisasi).

    2. SaveAs / SaveAs2 menggantung.
       Pada Word di komputer ini, menyimpan dokumen hasil Open() ke path BARU
       lewat SaveAs/SaveAs2 selalu menggantung. Yang berhasil hanyalah Save()
       ke berkas yang sedang dibuka itu sendiri (terukur: SaveAs menggantung,
       Save() berhasil 688 ms untuk dokumen yang sama).

    POLA YANG DIPAKAI KARENANYA
       salin sumber -> %TEMP%\ppat-kerja\<nama akhir>
       buka salinan itu  ->  ubah isinya  ->  Save()  ->  tutup
       salin hasilnya ke folder tujuan (penyalinan berkas biasa, tanpa Word)

    AKIBATNYA: format berkas tidak bisa diubah saat menyimpan. Template dan
    hasil generate sama-sama berformat .doc, mengikuti format sumbernya.
#>

$script:WD_FORMAT_DOC  = 0
$script:WD_FORMAT_DOCX = 16
$script:WD_FORMAT_PDF  = 17

function New-RuangKerja {
    param([string]$Nama = "ppat-kerja")
    $p = Join-Path $env:TEMP $Nama
    if (-not (Test-Path $p)) { New-Item -ItemType Directory -Force $p | Out-Null }
    return $p
}

function New-WordApp {
    $w = New-Object -ComObject Word.Application
    $w.Visible = $false
    $w.DisplayAlerts = 0
    return $w
}

function Close-WordApp {
    param($Word)
    if ($null -eq $Word) { return }
    try { $Word.Quit() } catch { }
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($Word) | Out-Null } catch { }
}

function Open-DokumenKerja {
    <#
      .SYNOPSIS
        Menyalin $Sumber ke folder kerja lokal memakai nama berkas TUJUAN,
        lalu membukanya read-write.
      .OUTPUTS
        Hashtable: @{ doc = <Document>; lokal = <path salinan kerja> }
    #>
    param(
        [Parameter(Mandatory)]$Word,
        [Parameter(Mandatory)][string]$Sumber,
        [Parameter(Mandatory)][string]$Tujuan,
        [string]$RuangKerja
    )
    if (-not (Test-Path $Sumber)) { throw "Berkas tidak ditemukan: $Sumber" }
    if (-not $RuangKerja) { $RuangKerja = New-RuangKerja }

    $namaAkhir = Split-Path $Tujuan -Leaf
    $lokal = Join-Path $RuangKerja ([guid]::NewGuid().ToString('N').Substring(0,6) + '_' + $namaAkhir)

    Copy-Item -LiteralPath $Sumber -Destination $lokal -Force
    try { Unblock-File -LiteralPath $lokal -ErrorAction Stop } catch { }

    # ConfirmConversions=false, ReadOnly=false, AddToRecentFiles=false
    $doc = $Word.Documents.Open($lokal, $false, $false, $false)
    return @{ doc = $doc; lokal = $lokal }
}

function Save-DokumenKerja {
    <#
      .SYNOPSIS
        Save() dokumen kerja, tutup, lalu salin hasilnya ke folder tujuan.
        JANGAN memakai SaveAs - lihat catatan di atas.
    #>
    param(
        [Parameter(Mandatory)]$Doc,
        [Parameter(Mandatory)][string]$Lokal,
        [Parameter(Mandatory)][string]$Tujuan
    )
    $Doc.Save()
    $Doc.Close($false)

    $dirTujuan = Split-Path $Tujuan -Parent
    if (-not (Test-Path $dirTujuan)) { New-Item -ItemType Directory -Force $dirTujuan | Out-Null }
    Copy-Item -LiteralPath $Lokal -Destination $Tujuan -Force
    return $Tujuan
}

function Export-DokumenPdf {
    <# PDF dibuat di folder lokal lalu disalin ke tujuan. #>
    param(
        [Parameter(Mandatory)]$Doc,
        [Parameter(Mandatory)][string]$Tujuan,
        [string]$RuangKerja
    )
    if (-not $RuangKerja) { $RuangKerja = New-RuangKerja }
    $lokal = Join-Path $RuangKerja ([guid]::NewGuid().ToString('N').Substring(0,6) + '.pdf')
    $Doc.ExportAsFixedFormat($lokal, $script:WD_FORMAT_PDF)
    Copy-Item -LiteralPath $lokal -Destination $Tujuan -Force
    return $Tujuan
}

function Invoke-GantiTeks {
    <#
      Find & Replace satu pasangan teks pada sebuah Range.
      Word membatasi teks cari DAN teks ganti maksimal 255 karakter.
      Mengembalikan $true bila ada yang terganti.
    #>
    param(
        [Parameter(Mandatory)]$Range,
        [Parameter(Mandatory)][string]$Cari,
        [Parameter(Mandatory)][AllowEmptyString()][string]$Ganti,
        [bool]$PekaHurufBesar = $true
    )
    $wdFindStop   = 0
    $wdReplaceAll = 2

    $f = $Range.Find
    $f.ClearFormatting()
    $f.Replacement.ClearFormatting()
    $f.Forward            = $true
    $f.Wrap               = $wdFindStop
    $f.Format             = $false
    $f.MatchCase          = $PekaHurufBesar
    $f.MatchWholeWord     = $false
    $f.MatchWildcards     = $false
    $f.MatchSoundsLike    = $false
    $f.MatchAllWordForms  = $false

    return $f.Execute([ref]$Cari, [ref]$PekaHurufBesar, [ref]$false, [ref]$false, [ref]$false, [ref]$false,
                      [ref]$true, [ref]$wdFindStop, [ref]$false, [ref]$Ganti, [ref]$wdReplaceAll)
}
