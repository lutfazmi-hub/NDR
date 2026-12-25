<#
    Lib-Berkas.ps1
    Memilih berkas kerja kalau -Berkas tidak diberikan.

    Dulu kedua skrip memuat satu nama berkas klien sebagai nilai bawaan. Itu
    menaruh nama orang sungguhan di dalam kode, yang ikut terbawa ke mana pun
    skripnya disalin. Sekarang berkas terakhir yang diubah yang dipilih, dan
    pilihannya selalu dicetak supaya tidak ada yang salah sasaran diam-diam.
#>

function Get-BerkasTerakhir {
    param([Parameter(Mandatory)][string]$Root)

    $dasar = Join-Path $Root "02_Berkas"
    if (-not (Test-Path $dasar)) {
        throw "Folder 02_Berkas tidak ada. Kalau ini hasil clone, pasang dulu data contoh:`n" +
              "  Copy-Item `"05_Contoh\01_Master-Data`" `"01_Master-Data`" -Recurse`n" +
              "  Copy-Item `"05_Contoh\02_Berkas`"      `"02_Berkas`"      -Recurse"
    }

    $calon = Get-ChildItem $dasar -Recurse -Filter "00_data.json" -File -ErrorAction SilentlyContinue |
             Sort-Object LastWriteTime -Descending

    if (-not $calon) {
        throw "Tidak ada berkas ber-00_data.json di bawah $dasar. Sebutkan -Berkas secara tegas."
    }

    $pilih = Split-Path $calon[0].FullName -Parent
    Write-Host ("Berkas tidak disebut, dipakai yang terakhir diubah: " +
                $pilih.Replace("$Root\", "")) -ForegroundColor DarkGray
    if ($calon.Count -gt 1) {
        Write-Host ("  (ada {0} berkas lain - sebutkan -Berkas kalau mau yang lain)" -f ($calon.Count - 1)) -ForegroundColor DarkGray
    }
    return $pilih
}
