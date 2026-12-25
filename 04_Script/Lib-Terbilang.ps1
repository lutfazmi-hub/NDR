<#
    Lib-Terbilang.ps1
    Mesin terbilang + tanggal gaya akta notaris/PPAT Indonesia.

    Kaidah ejaan yang dipakai (diturunkan dari akta contoh kantor ini):
      - satuan, puluh, belas, ratus  -> DIRANGKAI tanpa spasi
            72        -> tujuhpuluh dua
            1982      -> seribu sembilanratus delapanpuluh dua
      - ribu  -> dirangkai HANYA bila bagian ribuan 1-9
            2025      -> duaribu duapuluh lima
            500.000   -> limaratus ribu        (bukan "limaratusribu")
      - juta / milyar / triliun -> SELALU dipisah spasi
            200.000.000 -> duaratus juta
            261.000.000 -> duaratus enampuluh satu juta

    Diverifikasi terhadap akta contoh:
      72          = tujuhpuluh dua                                     (AJB)
      1982        = seribu sembilanratus delapanpuluh dua              (AJB)
      1993        = seribu sembilanratus sembilanpuluh tiga            (AJB/SKMHT)
      2025        = duaribu duapuluh lima                              (AJB)
      200.000.000 = duaratus juta                                      (AJB)
      261.000.000 = duaratus enampuluh satu juta                       (SKMHT)
      391.500.000 = tigaratus sembilanpuluh satu juta limaratus ribu   (SKMHT/APHAT)
#>

$script:TB_SATUAN = @('nol','satu','dua','tiga','empat','lima','enam','tujuh','delapan','sembilan')

$script:TB_BULAN = @('Januari','Februari','Maret','April','Mei','Juni',
                     'Juli','Agustus','September','Oktober','November','Desember')

$script:TB_HARI = @{
    'Sunday'    = 'Minggu'
    'Monday'    = 'Senin'
    'Tuesday'   = 'Selasa'
    'Wednesday' = 'Rabu'
    'Thursday'  = 'Kamis'
    'Friday'    = 'Jumat'
    'Saturday'  = 'Sabtu'
}

function ConvertTo-TerbilangRatusan {
    <# 1..999 -> teks, dengan perangkaian puluh/belas/ratus #>
    param([Parameter(Mandatory)][int]$n)

    if ($n -eq 0)   { return '' }
    if ($n -lt 10)  { return $script:TB_SATUAN[$n] }
    if ($n -eq 10)  { return 'sepuluh' }
    if ($n -eq 11)  { return 'sebelas' }
    if ($n -lt 20)  { return $script:TB_SATUAN[$n - 10] + 'belas' }

    if ($n -lt 100) {
        $p = [math]::Floor($n / 10)
        $s = $n % 10
        $out = $script:TB_SATUAN[$p] + 'puluh'
        if ($s -gt 0) { $out += ' ' + $script:TB_SATUAN[$s] }
        return $out
    }

    $r = [math]::Floor($n / 100)
    $s = $n % 100
    if ($r -eq 1) { $out = 'seratus' } else { $out = $script:TB_SATUAN[$r] + 'ratus' }
    if ($s -gt 0) { $out += ' ' + (ConvertTo-TerbilangRatusan -n $s) }
    return $out
}

function ConvertTo-Terbilang {
    <#
      .SYNOPSIS  Angka bulat -> terbilang gaya akta.
      .EXAMPLE   ConvertTo-Terbilang 391500000
                 tigaratus sembilanpuluh satu juta limaratus ribu
    #>
    param([Parameter(Mandatory)][long]$Angka)

    if ($Angka -eq 0) { return 'nol' }
    if ($Angka -lt 0) { return 'minus ' + (ConvertTo-Terbilang -Angka ([math]::Abs($Angka))) }

    $skala = @(
        @{ nilai = 1000000000000; nama = 'triliun'; rangkai = $false },
        @{ nilai = 1000000000;    nama = 'milyar';  rangkai = $false },
        @{ nilai = 1000000;       nama = 'juta';    rangkai = $false },
        @{ nilai = 1000;          nama = 'ribu';    rangkai = $true  }
    )

    foreach ($s in $skala) {
        if ($Angka -ge $s.nilai) {
            $bagian = [long][math]::Floor($Angka / $s.nilai)
            $sisa   = $Angka % $s.nilai

            if ($s.nama -eq 'ribu' -and $bagian -eq 1) {
                $out = 'seribu'
            }
            elseif ($s.rangkai -and $bagian -lt 10) {
                # duaribu, tigaribu ...
                $out = $script:TB_SATUAN[$bagian] + $s.nama
            }
            else {
                $depan = if ($bagian -ge 1000) { ConvertTo-Terbilang -Angka $bagian }
                         else { ConvertTo-TerbilangRatusan -n ([int]$bagian) }
                $out = $depan + ' ' + $s.nama
            }

            if ($sisa -gt 0) { $out += ' ' + (ConvertTo-Terbilang -Angka $sisa) }
            return $out
        }
    }

    return ConvertTo-TerbilangRatusan -n ([int]$Angka)
}

function ConvertTo-TerbilangRupiah {
    <# 200000000 -> "duaratus juta rupiah" #>
    param([Parameter(Mandatory)][long]$Angka)
    return (ConvertTo-Terbilang -Angka $Angka) + ' rupiah'
}

function Format-Rupiah {
    <# 200000000 -> "Rp.200.000.000,-" #>
    param([Parameter(Mandatory)][long]$Angka)
    return 'Rp.' + $Angka.ToString('N0', [cultureinfo]::GetCultureInfo('id-ID')) + ',-'
}

function ConvertTo-TanggalAkta {
    <#
      .SYNOPSIS  "1982-03-20" -> objek berisi semua bentuk tanggal yang dipakai akta.
      .OUTPUTS
        angka      20-03-1982
        terbilang  duapuluh Maret seribu sembilanratus delapanpuluh dua
        penuh      20-03-1982 (duapuluh Maret seribu sembilanratus delapanpuluh dua)
        hari       Sabtu
        tgl        20     bulan  Maret     tahun 1982
        tgl_kata   duapuluh         tahun_kata  seribu sembilanratus delapanpuluh dua
    #>
    param([Parameter(Mandatory)][string]$Tanggal)

    $d = [datetime]::ParseExact($Tanggal, 'yyyy-MM-dd', [cultureinfo]::InvariantCulture)

    $tglKata   = ConvertTo-TerbilangRatusan -n $d.Day
    $tahunKata = ConvertTo-Terbilang -Angka $d.Year
    $bulan     = $script:TB_BULAN[$d.Month - 1]
    $angka     = '{0:dd-MM-yyyy}' -f $d
    $terbilang = "$tglKata $bulan $tahunKata"

    return [pscustomobject]@{
        angka      = $angka
        terbilang  = $terbilang
        penuh      = "$angka ($terbilang)"
        hari       = $script:TB_HARI[$d.DayOfWeek.ToString()]
        tgl        = '{0:dd}' -f $d
        tgl_kata   = $tglKata
        bulan      = $bulan
        tahun      = [string]$d.Year
        tahun_kata = $tahunKata
        date       = $d
    }
}

function ConvertTo-TanggalPanjang {
    <# "2013-11-20" -> "20 November 2013" (dipakai di kop surat SK) #>
    param([Parameter(Mandatory)][string]$Tanggal)
    $d = [datetime]::ParseExact($Tanggal, 'yyyy-MM-dd', [cultureinfo]::InvariantCulture)
    return "{0} {1} {2}" -f $d.Day, $script:TB_BULAN[$d.Month - 1], $d.Year
}
