# FizoTeknisi - Windows & Office License Checker
# Version: 2.4
# Uses Microsoft-supported Windows licensing commands and Office ospp.vbs where supported.
# Run from an elevated PowerShell or CMD session.

$ErrorActionPreference = "Continue"
$Host.UI.RawUI.WindowTitle = "FizoTeknisi - License Tool"

function Show-Header {
    Clear-Host
    Write-Host "====================================================" -ForegroundColor Cyan
    Write-Host "                 FizoTeknisi" -ForegroundColor White
    Write-Host "       WINDOWS & OFFICE LICENSE MANAGEMENT" -ForegroundColor Cyan
    Write-Host "====================================================" -ForegroundColor Cyan
    Write-Host ""
}

function Test-Admin {
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = [Security.Principal.WindowsPrincipal]::new($identity)
    return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Pause-Tool {
    Write-Host ""
    Read-Host "Tekan ENTER untuk kembali ke menu" | Out-Null
}

function Get-OfficeOsppPaths {
    # Office16 = 2016/2019/2021/2024/365, Office15 = 2013, Office14 = 2010
    $roots = @($env:ProgramFiles, ${env:ProgramFiles(x86)}) | Where-Object { $_ }
    foreach ($ver in "Office16", "Office15", "Office14") {
        foreach ($root in $roots) {
            foreach ($sub in "Microsoft Office\$ver", "Microsoft Office\root\$ver") {
                $file = Join-Path $root "$sub\OSPP.VBS"
                if (Test-Path $file) { $file }
            }
        }
    }
}

function ConvertFrom-OsppStatus {
    param([string[]]$Lines)
    $item = $null
    foreach ($line in $Lines) {
        if ($line -match '^\s*SKU ID:') {
            if ($item -and $item.Nama) { [pscustomobject]$item }
            $item = [ordered]@{ Nama = ""; Status = ""; Key = "-"; Sisa = "-" }
        }
        if (-not $item) { continue }
        if ($line -match '^\s*LICENSE NAME:\s*(.+)$') { $item.Nama = $Matches[1].Trim() }
        elseif ($line -match '^\s*LICENSE STATUS:\s*-*(.+?)-*\s*$') { $item.Status = $Matches[1].Trim() }
        elseif ($line -match 'Last 5 characters of installed product key:\s*(\w{5})') { $item.Key = $Matches[1] }
        elseif ($line -match '^\s*REMAINING GRACE:\s*(\d+ days)') { $item.Sisa = $Matches[1] }
    }
    if ($item -and $item.Nama) { [pscustomobject]$item }
}

function Show-OsppSummary {
    param([string]$Path)
    $raw = & cscript.exe //nologo $Path /dstatus 2>&1 | ForEach-Object { "$_" }
    $list = @(ConvertFrom-OsppStatus $raw)
    if ($list.Count -eq 0) {
        # Tidak ada yang bisa diringkas: tampilkan output asli apa adanya
        $raw | ForEach-Object { Write-Host $_ }
        return
    }
    foreach ($lic in $list) {
        $color = if ($lic.Status -eq "LICENSED") { "Green" } else { "Yellow" }
        Write-Host ""
        Write-Host "Lisensi    : $($lic.Nama)"
        Write-Host "Status     : $($lic.Status)" -ForegroundColor $color
        Write-Host "5 digit key: $($lic.Key)"
        Write-Host "Sisa grace : $($lic.Sisa)"
    }
}

function Get-OfficeInfo {
    $configKeys = @(
        "HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration",
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\ClickToRun\Configuration"
    )
    foreach ($key in $configKeys) {
        if (Test-Path $key) {
            $cfg = Get-ItemProperty -Path $key -ErrorAction SilentlyContinue
            if ($cfg.ProductReleaseIds) {
                Write-Host "Produk Office : $($cfg.ProductReleaseIds)"
                Write-Host "Versi         : $($cfg.VersionToReport)"
                Write-Host "Platform      : $($cfg.Platform)"
                break
            }
        }
    }
}

function Show-WindowsStatus {
    Show-Header
    Write-Host "[ WINDOWS LICENSE STATUS ]" -ForegroundColor Yellow
    try {
        $os = Get-CimInstance Win32_OperatingSystem
        Write-Host "Windows       : $($os.Caption)"
        Write-Host "Build         : $($os.BuildNumber)"
    } catch {
        Write-Host "Informasi Windows tidak dapat dibaca."
    }

    Write-Host ""
    Write-Host "Status aktivasi (slmgr /xpr):" -ForegroundColor Cyan
    & cscript.exe //nologo "$env:windir\system32\slmgr.vbs" /xpr
    Write-Host ""
    Write-Host "Informasi lisensi (slmgr /dli):" -ForegroundColor Cyan
    & cscript.exe //nologo "$env:windir\system32\slmgr.vbs" /dli
    Pause-Tool
}

function Show-OfficeStatus {
    Show-Header
    Write-Host "[ OFFICE LICENSE STATUS ]" -ForegroundColor Yellow
    Get-OfficeInfo
    $paths = @(Get-OfficeOsppPaths)
    if ($paths.Count -eq 0) {
        Write-Host ""
        Write-Host "OSPP.VBS tidak ditemukan pada lokasi Office umum." -ForegroundColor Yellow
        Write-Host "Buka Word > File > Account untuk melihat status aktivasi."
    } else {
        # Satu OSPP sudah cukup per versi; folder ganda hanya mengulang hasil yang sama
        $perVersion = $paths | Group-Object { Split-Path (Split-Path $_ -Parent) -Leaf }
        foreach ($group in $perVersion) {
            $path = $group.Group[0]
            Write-Host ""
            Write-Host "Lokasi: $path" -ForegroundColor Cyan
            Show-OsppSummary $path

            # Lisensi Microsoft 365 (akun) tidak terbaca oleh OSPP
            $vnext = Join-Path (Split-Path $path -Parent) "vnextdiag.ps1"
            if (Test-Path $vnext) {
                Write-Host ""
                Write-Host "Lisensi berbasis akun (vnextdiag):" -ForegroundColor Cyan
                & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $vnext -action list
            }
        }
        Write-Host ""
        Write-Host "Catatan: untuk Microsoft 365, cek juga Word > File > Account."
    }
    Pause-Tool
}

function Read-ProductKey {
    param([string]$ProductName)
    Write-Host ""
    Write-Host "Masukkan product key $ProductName (25 karakter)." -ForegroundColor Yellow
    Write-Host "Key dipakai hanya untuk perintah aktivasi dan tidak disimpan oleh tool."
    $key = Read-Host "Product key"
    $key = ($key -replace '[^A-Za-z0-9]', '').ToUpperInvariant()
    if ($key.Length -ne 25) {
        Write-Host "Format key tidak valid. Pastikan berisi 25 karakter." -ForegroundColor Red
        return $null
    }
    return ($key -replace '(.{5})(?=.)','$1-')
}

function Activate-Windows {
    Show-Header
    Write-Host "[ AKTIVASI WINDOWS - RETAIL / MAK ]" -ForegroundColor Yellow
    Write-Host "Gunakan hanya key asli yang cocok dengan edisi Windows terpasang."
    Write-Host "MAK hanya berlaku untuk lisensi volume yang sesuai."
    $key = Read-ProductKey "Windows"
    if (-not $key) { Pause-Tool; return }

    Write-Host ""
    $confirm = Read-Host "Lanjut pasang key dan mencoba aktivasi online? (Y/N)"
    if ($confirm -notmatch '^(Y|YES)$') { return }

    Write-Host ""
    Write-Host "Memasang product key..." -ForegroundColor Cyan
    & cscript.exe //nologo "$env:windir\system32\slmgr.vbs" /ipk $key
    Write-Host ""
    Write-Host "Meminta aktivasi ke server Microsoft..." -ForegroundColor Cyan
    & cscript.exe //nologo "$env:windir\system32\slmgr.vbs" /ato
    Write-Log "AKTIVASI WINDOWS dijalankan (...$($key.Substring($key.Length - 5)))"
    Write-Host ""
    Write-Host "Hasil akhir:" -ForegroundColor Cyan
    & cscript.exe //nologo "$env:windir\system32\slmgr.vbs" /xpr
    Pause-Tool
}

function Activate-Office {
    Show-Header
    Write-Host "[ AKTIVASI OFFICE - MAK / VOLUME ]" -ForegroundColor Yellow
    Write-Host "Fitur ini hanya untuk Office volume yang mendukung OSPP.VBS."
    Write-Host "Office Retail dan Microsoft 365 umumnya harus diaktifkan melalui akun / alur resmi Microsoft."
    $paths = @(Get-OfficeOsppPaths)
    if ($paths.Count -eq 0) {
        Write-Host ""
        Write-Host "OSPP.VBS tidak ditemukan. Aktivasi key melalui tool ini tidak tersedia."
        Write-Host "Untuk Retail: buka Word > File > Account, lalu sign in atau redeem key di setup.office.com."
        Pause-Tool
        return
    }

    $path = $paths[0]
    Write-Host ""
    Write-Host "OSPP ditemukan: $path" -ForegroundColor Green
    $key = Read-ProductKey "Office"
    if (-not $key) { Pause-Tool; return }

    Write-Host ""
    $confirm = Read-Host "Lanjut memasang key Office dan mencoba aktivasi? (Y/N)"
    if ($confirm -notmatch '^(Y|YES)$') { return }

    Write-Host ""
    Set-OfficeKey $path $key
    Pause-Tool
}

function Show-RetailHelp {
    Show-Header
    Write-Host "[ PANDUAN OFFICE RETAIL / MICROSOFT 365 ]" -ForegroundColor Yellow
    Write-Host "1. Buka Word atau aplikasi Office lainnya."
    Write-Host "2. Pilih File > Account."
    Write-Host "3. Sign in dengan akun Microsoft pemilik lisensi, atau pilih Change Product Key jika tersedia."
    Write-Host "4. Untuk key baru yang belum diredeem, gunakan https://setup.office.com/"
    Write-Host ""
    Write-Host "Jangan berikan password atau product key kepada teknisi yang tidak dipercaya."
    Pause-Tool
}

function Remove-OfficeKey {
    Show-Header
    Write-Host "[ HAPUS KEY OFFICE ]" -ForegroundColor Yellow
    $paths = @(Get-OfficeOsppPaths)
    if ($paths.Count -eq 0) {
        Write-Host "OSPP.VBS tidak ditemukan."
        Pause-Tool
        return
    }
    $path = $paths[0]
    Write-Host "Status key Office saat ini:" -ForegroundColor Cyan
    $status = & cscript.exe //nologo $path /dstatusall 2>&1
    $status | ForEach-Object { Write-Host $_ }
    $last5 = Read-Host "Masukkan 5 karakter terakhir key yang ingin dihapus"
    $last5 = ($last5 -replace '[^A-Za-z0-9]', '').ToUpperInvariant()
    if ($last5.Length -ne 5) {
        Write-Host "Harus tepat 5 karakter." -ForegroundColor Red
        Pause-Tool
        return
    }
    $confirm = Read-Host "Yakin menghapus key Office dengan suffix $last5? (Y/N)"
    if ($confirm -match '^(Y|YES)$') {
        & cscript.exe //nologo $path "/unpkey:$last5"
        Write-Log "HAPUS KEY OFFICE dijalankan (...$last5)"
        & cscript.exe //nologo $path /dstatusall
    }
    Pause-Tool
}

function Remove-WindowsKey {
    Show-Header
    Write-Host "[ HAPUS KEY WINDOWS ]" -ForegroundColor Yellow
    Write-Host "Peringatan: tindakan ini menghapus product key yang terpasang dan dapat membuat Windows tidak aktif."
    $confirm = Read-Host "Ketik HAPUS untuk mengonfirmasi"
    if ($confirm -ceq "HAPUS") {
        & cscript.exe //nologo "$env:windir\system32\slmgr.vbs" /upk
        Write-Host "Perintah penghapusan key telah dijalankan."
        Write-Log "HAPUS KEY WINDOWS dijalankan"
    } else {
        Write-Host "Dibatalkan."
    }
    Pause-Tool
}

function Export-Report {
    Show-Header
    Write-Host "[ EXPORT LAPORAN ]" -ForegroundColor Yellow
    $pelanggan = Read-Host "Nama pelanggan (boleh kosong)"
    $teknisi = Read-Host "Nama teknisi (boleh kosong)"
    Write-Host "Mengumpulkan data..." -ForegroundColor Cyan

    $os = Get-CimInstance Win32_OperatingSystem -ErrorAction SilentlyContinue
    $pc = Get-CimInstance Win32_ComputerSystem -ErrorAction SilentlyContinue
    $bios = Get-CimInstance Win32_BIOS -ErrorAction SilentlyContinue

    $info = [ordered]@{
        "Tanggal cek"   = Get-Date -Format "yyyy-MM-dd HH:mm"
        "Pelanggan"     = $pelanggan
        "Teknisi"       = $teknisi
        "Nama PC"       = $env:COMPUTERNAME
        "Merek / Model" = "$($pc.Manufacturer) $($pc.Model)"
        "Serial number" = $bios.SerialNumber
        "Windows"       = "$($os.Caption) (build $($os.BuildNumber))"
    }

    $statusText = @{ 0 = "Unlicensed"; 1 = "Licensed"; 2 = "OOB Grace"; 3 = "OOT Grace"; 4 = "Non-Genuine Grace"; 5 = "Notification"; 6 = "Extended Grace" }
    $win = @(Get-CimInstance SoftwareLicensingProduct -Filter "ApplicationID='55c92734-d682-4d71-983e-d6ec3f16059f' AND PartialProductKey IS NOT NULL" -ErrorAction SilentlyContinue)
    if ($win.Count -eq 0) {
        $info["Lisensi Windows"] = "Tidak terbaca / tidak ada key terpasang"
    } else {
        $info["Lisensi Windows"] = ($win | ForEach-Object { "$($statusText[[int]$_.LicenseStatus]) (key ...$($_.PartialProductKey), $($_.Description))" }) -join "; "
    }

    $office = @()
    $paths = @(Get-OfficeOsppPaths)
    if ($paths.Count -eq 0) {
        $office += "OSPP.VBS tidak ditemukan. Cek manual di Word > File > Account."
    } else {
        foreach ($group in ($paths | Group-Object { Split-Path (Split-Path $_ -Parent) -Leaf })) {
            $path = $group.Group[0]
            $raw = & cscript.exe //nologo $path /dstatus 2>&1 | ForEach-Object { "$_" }
            $list = @(ConvertFrom-OsppStatus $raw)
            if ($list.Count -eq 0) { $office += "$($group.Name): tidak ada lisensi terbaca oleh OSPP." }
            foreach ($lic in $list) {
                $office += "$($lic.Nama) | $($lic.Status) | key: $($lic.Key) | sisa grace: $($lic.Sisa)"
            }
            $vnext = Join-Path (Split-Path $path -Parent) "vnextdiag.ps1"
            if (Test-Path $vnext) {
                $office += "Lisensi berbasis akun (vnextdiag):"
                $office += & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $vnext -action list 2>&1 | ForEach-Object { "$_" }
            }
        }
    }

    $text = @("LAPORAN PENGECEKAN - FizoTeknisi", "")
    $text += $info.Keys | ForEach-Object { "{0,-16}: {1}" -f $_, $info[$_] }
    $text += @("", "LISENSI OFFICE") + $office

    $enc = { param($v) [System.Net.WebUtility]::HtmlEncode("$v") }
    $rows = ($info.Keys | ForEach-Object { "<tr><th>$(& $enc $_)</th><td>$(& $enc $info[$_])</td></tr>" }) -join "`n"
    $officeHtml = & $enc ($office -join "`n")
    $html = @"
<!DOCTYPE html>
<html lang="id"><head><meta charset="utf-8"><title>Laporan FizoTeknisi</title>
<style>body{font-family:Segoe UI,Arial,sans-serif;max-width:800px;margin:24px auto;padding:0 16px}
table{border-collapse:collapse;width:100%}th,td{border:1px solid #ccc;padding:6px 10px;text-align:left;vertical-align:top}
th{width:160px;background:#f3f3f3}pre{white-space:pre-wrap;border:1px solid #ccc;padding:10px}</style></head>
<body><h1>Laporan Pengecekan - FizoTeknisi</h1>
<table>
$rows
</table>
<h2>Lisensi Office</h2>
<pre>$officeHtml</pre>
</body></html>
"@

    try {
        $dir = Join-Path ([Environment]::GetFolderPath("Desktop")) "Laporan FizoTeknisi"
        New-Item -ItemType Directory -Path $dir -Force -ErrorAction Stop | Out-Null
        $base = Join-Path $dir ("{0}_{1}" -f $env:COMPUTERNAME, (Get-Date -Format "yyyyMMdd-HHmmss"))
        $text | Out-File -FilePath "$base.txt" -Encoding UTF8 -ErrorAction Stop
        $html | Out-File -FilePath "$base.html" -Encoding UTF8 -ErrorAction Stop
        Write-Host ""
        Write-Host "Laporan tersimpan:" -ForegroundColor Green
        Write-Host "$base.txt"
        Write-Host "$base.html"
    } catch {
        Write-Host "Gagal menyimpan laporan: $($_.Exception.Message)" -ForegroundColor Red
    }
    Pause-Tool
}

function Remove-ToolFiles {
    Show-Header
    Write-Host "[ HAPUS FILE TOOL DARI PC INI ]" -ForegroundColor Yellow
    Write-Host "File script: $PSCommandPath"
    Write-Host "Lisensi Windows/Office tidak diubah."
    $confirm = Read-Host "Hapus file script ini lalu keluar? (Y/N)"
    if ($confirm -notmatch '^(Y|YES)$') { return $false }

    $dir = Join-Path ([Environment]::GetFolderPath("Desktop")) "Laporan FizoTeknisi"
    if (Test-Path -LiteralPath $dir) {
        Write-Host "Folder laporan: $dir"
        $also = Read-Host "Hapus juga laporan PC ini? (Y/N)"
        if ($also -match '^(Y|YES)$') {
            Get-ChildItem -LiteralPath $dir -File |
                Where-Object { $_.Name -like "$($env:COMPUTERNAME)_*" -and $_.Extension -in ".txt", ".html" } |
                Remove-Item -Force
            if (-not (Get-ChildItem -LiteralPath $dir -Force)) { Remove-Item -LiteralPath $dir -Force }
        }
    }

    try {
        Remove-Item -LiteralPath $PSCommandPath -Force -ErrorAction Stop
        Write-Host "File script sudah dihapus." -ForegroundColor Green
    } catch {
        Write-Host "Gagal menghapus: $($_.Exception.Message)" -ForegroundColor Red
    }
    Start-Sleep -Seconds 2
    return $true
}

function New-OdtXml {
    param([string[]]$ProductIds, [string]$Channel, [string]$Bit, [string]$Language)
    # Visio/Project selalu English: paket id-id pernah gagal (error 30053-44)
    $items = ($ProductIds | ForEach-Object {
        $lang = if ($_ -match '^(Visio|Project)') { "en-us" } else { $Language }
        "    <Product ID=`"$_`">`n      <Language ID=`"$lang`" />`n    </Product>"
    }) -join "`n"
    return @"
<Configuration>
  <Add OfficeClientEdition="$Bit" Channel="$Channel">
$items
  </Add>
  <Display Level="Full" AcceptEULA="FALSE" />
</Configuration>
"@
}

function Invoke-Odt {
    # Unduh setup.exe resmi, verifikasi, lalu jalankan dengan XML yang diberikan
    param([string]$XmlText)
    $work = Join-Path $env:TEMP "FizoODT"
    New-Item -ItemType Directory -Path $work -Force -ErrorAction Stop | Out-Null
    $setup = Join-Path $work "setup.exe"
    Write-Host "Mengunduh Office Deployment Tool dari Microsoft..." -ForegroundColor Cyan
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $ProgressPreference = "SilentlyContinue"
    Invoke-WebRequest -Uri "https://officecdn.microsoft.com/pr/wsus/setup.exe" -OutFile $setup -UseBasicParsing -ErrorAction Stop

    $sig = Get-AuthenticodeSignature -FilePath $setup
    if ($sig.Status -ne "Valid" -or $sig.SignerCertificate.Subject -notmatch 'O=Microsoft Corporation') {
        throw "Tanda tangan digital setup.exe tidak valid. Dibatalkan."
    }
    $xml = Join-Path $work "configuration.xml"
    $XmlText | Set-Content -LiteralPath $xml -Encoding ASCII
    Write-Host "Menjalankan Office Deployment Tool. Jangan tutup jendela ini..." -ForegroundColor Cyan
    $proc = Start-Process -FilePath $setup -ArgumentList "/configure `"$xml`"" -Wait -PassThru -ErrorAction Stop
    return $proc.ExitCode
}

function Get-InstalledOffice {
    $keys = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*",
            "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*"
    Get-ItemProperty -Path $keys -ErrorAction SilentlyContinue |
        Where-Object {
            $_.DisplayName -match '^Microsoft (Office (Professional|Standard|Home|Enterprise|Ultimate|Small Business|Visio|Project|LTSC|20\d\d)|365|Visio|Project)' -and
            $_.DisplayName -notmatch 'MUI|Proof|Viewer|Update|Runtime|Component' -and
            $_.UninstallString -and $_.SystemComponent -ne 1
        } |
        ForEach-Object {
            [pscustomobject]@{
                Nama    = $_.DisplayName
                Versi   = $_.DisplayVersion
                Tipe    = if ($_.UninstallString -match 'OfficeClickToRun') { "Click-to-Run" } else { "MSI" }
                Perintah = $_.UninstallString
            }
        } | Sort-Object Nama -Unique
}

function Get-C2RIds {
    $key = "HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration"
    $cfg = Get-ItemProperty -Path $key -ErrorAction SilentlyContinue
    return @("$($cfg.ProductReleaseIds)" -split ',' | Where-Object { $_ })
}

function Get-RemovableOffice {
    # Satu baris per produk: Office, Visio, dan Project terpisah
    $c2r = [ordered]@{}
    $msi = @()
    foreach ($app in @(Get-InstalledOffice)) {
        if ($app.Tipe -eq "MSI") {
            $msi += [pscustomobject]@{ Nama = $app.Nama; Tipe = "MSI"; Id = ""; Bahasa = @(); Perintah = $app.Perintah }
        } elseif ($app.Perintah -match 'productstoremove=(\w+?)\.16_([a-z]{2,3}(-\w+)+?)_') {
            $id = $Matches[1]; $lang = $Matches[2]
            if (-not $c2r.Contains($id)) {
                $c2r[$id] = [pscustomobject]@{ Nama = $app.Nama; Tipe = "Click-to-Run"; Id = $id; Bahasa = @(); Perintah = "" }
            }
            $c2r[$id].Bahasa += $lang
        }
    }
    return @(@($c2r.Values) + $msi)
}

function New-RemoveXml {
    param($Apps)
    $items = foreach ($app in $Apps) {
        $langs = ($app.Bahasa | Select-Object -Unique | ForEach-Object { "      <Language ID=`"$_`" />" }) -join "`n"
        "    <Product ID=`"$($app.Id)`">`n$langs`n    </Product>"
    }
    return "<Configuration>`n  <Remove>`n$($items -join "`n")`n  </Remove>`n  <Display Level=`"Full`" />`n</Configuration>"
}

function Test-OfficeRunning {
    $run = @(Get-Process -Name winword, excel, powerpnt, outlook, onenote, msaccess, mspub, visio, winproj -ErrorAction SilentlyContinue)
    if ($run.Count -eq 0) { return $false }
    Write-Host "Tutup dulu: $(($run | ForEach-Object { $_.Name } | Select-Object -Unique) -join ', ')" -ForegroundColor Red
    return $true
}

function Reset-OfficeCache {
    # Untuk kasus akun/lisensi lama masih tampil di File > Account
    Write-Host ""
    Write-Host "[ RESET CACHE AKUN & LISENSI OFFICE ]" -ForegroundColor Yellow
    Write-Host "Profil Windows yang dibersihkan: $env:USERNAME" -ForegroundColor Yellow
    Write-Host "Pastikan itu akun yang dipakai pelanggan. Pelanggan harus login/aktivasi ulang."
    Write-Host "Pastikan dia tahu email dan password akunnya."
    if (Test-OfficeRunning) { return }
    if ((Read-Host "Ketik RESET untuk konfirmasi") -cne "RESET") { return }

    $stamp = Get-Date -Format "yyyyMMdd-HHmmss"
    $failed = 0
    $folders = "Microsoft\Office\Licenses", "Microsoft\Office\16.0\Licensing", "Microsoft\OneAuth", "Microsoft\IdentityCache"
    foreach ($rel in $folders) {
        $dir = Join-Path $env:LOCALAPPDATA $rel
        if (-not (Test-Path -LiteralPath $dir)) { continue }
        try {
            # Diganti nama, bukan dihapus, supaya bisa dikembalikan
            Rename-Item -LiteralPath $dir -NewName "$(Split-Path $dir -Leaf).bak-$stamp" -ErrorAction Stop
            Write-Host "[OK] $rel" -ForegroundColor Green
        } catch {
            $failed++
            Write-Host "[GAGAL] $rel : $($_.Exception.Message)" -ForegroundColor Red
        }
    }

    $identity = "HKCU:\Software\Microsoft\Office\16.0\Common\Identity"
    if (Test-Path $identity) {
        $backup = Join-Path $env:TEMP "OfficeIdentity-$stamp.reg"
        & reg.exe export "HKCU\Software\Microsoft\Office\16.0\Common\Identity" $backup /y | Out-Null
        if ($LASTEXITCODE -eq 0) {
            try {
                Remove-Item -Path $identity -Recurse -Force -ErrorAction Stop
                Write-Host "[OK] Data akun di registry (backup: $backup)" -ForegroundColor Green
            } catch {
                $failed++
                Write-Host "[GAGAL] Registry: $($_.Exception.Message)" -ForegroundColor Red
            }
        } else {
            $failed++
            Write-Host "[GAGAL] Backup registry gagal, data akun tidak dihapus." -ForegroundColor Red
        }
    }
    Write-Log "RESET CACHE OFFICE ($env:USERNAME): $failed gagal"
    Write-Host "Selesai. Restart PC, lalu buka Word > File > Account."
}

function Invoke-OfficeScrub {
    # Opsi terakhir: alat uninstall resmi Microsoft (Get Help command line)
    Write-Host ""
    Write-Host "[ BERSIHKAN TOTAL - OPSI TERAKHIR ]" -ForegroundColor Red
    Write-Host "SEMUA Office di PC ini akan dihapus. Backup data Outlook dulu."
    Write-Host "Siapkan lisensi pelanggan untuk install ulang."
    if (Test-OfficeRunning) { return }
    if ((Read-Host "Ketik BERSIHKAN untuk konfirmasi") -cne "BERSIHKAN") { return }

    try {
        $work = Join-Path $env:TEMP "FizoScrub-$(Get-Date -Format 'yyyyMMdd-HHmmss')"
        New-Item -ItemType Directory -Path $work -ErrorAction Stop | Out-Null
        $zip = Join-Path $work "gethelp.zip"
        Write-Host "Mengunduh alat dari Microsoft..." -ForegroundColor Cyan
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        $ProgressPreference = "SilentlyContinue"
        Invoke-WebRequest -Uri "https://aka.ms/SaRA_EnterpriseVersionFiles" -OutFile $zip -UseBasicParsing -ErrorAction Stop
        Expand-Archive -LiteralPath $zip -DestinationPath $work -ErrorAction Stop
        $exe = Get-ChildItem -Path $work -Filter "GetHelpCmd.exe" -Recurse | Select-Object -First 1
        if (-not $exe) { throw "GetHelpCmd.exe tidak ada di file unduhan." }
        $sig = Get-AuthenticodeSignature -FilePath $exe.FullName
        if ($sig.Status -ne "Valid" -or $sig.SignerCertificate.Subject -notmatch 'O=Microsoft Corporation') {
            throw "Tanda tangan digital tidak valid. Dibatalkan."
        }
        Write-Host "Membersihkan Office. Bisa lama, jangan tutup jendela ini..." -ForegroundColor Cyan
        & $exe.FullName -S OfficeScrubScenario -AcceptEula -OfficeVersion All
        $code = $LASTEXITCODE
        $left = @(Get-InstalledOffice)
        if ($code -eq 0 -and $left.Count -eq 0) {
            Write-Host "[BERHASIL] Office sudah dibersihkan. Restart PC." -ForegroundColor Green
        } else {
            Write-Host "[BELUM BERSIH] kode $code. Restart PC lalu scan lagi." -ForegroundColor Red
            $left | ForEach-Object { Write-Host " - $($_.Nama)" }
        }
        Write-Log "BERSIHKAN TOTAL: kode $code, sisa $($left.Count) produk"
    } catch {
        Write-Host "Gagal: $($_.Exception.Message)" -ForegroundColor Red
        Write-Log "BERSIHKAN TOTAL gagal dijalankan"
    }
}

function Uninstall-Office {
    Show-Header
    Write-Host "[ DETEKSI & UNINSTALL OFFICE ]" -ForegroundColor Yellow
    $list = @(Get-RemovableOffice)
    if ($list.Count -eq 0) {
        Write-Host "Tidak ada Office / Visio / Project yang terdeteksi."
    }
    for ($i = 0; $i -lt $list.Count; $i++) {
        Write-Host " [$($i + 1)] $($list[$i].Nama) | $($list[$i].Tipe)"
    }
    Write-Host " [A] Hapus semua yang Click-to-Run"
    Write-Host " [B] Bersihkan total (opsi terakhir, untuk yang nyangkut/rusak)"
    Write-Host " [C] Reset cache akun & lisensi (akun lama masih tampil)"
    Write-Host " [0] Batal"
    Write-Host ""
    Write-Host "Tutup semua aplikasi Office. Backup data Outlook dan pastikan lisensi/akun pelanggan tersedia." -ForegroundColor Yellow
    $answer = Read-Host "Pilih nomor (boleh lebih dari satu, contoh: 1,3)"

    if ($answer -eq "B") { Invoke-OfficeScrub; Pause-Tool; return }
    if ($answer -eq "C") { Reset-OfficeCache; Pause-Tool; return }

    if ($answer -eq "A") {
        $chosen = @($list | Where-Object { $_.Tipe -ne "MSI" })
    } else {
        $numbers = @($answer -split '[,\s]+' | Where-Object { $_ } | Select-Object -Unique)
        $bad = @($numbers | Where-Object { $_ -notmatch '^[1-9]\d?$' -or [int]$_ -gt $list.Count })
        if ($numbers.Count -eq 0 -or $bad.Count -gt 0) { return }
        $chosen = @($numbers | ForEach-Object { $list[[int]$_ - 1] })
    }
    if ($chosen.Count -eq 0) { return }

    Write-Host ""
    $chosen | ForEach-Object { Write-Host "Akan dihapus: $($_.Nama)" }
    if ((Read-Host "Ketik HAPUS untuk konfirmasi") -cne "HAPUS") { return }

    try {
        $apps = @($chosen | Where-Object { $_.Tipe -ne "MSI" })
        if ($apps.Count -gt 0) {
            $code = Invoke-Odt (New-RemoveXml $apps)
            if ($code -ne 0) { Write-Host "ODT mengembalikan kode error $code." -ForegroundColor Red }
        }
        foreach ($app in ($chosen | Where-Object { $_.Tipe -eq "MSI" })) {
            Start-Process -FilePath "cmd.exe" -ArgumentList "/c `"$($app.Perintah)`"" -Wait
        }
    } catch {
        Write-Host "Gagal: $($_.Exception.Message)" -ForegroundColor Red
    }

    # Cek ulang apa yang benar-benar masih terpasang
    Write-Host ""
    Write-Host "HASIL UNINSTALL" -ForegroundColor Cyan
    $ids = @(Get-C2RIds)
    $names = @(Get-InstalledOffice | ForEach-Object { $_.Nama })
    foreach ($app in $chosen) {
        $still = if ($app.Tipe -eq "MSI") { $names -contains $app.Nama } else { $ids -contains $app.Id }
        if ($still) {
            Write-Host "[BELUM TERHAPUS] $($app.Nama) - restart PC lalu cek lagi." -ForegroundColor Red
            Write-Log "UNINSTALL BELUM TERHAPUS: $($app.Nama)"
        } else {
            Write-Host "[BERHASIL] $($app.Nama) sudah dihapus." -ForegroundColor Green
            Write-Log "UNINSTALL BERHASIL: $($app.Nama)"
        }
    }
    Pause-Tool
}

function Set-OfficeKey {
    param([string]$Path, [string]$Key)
    $out = (& cscript.exe //nologo $Path "/inpkey:$Key" 2>&1 | ForEach-Object { "$_" }) -join "`n"
    $last5 = $Key.Substring($Key.Length - 5)
    if ($out -notmatch 'key installation successful') {
        Write-Log "KEY OFFICE GAGAL dipasang (...$last5)"
        Write-Host ""
        if ($out -match '0xC004F069') {
            Write-Host "KEY TIDAK COCOK dengan produk Office yang terpasang." -ForegroundColor Red
        } elseif ($out -match '0xC004F050') {
            Write-Host "KEY TIDAK VALID. Cek lagi penulisannya." -ForegroundColor Red
        } else {
            Write-Host "Key gagal dipasang. Detail dari Office:" -ForegroundColor Red
            Write-Host ($out -replace [regex]::Escape($Key), "(key)")
        }
        return
    }
    Write-Host "Key terpasang. Mencoba aktivasi..." -ForegroundColor Cyan
    $act = (& cscript.exe //nologo $Path /act 2>&1 | ForEach-Object { "$_" }) -join "`n"
    Write-Host $act
    $hasil = if ($act -match 'activation successful') { "BERHASIL" } else { "GAGAL" }
    Write-Log "AKTIVASI OFFICE $hasil (...$last5)"
    Write-Host "Cek status tiap produk lewat menu 5." -ForegroundColor Cyan
}

function Get-ConflictingIds {
    # Produk terpasang yang beda tahun atau beda jenis (Retail/Volume) dari yang akan diinstall
    param([string[]]$Installed, [string]$New)
    $gen = { param($id) "$([regex]::Match($id, '2019|2021|2024').Value)-$([regex]::Match($id, 'Volume|Retail').Value)" }
    $target = & $gen $New
    return @($Installed | Where-Object { (& $gen $_) -ne $target })
}

function Test-M365AddOn {
    # True jika yang diinstall hanya Visio/Project 2021/2024 di atas Microsoft 365
    param([string[]]$Installed, [string[]]$New)
    if (-not ($Installed -match '^O365')) { return $false }
    if ($New | Where-Object { $_ -notmatch '^(Visio|Project)\w+(2021|2024)(Volume|Retail)$' }) { return $false }
    $others = @($Installed | Where-Object { $_ -notmatch '^O365' })
    return (@(Get-ConflictingIds $others $New[0]).Count -eq 0)
}

function Get-M365Setup {
    $cfg = Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration" -ErrorAction SilentlyContinue
    $channels = @{
        "492350f6-3a01-4f97-b9c0-c7c6ddf67d60" = "Current"
        "64256afe-f5d9-4f86-8936-8840a6a4f5be" = "CurrentPreview"
        "55336b82-a18d-4dd6-b5f6-9e5095c314a6" = "MonthlyEnterprise"
        "7ffbc6bf-bc32-4f92-8982-f9dd17fd3114" = "SemiAnnual"
    }
    $guid = ("$($cfg.CDNBaseUrl)" -split '/')[-1]
    [pscustomobject]@{
        Channel = $channels[$guid]
        Bit     = if ($cfg.Platform -eq "x86") { "32" } else { "64" }
        Build   = [int](("$($cfg.VersionToReport)" -split '\.')[2])
    }
}

function Install-Office {
    Show-Header
    Write-Host "[ INSTALL OFFICE - Office Deployment Tool ]" -ForegroundColor Yellow
    Write-Host "Pilih sesuai lisensi yang DIMILIKI pelanggan."
    $old = @(Get-InstalledOffice)
    if ($old.Count -gt 0) {
        Write-Host ""
        Write-Host "Sudah terpasang:" -ForegroundColor Yellow
        $old | ForEach-Object { Write-Host " - $($_.Nama) ($($_.Tipe))" }
        Write-Host "Jika beda generasi, uninstall dulu lewat menu 7."
    }

    Write-Host ""
    Write-Host " [1] Volume / LTSC (key MAK)"
    Write-Host " [2] Retail (beli satuan)"
    Write-Host " [3] Microsoft 365 (langganan)"
    Write-Host " [0] Batal"
    $gen = Read-Host "Pilih jenis lisensi"
    if ($gen -notin "1", "2", "3") { return }

    $year = ""
    if ($gen -ne "3") {
        $years = if ($gen -eq "1") { "2024", "2021", "2019" } else { "2024", "2021", "2019", "2016" }
        Write-Host ""
        Write-Host "Cek tahun di invoice, kartu/email pembelian, atau account.microsoft.com."
        for ($i = 0; $i -lt $years.Count; $i++) {
            $note = if ($years[$i] -eq "2024") { "" } else { "(dukungan Microsoft sudah berakhir)" }
            Write-Host " [$($i + 1)] $($years[$i]) $note"
        }
        Write-Host " [0] Batal"
        $pickYear = Read-Host "Pilih tahun"
        if ($pickYear -notmatch '^[1-9]$' -or [int]$pickYear -gt $years.Count) { return }
        $year = $years[[int]$pickYear - 1]
    }

    # Product ID versi 2016 tidak memakai angka tahun
    $tag = if ($year -eq "2016") { "" } else { $year }

    # Nama, Product ID, kelompok (maksimal satu per kelompok)
    switch ($gen) {
        "1" {
            $channel = "PerpetualVL$year"
            $menu = @(
                @("Office LTSC / Professional Plus $year", "ProPlus${year}Volume", "Office"),
                @("Office LTSC / Standard $year", "Standard${year}Volume", "Office"),
                @("Visio Professional $year", "VisioPro${year}Volume", "Visio"),
                @("Visio Standard $year", "VisioStd${year}Volume", "Visio"),
                @("Project Professional $year", "ProjectPro${year}Volume", "Project"),
                @("Project Standard $year", "ProjectStd${year}Volume", "Project")
            )
        }
        "2" {
            $channel = "Current"
            $homeId = if ($year -eq "2024") { "Home2024Retail" } else { "HomeStudent${tag}Retail" }
            $menu = @(
                @("Office Professional Plus $year", "ProPlus${tag}Retail", "Office"),
                @("Office Home & Business $year", "HomeBusiness${tag}Retail", "Office"),
                @("Office Home / Home & Student $year", $homeId, "Office"),
                @("Visio Professional $year", "VisioPro${tag}Retail", "Visio"),
                @("Project Professional $year", "ProjectPro${tag}Retail", "Project")
            )
        }
        "3" {
            $channel = "Current"
            $menu = @(
                @("Microsoft 365 Apps Business", "O365BusinessRetail", "Office"),
                @("Microsoft 365 E3/E5", "O365ProPlusRetail", "Office")
            )
        }
    }

    Write-Host ""
    for ($i = 0; $i -lt $menu.Count; $i++) { Write-Host " [$($i + 1)] $($menu[$i][0])" }
    $answer = Read-Host "Pilih nomor (boleh lebih dari satu, contoh: 1,3,5)"
    $numbers = @($answer -split '[,\s]+' | Where-Object { $_ } | Select-Object -Unique)
    $bad = @($numbers | Where-Object { $_ -notmatch '^\d$' -or [int]$_ -lt 1 -or [int]$_ -gt $menu.Count })
    if ($numbers.Count -eq 0 -or $bad.Count -gt 0) {
        Write-Host "Pilihan tidak valid." -ForegroundColor Red
        Pause-Tool
        return
    }
    $chosen = @($numbers | ForEach-Object { , $menu[[int]$_ - 1] })
    if ($chosen.Count -ne @($chosen | ForEach-Object { $_[2] } | Select-Object -Unique).Count) {
        Write-Host "Pilih maksimal satu Office, satu Visio, dan satu Project." -ForegroundColor Red
        Pause-Tool
        return
    }

    $bit = if ((Read-Host "Versi 32-bit atau 64-bit? (ENTER = 64)") -eq "32") { "32" } else { "64" }
    $language = if ((Read-Host "Bahasa: [1] English [2] Indonesia (ENTER = 1)") -eq "2") { "id-id" } else { "en-us" }
    Write-Host ""
    $chosen | ForEach-Object { Write-Host "Produk : $($_[0])" }
    Write-Host "Versi  : $bit-bit, $language"
    if ($language -ne "en-us" -and ($chosen | Where-Object { $_[2] -ne "Office" })) {
        Write-Host "Catatan: Visio/Project dipasang dalam English agar tidak gagal." -ForegroundColor Yellow
    }
    if ((Read-Host "Lanjut install? (Y/N)") -notmatch '^(Y|YES)$') { return }

    $ids = @($chosen | ForEach-Object { $_[1] })
    $conflict = @(Get-ConflictingIds @(Get-C2RIds) $ids[0])
    $installed = @(Get-C2RIds)
    if ($conflict.Count -gt 0 -and (Test-M365AddOn $installed $ids)) {
        $m365 = Get-M365Setup
        $minBuild = if ($ids -match '2024') { 17928 } else { 14326 }
        $problem = ""
        if (-not $m365.Channel) { $problem = "Update channel Microsoft 365 tidak dikenali." }
        elseif ($m365.Bit -ne $bit) { $problem = "Microsoft 365 terpasang $($m365.Bit)-bit. Pilih versi yang sama." }
        elseif ($m365.Build -lt $minBuild) { $problem = "Update Microsoft 365 dulu (File > Account > Update Options)." }
        if ($problem) {
            Write-Host "INSTALL DIBATALKAN: $problem" -ForegroundColor Red
            Write-Log "INSTALL DIBATALKAN: $problem"
            Pause-Tool
            return
        }
        Write-Host ""
        Write-Host "PERINGATAN: menambah Visio/Project di atas Microsoft 365 (channel $($m365.Channel))." -ForegroundColor Yellow
        Write-Host "Pastikan lisensi pelanggan memang untuk produk ini."
        if ((Read-Host "Tetap lanjut? (Y/N)") -notmatch '^(Y|YES)$') { return }
        $channel = $m365.Channel
        $conflict = @()
    }
    if ($conflict.Count -gt 0) {
        Write-Host ""
        Write-Host "INSTALL DIBATALKAN: masih ada versi lain yang terpasang:" -ForegroundColor Red
        $conflict | ForEach-Object { Write-Host " - $_" }
        Write-Host "Uninstall dulu, restart PC, lalu install lagi."
        Write-Log "INSTALL DIBATALKAN: bentrok dengan $($conflict -join ', ')"
        if ((Read-Host "Buka menu uninstall sekarang? (Y/N)") -match '^(Y|YES)$') { Uninstall-Office } else { Pause-Tool }
        return
    }

    try {
        $code = Invoke-Odt (New-OdtXml $ids $channel $bit $language)
        $now = @(Get-C2RIds)
        Write-Host ""
        Write-Host "HASIL INSTALL" -ForegroundColor Cyan
        foreach ($item in $chosen) {
            if ($now -contains $item[1]) {
                Write-Host "[BERHASIL] $($item[0]) terpasang." -ForegroundColor Green
                Write-Log "INSTALL BERHASIL: $($item[0]) $bit-bit $language"
            } else {
                Write-Host "[GAGAL] $($item[0]) belum terpasang." -ForegroundColor Red
                Write-Log "INSTALL GAGAL: $($item[0]) (kode $code)"
            }
        }
        if ($code -ne 0 -or @($ids | Where-Object { $now -notcontains $_ }).Count -gt 0) {
            Write-Host "Instalasi tidak lengkap (kode $code)." -ForegroundColor Red
            if ($code -eq 17004) {
                Write-Host "Cek: sisa Office lama / versi Microsoft Store, restart PC, internet, dan sisa disk C:."
                Write-Host "Log detail ada di folder: $env:TEMP"
            }
        } elseif ($gen -ne "1") {
            Write-Host "Instalasi selesai. Aktivasi lewat akun / setup.office.com (menu 9)." -ForegroundColor Green
        } else {
            $path = @(Get-OfficeOsppPaths)[0]
            if ($path) {
                foreach ($item in $chosen) {
                    Write-Host ""
                    if ((Read-Host "Masukkan key MAK untuk $($item[0]) sekarang? (Y/N)") -match '^(Y|YES)$') {
                        $key = Read-ProductKey $item[0]
                        if ($key) { Set-OfficeKey $path $key }
                    }
                }
            }
        }
    } catch {
        Write-Host "Gagal: $($_.Exception.Message)" -ForegroundColor Red
    }
    Pause-Tool
}

function Write-Log {
    # Catatan tindakan. Jangan pernah menulis product key lengkap di sini.
    param([string]$Message)
    try {
        $dir = Join-Path ([Environment]::GetFolderPath("Desktop")) "Laporan FizoTeknisi"
        New-Item -ItemType Directory -Path $dir -Force -ErrorAction Stop | Out-Null
        "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') | $Message" |
            Add-Content -LiteralPath (Join-Path $dir "$($env:COMPUTERNAME)_log.txt") -Encoding UTF8 -ErrorAction Stop
    } catch {
        Write-Host "Log tidak bisa ditulis: $($_.Exception.Message)" -ForegroundColor Yellow
    }
}

function Find-OfficeProduct {
    param([ValidateSet("Office", "Visio", "Project")][string]$Jenis)
    $all = @(Get-InstalledOffice)
    # Office versi Microsoft Store tidak muncul di daftar uninstall biasa
    $all += @(Get-AppxPackage -AllUsers -Name "Microsoft.Office.Desktop*" -ErrorAction SilentlyContinue |
        ForEach-Object { [pscustomobject]@{ Nama = "Office (Microsoft Store): $($_.Name)"; Versi = "$($_.Version)"; Tipe = "Store"; Perintah = "" } })
    switch ($Jenis) {
        "Visio"   { return @($all | Where-Object { $_.Nama -match 'Visio' }) }
        "Project" { return @($all | Where-Object { $_.Nama -match 'Project' }) }
        default   { return @($all | Where-Object { $_.Nama -notmatch 'Visio|Project' }) }
    }
}

function Show-ScanMenu {
    while ($true) {
        Show-Header
        Write-Host "[ SCAN APLIKASI TERPASANG ]" -ForegroundColor Yellow
        Write-Host " [1] Scan Office"
        Write-Host " [2] Scan Visio"
        Write-Host " [3] Scan Project"
        Write-Host " [0] Kembali"
        $pick = Read-Host "Pilih"
        if ($pick -eq "0") { return }
        $jenis = @{ "1" = "Office"; "2" = "Visio"; "3" = "Project" }[$pick]
        if (-not $jenis) { continue }

        Write-Host ""
        Write-Host "Memindai $jenis..." -ForegroundColor Cyan
        $found = @(Find-OfficeProduct $jenis)
        if ($found.Count -eq 0) {
            Write-Host "Tidak ditemukan $jenis yang terpasang." -ForegroundColor Green
            Write-Log "SCAN $jenis : tidak ditemukan"
            Pause-Tool
            continue
        }
        Write-Host "DITEMUKAN $($found.Count) $jenis terpasang:" -ForegroundColor Yellow
        foreach ($app in $found) {
            Write-Host " - $($app.Nama) | versi $($app.Versi) | $($app.Tipe)"
            Write-Log "SCAN $jenis : $($app.Nama) ($($app.Tipe))"
        }
        Write-Host ""
        Write-Host "Kalau mau install generasi lain, uninstall dulu supaya tidak bentrok."
        if (@($found | Where-Object { $_.Tipe -eq "Store" }).Count -gt 0) {
            Write-Host "Versi Store dihapus lewat Settings > Apps."
        }
        if ((Read-Host "Buka menu uninstall sekarang? (Y/N)") -match '^(Y|YES)$') { Uninstall-Office }
    }
}

function Show-PcInfo {
    Show-Header
    Write-Host "[ INFO PC ]" -ForegroundColor Yellow
    $os = Get-CimInstance Win32_OperatingSystem -ErrorAction SilentlyContinue
    $pc = Get-CimInstance Win32_ComputerSystem -ErrorAction SilentlyContinue
    $bios = Get-CimInstance Win32_BIOS -ErrorAction SilentlyContinue
    $cpu = @(Get-CimInstance Win32_Processor -ErrorAction SilentlyContinue)[0]
    $disk = Get-CimInstance Win32_LogicalDisk -Filter "DeviceID='$env:SystemDrive'" -ErrorAction SilentlyContinue

    Write-Host "Nama PC       : $env:COMPUTERNAME"
    Write-Host "Merek / Model : $($pc.Manufacturer) $($pc.Model)"
    Write-Host "Serial number : $($bios.SerialNumber)"
    Write-Host "Windows       : $($os.Caption) $($os.OSArchitecture) (build $($os.BuildNumber))"
    Write-Host "Processor     : $($cpu.Name)"
    if ($pc.TotalPhysicalMemory) {
        Write-Host "RAM           : $([math]::Round($pc.TotalPhysicalMemory / 1GB, 1)) GB"
    }
    if ($disk.Size) {
        $free = [math]::Round($disk.FreeSpace / 1GB, 1)
        $color = if ($free -lt 10) { "Red" } else { "Green" }
        Write-Host "Disk $env:SystemDrive       : $free GB kosong dari $([math]::Round($disk.Size / 1GB, 1)) GB" -ForegroundColor $color
        if ($free -lt 10) { Write-Host "Disk hampir penuh, install Office bisa gagal." -ForegroundColor Red }
    }
    foreach ($d in @(Get-PhysicalDisk -ErrorAction SilentlyContinue)) {
        Write-Host "Drive fisik   : $($d.FriendlyName) | $($d.MediaType) | $($d.HealthStatus)"
    }
    if ($os.LastBootUpTime) {
        $up = (Get-Date) - $os.LastBootUpTime
        Write-Host "Menyala sejak : $($up.Days) hari $($up.Hours) jam"
    }
    Pause-Tool
}

if (-not (Test-Admin)) {
    Write-Host "FizoTeknisi perlu dijalankan sebagai Administrator." -ForegroundColor Red
    Write-Host "Klik kanan PowerShell/CMD > Run as administrator, lalu jalankan script ini."
    Read-Host "Tekan ENTER untuk keluar" | Out-Null
    exit 1
}

:menu while ($true) {
    Show-Header
    Write-Host " WINDOWS" -ForegroundColor Cyan
    Write-Host "  [1]  Cek aktivasi Windows"
    Write-Host "  [2]  Aktivasi Windows (Retail / MAK)"
    Write-Host "  [3]  Hapus product key Windows"
    Write-Host ""
    Write-Host " OFFICE / VISIO / PROJECT" -ForegroundColor Cyan
    Write-Host "  [4]  Scan aplikasi terpasang"
    Write-Host "  [5]  Cek aktivasi"
    Write-Host "  [6]  Install (ODT)"
    Write-Host "  [7]  Uninstall"
    Write-Host "  [8]  Aktivasi key (MAK / Volume)"
    Write-Host "  [9]  Panduan Retail / Microsoft 365"
    Write-Host "  [10] Hapus product key"
    Write-Host ""
    Write-Host " LAINNYA" -ForegroundColor Cyan
    Write-Host "  [11] Export laporan (TXT + HTML)"
    Write-Host "  [12] Hapus file tool dari PC ini & keluar"
    Write-Host "  [13] Info PC"
    Write-Host "  [0]  Keluar"
    Write-Host ""
    $choice = Read-Host "Pilih menu"
    switch ($choice) {
        "1" { Show-WindowsStatus }
        "2" { Activate-Windows }
        "3" { Remove-WindowsKey }
        "4" { Show-ScanMenu }
        "5" { Show-OfficeStatus }
        "6" { Install-Office }
        "7" { Uninstall-Office }
        "8" { Activate-Office }
        "9" { Show-RetailHelp }
        "10" { Remove-OfficeKey }
        "11" { Export-Report }
        "12" { if (Remove-ToolFiles) { break menu } }
        "13" { Show-PcInfo }
        "0" { break menu }
        default { Write-Host "Pilihan tidak valid." -ForegroundColor Red; Start-Sleep -Seconds 1 }
    }
}
