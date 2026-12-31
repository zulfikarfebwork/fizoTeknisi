# FizoTeknisi - Windows & Office License Checker
# Version: 1.3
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
    Write-Host "Memasang product key Office..." -ForegroundColor Cyan
    & cscript.exe //nologo $path "/inpkey:$key"
    Write-Host ""
    Write-Host "Meminta aktivasi Office..." -ForegroundColor Cyan
    & cscript.exe //nologo $path /act
    Write-Host ""
    Write-Host "Status lisensi Office:" -ForegroundColor Cyan
    & cscript.exe //nologo $path /dstatusall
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

if (-not (Test-Admin)) {
    Write-Host "FizoTeknisi perlu dijalankan sebagai Administrator." -ForegroundColor Red
    Write-Host "Klik kanan PowerShell/CMD > Run as administrator, lalu jalankan script ini."
    Read-Host "Tekan ENTER untuk keluar" | Out-Null
    exit 1
}

:menu while ($true) {
    Show-Header
    Write-Host " [1] Cek aktivasi Windows"
    Write-Host " [2] Cek aktivasi Office"
    Write-Host " [3] Aktivasi Windows (Retail / MAK)"
    Write-Host " [4] Aktivasi Office (MAK / Volume yang kompatibel)"
    Write-Host " [5] Panduan aktivasi Office Retail / Microsoft 365"
    Write-Host " [6] Hapus product key Office"
    Write-Host " [7] Hapus product key Windows"
    Write-Host " [8] Export laporan (TXT + HTML)"
    Write-Host " [9] Hapus file tool dari PC ini & keluar"
    Write-Host " [0] Keluar"
    Write-Host ""
    $choice = Read-Host "Pilih menu"
    switch ($choice) {
        "1" { Show-WindowsStatus }
        "2" { Show-OfficeStatus }
        "3" { Activate-Windows }
        "4" { Activate-Office }
        "5" { Show-RetailHelp }
        "6" { Remove-OfficeKey }
        "7" { Remove-WindowsKey }
        "8" { Export-Report }
        "9" { if (Remove-ToolFiles) { break menu } }
        "0" { break menu }
        default { Write-Host "Pilihan tidak valid." -ForegroundColor Red; Start-Sleep -Seconds 1 }
    }
}
