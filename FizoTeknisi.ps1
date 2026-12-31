# FizoTeknisi - Windows & Office License Checker
# Version: 1.0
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
    $paths = @(
        "$env:ProgramFiles\Microsoft Office\Office16\OSPP.VBS",
        "${env:ProgramFiles(x86)}\Microsoft Office\Office16\OSPP.VBS",
        "$env:ProgramFiles\Microsoft Office\root\Office16\OSPP.VBS",
        "${env:ProgramFiles(x86)}\Microsoft Office\root\Office16\OSPP.VBS"
    ) | Where-Object { $_ -and (Test-Path $_) }

    # Also search common Click-to-Run locations without scanning the whole disk.
    $candidates = @(
        "$env:ProgramFiles\Microsoft Office\root\Office16",
        "${env:ProgramFiles(x86)}\Microsoft Office\root\Office16",
        "$env:ProgramFiles\Microsoft Office\Office16",
        "${env:ProgramFiles(x86)}\Microsoft Office\Office16"
    )
    foreach ($dir in $candidates) {
        if ($dir -and (Test-Path $dir)) {
            $candidate = Join-Path $dir "OSPP.VBS"
            if ((Test-Path $candidate) -and ($paths -notcontains $candidate)) {
                $paths += $candidate
            }
        }
    }
    return @($paths | Select-Object -Unique)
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
    Write-Host ""

    Get-OfficeInfo
    $paths = Get-OfficeOsppPaths

    if ($paths.Count -eq 0) {
        Write-Host "OSPP.VBS tidak ditemukan." -ForegroundColor Yellow
        Write-Host "Periksa aktivasi melalui Word > File > Account."
        Pause-Tool
        return
    }

    $raw = & cscript.exe //nologo $paths[0] /dstatusall 2>&1 |
        Out-String

    $chunks = $raw -split '(?=SKU ID:)'
    $records = @()

    foreach ($chunk in $chunks) {
        if ($chunk -notmatch 'SKU ID:') { continue }

        $name = ""
        $desc = ""
        $status = ""
        $last5 = ""

        if ($chunk -match '(?im)^LICENSE NAME:\s*(.+)$') {
            $name = $Matches[1].Trim()
        }
        if ($chunk -match '(?im)^LICENSE DESCRIPTION:\s*(.+)$') {
            $desc = $Matches[1].Trim()
        }
        if ($chunk -match '(?im)^LICENSE STATUS:\s*---(.*?)---') {
            $status = $Matches[1].Trim().ToUpper()
        }
        if ($chunk -match '(?im)^Last 5 characters of installed product key:\s*(\w{5})') {
            $last5 = $Matches[1].Trim()
        }

        if ($status) {
            $records += [PSCustomObject]@{
                Name = $name
                Description = $desc
                Status = $status
                Last5 = $last5
            }
        }
    }

    $licensed = @($records | Where-Object Status -eq "LICENSED")
    $expired = @($records | Where-Object Status -eq "NOTIFICATIONS")
    $unlicensed = @($records | Where-Object Status -eq "UNLICENSED")

    Write-Host "===================================================="
    Write-Host "             HASIL PEMERIKSAAN OFFICE"
    Write-Host "===================================================="

    Write-Host ""
    if ($licensed.Count -gt 0) {
        Write-Host " STATUS LISENSI : OFFICE SUDAH AKTIF" -ForegroundColor Green
    } else {
        Write-Host " STATUS LISENSI : OFFICE BELUM AKTIF" -ForegroundColor Red
    }

    Write-Host ""
    Write-Host "SKU aktif             : $($licensed.Count)" -ForegroundColor Green
    Write-Host "Entri SKU tidak aktif : $($unlicensed.Count)" -ForegroundColor Gray
    Write-Host "Entri grace/notification: $($expired.Count)" -ForegroundColor Yellow

    if ($licensed.Count -gt 0) {
        Write-Host ""
        Write-Host "[ LISENSI AKTIF ]" -ForegroundColor Green

        foreach ($item in $licensed) {
            Write-Host "Produk      : $($item.Name)"
            Write-Host "Channel     : $($item.Description)"
            if ($item.Last5) {
                Write-Host "Product Key : XXXXX-$($item.Last5)"
            }
            Write-Host "Status      : LICENSED" -ForegroundColor Green
            Write-Host "----------------------------------------------------"
        }
    }

    Write-Host ""
    Write-Host "Tekan D untuk melihat detail seluruh SKU."
    Write-Host "Tekan ENTER untuk kembali ke menu."

    $choice = Read-Host "Pilihan"

    if ($choice -match '^[Dd]$') {
        Show-Header
        Write-Host "[ DETAIL SELURUH SKU OFFICE ]" -ForegroundColor Yellow

        foreach ($item in $records) {
            $color = switch ($item.Status) {
                "LICENSED" { "Green" }
                "NOTIFICATIONS" { "Yellow" }
                default { "Gray" }
            }

            Write-Host ""
            Write-Host "Produk  : $($item.Name)"
            Write-Host "Channel : $($item.Description)"
            Write-Host "Status  : $($item.Status)" -ForegroundColor $color

            if ($item.Last5) {
                Write-Host "Key     : XXXXX-$($item.Last5)"
            }
            Write-Host "----------------------------------------------------"
        }

        Read-Host "Tekan ENTER untuk kembali" | Out-Null
    }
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
    $paths = Get-OfficeOsppPaths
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
    $paths = Get-OfficeOsppPaths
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

if (-not (Test-Admin)) {
    Write-Host "FizoTeknisi perlu dijalankan sebagai Administrator." -ForegroundColor Red
    Write-Host "Klik kanan PowerShell/CMD > Run as administrator, lalu jalankan script ini."
    Read-Host "Tekan ENTER untuk keluar" | Out-Null
    exit 1
}

while ($true) {
    Show-Header
    Write-Host " [1] Cek aktivasi Windows"
    Write-Host " [2] Cek aktivasi Office"
    Write-Host " [3] Aktivasi Windows (Retail / MAK)"
    Write-Host " [4] Aktivasi Office (MAK / Volume yang kompatibel)"
    Write-Host " [5] Panduan aktivasi Office Retail / Microsoft 365"
    Write-Host " [6] Hapus product key Office"
    Write-Host " [7] Hapus product key Windows"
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
        "0" { break }
        default { Write-Host "Pilihan tidak valid." -ForegroundColor Red; Start-Sleep -Seconds 1 }
    }
}
