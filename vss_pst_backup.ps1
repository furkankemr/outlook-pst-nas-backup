# ============================================================
# vss_pst_backup.ps1
#
# Aciklama : Outlook PST/OST dosyalarini VSS shadow copy ile
#            Restic kullanarak NAS SMB paylasimina
#            max compression + 7 gunluk versiyonlu yedekler.
#
# Destekler:
# - Outlook acikken PST/OST yedegi (VSS ile kilitli dosya sorunu yok)
# - VSS snapshot + temporary junction link
# - NAS erisebilirlik kontrolu (SSID bagimsiz, ping bazli)
# - Restic max compression (zstd)
# - Restic block-level deduplication
# - 7 gunluk versiyonlu snapshot saklama
# - BOM'suz UTF-8 log
# - Unicode / Turkce karakterli path destegi (.NET IO API)
# - Junction uzerinden degil dosya listesi ile backup (0 B sorunu yok)
#
# Gereksinimler:
# - restic.exe $ResticExe ile belirtilen yolda olmali
# - Admin PowerShell (VSS icin zorunlu)
# - NAS SMB paylasimi erisebilir olmali
#
# Kurulum:
# - Her cihaza kopyalandiginda sadece "AYARLAR" blogunu duzenle
# - Ilk calistirmada restic repo otomatik olarak baslatilir
# - Script UTF-8 BOM ile kaydedilmeli (Notepad: Farkli Kaydet > UTF-8 BOM)
# ============================================================


# ------------------------------------------------------------
# ENCODING - Script basinda tanimlanmali
# Turkce karakterli path ve cikti icin gerekli
# ------------------------------------------------------------

[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
[Console]::InputEncoding  = [System.Text.Encoding]::UTF8
$OutputEncoding           = [System.Text.Encoding]::UTF8

# ------------------------------------------------------------


# ------------------------------------------------------------
# AYARLAR - KURULUMDA DUZENLE
# ------------------------------------------------------------

# NAS paylasimindaki hedef klasor adi (kisi/cihaz bazli benzersiz olmali)
$NasKlasor = "userFolder"

# Bu PC'deki PST/OST dosyalarinin bulundugu klasor
# Turkce karakter iceren path'ler desteklenir
# Script UTF-8 BOM ile kaydedildiginde bu satirda Turkce karakter kullanilabilir
$OutlookPath = "C:\Users\KULLANICI\Documents\Outlook Dosyaları"

# Restic repository sifresi - kaybet = backup erisilemez
# Her cihaz icin farkli sifre kullanilabilir
# NOT: Bu sifreyi ayri bir yerde (sifre yoneticisi vb.) mutlaka sakla
$ResticPassword = "guclu-bir-sifre-yaziniz"

# Restic binary'sinin tam yolu
$ResticExe = "C:\backup_tools\restic.exe"

# Kac gunluk snapshot saklanacak
$RetentionDays = 7

# ------------------------------------------------------------


# ------------------------------------------------------------
# SABIT AYARLAR - DOKUNMA
# ------------------------------------------------------------

$NasIp    = "192.168.0.30"
$NasShare = "pst_backups"

# Restic repo her kullanici icin ayri klasorde tutulur
# Ornek: \\192.168.0.30\pst_backups\server_repo
$RepoPath = "\\$NasIp\$NasShare\${NasKlasor}_repo"

$LogFile      = "C:\backup_logs\pst_backup.log"
$tempLink     = "C:\shadow_outlook"

# Restic'e verilecek dosya listesi - ASCII path, encoding sorunu yok
$fileListPath = "C:\backup_logs\restic_files.txt"

# Restic environment degiskenleri - komut satirinda sifre girmemek icin
$env:RESTIC_REPOSITORY = $RepoPath
$env:RESTIC_PASSWORD   = $ResticPassword

# ------------------------------------------------------------


# ------------------------------------------------------------
# FONKSIYONLAR
# ------------------------------------------------------------

function Write-Log {
    param([string]$Message)
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $line = "$timestamp | $env:COMPUTERNAME | $env:USERNAME | $Message"
    # BOM'suz gercek UTF-8 ile yaz
    [System.IO.File]::AppendAllText(
        $LogFile,
        ($line + [System.Environment]::NewLine),
        [System.Text.Encoding]::UTF8
    )
}

function Test-NasReachable {
    return (
        Test-Connection `
            -ComputerName $NasIp `
            -Count 2 `
            -Quiet `
            -ErrorAction SilentlyContinue
    )
}

function Invoke-Cmd {
    # cmd.exe'yi Unicode encoding ile calistir
    # Boylece Turkce karakterli path'ler bozulmadan iletilir
    param([string]$Arguments)
    $processInfo = New-Object System.Diagnostics.ProcessStartInfo
    $processInfo.FileName               = "cmd.exe"
    $processInfo.Arguments              = "/c $Arguments"
    $processInfo.StandardOutputEncoding = [System.Text.Encoding]::Unicode
    $processInfo.StandardErrorEncoding  = [System.Text.Encoding]::Unicode
    $processInfo.RedirectStandardOutput = $true
    $processInfo.RedirectStandardError  = $true
    $processInfo.UseShellExecute        = $false
    $processInfo.CreateNoWindow         = $true
    $process = [System.Diagnostics.Process]::Start($processInfo)
    $process.WaitForExit()
    return $process.ExitCode
}

function Remove-ShadowLink {
    if ([System.IO.Directory]::Exists($tempLink)) {
        Invoke-Cmd "rmdir `"$tempLink`"" | Out-Null
        Write-Log "Shadow link temizlendi."
    }
}

function Remove-ShadowCopy {
    if ($script:shadow) {
        try {
            $script:shadow.Delete()
            Write-Log "Shadow copy temizlendi."
        }
        catch {
            Write-Log "UYARI: Shadow copy silinemedi: $_"
        }
    }
}

# ------------------------------------------------------------


# ------------------------------------------------------------
# LOG KLASORU
# ------------------------------------------------------------

# Test-Path ASCII path icin guvenli, log klasoru sabit Latin karakterli
if (-not (Test-Path "C:\backup_logs")) {
    New-Item -ItemType Directory -Path "C:\backup_logs" -Force | Out-Null
}

# ------------------------------------------------------------


# ============================================================
# ANA AKIS
# ============================================================

Write-Log "===== Backup baslatildi ====="
Write-Log "Repo   : $RepoPath"
Write-Log "Kaynak : $OutlookPath"


# ------------------------------------------------------------
# 1. RESTIC BINARY KONTROL
# ------------------------------------------------------------

# restic.exe path'i ASCII oldugu icin Test-Path burada guvenli
if (-not (Test-Path $ResticExe)) {
    Write-Log "HATA: restic.exe bulunamadi: $ResticExe"
    Write-Log "Indirme: https://github.com/restic/restic/releases"
    exit 1
}

$resticVersion = & $ResticExe version 2>&1
Write-Log "Restic version: $resticVersion"


# ------------------------------------------------------------
# 2. NAS KONTROL
# ------------------------------------------------------------

Write-Log "NAS kontrol ediliyor: $NasIp"

if (-not (Test-NasReachable)) {
    Write-Log "NAS erisilebilir degil. Cihaz ofis disinda veya NAS kapali. Script sonlandirildi."
    exit 0
}

Write-Log "NAS erisilebilir: $NasIp"


# ------------------------------------------------------------
# 3. KAYNAK KLASOR KONTROL
# ------------------------------------------------------------

# [System.IO.Directory]::Exists() .NET UTF-16 ile calisir
# Turkce karakterli path'lerde Test-Path yerine bunu kullan
if (-not [System.IO.Directory]::Exists($OutlookPath)) {
    Write-Log "HATA: Outlook klasoru bulunamadi: $OutlookPath"
    exit 1
}

Write-Log "Kaynak klasor dogrulandi: $OutlookPath"


# ------------------------------------------------------------
# 4. RESTIC REPO - INIT (ilk kurulumda otomatik, sonra atlar)
#
# "snapshots" komutu ile repo'nun var olup olmadigini test et.
# Repo yoksa restic "Fatal: unable to open config file" ile cikar
# ve exit code != 0 doner - bu durumda init calistirilir.
# ------------------------------------------------------------

& $ResticExe snapshots --quiet 2>&1 | Out-Null

if ($LASTEXITCODE -ne 0) {

    Write-Log "Restic repo bulunamadi, baslatiliyor: $RepoPath"

    if (-not [System.IO.Directory]::Exists($RepoPath)) {
        [System.IO.Directory]::CreateDirectory($RepoPath) | Out-Null
    }

    & $ResticExe init 2>&1 | ForEach-Object { Write-Log $_ }

    if ($LASTEXITCODE -ne 0) {
        Write-Log "HATA: Restic repo baslatılamadı. Exit code: $LASTEXITCODE"
        exit 1
    }

    Write-Log "Restic repo basariyla olusturuldu."
}
else {
    Write-Log "Restic repo dogrulandi: $RepoPath"
}


# ------------------------------------------------------------
# 5. VSS SHADOW COPY
# ------------------------------------------------------------

Write-Log "VSS shadow copy olusturuluyor..."

try {
    $drive        = $OutlookPath.Substring(0, 3)
    $wmiClass     = [WMICLASS]"root\cimv2:Win32_ShadowCopy"
    $shadowResult = $wmiClass.Create($drive, "ClientAccessible")
    $shadowId     = $shadowResult.ShadowID

    $script:shadow = Get-WmiObject Win32_ShadowCopy |
        Where-Object { $_.ID -eq $shadowId }

    if ($null -eq $script:shadow) {
        Write-Log "HATA: Shadow copy olusturulamadi."
        exit 1
    }

    Write-Log "Shadow device: $($script:shadow.DeviceObject)"
}
catch {
    Write-Log "HATA: VSS exception: $_"
    exit 1
}


# ------------------------------------------------------------
# 6. TEMP JUNCTION LINK OLUSTUR
# ------------------------------------------------------------

try {
    # Eski link varsa temizle
    if ([System.IO.Directory]::Exists($tempLink)) {
        Invoke-Cmd "rmdir `"$tempLink`"" | Out-Null
    }

    # Surucu harfi sonrasini al: "C:\Users\...\Outlook Dosyalari" -> "Users\...\Outlook Dosyalari"
    $relativePath = $OutlookPath.Substring(3)
    $shadowSource = "$($script:shadow.DeviceObject)\$relativePath"

    Write-Log "Shadow source: $shadowSource"

    # Invoke-Cmd ile Unicode encoding uzerinden cmd'ye ilet
    # Boylece Turkce karakterli shadowSource bozulmadan mklink'e gecilir
    $exitCode = Invoke-Cmd "mklink /j `"$tempLink`" `"$shadowSource`""

    if (-not [System.IO.Directory]::Exists($tempLink)) {
        Write-Log "HATA: Shadow link olusturulamadi. (mklink exit: $exitCode)"
        Remove-ShadowCopy
        exit 1
    }

    Write-Log "Shadow link olusturuldu: $tempLink"
}
catch {
    Write-Log "HATA: Symlink exception: $_"
    Remove-ShadowCopy
    exit 1
}


# ------------------------------------------------------------
# 7. PST/OST DOSYA LISTESİ OLUSTUR
#
# Restic'e junction path yerine gercek dosya path'lerini veriyoruz.
# Junction uzerinden backup alindiginda restic link'i kaydeder,
# icerik 0 B gelir. Dosya listesi ile her PST/OST path'i
# dogrudan restic'e iletilir, gercek icerik backup alinir.
#
# $tempLink ASCII path oldugu icin Get-ChildItem burada guvenli.
# PST dosyalarinin gercek path'i $tempLink uzerinden gorunur.
# ------------------------------------------------------------

Write-Log "PST/OST dosyalari taranıyor: $tempLink"

$pstFiles = Get-ChildItem -Path $tempLink -Recurse -Include "*.pst","*.ost" |
    Select-Object -ExpandProperty FullName

if ($null -eq $pstFiles -or $pstFiles.Count -eq 0) {
    Write-Log "UYARI: Hicbir PST/OST dosyasi bulunamadi: $tempLink"
    Remove-ShadowLink
    Remove-ShadowCopy
    exit 1
}

Write-Log "Bulunan dosya sayisi: $($pstFiles.Count)"
$pstFiles | ForEach-Object { Write-Log "  $_" }

# Dosya listesini UTF-8 ile yaz — restic --files-from UTF-8 okur
[System.IO.File]::WriteAllLines(
    $fileListPath,
    $pstFiles,
    [System.Text.Encoding]::UTF8
)

Write-Log "Dosya listesi olusturuldu: $fileListPath"


# ------------------------------------------------------------
# 8. RESTIC BACKUP
#
# Parametreler:
#   backup            : yedekleme komutu
#   --tag             : snapshot'a etiket - filtreleme icin kullanisli
#   --compression max : maksimum zstd compression (restic 0.14+)
#   --files-from      : backup alinacak dosyalarin listesi
#                       junction path yerine gercek dosya path'leri
#                       bu sayede snapshot 0 B sorunu ortadan kalkar
# ------------------------------------------------------------

Write-Log "Restic backup basliyor..."
Write-Log "Compression: max | Retention: $RetentionDays gun"

& $ResticExe backup `
    --tag "pst-backup" `
    --tag "$env:COMPUTERNAME" `
    --compression max `
    --files-from "$fileListPath" `
    2>&1 | ForEach-Object { Write-Log $_ }

$backupExit = $LASTEXITCODE

# Gecici dosya listesini temizle
if (Test-Path $fileListPath) {
    Remove-Item $fileListPath -Force -ErrorAction SilentlyContinue
}


# ------------------------------------------------------------
# 9. VSS CLEANUP - backup bitti, artik gerek yok
# ------------------------------------------------------------

Remove-ShadowLink
Remove-ShadowCopy


# ------------------------------------------------------------
# 10. BACKUP SONUC KONTROL
# ------------------------------------------------------------

if ($backupExit -ne 0) {
    Write-Log "HATA: Restic backup basarisiz. Exit code: $backupExit"
    exit 1
}

Write-Log "Restic backup tamamlandi."


# ------------------------------------------------------------
# 11. ESKI SNAPSHOTLARI TEMIZLE
#
# forget --keep-daily N : son N gun icinde alinan snapshot'lardan
#                         her gun icin en son 1 tanesini sakla,
#                         gerisini isaretle
# --prune               : isaretlenen snapshot'lara ait veri
#                         bloklarini fiziksel olarak diskten sil
# --tag "pst-backup"    : sadece bu tag'li snapshot'lara uygula,
#                         baska araclarin repo'suna dokunma
# ------------------------------------------------------------

Write-Log "Eski snapshotlar temizleniyor (son $RetentionDays gun korunuyor)..."

& $ResticExe forget `
    --tag "pst-backup" `
    --keep-daily $RetentionDays `
    --prune `
    2>&1 | ForEach-Object { Write-Log $_ }

if ($LASTEXITCODE -ne 0) {
    Write-Log "UYARI: Snapshot temizleme basarisiz. Exit code: $LASTEXITCODE"
}
else {
    Write-Log "Snapshot temizleme tamamlandi."
}


# ------------------------------------------------------------
# 12. MEVCUT SNAPSHOT OZETI
# ------------------------------------------------------------

Write-Log "--- Mevcut snapshotlar ---"

& $ResticExe snapshots `
    --tag "pst-backup" `
    2>&1 | ForEach-Object { Write-Log $_ }


# ------------------------------------------------------------
# 13. BITIS
# ------------------------------------------------------------

Write-Log "===== Backup tamamlandi ====="
Write-Log ""

exit 0