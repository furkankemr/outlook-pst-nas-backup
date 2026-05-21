# outlook-pst-nas-backup

Outlook PST/OST dosyalarını, Outlook açıkken bile VSS (Volume Shadow Copy) kullanarak NAS üzerine otomatik yedekleyen PowerShell aracı.

**Özellikler:**

- Outlook açık olsa bile dosya kilidi sorunu yaşanmaz (VSS)
- Restic ile block-level deduplication + max compression (zstd)
- 7 günlük versiyonlu snapshot — geri dönüş imkânı
- NAS erişilebilirlik kontrolü (ping bazlı, SSID bağımsız)
- Unicode / Türkçe karakterli path desteği
- BOM'suz UTF-8 log
- Her cihaz için bağımsız yapılandırma

---

## Nasıl Çalışır

```
[18:00 Task Scheduler]
        │
        ▼
  NAS ping kontrolü ──── Erişilemez → sessizce çık (ofis dışı)
        │
        ▼
  VSS Shadow Copy oluştur (Outlook açıkken kilitli PST'yi okumak için)
        │
        ▼
  Junction link: C:\shadow_outlook → VSS snapshot içi
        │
        ▼
  PST/OST dosyalarını listele → restic_files.txt
        │
        ▼
  Restic backup → NAS SMB (max compression + deduplication)
        │
        ▼
  VSS + junction temizle
        │
        ▼
  7 günden eski snapshotları prune et
        │
        ▼
  Log yaz
```

---

## Gereksinimler

| Bileşen    | Versiyon      | Not                      |
| ---------- | ------------- | ------------------------ |
| Windows    | 10 / 11       | VSS desteği gerekli      |
| PowerShell | 5.1+          | Windows varsayılanı      |
| restic     | 0.14+         | `--compression max` için |
| NAS        | SMB paylaşımı | Statik IP önerilir       |

---

## NAS Hazırlığı (Bir Kez Yapılır)

### 1. SMB Paylaşımı Oluştur

QNAP / Synology / herhangi bir NAS'ta:

```
Paylaşım adı : pst_backups
İzinler      : Her kullanıcı sadece kendi alt klasörüne yazabilsin
```

### 2. NAS Klasör Yapısı

Her cihaz için ayrı bir Restic repository oluşacak:

```
\\192.168.0.30\pst_backups\
├── ahmet_repo\       ← Restic repository (binary, otomatik oluşur)
├── ayse_repo\
└── mehmet_repo\
```

> **Not:** Klasörler ilk script çalıştırmasında otomatik oluşturulur, elle oluşturmana gerek yoktur.

---

## Kurulum (Her Cihaz İçin)

### Adım 1 — Klasörleri Oluştur

Admin PowerShell'de:

```powershell
New-Item -ItemType Directory -Path "C:\backup_scripts" -Force
New-Item -ItemType Directory -Path "C:\backup_tools" -Force
New-Item -ItemType Directory -Path "C:\backup_logs" -Force
```

### Adım 2 — Restic İndir

[restic/releases](https://github.com/restic/restic/releases) sayfasından `restic_x.x.x_windows_amd64.zip` indir.

ZIP içindeki `restic.exe` dosyasını şuraya kopyala:

```
C:\backup_tools\restic.exe
```

### Adım 3 — Script Dosyasını Kopyala

`vss_pst_backup.ps1` dosyasını şuraya kopyala:

```
C:\backup_scripts\vss_pst_backup.ps1
```

> **Önemli:** Script dosyası **UTF-8 BOM** ile kaydedilmiş olmalıdır.
> Notepad ile açıp "Farklı Kaydet → Encoding: UTF-8 with BOM" seçerek yeniden kaydedebilirsin.
>
> Veya PowerShell ile doğrula / düzelt:
>
> ```powershell
> $path = "C:\backup_scripts\vss_pst_backup.ps1"
> $bytes = [System.IO.File]::ReadAllBytes($path)
> "{0:X2} {1:X2} {2:X2}" -f $bytes[0], $bytes[1], $bytes[2]
> # Çıktı "EF BB BF" olmalı — BOM doğru
> ```
>
> Değilse düzelt:
>
> ```powershell
> $content = [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8)
> $utf8Bom = New-Object System.Text.UTF8Encoding $true
> [System.IO.File]::WriteAllText($path, $content, $utf8Bom)
> ```

### Adım 4 — Ayarları Düzenle

Script'i bir metin editörü ile aç, sadece üstteki **AYARLAR** bloğunu düzenle:

```powershell
# ------------------------------------------------------------
# AYARLAR - KURULUMDA DUZENLE
# ------------------------------------------------------------

$NasKlasor      = "ahmet"                              # NAS'taki klasör adı — her cihazda benzersiz olmalı
$OutlookPath    = "C:\Users\Ahmet\Documents\Outlook"   # Bu PC'deki PST/OST klasörü
$ResticPassword = "guclu-bir-sifre-yaz"                # Repo şifresi — kaydetmeyi unutma!
$ResticExe      = "C:\backup_tools\restic.exe"         # restic.exe yolu
$RetentionDays  = 7                                    # Kaç günlük snapshot saklanacak
```

> **Şifre Uyarısı:** `$ResticPassword` değerini şifre yöneticisinde sakla.
> Bu şifreyi kaybedersen NAS'taki backup'a erişemezsin.

#### Outlook PST Klasörünü Bulmak

Outlook'ta:

```
Dosya → Hesap Ayarları → Veri Dosyaları sekmesi → Konum sütunu
```

#### NAS IP ve Paylaşım Adını Değiştirmek

Sabit ayarlar bloğunda:

```powershell
$NasIp    = "192.168.0.30"   # NAS'ın statik IP adresi
$NasShare = "pst_backups"    # SMB paylaşım adı
```

### Adım 5 — Manuel Test

Admin PowerShell'de çalıştır:

```powershell
powershell.exe -ExecutionPolicy Bypass -File "C:\backup_scripts\vss_pst_backup.ps1"
```

Bittikten sonra log'u kontrol et:

```powershell
Get-Content "C:\backup_logs\pst_backup.log" -Tail 40
```

Beklenen başarılı log çıktısı:

```
2026-05-21 18:00:01 | AHMET-PC | ahmet | ===== Backup baslatildi =====
2026-05-21 18:00:02 | AHMET-PC | ahmet | NAS erisilebilir: 192.168.0.30
2026-05-21 18:00:03 | AHMET-PC | ahmet | Kaynak klasor dogrulandi: C:\...
2026-05-21 18:00:03 | AHMET-PC | ahmet | Restic repo dogrulandi: \\...
2026-05-21 18:00:04 | AHMET-PC | ahmet | Shadow device: \\?\GLOBALROOT\Device\...
2026-05-21 18:00:05 | AHMET-PC | ahmet | Shadow link olusturuldu: C:\shadow_outlook
2026-05-21 18:00:05 | AHMET-PC | ahmet | Bulunan dosya sayisi: 2
2026-05-21 18:00:35 | AHMET-PC | ahmet | Restic backup tamamlandi.
2026-05-21 18:00:37 | AHMET-PC | ahmet | Snapshot temizleme tamamlandi.
2026-05-21 18:00:38 | AHMET-PC | ahmet | ===== Backup tamamlandi =====
```

### Adım 6 — Task Scheduler Kurulumu

#### Yöntem A — PowerShell ile (Hızlı Deploy)

Admin PowerShell'de:

```powershell
$taskName    = "PST Backup"
$scriptPath  = "C:\backup_scripts\vss_pst_backup.ps1"
$triggerTime = "18:00"

$action = New-ScheduledTaskAction `
    -Execute "powershell.exe" `
    -Argument "-ExecutionPolicy Bypass -NonInteractive -WindowStyle Hidden -File `"$scriptPath`""

$trigger = New-ScheduledTaskTrigger `
    -Daily `
    -At $triggerTime

$settings = New-ScheduledTaskSettingsSet `
    -MultipleInstances IgnoreNew `
    -ExecutionTimeLimit (New-TimeSpan -Hours 3) `
    -RestartCount 3 `
    -RestartInterval (New-TimeSpan -Minutes 5) `
    -StartWhenAvailable

$principal = New-ScheduledTaskPrincipal `
    -UserId "$env:USERDOMAIN\$env:USERNAME" `
    -LogonType Interactive `
    -RunLevel Highest

Register-ScheduledTask `
    -TaskName $taskName `
    -Action $action `
    -Trigger $trigger `
    -Settings $settings `
    -Principal $principal `
    -Force
```

#### Yöntem B — GUI ile

```
Başlat → Task Scheduler → Create Task (Basic değil)

[General]
  Name                   : PST Backup
  Run only when logged on : ✅ (kullanıcı değişkenleri için şart)
  Run with highest priv.  : ✅ (VSS için şart)

[Triggers]
  Daily → 18:00

[Actions]
  Program : powershell.exe
  Args    : -ExecutionPolicy Bypass -NonInteractive -WindowStyle Hidden -File "C:\backup_scripts\vss_pst_backup.ps1"

[Conditions]
  Network available      : ✅
  Only on AC power       : ❌ (laptop için kaldır)

[Settings]
  If already running     : Do not start
  Stop if runs longer    : 3 hours
  Restart on failure     : 3 times, 5 min interval
```

### Adım 7 — Task'ı Test Et

```powershell
# Manuel tetikle
Start-ScheduledTask -TaskName "PST Backup"

# Log'u izle
Get-Content "C:\backup_logs\pst_backup.log" -Tail 20 -Wait
```

---

## Restore (Geri Yükleme)

Herhangi bir Windows makinede, Admin PowerShell'de:

```powershell
$env:RESTIC_REPOSITORY = "\\192.168.0.30\pst_backups\ahmet_repo"
$env:RESTIC_PASSWORD   = "guclu-bir-sifre-yaz"
$restic = "C:\backup_tools\restic.exe"

# Mevcut snapshot'ları listele
& $restic snapshots --tag "pst-backup"

# En son snapshot'ı geri yükle
& $restic restore latest --tag "pst-backup" --target "C:\restored_pst"

# Belirli bir snapshot'ı geri yükle (ID'yi listeden al)
& $restic restore abc12345 --target "C:\restored_pst"
```

Dosyalar `C:\restored_pst\` altında görünür, oradan Outlook'a import edilebilir.

---

## Storage Tahmini

| Durum                        | Boyut       |
| ---------------------------- | ----------- |
| Ham PST (100 GB)             | 100 GB      |
| İlk Restic backup            | ~82–85 GB   |
| Her gün delta (~%3 değişim)  | +~3 GB      |
| 7 günlük toplam              | ~100–105 GB |
| 5 cihaz × 7 gün (ham mirror) | ~3.5 TB     |
| 5 cihaz × 7 gün (Restic)     | ~500 GB     |

Restic'in deduplication özelliği sayesinde versiyonlama ek storage maliyeti yaratmaz — sadece değişen bloklar yazılır.

---

## Sık Karşılaşılan Sorunlar

| Sorun                        | Sebep                        | Çözüm                                                          |
| ---------------------------- | ---------------------------- | -------------------------------------------------------------- |
| `cannot be loaded`           | ExecutionPolicy kısıtı       | `-ExecutionPolicy Bypass` ile çalıştır                         |
| `Access denied` / VSS hatası | Admin değil                  | PowerShell'i yönetici olarak aç                                |
| `Outlook klasoru bulunamadi` | `$OutlookPath` yanlış        | Outlook → Hesap Ayarları → Veri Dosyaları'ndan doğru path'i al |
| `NAS erisilebilir degil`     | Ofis dışında veya NAS kapalı | Beklenen davranış, script sessizce çıkar                       |
| Snapshot boyutu 0 B          | Junction üzerinden backup    | `--files-from` kullanıldığından bu sorun mevcut versiyonda yok |
| Türkçe karakter sorunu       | Script ANSI kaydedilmiş      | Script'i UTF-8 BOM ile kaydet                                  |

---

## Dosya Yapısı

```
C:\
├── backup_scripts\
│   └── vss_pst_backup.ps1    ← Ana script
├── backup_tools\
│   └── restic.exe            ← Restic binary
└── backup_logs\
    └── pst_backup.log        ← Çalışma logları

\\192.168.0.30\pst_backups\
├── ahmet_repo\               ← Restic repository
├── ayse_repo\
└── mehmet_repo\
```

---

## Kurulum Checklist

Her cihaz için:

```
□ C:\backup_scripts\, C:\backup_tools\, C:\backup_logs\ oluştur
□ restic.exe → C:\backup_tools\ kopyala
□ vss_pst_backup.ps1 → C:\backup_scripts\ kopyala
□ Script'in UTF-8 BOM ile kaydedildiğini doğrula
□ AYARLAR bloğunu düzenle ($NasKlasor, $OutlookPath, $ResticPassword)
□ Admin PowerShell'de manuel test çalıştır
□ Log'u kontrol et — hata yoksa devam et
□ Task Scheduler'ı kur
□ Task'ı manuel tetikle ve log'u tekrar kontrol et
□ restic snapshots ile snapshot'ın boyutunu doğrula (0 B olmamalı)
```

---

## Lisans

MIT
