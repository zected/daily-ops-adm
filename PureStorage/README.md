# Pure Storage

Kumpulan skrip untuk administrasi Pure Storage FlashArray.

## Prasyarat

```powershell
# PowerShell 7+ (script memakai #Requires -Version 7.0)
Install-Module -Name PureStoragePowerShellSDK2 -RequiredVersion 2.52.323 -Scope CurrentUser

# Opsional (disarankan) untuk penyimpanan token aman:
Install-Module -Name Microsoft.PowerShell.SecretManagement -Scope CurrentUser
Install-Module -Name Microsoft.PowerShell.SecretStore -Scope CurrentUser
```

- Akses REST API v2 (HTTPS 443) ke endpoint FlashArray.
- API Token dengan role yang cukup untuk membuat volume snapshot.
- Sertifikat TLS internal array -> atur `ignoreCertificateError: true` per endpoint di config.

## Skrip

### `New-PureVolumeSnapshot.ps1`

Tool operasional harian untuk pembuatan snapshot **volume satuan** di beberapa endpoint FlashArray tanpa Web GUI.

**Fitur utama**

| Area | Ringkasan |
| --- | --- |
| Pre-Flight global | Cek PowerShell 7, modul `PureStoragePowerShellSDK2` (catat versinya), validasi `endpoints.json`, folder `logs/` + rotasi awal |
| Pre-Flight endpoint | Uji TCP 443 dengan `tcpTimeoutMs` (endpoint mati tidak memblokir terminal), lalu `Connect-Pfa2Array`, tampilkan nama array + ApiVersion |
| Autentikasi | API Token tidak pernah plain text di script/config: SecretManagement -> environment variable (`tokenRef`) -> prompt `Read-Host -AsSecureString` |
| Input target | (1) Browse interaktif volume aktif, (2) Input manual single/koma, (3) Import bulk `.txt` (mendukung `AliasEndpoint:Volume`) |
| Pre-Check | `Ready` / `SnapshotExists` / `NotFound` / `Destroyed` (+ `InvalidEndpoint`, `EndpointUnreachable`, `InvalidSuffix`) sebelum eksekusi |
| Penamaan | Suffix wajib `DDMM-NOTIKET` (mis. `0101-CHG-0000-000000`), validasi regex `ticketPattern` + batas panjang nama snapshot |
| Eksekusi | Per volume dalam `try/catch`, `New-Pfa2VolumeSnapshot -SourceName <List[string]> -Suffix`, `Disconnect-Pfa2Array` selalu di `finally` |
| Audit log | CSV + JSONL per bulan (`snapshot-audit-yyyyMM.*`), rotasi ukuran + arsip `.zip` + retensi `retentionDays` |

**Struktur folder**

```text
PureStorage/
├── New-PureVolumeSnapshot.ps1        # entry point interaktif + seluruh fungsi (per #region)
├── config/
│   └── endpoints.example.json        # 5 endpoint dummy + parameter global (salin -> endpoints.json)
├── sample-targets.example.txt        # contoh input bulk (komentar, baris kosong, lintas endpoint)
├── logs/                             # dibuat otomatis: log aktif + archive/ hasil rotasi
└── README.md
```

**Region di dalam `New-PureVolumeSnapshot.ps1`**

1. `KONFIGURASI & VARIABEL GLOBAL`
2. `PRE-FLIGHT GLOBAL`
3. `KEAMANAN & TOKEN`
4. `LOGGING & ROTASI LOG`
5. `FLASHARRAY OPERATIONS (SDK2 / REST API v2)`
6. `TARGET IMPORT (MANUAL / BULK FILE) & PRE-CHECK`
7. `INTERACTIVE UI`
8. `ENTRY POINT`

**Alur singkat**

```text
Pre-Flight global (PS7, SDK2, config, log)
        │
        ├─ Banner (versi PS/SDK, jumlah endpoint, log aktif, RunId)
        │
        └─ Menu endpoint  [1..N | 1,3 | 1-3 | A | B=bulk .txt | P=Pre-Check Only | Q]
                 │
                 ├─ Mode target: Browse / Manual / Bulk .txt
                 ├─ Input NOTIKET + DDMM  ->  suffix DDMM-NOTIKET
                 ├─ Pre-Check (status + Note)  ->  tabel rencana + ringkasan
                 └─ Konfirmasi  [Y] eksekusi  [D] dry-run  [P] export pre-check  [C] batal
                              │
                              └─ Ringkasan akhir (Success/Skipped/NotFound/Destroyed/Failed/DryRun)
                                        + Disconnect-Pfa2Array (finally)
```

## Setup awal (5 endpoint)

1. **Salin config** lalu sesuaikan nilainya:

   ```powershell
   Copy-Item .\PureStorage\config\endpoints.example.json .\PureStorage\config\endpoints.json
   ```

   `endpoints.json` hanya memuat metadata + `tokenRef` (nama referensi), **bukan token**.

   ```json
   {
     "logDirectory": "./logs",
     "logFormat": "both",
     "maxLogSizeMB": 10,
     "retentionDays": 60,
     "compressArchive": true,
     "ticketPattern": "^[A-Z]{3}-\\d{4}-\\d{6}$",
     "tcpTimeoutMs": 3000,
     "httpTimeout": 60,
     "endpoints": [
       {
         "alias": "pa-alpha-01",
         "environment": "Production",
         "endpoint": "flasharray-alpha-01.example.com",
         "description": "FlashArray //X70 - Site A",
         "ignoreCertificateError": true,
         "tokenRef": "PURE_TOKEN_ALPHA01"
       }
     ]
   }
   ```

   Ulangi blok `endpoints` untuk 5 array Anda (alias harus unik, endpoint harus unik).

2. **Siapkan API Token** (pilih salah satu; script mencoba berurutan seperti di bawah):

   ```powershell
   # Opsi 1 - SecretManagement (disarankan)
   Register-SecretVault -Name LocalStore -ModuleName Microsoft.PowerShell.SecretStore -DefaultVault
   $token = Read-Host -Prompt 'API Token pa-alpha-01' -AsSecureString
   Set-Secret -Name PURE_TOKEN_ALPHA01 -Secret $token

   # Opsi 2 - environment variable (nama variabel = tokenRef)
   $env:PURE_TOKEN_ALPHA01 = '<API_TOKEN>'

   # Opsi 3 - tanpa persiapan: script akan meminta token dengan input tersembunyi
   ```

   Token hanya dikonversi ke string tepat saat `Connect-Pfa2Array -ApiToken` dipanggil, lalu
   variabelnya dikosongkan di blok `finally`. Nilai token tidak pernah ditulis ke log (dimasking
   menjadi `<REDACTED>` bila muncul di pesan exception).

3. **Uji konektivitas** dari terminal sebelum menjalankan menu (contoh, token disamarkan):

   ```powershell
   Import-Module PureStoragePowerShellSDK2 -RequiredVersion 2.52.323
   $Endpoint  = 'flasharray-alpha-01.example.com'
   $ApiToken  = '<API_TOKEN>'
   $FlashArray = Connect-Pfa2Array -EndPoint $Endpoint -ApiToken $ApiToken -IgnoreCertificateError
   $FlashArray.ArrayName
   $FlashArray.ApiVersion
   Disconnect-Pfa2Array -Array $FlashArray
   ```

## Contoh pemakaian

```powershell
Set-ExecutionPolicy -Scope Process RemoteSigned

# Mode interaktif standar (config default: .\PureStorage\config\endpoints.json)
pwsh -File .\PureStorage\New-PureVolumeSnapshot.ps1

# Config lain
pwsh -File .\PureStorage\New-PureVolumeSnapshot.ps1 -ConfigPath .\PureStorage\config\endpoints.json

# Simulasi (tidak membuat snapshot, tetapi audit log tetap ditulis dengan Status = DryRun)
pwsh -File .\PureStorage\New-PureVolumeSnapshot.ps1 -DryRun

# Prefill file bulk + WhatIf (setara dry-run lewat mekanisme ShouldProcess)
pwsh -File .\PureStorage\New-PureVolumeSnapshot.ps1 -TargetFile .\PureStorage\sample-targets.example.txt -WhatIf
```

> `-DryRun` / `-WhatIf` **tidak pernah** memanggil `New-Pfa2VolumeSnapshot`.

## Format file bulk `.txt`

```text
# baris komentar
vm-app-01                    # memakai endpoint default / endpoint yang dipilih
pa-alpha-02:vm-app-02        # lintas endpoint (alias dari endpoints.json)
pa-alpha-02;vm-db-02         # pemisah ';' juga didukung
```

- Baris kosong & baris berawalan `#` diabaikan; setiap baris di-`.Trim()`.
- Duplikat (alias + volume sama) dibersihkan dan jumlahnya ditampilkan.
- Alias tidak dikenal, atau pemisah tanpa alias -> `PreCheckStatus = InvalidEndpoint` (diblokir).

## Pemetaan status

| `PreCheckStatus` | Arti | `Status` di audit log saat eksekusi |
| --- | --- | --- |
| `Ready` | Volume aktif & suffix belum dipakai | `Success` (atau `Failed` bila API gagal, `DryRun` saat simulasi) |
| `SnapshotExists` | Snapshot dengan suffix sama sudah ada | `Skipped` |
| `NotFound` | Nama volume tidak ada di endpoint tsb | `NotFound` |
| `Destroyed` | Volume berstatus destroyed | `Destroyed` |
| `InvalidEndpoint` | Alias endpoint tidak terdaftar / tidak ada default endpoint | `Failed` |
| `EndpointUnreachable` | TCP 443 gagal / `Connect-Pfa2Array` gagal / inventori gagal dibaca | `Failed` |
| `InvalidSuffix` | Suffix tidak valid untuk volume tsb (karakter/panjang) | `Failed` |

Field audit log: `Timestamp` (ISO 8601 + offset, mis. `+07:00`), `RunId`, `Operator`, `HostName`,
`InputMode` (`Interactive`/`Manual`/`BulkFile`), `TicketNumber`, `Suffix`, `EndpointAlias`,
`EndpointAddress`, `ArrayName`, `VolumeName`, `SnapshotName`, `PreCheckStatus`,
`Action` (`CreateSnapshot`/`DryRun`/`PreCheckOnly`), `Status`, `Message`, `SdkVersion`, `DurationMs`.

Lokasi log: `logs/snapshot-audit-yyyyMM.csv` dan `logs/snapshot-audit-yyyyMM.jsonl`;
arsip rotasi: `logs/archive/snapshot-audit-yyyyMM-yyyyMMdd-HHmmss.<ext>[.zip]`.

## Checklist pengujian aman

1. **Dry-Run** — jalankan `pwsh -File .\PureStorage\New-PureVolumeSnapshot.ps1 -DryRun`; pastikan tidak ada snapshot baru
   di array (`Get-Pfa2VolumeSnapshot -Array $FlashArray -SourceName ...`) dan audit log berisi `Action/Status = DryRun`.
2. **Token salah** — set env var token salah (`$env:PURE_TOKEN_ALPHA01 = '<TOKEN_PALSU>'`); script harus menampilkan
   `[ERROR] Gagal terhubung ...` tanpa mencetak token, dan tetap bisa lanjut ke endpoint lain.
3. **1 endpoint unreachable** — pakai hostname dummy yang tidak resolve (`flasharray-offline.example.com`); menu harus
   kembali dalam ~`tcpTimeoutMs` dengan status `EndpointUnreachable`, tidak hang.
4. **File `.txt` campuran** — satu file berisi volume valid + typo + duplikat + volume destroyed; hasil pre-check harus
   memisahkan `Ready`, `NotFound`, `Destroyed`, `SnapshotExists`, dan menampilkan jumlah duplikat yang dibersihkan.
5. **Bentrok suffix** — jalankan batch yang sama dua kali dengan `NOTIKET` sama; eksekusi kedua harus `Skipped`
   (`SnapshotExists`) untuk volume yang snapshot-nya sudah ada.
6. **Rotasi log** — set `maxLogSizeMB` kecil (mis. `0.01`); setelah batas terlampaui, file aktif harus pindah ke
   `logs/archive/snapshot-audit-yyyyMM-yyyyMMdd-HHmmss.csv.zip` dan log aktif baru dibuat lagi.
7. **Retensi arsip** — set `retentionDays = 1`; file arsip lebih tua dari batas harus dihapus dengan peringatan jelas.
8. **Sesi putus di tengah batch** — matikan koneksi; item terkait harus `Failed` tanpa menghentikan volume lain, dan
   `Disconnect-Pfa2Array` tetap dipanggil di blok `finally`.

## Asumsi / `# VERIFY:` (konfirmasi di array & lingkungan Anda)

| # | Asumsi | Lokasi di script |
| --- | --- | --- |
| 1 | Satuan `Connect-Pfa2Array -HttpTimeout` (detik vs milidetik) | `Connect-PureArraySession` |
| 2 | Semantik `Get-Pfa2Volume -Destroyed $true` (hanya mengembalikan objek destroyed) | `Get-PureVolumeInventory`, `Get-PureDestroyedVolume` |
| 3 | Batas maksimum `-Limit` / `-Offset` REST API v2 (script memakai guard `$script:DefaultPageSize = 1000`) | `Get-PureVolumeInventory`, `Get-PureVolumeSnapshotList` |
| 4 | Sintaks `-Filter` REST v2 (tidak dipakai; filter dilakukan di sisi client) | – |
| 5 | Nama properti return snapshot: `Name`, `Suffix`, `Destroyed` | `Test-PureSnapshotSuffixExists` |
| 6 | Pola penamaan snapshot `<source>.<suffix>` | `Get-PureExpectedSnapshotName` |
| 7 | Batas panjang & karakter nama snapshot/suffix (asumsi 63 karakter, `[A-Za-z0-9._-]`) | `$script:MaxSnapshotNameLength`, `$script:SuffixAllowedPattern` |
| 8 | `$FlashArray.ArrayName` / `$FlashArray.ApiVersion` tersedia pada objek hasil `Connect-Pfa2Array` (ada fallback `Get-Pfa2Array`) | `Get-PureArrayIdentity` |
| 9 | Perilaku riil `New-Pfa2VolumeSnapshotTest` (tidak dipakai; Dry-Run tidak memanggil API) | `Invoke-PureSnapshotExecution` |

Perintah `Get-Help` untuk memverifikasi:

```powershell
Import-Module PureStoragePowerShellSDK2 -RequiredVersion 2.52.323

Get-Help Connect-Pfa2Array -Parameter HttpTimeout
Get-Help Connect-Pfa2Array -Parameter ApiToken
Get-Help Get-Pfa2Volume -Parameter Destroyed
Get-Help Get-Pfa2Volume -Parameter Limit
Get-Help Get-Pfa2Volume -Parameter Offset
Get-Help Get-Pfa2Volume -Parameter Filter
Get-Help Get-Pfa2VolumeSnapshot -Parameter SourceName
Get-Help Get-Pfa2VolumeSnapshot -Parameter Limit
Get-Help New-Pfa2VolumeSnapshot -Parameter SourceName
Get-Help New-Pfa2VolumeSnapshot -Parameter Suffix
Get-Help New-Pfa2VolumeSnapshotTest

# Kontrak tipe parameter (harus sesuai catatan pada header script)
(Get-Command Get-Pfa2Volume).Parameters['Name'].ParameterType.FullName
(Get-Command Get-Pfa2VolumeSnapshot).Parameters['SourceName'].ParameterType.FullName
(Get-Command New-Pfa2VolumeSnapshot).Parameters['SourceName'].ParameterType.FullName
(Get-Command Connect-Pfa2Array).Parameters['ApiToken'].ParameterType.FullName

# Perilaku nyata pada array (read-only, token disamarkan)
$fa = Connect-Pfa2Array -EndPoint 'flasharray-alpha-01.example.com' -ApiToken '<API_TOKEN>' -IgnoreCertificateError
Get-Pfa2Volume -Array $fa -Destroyed $false -Limit 5 | Select-Object Name, Destroyed
Get-Pfa2Volume -Array $fa -Name 'vm-app-01' -Destroyed $false | Select-Object Name, Destroyed, Provisioned
Get-Pfa2VolumeSnapshot -Array $fa -SourceName ([System.Collections.Generic.List[string]]::new([string[]]@('vm-app-01'))) |
    Select-Object Name, Suffix, Destroyed
$fa.ArrayName; $fa.ApiVersion
Disconnect-Pfa2Array -Array $fa
```

## Keamanan (ringkasan aturan repo)

- Jangan meng-commit API token, password, alamat IP internal, FQDN/hostname internal, nama array/volume produksi,
  atau file export `.csv`/`.log` hasil produksi.
- Contoh di dokumentasi memakai placeholder: `flasharray-alpha-01.example.com`, `<API_TOKEN>`, `vm-app-01`, `CHG-0000`.
- `logs/` hanya berisi placeholder `.gitkeep`; file log nyata dibuat saat script dijalankan dan bersifat lokal.

## Kontribusi skrip

Tambahkan skrip harian dengan parameter endpoint, API version, kredensial aman, dan format output.
Jangan meng-commit API token atau sertifikat sensitif.

