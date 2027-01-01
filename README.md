# daily-ops-adm

Kumpulan script PowerShell untuk tugas administrasi sistem harian pada lingkungan VMware, NetApp, Pure Storage, dan HPE.

## Struktur

```text
.
├── VMware/
├── NetApp/
├── PureStorage/
└── HPE/
```

Setiap folder berisi skrip yang relevan beserta dokumentasi singkat. Skrip dirancang agar aman untuk dijalankan secara interaktif dan tidak menyimpan kredensial langsung di source code.

## Persyaratan umum

- Windows PowerShell 5.1 atau PowerShell 7
- Hak akses administrasi pada platform yang dituju
- Modul/vendor PowerShell yang sesuai
- Eksekusi script:

```powershell
Set-ExecutionPolicy -Scope Process RemoteSigned
.\VMware\Get-VMInventory.ps1 -Server vcenter.example.com
```

## Vendor

- **[VMware](./VMware/README.md)** - VMware vSphere dan PowerCLI
- **[NetApp](./NetApp/README.md)** - ONTAP dan NetApp PowerShell Toolkit
- **[Pure Storage](./PureStorage/README.md)** - Pure Storage FlashArray REST API v2 (PowerShell 7 + `PureStoragePowerShellSDK2`), termasuk tool snapshot volume harian
- **[HPE](./HPE/README.md)** - HPE iLO dan ProLiant

## Praktik keamanan

- Gunakan `Get-Credential` atau secret store untuk kredensial.
- Jangan meng-commit password, API token, alamat IP sensitif, atau data produksi.
- Jalankan terlebih dahulu di lingkungan uji dan tinjau output sebelum mengubah konfigurasi.
- Tambahkan `-WhatIf` atau `SupportsShouldProcess` pada skrip yang melakukan perubahan.

## Kontribusi

1. Buat branch baru.
2. Tambahkan skrip dalam folder vendor yang sesuai.
3. Sertakan parameter, contoh penggunaan, dan Prasyarat.
4. Uji skrip sebelum membuka pull request.
