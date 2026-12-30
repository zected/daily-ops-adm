# VMware

Kumpulan skrip untuk administrasi VMware vSphere.

## Prasyarat

```powershell
Install-Module -Name VMware.PowerCLI -Scope CurrentUser
Set-PowerCLIConfiguration -InvalidCertificateAction Ignore -Confirm:$false
```

## Skrip

- `Get-VMInventory.ps1` - menampilkan daftar VM beserta CPU, memori, guest OS, dan status daya.
- `Snapshot-Manager.ps1` - manajemen snapshot interaktif (PowerShell 7+) untuk lingkungan multi-vCenter / Linked Mode.
  - **Prasyarat tambahan:** PowerShell 7+, modul `VMware.VimAutomation.Core`, dan sesi vCenter sudah aktif (`Connect-VIServer` dilakukan sebelum menjalankan skrip).
  - **Fitur utama:**
    - Auto-detect sesi vCenter aktif (single maupun Linked Mode) dan opsi pembatasan scope sementara.
    - VM resolution lintas vCenter dengan filter placeholder SRM / zero-footprint dan proteksi duplikat.
    - Pre-check storage khusus datastore VMDK (`>25%` free atau `>2x` used VM).
    - Manajemen manual (Menu 1–3): buat snapshot (Single/Bulk), hapus exact multi-nama, hapus berdasarkan umur (paralel maks. 3 task dengan continuous queue & per-VM lock).
    - Jadwal native vCenter Scheduled Tasks (Menu 4–6): jadwalkan create snapshot, jadwalkan delete snapshot (`RetentionDays`), serta lihat/batalkan jadwal (zona waktu WIB / GMT+7).
    - Utilitas (Menu 7–9): audit/dry-run pre-check storage, ubah scope target vCenter, dan list snapshot berdasarkan filter pola nama (`*SNAP-*`, `CHG-*`, `MAINT-*`).
  - **Penggunaan:**
    ```powershell
    Connect-VIServer -Server vcenter.example.com
    pwsh -File .\VMware\Snapshot-Manager.ps1
    ```
