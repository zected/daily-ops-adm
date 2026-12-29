# VMware

Kumpulan skrip untuk administrasi VMware vSphere.

## Prasyarat

```powershell
Install-Module -Name VMware.PowerCLI -Scope CurrentUser
Set-PowerCLIConfiguration -InvalidCertificateAction Ignore -Confirm:$false
```

## Skrip

- `Get-VMInventory.ps1` - menampilkan daftar VM beserta CPU, memori, guest OS, dan status daya.
