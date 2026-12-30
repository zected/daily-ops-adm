---
description: Aturan kerja repositori daily-ops-adm untuk mencegah kebocoran data sensitif pada seluruh kode dan dokumentasi.
---

# Aturan Repositori: Tanpa Data Sensitif (Zero Sensitive Data / Redaction)

Semua kode, konfigurasi, contoh perintah, komentar, dokumentasi (`README.md`), output log, maupun file lain di repositori ini **TIDAK BOLEH** memuat data sensitif asli. Jika nilai contoh diperlukan untuk dokumentasi atau struktur skrip, **wajib di-blur / disamarkan (redacted)** menggunakan placeholder generik.

## 1. Kategori Data yang Dilarang (Wajib Dihapus atau Di-Blur)

- **Kredensial & rahasia:** password, passphrase, API token/key, bearer token, session ID, cookie, private key, sertifikat internal, connection string.
- **Identitas & akses:** username asli/akun layanan, email, domain Active Directory internal, nomor telepon, nama operator.
- **Jaringan & infrastruktur:** alamat IP produksi/internal (kecuali contoh dokumentasi RFC 5737 seperti `192.0.2.x` atau format blur `10.x.x.x`), FQDN/hostname internal (vCenter, ESXi, NetApp, Pure Storage, HPE iLO, jump host).
- **Data lingkungan produksi:** nama VM produksi, nama cluster/datacenter/datastore/volume asli, nomor serial perangkat, UUID/MoRef produksi, nomor tiket/change request asli, maupun data hasil export CSV/log mentah dari produksi.

## 2. Standar Redaksi / Placeholder

Gunakan placeholder yang jelas dan aman saat menulis kode atau contoh:

- Hostname / FQDN: `vcenter.example.com`, `array.example.com`, atau `<VCENTER_HOST>`
- Alamat IP: `10.x.x.x`, `192.0.2.10`, atau `<IP_ADDRESS>`
- Kredensial / token: gunakan `Get-Credential`, environment variable, secret store, atau sesi aktif (mis. `$global:DefaultVIServers`). Untuk contoh dokumentasi gunakan `<API_TOKEN>`, `<USERNAME>`, `<REDACTED>`.
- Nama objek produksi: `vm-app-01`, `ds-example-01`, `CHG-0000`, atau `<VM_NAME>`.

## 3. Kewajiban Saat Menambah atau Mengubah File

1. **Periksa sebelum menyimpan:** Setiap kali membuat, menyalin, atau mengedit file dari input user (termasuk file di luar repo), pindai apakah ada data sensitif.
2. **Blur otomatis sebelum masuk repo:** Jika ditemukan data sensitif pada input atau file sumber, **jangan** tulis nilai aslinya ke repositori—ganti dengan placeholder/versi blur terlebih dahulu, lalu beri tahu user bagian mana yang disamarkan (tanpa mengulang nilai rahasia aslinya di chat).
3. **Verifikasi sebelum commit/push:** Pastikan tidak ada secret, IP internal, atau file data produksi (`.csv`, `.log`, `.txt` export, dll.) yang ikut ter-stage sebelum melakukan `git commit` atau `git push`.
