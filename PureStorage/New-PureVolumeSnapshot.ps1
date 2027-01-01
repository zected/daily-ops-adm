#Requires -Version 7.0

<#
.SYNOPSIS
    Pure Storage FlashArray - Daily Ops Volume Snapshot Tool (interaktif).

.DESCRIPTION
    Tool operasional harian untuk pembuatan snapshot VOLUME SATUAN (single volume)
    pada beberapa endpoint Pure Storage FlashArray tanpa Web GUI.

    Karakteristik:
      - PowerShell 7+ dengan modul PureStoragePowerShellSDK2 (REST API v2).
      - Autentikasi API Token yang tidak pernah disimpan plain text di script/config
        (SecretManagement -> environment variable -> prompt tersembunyi).
      - Pre-Flight global (versi PS, versi modul SDK2, validasi endpoints.json, log).
      - Pre-Flight per endpoint (TCP 443 + Connect-Pfa2Array + identitas array).
      - 3 mode input target volume: Browse interaktif, Input manual, Import bulk .txt.
      - Pre-Check target volume (Ready / SnapshotExists / NotFound / Destroyed).
      - Suffix snapshot wajib format DDMM-NOTIKET.
      - Audit log terstruktur CSV + JSONL dengan rotasi & retensi otomatis.
      - Eksekusi resilien: isolasi error per endpoint & per volume, sesi selalu
        diputus dengan Disconnect-Pfa2Array di blok finally.

.PARAMETER ConfigPath
    Path file konfigurasi endpoint. Default: .\config\endpoints.json (relatif ke folder script).

.PARAMETER TargetFile
    Path file .txt berisi daftar volume (bulk). Jika diisi, menu Import Bulk File
    akan memakai path ini sebagai default.

.PARAMETER DryRun
    Mode simulasi. Tidak ada snapshot yang dibuat, namun seluruh rencana eksekusi
    tetap ditulis ke audit log dengan Status = DryRun.

.INPUTS
    Tidak menerima input pipeline. Input diberikan melalui prompt interaktif.

.OUTPUTS
    Tidak mengembalikan objek ke pipeline (output berupa tampilan terminal + file log).

.EXAMPLE
    pwsh -File .\New-PureVolumeSnapshot.ps1

.EXAMPLE
    pwsh -File .\New-PureVolumeSnapshot.ps1 -ConfigPath .\config\endpoints.json

.EXAMPLE
    pwsh -File .\New-PureVolumeSnapshot.ps1 -TargetFile .\targets-harian.txt -DryRun

.NOTES
    Versi target modul : PureStoragePowerShellSDK2 2.52.323 (REST API v2).
    Zona waktu log     : waktu lokal (mis. WIB / +07:00) dalam format ISO 8601.
    Cmdlet SDK2 yang dipakai (terkonfirmasi dari metadata modul):
        Connect-Pfa2Array          -Endpoint -ApiToken -HttpTimeout -IgnoreCertificateError
        Disconnect-Pfa2Array       -Array
        Get-Pfa2Array              (fallback identitas array)
        Get-Pfa2Volume             -Name (String) -Destroyed (Nullable[bool]) -Limit -Offset
        Get-Pfa2VolumeSnapshot     -SourceName (List[string]) -Limit -Offset
        New-Pfa2VolumeSnapshot     -SourceName (List[string]) -Suffix (String)
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param (
    [Parameter()]
    [string]$ConfigPath,

    [Parameter()]
    [string]$TargetFile,

    [Parameter()]
    [switch]$DryRun
)

Set-StrictMode -Version Latest

# ==============================================================================
# REGION: KONFIGURASI & VARIABEL GLOBAL
# ==============================================================================
$script:ExpectedSdkVersion    = '2.52.323'
$script:ScriptRoot            = $PSScriptRoot
$script:Config                = $null
$script:SdkVersion            = ''
$script:RunId                 = [guid]::NewGuid().ToString()
$script:OperatorName          = [Environment]::UserName
$script:HostName              = [Environment]::MachineName
$script:LogDirectory          = ''
$script:LogFormat             = 'both'
$script:MainPSCmdlet          = $null
$script:DryRunMode            = $false
$script:TargetFileDefault     = ''

# Sesi array aktif (alias -> session object). OrdinalIgnoreCase agar aman dari beda kapitalisasi.
$script:ArraySessions = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)

# Cache inventori volume aktif per endpoint (alias -> Dictionary[string, object]).
$script:VolumeInventoryCache = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)

# Pagination guard. # VERIFY: pastikan nilai maksimum -Limit yang didukung REST API v2
# (lihat daftar perintah Get-Help di README). Nilai berikut hanya guard sisi client.
$script:DefaultPageSize       = 1000
$script:MaxPageIterations     = 100

# Batas panjang nama snapshot (volume + '.' + suffix).
# # VERIFY: konfirmasi batas karakter nama snapshot pada Purity//FA (asumsi 63 karakter).
$script:MaxSnapshotNameLength = 63

# Karakter yang diizinkan pada suffix snapshot.
# # VERIFY: konfirmasi aturan karakter suffix snapshot di REST API v2 (asumsi A-Z a-z 0-9 . _ -).
$script:SuffixAllowedPattern  = '^[A-Za-z0-9._-]+$'

# Daftar status pre-check yang dipakai script. Dua status terakhir adalah tambahan
# operasional agar kegagalan endpoint/suffix tidak disalahartikan sebagai NotFound.
$script:PreCheckStatuses = @('Ready', 'SnapshotExists', 'NotFound', 'Destroyed', 'InvalidEndpoint', 'EndpointUnreachable', 'InvalidSuffix')


# ==============================================================================
# REGION: PRE-FLIGHT GLOBAL
# ==============================================================================

function Resolve-PurePath {
    <#
    .SYNOPSIS
        Mengubah path (relatif/absolut) menjadi path absolut lintas platform.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [string]$BasePath = ''
    )

    if ([string]::IsNullOrWhiteSpace($Path)) { return '' }
    if ([System.IO.Path]::IsPathRooted($Path)) {
        return [System.IO.Path]::GetFullPath($Path)
    }
    if ([string]::IsNullOrWhiteSpace($BasePath)) {
        $BasePath = (Get-Location).ProviderPath
    }
    return [System.IO.Path]::GetFullPath((Join-Path -Path $BasePath -ChildPath $Path))
}

function Get-PurePropertyValue {
    <#
    .SYNOPSIS
        Membaca properti objek secara aman (tidak error di bawah Set-StrictMode -Version Latest).
    #>
    param (
        [Parameter()]
        [AllowNull()]
        [object]$InputObject,

        [Parameter(Mandatory = $true)]
        [string]$Name,

        [Parameter()]
        [AllowNull()]
        [object]$Default = $null
    )

    if ($null -eq $InputObject) { return $Default }
    $prop = $InputObject.PSObject.Properties[$Name]
    if ($null -eq $prop) { return $Default }
    if ($null -eq $prop.Value) { return $Default }
    return $prop.Value
}

function Import-PureSdkModule {
    <#
    .SYNOPSIS
        Memastikan modul PureStoragePowerShellSDK2 terpasang, ter-import, lalu mengembalikan versinya.
    #>
    param (
        [string]$ExpectedVersion = $script:ExpectedSdkVersion
    )

    $available = Get-Module -ListAvailable -Name 'PureStoragePowerShellSDK2' |
        Sort-Object -Property Version -Descending |
        Select-Object -First 1

    if (-not $available) {
        throw "Modul PureStoragePowerShellSDK2 tidak ditemukan. Install: Install-Module -Name PureStoragePowerShellSDK2 -Scope CurrentUser"
    }

    if (-not (Get-Module -Name 'PureStoragePowerShellSDK2')) {
        Import-Module -Name 'PureStoragePowerShellSDK2' -ErrorAction Stop
    }

    $loaded = Get-Module -Name 'PureStoragePowerShellSDK2' | Select-Object -First 1
    if (-not $loaded) {
        throw "Modul PureStoragePowerShellSDK2 gagal dimuat ke sesi ini."
    }

    $version = $loaded.Version.ToString()
    if ($version -ne $ExpectedVersion) {
        Write-Host "[WARN] Versi PureStoragePowerShellSDK2 terpasang $version, diharapkan $ExpectedVersion. Lanjut memakai versi terpasang." -ForegroundColor Yellow
    }

    return $version
}

function Read-PureConfig {
    <#
    .SYNOPSIS
        Membaca dan memvalidasi config/endpoints.json.
    .DESCRIPTION
        Validasi: file ada, JSON valid, field wajib endpoint terisi, tanpa duplikat
        alias/endpoint, minimal 1 endpoint. Nilai global yang hilang memakai default + peringatan.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        throw "File konfigurasi tidak ditemukan: $Path (salin dari config/endpoints.example.json lalu sesuaikan)."
    }

    $raw = Get-Content -LiteralPath $Path -Raw -ErrorAction Stop
    if ([string]::IsNullOrWhiteSpace($raw)) {
        throw "File konfigurasi kosong: $Path"
    }

    try {
        $cfg = $raw | ConvertFrom-Json -ErrorAction Stop
    }
    catch {
        throw "Format JSON tidak valid pada $Path : $($_.Exception.Message)"
    }

    $globalDefaults = [ordered]@{
        logDirectory    = './logs'
        logFormat       = 'both'
        maxLogSizeMB    = 10
        retentionDays   = 60
        compressArchive = $true
        ticketPattern   = '^[A-Z]{3}-\d{4}-\d{6}$'
        tcpTimeoutMs    = 3000
        httpTimeout     = 60
    }

    $globals = @{}
    foreach ($key in $globalDefaults.Keys) {
        $value = Get-PurePropertyValue -InputObject $cfg -Name $key -Default $null
        if ($null -eq $value) {
            Write-Host "[WARN] Field global '$key' tidak ada di config, memakai default: $($globalDefaults[$key])" -ForegroundColor Yellow
            $globals[$key] = $globalDefaults[$key]
        }
        else {
            $globals[$key] = $value
        }
    }

    if ([string]$globals['logFormat'] -notin @('both', 'csv', 'jsonl')) {
        throw "logFormat tidak valid: '$($globals['logFormat'])' (pilihan: both | csv | jsonl)."
    }

    $rawEndpoints = @(Get-PurePropertyValue -InputObject $cfg -Name 'endpoints' -Default @())
    if ($rawEndpoints.Count -eq 0) {
        throw "Config harus berisi minimal 1 endpoint pada array 'endpoints'."
    }

    $aliasSeen    = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $endpointSeen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $validated    = [System.Collections.Generic.List[object]]::new()
    $index        = 0

    foreach ($ep in $rawEndpoints) {
        $index++
        foreach ($field in @('alias', 'environment', 'endpoint', 'tokenRef')) {
            $value = [string](Get-PurePropertyValue -InputObject $ep -Name $field -Default '')
            if ([string]::IsNullOrWhiteSpace($value)) {
                throw "Endpoint ke-$index : field wajib '$field' kosong atau tidak ada."
            }
        }

        $alias    = ([string](Get-PurePropertyValue -InputObject $ep -Name 'alias' -Default '')).Trim()
        $address  = ([string](Get-PurePropertyValue -InputObject $ep -Name 'endpoint' -Default '')).Trim()
        $tokenRef = ([string](Get-PurePropertyValue -InputObject $ep -Name 'tokenRef' -Default '')).Trim()

        if (-not $aliasSeen.Add($alias)) {
            throw "Duplikat alias endpoint di config: '$alias'."
        }
        if (-not $endpointSeen.Add($address)) {
            throw "Duplikat endpoint address di config: '$address'."
        }
        if ($tokenRef.Length -gt 64) {
            throw "tokenRef pada endpoint '$alias' terlalu panjang dan tampak seperti token asli. Simpan HANYA NAMA REFERENSI (contoh: PURE_TOKEN_ALPHA01) di config, bukan API token."
        }

        $validated.Add([PSCustomObject]@{
            alias                  = $alias
            environment            = ([string](Get-PurePropertyValue -InputObject $ep -Name 'environment' -Default '')).Trim()
            endpoint               = $address
            description            = [string](Get-PurePropertyValue -InputObject $ep -Name 'description' -Default '')
            ignoreCertificateError = [bool](Get-PurePropertyValue -InputObject $ep -Name 'ignoreCertificateError' -Default $false)
            tokenRef               = $tokenRef
        })
    }

    return [PSCustomObject]@{
        logDirectory    = [string]$globals['logDirectory']
        logFormat       = [string]$globals['logFormat']
        maxLogSizeMB    = [double]$globals['maxLogSizeMB']
        retentionDays   = [int]$globals['retentionDays']
        compressArchive = [bool]$globals['compressArchive']
        ticketPattern   = [string]$globals['ticketPattern']
        tcpTimeoutMs    = [int]$globals['tcpTimeoutMs']
        httpTimeout     = [int]$globals['httpTimeout']
        endpoints       = @($validated.ToArray())
    }
}

function New-PureEndpointLookup {
    <#
    .SYNOPSIS
        Membuat lookup alias -> endpoint config (case-insensitive).
    #>
    param (
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$Endpoints
    )

    $lookup = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($ep in @($Endpoints)) {
        if ($null -eq $ep) { continue }
        $alias = [string]$ep.alias
        if ([string]::IsNullOrWhiteSpace($alias)) { continue }
        if (-not $lookup.ContainsKey($alias)) {
            $lookup[$alias] = $ep
        }
    }
    return $lookup
}


# ==============================================================================
# REGION: KEAMANAN & TOKEN (API TOKEN TIDAK PERNAH DISIMPAN PLAIN TEXT)
# ==============================================================================

function Protect-PureSecret {
    <#
    .SYNOPSIS
        Menyamarkan nilai rahasia pada teks (pesan error / log) sebelum dicetak atau ditulis.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Text,

        [Parameter()]
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Secret
    )

    if ([string]::IsNullOrEmpty($Text)) { return $Text }

    $clean = $Text
    if (-not [string]::IsNullOrEmpty($Secret)) {
        $clean = $clean.Replace($Secret, '<REDACTED>')
    }
    # Pola umum "token=..." / "ApiToken: ..." / "Authorization: ..." pada pesan exception.
    $clean = [regex]::Replace($clean, '(?i)(api[_-]?token|token|authorization)(\s*[=:]\s*)([^\s,;)\]"]+)', '$1$2<REDACTED>')
    return $clean
}

function Get-PureSecretFromVault {
    <#
    .SYNOPSIS
        Mengambil API Token dari Microsoft.PowerShell.SecretManagement (jika modul & vault tersedia).
    .OUTPUTS
        [System.Security.SecureString] atau $null bila tidak tersedia.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$TokenRef
    )

    $module = Get-Module -ListAvailable -Name 'Microsoft.PowerShell.SecretManagement' | Select-Object -First 1
    if (-not $module) { return $null }

    if (-not (Get-Module -Name 'Microsoft.PowerShell.SecretManagement')) {
        try {
            Import-Module -Name 'Microsoft.PowerShell.SecretManagement' -ErrorAction Stop
        }
        catch {
            return $null
        }
    }

    try {
        $vaults = @(Get-SecretVault -ErrorAction Stop)
        if ($vaults.Count -eq 0) { return $null }

        $secret = Get-Secret -Name $TokenRef -ErrorAction Stop
        if ($null -eq $secret) { return $null }
        if ($secret -is [System.Security.SecureString]) {
            if ($secret.Length -eq 0) { return $null }
            return $secret
        }

        $plain = [string]$secret
        if ([string]::IsNullOrWhiteSpace($plain)) { return $null }
        $secure = ConvertTo-SecureString -String $plain.Trim() -AsPlainText -Force
        $plain = $null
        return $secure
    }
    catch {
        return $null
    }
}

function Resolve-PureApiToken {
    <#
    .SYNOPSIS
        Mengambil API Token dengan urutan fallback: SecretManagement -> env var -> prompt tersembunyi.
    .OUTPUTS
        PSCustomObject { SecureToken (SecureString), Source (String) }
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$TokenRef,

        [Parameter(Mandatory = $true)]
        [string]$Alias,

        [string]$EndpointAddress = ''
    )

    # 1) Secret store lokal (Microsoft.PowerShell.SecretManagement)
    $secure = Get-PureSecretFromVault -TokenRef $TokenRef
    if ($null -ne $secure) {
        return [PSCustomObject]@{ SecureToken = $secure; Source = 'SecretManagement' }
    }

    # 2) Environment variable sesuai tokenRef (contoh: PURE_TOKEN_ALPHA01)
    $envValue = [Environment]::GetEnvironmentVariable($TokenRef)
    if (-not [string]::IsNullOrWhiteSpace($envValue)) {
        $secureFromEnv = ConvertTo-SecureString -String $envValue.Trim() -AsPlainText -Force
        $envValue = $null
        return [PSCustomObject]@{ SecureToken = $secureFromEnv; Source = "Environment:$TokenRef" }
    }

    # 3) Prompt tersembunyi interaktif
    Write-Host "[INFO] Token untuk '$Alias' tidak ditemukan di secret vault maupun environment variable '$TokenRef'." -ForegroundColor Yellow
    if (-not [string]::IsNullOrWhiteSpace($EndpointAddress)) {
        Write-Host "       Endpoint: $Alias ($EndpointAddress)" -ForegroundColor Gray
    }
    $prompted = Read-Host -Prompt "Masukkan API Token untuk $Alias (input tersembunyi)" -AsSecureString
    if ($null -eq $prompted -or $prompted.Length -eq 0) {
        throw "API Token kosong untuk endpoint '$Alias'."
    }
    return [PSCustomObject]@{ SecureToken = $prompted; Source = 'Prompt' }
}

function ConvertTo-PurePlainToken {
    <#
    .SYNOPSIS
        Konversi SecureString ke String tepat saat akan dipakai Connect-Pfa2Array -ApiToken.
    .NOTES
        Connect-Pfa2Array -ApiToken bertipe System.String sehingga konversi diperlukan.
        Pemanggil WAJIB membersihkan variabel hasil konversi di blok finally.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [System.Security.SecureString]$SecureToken
    )

    return (ConvertFrom-SecureString -SecureString $SecureToken -AsPlainText)
}


# ==============================================================================
# REGION: LOGGING & ROTASI LOG
# ==============================================================================

function Compress-PureArchiveFile {
    <#
    .SYNOPSIS
        Mengompres file arsip log menjadi .zip lalu menghapus file aslinya.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    $zipPath = "$Path.zip"
    try {
        Compress-Archive -LiteralPath $Path -DestinationPath $zipPath -Force -ErrorAction Stop
        Remove-Item -LiteralPath $Path -Force -ErrorAction Stop
    }
    catch {
        Write-Host "[WARN] Gagal mengompres arsip log '$([System.IO.Path]::GetFileName($Path))': $($_.Exception.Message). File arsip tidak dikompres." -ForegroundColor Yellow
    }
}

function Remove-PureExpiredArchive {
    <#
    .SYNOPSIS
        Menghapus file arsip log yang lebih tua dari retentionDays.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$ArchiveDirectory,

        [int]$RetentionDays = 60
    )

    if ($RetentionDays -le 0) { return 0 }
    if (-not (Test-Path -LiteralPath $ArchiveDirectory)) { return 0 }

    $cutoff  = (Get-Date).AddDays(-1 * $RetentionDays)
    $removed = 0

    foreach ($item in @(Get-ChildItem -LiteralPath $ArchiveDirectory -File -ErrorAction SilentlyContinue)) {
        if ($item.LastWriteTime -ge $cutoff) { continue }
        try {
            Remove-Item -LiteralPath $item.FullName -Force -ErrorAction Stop
            $removed++
        }
        catch {
            Write-Host "[WARN] Gagal menghapus arsip lama '$($item.Name)': $($_.Exception.Message)" -ForegroundColor Yellow
        }
    }

    return $removed
}

function Invoke-PureLogRotation {
    <#
    .SYNOPSIS
        Rotasi log aktif berbasis ukuran (maxLogSizeMB) dan pergantian bulan, plus retensi arsip.
    .DESCRIPTION
        - Log aktif : <logDirectory>\snapshot-audit-yyyyMM.csv / .jsonl
        - Arsip     : <logDirectory>\archive\snapshot-audit-yyyyMM-yyyyMMdd-HHmmss.<ext>[.zip]
        Kegagalan rotasi TIDAK menghentikan program (hanya peringatan).
    #>
    param (
        [switch]$IncludeRetention
    )

    if ([string]::IsNullOrWhiteSpace($script:LogDirectory)) { return 0 }
    if (-not (Test-Path -LiteralPath $script:LogDirectory)) { return 0 }
    if ($null -eq $script:Config) { return 0 }

    $maxBytes      = [int64]([double]$script:Config.maxLogSizeMB * 1MB)
    $archiveDir    = Join-Path -Path $script:LogDirectory -ChildPath 'archive'
    $currentMonth  = (Get-Date).ToString('yyyyMM')
    $rotatedCount  = 0

    foreach ($ext in @('csv', 'jsonl')) {
        $files = @(Get-ChildItem -LiteralPath $script:LogDirectory -Filter "snapshot-audit-*.$ext" -File -ErrorAction SilentlyContinue)
        foreach ($file in $files) {
            $monthStamp = ''
            if ($file.Name -match 'snapshot-audit-(\d{6})\.') { $monthStamp = $Matches[1] }

            $oversize   = ($maxBytes -gt 0 -and $file.Length -ge $maxBytes)
            $staleMonth = (-not [string]::IsNullOrWhiteSpace($monthStamp) -and $monthStamp -ne $currentMonth)
            if (-not ($oversize -or $staleMonth)) { continue }

            try {
                if (-not (Test-Path -LiteralPath $archiveDir)) {
                    New-Item -ItemType Directory -Path $archiveDir -Force | Out-Null
                }

                $stamp    = (Get-Date).ToString('yyyyMMdd-HHmmss')
                $baseName = [System.IO.Path]::GetFileNameWithoutExtension($file.Name)
                $target   = Join-Path -Path $archiveDir -ChildPath "$baseName-$stamp.$ext"
                $attempt  = 1
                while (Test-Path -LiteralPath $target) {
                    $target  = Join-Path -Path $archiveDir -ChildPath "$baseName-$stamp-$attempt.$ext"
                    $attempt++
                }

                Move-Item -LiteralPath $file.FullName -Destination $target -Force -ErrorAction Stop
                $rotatedCount++

                if ($script:Config.compressArchive) {
                    Compress-PureArchiveFile -Path $target
                }
            }
            catch {
                Write-Host "[WARN] Rotasi log '$($file.Name)' gagal: $($_.Exception.Message)" -ForegroundColor Yellow
            }
        }
    }

    if ($IncludeRetention) {
        try {
            $removed = Remove-PureExpiredArchive -ArchiveDirectory $archiveDir -RetentionDays ([int]$script:Config.retentionDays)
            if ($removed -gt 0) {
                Write-Host "[INFO] $removed file arsip log lebih tua dari $($script:Config.retentionDays) hari telah dihapus." -ForegroundColor DarkGray
            }
        }
        catch {
            Write-Host "[WARN] Pembersihan arsip log lama gagal: $($_.Exception.Message)" -ForegroundColor Yellow
        }
    }

    return $rotatedCount
}

function Initialize-PureLogging {
    <#
    .SYNOPSIS
        Menyiapkan folder log, menguji hak tulis, dan menjalankan rotasi awal.
    .OUTPUTS
        PSCustomObject { LogDirectory, LogFormat, ActiveLogs, Writable }
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$LogDirectory,

        [Parameter(Mandatory = $true)]
        [ValidateSet('both', 'csv', 'jsonl')]
        [string]$LogFormat
    )

    $script:LogDirectory = $LogDirectory
    $script:LogFormat    = $LogFormat

    if (-not (Test-Path -LiteralPath $LogDirectory)) {
        try {
            New-Item -ItemType Directory -Path $LogDirectory -Force -ErrorAction Stop | Out-Null
        }
        catch {
            throw "Folder log '$LogDirectory' tidak dapat dibuat: $($_.Exception.Message)"
        }
    }

    # Uji hak tulis nyata (bukan hanya keberadaan folder).
    $probePath = Join-Path -Path $LogDirectory -ChildPath ('.write-probe-{0}.tmp' -f $script:RunId)
    try {
        Set-Content -LiteralPath $probePath -Value 'probe' -Encoding utf8 -ErrorAction Stop
        Remove-Item -LiteralPath $probePath -Force -ErrorAction Stop
    }
    catch {
        throw "Folder log '$LogDirectory' tidak dapat ditulis: $($_.Exception.Message)"
    }

    # Rotasi awal (ukuran + pergantian bulan) dan pembersihan arsip lama.
    # Kegagalan di sini tidak menghentikan program.
    try {
        $rotated = Invoke-PureLogRotation -IncludeRetention
        if ($rotated -gt 0) {
            Write-Host "[INFO] $rotated file log lama telah dirotasi ke folder arsip." -ForegroundColor DarkGray
        }
    }
    catch {
        Write-Host "[WARN] Rotasi log awal gagal diproses (program tetap lanjut): $($_.Exception.Message)" -ForegroundColor Yellow
    }

    $monthStamp = (Get-Date).ToString('yyyyMM')
    $activeLogs = [System.Collections.Generic.List[string]]::new()
    if ($LogFormat -in @('both', 'csv')) {
        $activeLogs.Add((Join-Path -Path $LogDirectory -ChildPath "snapshot-audit-$monthStamp.csv"))
    }
    if ($LogFormat -in @('both', 'jsonl')) {
        $activeLogs.Add((Join-Path -Path $LogDirectory -ChildPath "snapshot-audit-$monthStamp.jsonl"))
    }

    return [PSCustomObject]@{
        LogDirectory = $LogDirectory
        LogFormat    = $LogFormat
        ActiveLogs   = @($activeLogs.ToArray())
    }
}

function New-PureAuditRecord {
    <#
    .SYNOPSIS
        Membuat satu baris audit log terstruktur (field & urutan kolom konsisten).
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$InputMode,

        [string]$TicketNumber = '',
        [string]$Suffix = '',
        [string]$EndpointAlias = '',
        [string]$EndpointAddress = '',
        [string]$ArrayName = '',
        [string]$VolumeName = '',
        [string]$SnapshotName = '',
        [string]$PreCheckStatus = '',

        [Parameter(Mandatory = $true)]
        [string]$Action,

        [Parameter(Mandatory = $true)]
        [string]$Status,

        [string]$Message = '',
        [int]$DurationMs = 0
    )

    return [PSCustomObject][ordered]@{
        Timestamp       = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss.fffzzz')
        RunId           = $script:RunId
        Operator        = $script:OperatorName
        HostName        = $script:HostName
        InputMode       = $InputMode
        TicketNumber    = $TicketNumber
        Suffix          = $Suffix
        EndpointAlias   = $EndpointAlias
        EndpointAddress = $EndpointAddress
        ArrayName       = $ArrayName
        VolumeName      = $VolumeName
        SnapshotName    = $SnapshotName
        PreCheckStatus  = $PreCheckStatus
        Action          = $Action
        Status          = $Status
        Message         = $Message
        SdkVersion      = $script:SdkVersion
        DurationMs      = $DurationMs
    }
}

function Write-PureAuditEntry {
    <#
    .SYNOPSIS
        Menulis satu baris audit log ke CSV dan/atau JSONL (sesuai logFormat).
    #>
    param (
        [Parameter(Mandatory = $true)]
        [pscustomobject]$Record
    )

    if ([string]::IsNullOrWhiteSpace($script:LogDirectory)) { return }

    try {
        # Rotasi dicek sebelum menulis agar file aktif tidak melewati batas ukuran.
        Invoke-PureLogRotation | Out-Null

        $monthStamp = (Get-Date).ToString('yyyyMM')
        $format     = $script:LogFormat

        if ($format -in @('both', 'csv')) {
            $csvPath   = Join-Path -Path $script:LogDirectory -ChildPath "snapshot-audit-$monthStamp.csv"
            $csvParams = @{
                LiteralPath = $csvPath
                Append      = $true
                Encoding    = 'utf8'
                Force       = $true
            }
            # -NoTypeInformation sudah obsolete (tanpa efek) sejak PowerShell 7.7; pada
            # PowerShell 7.0-7.6 parameter ini masih diperlukan agar header "#TYPE" tidak ditulis.
            if ($PSVersionTable.PSVersion -lt [version]'7.7') {
                $csvParams['NoTypeInformation'] = $true
            }
            $Record | Export-Csv @csvParams
        }

        if ($format -in @('both', 'jsonl')) {
            $jsonlPath = Join-Path -Path $script:LogDirectory -ChildPath "snapshot-audit-$monthStamp.jsonl"
            ($Record | ConvertTo-Json -Compress -Depth 5) | Add-Content -LiteralPath $jsonlPath -Encoding utf8
        }
    }
    catch {
        Write-Host "[WARN] Gagal menulis audit log: $($_.Exception.Message)" -ForegroundColor Yellow
    }
}


# ==============================================================================
# REGION: FLASHARRAY OPERATIONS (SDK2 / REST API v2)
# ==============================================================================

function Test-PureTcpConnectivity {
    <#
    .SYNOPSIS
        Uji konektivitas TCP (default port 443) dengan timeout pendek agar endpoint
        unreachable tidak membekukan terminal.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$ComputerName,

        [int]$Port = 443,

        [int]$TimeoutMs = 3000
    )

    if ($TimeoutMs -le 0) { $TimeoutMs = 3000 }

    $client = [System.Net.Sockets.TcpClient]::new()
    try {
        $async = $client.BeginConnect($ComputerName, $Port, $null, $null)
        if (-not $async.AsyncWaitHandle.WaitOne($TimeoutMs)) {
            return [PSCustomObject]@{ Ok = $false; Message = "Timeout TCP setelah $TimeoutMs ms" }
        }
        $client.EndConnect($async)
        return [PSCustomObject]@{ Ok = $true; Message = 'OK' }
    }
    catch {
        return [PSCustomObject]@{ Ok = $false; Message = $_.Exception.Message }
    }
    finally {
        try { $client.Dispose() } catch { }
    }
}

function Expand-PureResponseItems {
    <#
    .SYNOPSIS
        Menormalkan hasil cmdlet Get-Pfa2* : menerima objek item langsung maupun
        wrapper respons (MoreItemsRemaining/Items) lalu mengembalikan daftar item.
    .NOTES
        Normalisasi ini membuat script aman terhadap kedua bentuk output SDK2
        tanpa perlu menebak bentuk return sebenarnya.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$Response
    )

    $flat = [System.Collections.Generic.List[object]]::new()
    foreach ($entry in @($Response)) {
        if ($null -eq $entry) { continue }
        $itemsProp = $entry.PSObject.Properties['Items']
        if ($null -ne $itemsProp -and $null -ne $itemsProp.Value) {
            foreach ($child in $itemsProp.Value) { $flat.Add($child) }
        }
        else {
            $flat.Add($entry)
        }
    }
    return $flat.ToArray()
}

function Get-PureArrayIdentity {
    <#
    .SYNOPSIS
        Mengambil identitas ringkas array (nama array + versi API/Purity) dari sesi aktif.
    .DESCRIPTION
        Objek Rest2Api hasil Connect-Pfa2Array sudah memiliki properti ArrayName dan
        ApiVersion. Bila ArrayName kosong, dipakai fallback Get-Pfa2Array.
        # VERIFY: bila objek $FlashArray pada versi SDK Anda tidak memuat ArrayName,
        #          fallback Get-Pfa2Array di bawah ini yang akan dipakai.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [pscustomobject]$Session
    )

    $arrayName  = ''
    $apiVersion = ''

    if ($null -ne $Session.FlashArray) {
        $arrayName  = [string](Get-PurePropertyValue -InputObject $Session.FlashArray -Name 'ArrayName' -Default '')
        $apiVersion = [string](Get-PurePropertyValue -InputObject $Session.FlashArray -Name 'ApiVersion' -Default '')
    }

    if ([string]::IsNullOrWhiteSpace($arrayName) -and $null -ne $Session.FlashArray) {
        try {
            $arrayInfo = @(Get-Pfa2Array -Array $Session.FlashArray -ErrorAction Stop)
            $items     = @(Expand-PureResponseItems -Response $arrayInfo)
            $first     = $items | Select-Object -First 1
            if ($null -ne $first) {
                $arrayName  = [string](Get-PurePropertyValue -InputObject $first -Name 'Name' -Default '')
                $apiVersion = [string](Get-PurePropertyValue -InputObject $first -Name '_Version' -Default $apiVersion)
            }
        }
        catch {
            # Identitas array hanya informatif; kegagalan di sini tidak menggagalkan koneksi.
            $arrayName = ''
        }
    }

    return [PSCustomObject]@{
        ArrayName  = $arrayName
        ApiVersion = $apiVersion
    }
}

function Connect-PureArraySession {
    <#
    .SYNOPSIS
        Membuka sesi ke satu endpoint FlashArray (TCP pre-check + Connect-Pfa2Array).
    .DESCRIPTION
        Mengembalikan objek session. Session selalu di-cache di $script:ArraySessions
        (termasuk yang gagal) agar satu endpoint tidak dihubungi berulang kali.
    .OUTPUTS
        PSCustomObject { Alias, Address, Environment, Connected, FlashArray, ArrayName,
                         ApiVersion, TokenSource, Error, Config }
    #>
    param (
        [Parameter(Mandatory = $true)]
        [pscustomobject]$EndpointConfig
    )

    $alias = [string]$EndpointConfig.alias
    if ($script:ArraySessions.ContainsKey($alias)) {
        return $script:ArraySessions[$alias]
    }

    $session = [PSCustomObject]@{
        Alias       = $alias
        Address     = [string]$EndpointConfig.endpoint
        Environment = [string]$EndpointConfig.environment
        Connected   = $false
        FlashArray  = $null
        ArrayName   = ''
        ApiVersion  = ''
        TokenSource = ''
        Error       = ''
        Config      = $EndpointConfig
    }

    Write-Host "[INFO] Menghubungi endpoint $alias ($($session.Address)) ..." -ForegroundColor Cyan

    # --- Pre-Flight level endpoint: TCP 443 dulu, agar endpoint mati tidak memblokir terminal.
    $tcp = Test-PureTcpConnectivity -ComputerName $session.Address -Port 443 -TimeoutMs ([int]$script:Config.tcpTimeoutMs)
    if (-not $tcp.Ok) {
        $session.Error = "Konektivitas TCP 443 ke $($session.Address) gagal: $($tcp.Message)"
        Write-Host "[ERROR] $($session.Error)" -ForegroundColor Red
        $script:ArraySessions[$alias] = $session
        return $session
    }

    $plainToken = $null
    try {
        $tokenInfo = Resolve-PureApiToken -TokenRef ([string]$EndpointConfig.tokenRef) -Alias $alias -EndpointAddress $session.Address
        $session.TokenSource = $tokenInfo.Source

        # Connect-Pfa2Array -ApiToken bertipe System.String -> konversi sesaat di sini.
        $plainToken = ConvertTo-PurePlainToken -SecureToken $tokenInfo.SecureToken

        $connectParams = @{
            Endpoint = $session.Address
            ApiToken = $plainToken
        }
        if ($EndpointConfig.ignoreCertificateError) {
            $connectParams['IgnoreCertificateError'] = $true
        }
        # # VERIFY: satuan -HttpTimeout (detik vs milidetik) - nilai config dipakai apa adanya.
        if ([int]$script:Config.httpTimeout -gt 0) {
            $connectParams['HttpTimeout'] = [int]$script:Config.httpTimeout
        }

        $flashArray = Connect-Pfa2Array @connectParams -ErrorAction Stop
        if ($null -eq $flashArray) {
            throw 'Connect-Pfa2Array tidak mengembalikan objek sesi array.'
        }

        $session.FlashArray = $flashArray
        $session.Connected  = $true

        $identity = Get-PureArrayIdentity -Session $session
        $session.ArrayName  = $identity.ArrayName
        $session.ApiVersion = $identity.ApiVersion

        $arrayLabel = if (-not [string]::IsNullOrWhiteSpace($session.ArrayName)) { $session.ArrayName } else { '(nama array tidak terbaca)' }
        Write-Host "[OK] Terhubung ke $alias - Array: $arrayLabel - ApiVersion: $($session.ApiVersion) - Token source: $($session.TokenSource)" -ForegroundColor Green
    }
    catch {
        $session.Connected  = $false
        $session.FlashArray = $null
        $session.Error      = Protect-PureSecret -Text $_.Exception.Message -Secret $plainToken
        Write-Host "[ERROR] Gagal terhubung ke $alias ($($session.Address)): $($session.Error)" -ForegroundColor Red
    }
    finally {
        # Bersihkan salinan plain text token secepatnya.
        if ($null -ne $plainToken) { $plainToken = $null }
        [System.GC]::Collect()
        $script:ArraySessions[$alias] = $session
    }

    return $session
}

function Disconnect-PureArraySessions {
    <#
    .SYNOPSIS
        Memutus semua sesi array aktif dengan Disconnect-Pfa2Array.
    #>
    if ($script:ArraySessions.Count -eq 0) { return }

    foreach ($key in @($script:ArraySessions.Keys)) {
        $session = $script:ArraySessions[$key]
        if ($null -eq $session) { continue }
        if (-not $session.Connected) { continue }
        if ($null -eq $session.FlashArray) { continue }

        try {
            Disconnect-Pfa2Array -Array $session.FlashArray -ErrorAction Stop
            Write-Host "[INFO] Sesi $($session.Alias) diputus." -ForegroundColor DarkGray
        }
        catch {
            Write-Host "[WARN] Gagal memutus sesi $($session.Alias): $($_.Exception.Message)" -ForegroundColor Yellow
        }
        finally {
            $session.Connected  = $false
            $session.FlashArray = $null
        }
    }
}

function Get-PureVolumeInventory {
    <#
    .SYNOPSIS
        Mengambil daftar volume satu endpoint (aktif atau destroyed) dengan pagination.
    .DESCRIPTION
        Get-Pfa2Volume -Destroyed bertipe Nullable[bool]; destroyed=false -> volume aktif,
        destroyed=true -> volume yang sudah dihapus (destroyed).
        # VERIFY: semantik -Destroyed $true (apakah hanya mengembalikan objek destroyed).
        # VERIFY: batas maksimum -Limit / -Offset REST API v2 (script memakai $script:DefaultPageSize).
    #>
    param (
        [Parameter(Mandatory = $true)]
        [pscustomobject]$Session,

        [Parameter(Mandatory = $true)]
        [ValidateSet('Active', 'Destroyed')]
        [string]$Scope,

        [int]$PageSize = $script:DefaultPageSize
    )

    if (-not $Session.Connected -or $null -eq $Session.FlashArray) {
        throw "Endpoint $($Session.Alias) tidak terhubung."
    }
    if ($PageSize -le 0) { $PageSize = $script:DefaultPageSize }

    $destroyedFlag = ($Scope -eq 'Destroyed')
    $collected     = [System.Collections.Generic.List[object]]::new()
    $offset        = 0

    for ($iteration = 0; $iteration -lt $script:MaxPageIterations; $iteration++) {
        $pageParams = @{
            Array     = $Session.FlashArray
            Destroyed = [Nullable[bool]]$destroyedFlag
            Limit     = [Nullable[int]]$PageSize
            Offset    = [Nullable[int]]$offset
        }

        $response = @(Get-Pfa2Volume @pageParams -ErrorAction Stop)
        $items    = @(Expand-PureResponseItems -Response $response)
        if ($items.Count -eq 0) { break }

        foreach ($item in $items) { $collected.Add($item) }

        if ($items.Count -lt $PageSize) { break }
        $offset += $items.Count
    }

    return $collected.ToArray()
}

function Get-PureActiveVolumeLookup {
    <#
    .SYNOPSIS
        Lookup volume aktif per endpoint (di-cache) dalam bentuk Dictionary nama -> objek volume.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [pscustomobject]$Session
    )

    $cacheKey = [string]$Session.Alias
    if ($script:VolumeInventoryCache.ContainsKey($cacheKey)) {
        return $script:VolumeInventoryCache[$cacheKey]
    }

    $volumes = @(Get-PureVolumeInventory -Session $Session -Scope 'Active')
    $lookup  = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)

    foreach ($volume in $volumes) {
        $name = [string](Get-PurePropertyValue -InputObject $volume -Name 'Name' -Default '')
        if ([string]::IsNullOrWhiteSpace($name)) { continue }
        if (-not $lookup.ContainsKey($name)) {
            $lookup[$name] = $volume
        }
    }

    $script:VolumeInventoryCache[$cacheKey] = $lookup
    return $lookup
}

function Get-PureDestroyedVolume {
    <#
    .SYNOPSIS
        Mencari satu volume berstatus destroyed (untuk membedakan Destroyed vs NotFound).
    .OUTPUTS
        Objek volume destroyed, atau $null bila tidak ditemukan.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [pscustomobject]$Session,

        [Parameter(Mandatory = $true)]
        [string]$VolumeName
    )

    if (-not $Session.Connected -or $null -eq $Session.FlashArray) { return $null }

    try {
        # Get-Pfa2Volume -Name bertipe System.String (tunggal) - aman untuk satu nama.
        $response = @(Get-Pfa2Volume -Array $Session.FlashArray -Name $VolumeName -Destroyed ([Nullable[bool]]$true) -ErrorAction Stop)
        $items    = @(Expand-PureResponseItems -Response $response)
        foreach ($item in $items) {
            $name = [string](Get-PurePropertyValue -InputObject $item -Name 'Name' -Default '')
            if ($name -ieq $VolumeName) { return $item }
        }
    }
    catch {
        # API mengembalikan error bila volume tidak ada sama sekali -> diperlakukan NotFound.
        return $null
    }

    return $null
}

function Get-PureVolumeSnapshotList {
    <#
    .SYNOPSIS
        Mengambil daftar snapshot untuk satu volume sumber.
    .DESCRIPTION
        Get-Pfa2VolumeSnapshot -SourceName bertipe List[string], sehingga dikirim dalam bentuk
        eksplisit [System.Collections.Generic.List[string]]::new([string[]]@($VolumeName)).
        Cmdlet ini TIDAK memiliki parameter -Suffix, jadi pencocokan suffix dilakukan di sisi client.
        # VERIFY: nama properti return snapshot (Name, Suffix, Destroyed) - lihat Get-Help.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [pscustomobject]$Session,

        [Parameter(Mandatory = $true)]
        [string]$VolumeName,

        [int]$PageSize = $script:DefaultPageSize
    )

    if (-not $Session.Connected -or $null -eq $Session.FlashArray) {
        throw "Endpoint $($Session.Alias) tidak terhubung."
    }
    if ($PageSize -le 0) { $PageSize = $script:DefaultPageSize }

    $sourceList = [System.Collections.Generic.List[string]]::new([string[]]@($VolumeName))
    $collected  = [System.Collections.Generic.List[object]]::new()
    $offset     = 0

    for ($iteration = 0; $iteration -lt $script:MaxPageIterations; $iteration++) {
        $pageParams = @{
            Array      = $Session.FlashArray
            SourceName = $sourceList
            Limit      = [Nullable[int]]$PageSize
            Offset     = [Nullable[int]]$offset
        }

        $response = @(Get-Pfa2VolumeSnapshot @pageParams -ErrorAction Stop)
        $items    = @(Expand-PureResponseItems -Response $response)
        if ($items.Count -eq 0) { break }

        foreach ($item in $items) { $collected.Add($item) }

        if ($items.Count -lt $PageSize) { break }
        $offset += $items.Count
    }

    return $collected.ToArray()
}

function New-PureVolumeSnapshotSingle {
    <#
    .SYNOPSIS
        Membuat SATU snapshot volume (dipanggil per volume di dalam try/catch pemanggil).
    .DESCRIPTION
        -SourceName dikirim sebagai List[string] berisi 1 elemen (kontrak SDK2).
        TagKey / TagValue / AllowThrottle sengaja TIDAK diaktifkan pada default implementasi;
        tambahkan pada splatting bila kelak diperlukan.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [pscustomobject]$Session,

        [Parameter(Mandatory = $true)]
        [string]$VolumeName,

        [Parameter(Mandatory = $true)]
        [string]$Suffix
    )

    if (-not $Session.Connected -or $null -eq $Session.FlashArray) {
        throw "Endpoint $($Session.Alias) tidak terhubung."
    }

    $sourceList = [System.Collections.Generic.List[string]]::new([string[]]@($VolumeName))

    return @(New-Pfa2VolumeSnapshot -Array $Session.FlashArray -SourceName $sourceList -Suffix $Suffix -ErrorAction Stop)
}


# ==============================================================================
# REGION: TARGET IMPORT (MANUAL / BULK FILE) & PRE-CHECK
# ==============================================================================

function Read-PureBulkTargetFile {
    <#
    .SYNOPSIS
        Membaca file .txt daftar volume target (mendukung format AliasEndpoint:Volume).
    .DESCRIPTION
        Aturan parsing:
          - Baris kosong dan baris komentar ('#') diabaikan, setiap baris di-.Trim().
          - 1 nama volume per baris  -> memakai $DefaultEndpointAlias.
          - "Alias:Volume" atau "Alias;Volume" -> memakai alias tsb (harus terdaftar).
          - Duplikat (endpoint + volume) dibersihkan dan jumlahnya dilaporkan.
    .OUTPUTS
        PSCustomObject { Items, DuplicateCount, UnknownAliasCount, FilePath }
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter()]
        [AllowNull()]
        [AllowEmptyString()]
        [string]$DefaultEndpointAlias = '',

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [string[]]$KnownAliases
    )

    $resolvedPath = Resolve-PurePath -Path $Path
    if (-not (Test-Path -LiteralPath $resolvedPath)) {
        throw "File target bulk tidak ditemukan: $Path"
    }

    $aliasLookup = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($known in @($KnownAliases)) {
        if (-not [string]::IsNullOrWhiteSpace($known)) { [void]$aliasLookup.Add($known.Trim()) }
    }

    $items        = [System.Collections.Generic.List[object]]::new()
    $seen         = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $duplicate    = 0
    $unknownAlias = 0
    $lineNumber   = 0
    $defaultAlias = if ($null -eq $DefaultEndpointAlias) { '' } else { $DefaultEndpointAlias.Trim() }

    foreach ($rawLine in @(Get-Content -LiteralPath $resolvedPath -ErrorAction Stop)) {
        $lineNumber++
        if ($null -eq $rawLine) { continue }
        $line = ([string]$rawLine).Trim()

        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        if ($line.StartsWith('#')) { continue }

        $endpointAlias = $defaultAlias
        $volumeName    = $line
        $isUnknown     = $false
        $note          = ''

        $separatorIndex = $line.IndexOfAny([char[]]@(':', ';'))
        if ($separatorIndex -ge 0) {
            $left  = $line.Substring(0, $separatorIndex).Trim()
            $right = $line.Substring($separatorIndex + 1).Trim()

            if (-not [string]::IsNullOrWhiteSpace($left) -and $aliasLookup.Contains($left)) {
                $endpointAlias = $left
                $volumeName    = $right
            }
            else {
                # Sisi kiri bukan alias terdaftar (atau kosong) -> InvalidEndpoint (tidak dibuang).
                $endpointAlias = $left
                $volumeName    = $right
                $isUnknown     = $true
                $unknownAlias++
                $note = if ([string]::IsNullOrWhiteSpace($left)) {
                    'Format Alias:Volume tidak lengkap (alias endpoint kosong sebelum pemisah).'
                }
                else {
                    "Alias endpoint '$left' tidak terdaftar di config."
                }
            }
        }

        if ([string]::IsNullOrWhiteSpace($volumeName)) {
            $note = 'Nama volume kosong pada baris ini.'
            if (-not $isUnknown) {
                $endpointAlias = $endpointAlias.Trim()
            }
        }

        if (-not $isUnknown -and [string]::IsNullOrWhiteSpace($endpointAlias)) {
            $isUnknown = $true
            $note      = 'Baris tidak memakai alias endpoint dan tidak ada default endpoint yang dipilih.'
        }

        $dedupKey = ('{0}|{1}' -f $endpointAlias, $volumeName)
        if (-not $isUnknown) {
            if (-not $seen.Add($dedupKey)) {
                $duplicate++
                continue
            }
        }

        $items.Add([PSCustomObject]@{
            EndpointAlias   = $endpointAlias
            VolumeName      = $volumeName
            LineNumber      = $lineNumber
            RawLine         = $line
            InvalidEndpoint = $isUnknown
            Note            = $note
        })
    }

    return [PSCustomObject]@{
        Items             = @($items.ToArray())
        DuplicateCount    = $duplicate
        UnknownAliasCount = $unknownAlias
        FilePath          = $resolvedPath
    }
}

function Split-PureManualTargets {
    <#
    .SYNOPSIS
        Memecah input manual (single atau dipisah koma) menjadi daftar nama volume unik.
    .OUTPUTS
        PSCustomObject { VolumeNames (string[]), DuplicateCount }
    #>
    param (
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$InputText
    )

    $names     = [System.Collections.Generic.List[string]]::new()
    $seen      = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $duplicate = 0

    foreach ($token in ([string]$InputText -split ',')) {
        $name = $token.Trim()
        if ([string]::IsNullOrWhiteSpace($name)) { continue }
        if ($seen.Add($name)) {
            $names.Add($name)
        }
        else {
            $duplicate++
        }
    }

    return [PSCustomObject]@{
        VolumeNames    = @($names.ToArray())
        DuplicateCount = $duplicate
    }
}

function Get-PureExpectedSnapshotName {
    <#
    .SYNOPSIS
        Menyusun perkiraan nama snapshot: <VolumeName>.<Suffix>.
    .NOTES
        # VERIFY: pola penamaan snapshot FlashArray (asumsi <source>.<suffix>).
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$VolumeName,

        [Parameter(Mandatory = $true)]
        [string]$Suffix
    )

    return ('{0}.{1}' -f $VolumeName, $Suffix)
}

function Test-PureSuffixForVolume {
    <#
    .SYNOPSIS
        Validasi suffix terhadap aturan karakter & panjang nama snapshot untuk satu volume.
    .OUTPUTS
        string[] daftar masalah (kosong = valid).
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$Suffix,

        [Parameter(Mandatory = $true)]
        [string]$VolumeName
    )

    $problems = [System.Collections.Generic.List[string]]::new()

    if ([string]::IsNullOrWhiteSpace($Suffix)) {
        $problems.Add('Suffix kosong.')
    }
    elseif ($Suffix -notmatch $script:SuffixAllowedPattern) {
        $problems.Add("Suffix '$Suffix' memuat karakter tidak diizinkan (pola: $($script:SuffixAllowedPattern)).")
    }

    $fullName = Get-PureExpectedSnapshotName -VolumeName $VolumeName -Suffix $Suffix
    if ($fullName.Length -gt $script:MaxSnapshotNameLength) {
        $problems.Add("Nama snapshot '$fullName' melebihi $($script:MaxSnapshotNameLength) karakter.")
    }

    return $problems.ToArray()
}

function Test-PureSnapshotSuffixExists {
    <#
    .SYNOPSIS
        Cek bentrok snapshot untuk satu volume + suffix (pencocokan di sisi client).
    .DESCRIPTION
        Get-Pfa2VolumeSnapshot tidak memiliki parameter -Suffix, sehingga daftar snapshot
        volume diambil lewat -SourceName lalu dicocokkan Name/Suffix di sisi client.
    .OUTPUTS
        PSCustomObject { Exists, SnapshotName, Warning }
    #>
    param (
        [Parameter(Mandatory = $true)]
        [pscustomobject]$Session,

        [Parameter(Mandatory = $true)]
        [string]$VolumeName,

        [Parameter(Mandatory = $true)]
        [string]$Suffix
    )

    $expected = Get-PureExpectedSnapshotName -VolumeName $VolumeName -Suffix $Suffix

    try {
        $snapshots = @(Get-PureVolumeSnapshotList -Session $Session -VolumeName $VolumeName)
    }
    catch {
        return [PSCustomObject]@{
            Exists       = $false
            SnapshotName = $expected
            Warning      = "Gagal membaca daftar snapshot: $(Protect-PureSecret -Text $_.Exception.Message)"
        }
    }

    foreach ($snapshot in $snapshots) {
        $snapName   = [string](Get-PurePropertyValue -InputObject $snapshot -Name 'Name' -Default '')
        $snapSuffix = [string](Get-PurePropertyValue -InputObject $snapshot -Name 'Suffix' -Default '')
        $destroyed  = Get-PurePropertyValue -InputObject $snapshot -Name 'Destroyed' -Default $null

        if ($null -ne $destroyed -and [bool]$destroyed) { continue }

        if ($snapName -ieq $expected -or $snapSuffix -ieq $Suffix) {
            $resolved = if (-not [string]::IsNullOrWhiteSpace($snapName)) { $snapName } else { $expected }
            return [PSCustomObject]@{
                Exists       = $true
                SnapshotName = $resolved
                Warning      = ''
            }
        }
    }

    return [PSCustomObject]@{
        Exists       = $false
        SnapshotName = $expected
        Warning      = ''
    }
}

function New-PurePlanRow {
    <#
    .SYNOPSIS
        Membuat satu baris rencana eksekusi / hasil pre-check.
    #>
    param (
        [string]$EndpointAlias = '',
        [string]$EndpointAddress = '',
        [string]$ArrayName = '',
        [string]$VolumeName = '',
        [string]$Suffix = '',
        [string]$ExpectedSnapshotName = '',
        [string]$PreCheckStatus = '',
        [string]$Note = '',
        [string]$TicketNumber = '',
        [int]$SourceLine = 0
    )

    return [PSCustomObject]@{
        EndpointAlias        = $EndpointAlias
        EndpointAddress      = $EndpointAddress
        ArrayName            = $ArrayName
        VolumeName           = $VolumeName
        Suffix               = $Suffix
        ExpectedSnapshotName = $ExpectedSnapshotName
        PreCheckStatus       = $PreCheckStatus
        Note                 = $Note
        TicketNumber         = $TicketNumber
        SourceLine           = $SourceLine
    }
}

function Invoke-PureTargetPreCheck {
    <#
    .SYNOPSIS
        Pre-Check semua target volume sebelum eksekusi.
    .DESCRIPTION
        Klasifikasi status per baris:
          Ready               - volume aktif ditemukan & suffix belum dipakai.
          SnapshotExists      - snapshot dengan suffix/nama sama sudah ada (Skipped saat eksekusi).
          NotFound            - nama volume tidak ditemukan di endpoint tsb (diblokir).
          Destroyed           - volume berstatus destroyed (diblokir).
          InvalidEndpoint     - alias endpoint tidak dikenal / tidak ada (diblokir).
          EndpointUnreachable - endpoint gagal dihubungi / inventori gagal dibaca (diblokir).
          InvalidSuffix       - suffix tidak valid untuk volume tsb (diblokir).
    .OUTPUTS
        Array PSCustomObject (lihat New-PurePlanRow).
    #>
    param (
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$Targets,

        [Parameter(Mandatory = $true)]
        [string]$Suffix,

        [Parameter(Mandatory = $true)]
        [string]$TicketNumber,

        [Parameter(Mandatory = $true)]
        [System.Collections.Generic.Dictionary[string, object]]$EndpointLookup
    )

    $planRows = [System.Collections.Generic.List[object]]::new()

    foreach ($target in @($Targets)) {
        $alias      = ([string](Get-PurePropertyValue -InputObject $target -Name 'EndpointAlias' -Default '')).Trim()
        $volumeName = ([string](Get-PurePropertyValue -InputObject $target -Name 'VolumeName' -Default '')).Trim()
        $inputNote  = [string](Get-PurePropertyValue -InputObject $target -Name 'Note' -Default '')
        $lineNumber = [int](Get-PurePropertyValue -InputObject $target -Name 'LineNumber' -Default 0)

        $row = @{
            EndpointAlias        = $alias
            EndpointAddress      = ''
            ArrayName            = ''
            VolumeName           = $volumeName
            Suffix               = $Suffix
            ExpectedSnapshotName = (Get-PureExpectedSnapshotName -VolumeName $volumeName -Suffix $Suffix)
            PreCheckStatus       = ''
            Note                 = ''
            TicketNumber         = $TicketNumber
            SourceLine           = $lineNumber
        }

        # --- 1) Validasi alias endpoint
        if ([string]::IsNullOrWhiteSpace($alias) -or -not $EndpointLookup.ContainsKey($alias)) {
            $row['PreCheckStatus'] = 'InvalidEndpoint'
            $row['Note'] = if (-not [string]::IsNullOrWhiteSpace($inputNote)) {
                $inputNote
            }
            elseif ([string]::IsNullOrWhiteSpace($alias)) {
                'Baris tidak memiliki alias endpoint dan tidak ada default endpoint.'
            }
            else {
                "Alias endpoint '$alias' tidak terdaftar di config."
            }
            $planRows.Add((New-PurePlanRow @row))
            continue
        }

        $endpointConfig        = $EndpointLookup[$alias]
        $row['EndpointAddress'] = [string]$endpointConfig.endpoint

        # --- 2) Pastikan sesi endpoint tersedia (TCP check + Connect-Pfa2Array, di-cache)
        $session = Connect-PureArraySession -EndpointConfig $endpointConfig
        if (-not $session.Connected) {
            $row['PreCheckStatus'] = 'EndpointUnreachable'
            $row['Note']           = [string]$session.Error
            $planRows.Add((New-PurePlanRow @row))
            continue
        }
        $row['ArrayName'] = [string]$session.ArrayName

        # --- 3) Inventori volume aktif endpoint (di-cache per endpoint)
        try {
            $activeLookup = Get-PureActiveVolumeLookup -Session $session
        }
        catch {
            $row['PreCheckStatus'] = 'EndpointUnreachable'
            $row['Note']           = "Gagal membaca inventori volume: $(Protect-PureSecret -Text $_.Exception.Message)"
            $planRows.Add((New-PurePlanRow @row))
            continue
        }

        # --- 4) Keberadaan & status volume
        if (-not $activeLookup.ContainsKey($volumeName)) {
            $destroyedVolume = Get-PureDestroyedVolume -Session $session -VolumeName $volumeName
            if ($null -ne $destroyedVolume) {
                $row['PreCheckStatus'] = 'Destroyed'
                $row['Note']           = 'Volume berstatus destroyed (diblokir dari eksekusi).'
            }
            else {
                $row['PreCheckStatus'] = 'NotFound'
                $row['Note']           = "Volume tidak ditemukan di endpoint $alias (cek typo / salah array)."
            }
            $planRows.Add((New-PurePlanRow @row))
            continue
        }

        # --- 5) Validasi suffix terhadap aturan nama snapshot
        $suffixProblems = @(Test-PureSuffixForVolume -Suffix $Suffix -VolumeName $volumeName)
        if ($suffixProblems.Count -gt 0) {
            $row['PreCheckStatus'] = 'InvalidSuffix'
            $row['Note']           = ($suffixProblems -join ' ')
            $planRows.Add((New-PurePlanRow @row))
            continue
        }

        # --- 6) Cek bentrok snapshot dengan suffix yang sama (pencocokan di sisi client)
        $collision = Test-PureSnapshotSuffixExists -Session $session -VolumeName $volumeName -Suffix $Suffix
        $row['ExpectedSnapshotName'] = $collision.SnapshotName

        if ($collision.Exists) {
            $row['PreCheckStatus'] = 'SnapshotExists'
            $row['Note']           = "Snapshot dengan suffix sama sudah ada: $($collision.SnapshotName) (akan di-Skip)."
        }
        else {
            $row['PreCheckStatus'] = 'Ready'
            $row['Note']           = if (-not [string]::IsNullOrWhiteSpace($collision.Warning)) { $collision.Warning } else { '' }
        }

        $planRows.Add((New-PurePlanRow @row))
    }

    return $planRows.ToArray()
}


# ==============================================================================
# REGION: INTERACTIVE UI
# ==============================================================================

function Show-PureStartupBanner {
    <#
    .SYNOPSIS
        Menampilkan banner ringkas hasil Pre-Flight global.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [pscustomobject]$PreFlight
    )

    $modeColor = if ($script:DryRunMode) { 'Yellow' } else { 'Gray' }
    Write-Host ''
    Write-Host '================================================================' -ForegroundColor Cyan
    Write-Host '        PURE STORAGE VOLUME SNAPSHOT - DAILY OPS TOOL              ' -ForegroundColor White
    Write-Host '================================================================' -ForegroundColor Cyan
    Write-Host " PowerShell : $($PreFlight.PowerShellVersion) ($($PreFlight.Platform))" -ForegroundColor Gray
    Write-Host " SDK2       : PureStoragePowerShellSDK2 $($PreFlight.SdkVersion)" -ForegroundColor Gray
    Write-Host " Config     : $($PreFlight.ConfigPath)" -ForegroundColor Gray
    Write-Host " Endpoints  : $($PreFlight.EndpointCount) endpoint terdaftar" -ForegroundColor Green
    Write-Host " Log aktif  : $($PreFlight.LogSummary)" -ForegroundColor Gray
    Write-Host " Mode       : $($PreFlight.ModeLabel)" -ForegroundColor $modeColor
    Write-Host " RunId      : $($script:RunId)" -ForegroundColor DarkCyan
    Write-Host '================================================================' -ForegroundColor Cyan
}

function Show-PureMainMenu {
    <#
    .SYNOPSIS
        Menampilkan daftar endpoint FlashArray yang terdaftar.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$Endpoints
    )

    Write-Host ''
    Write-Host '---------------- DAFTAR ENDPOINT FLASHARRAY ----------------' -ForegroundColor Cyan
    $index = 0
    foreach ($ep in @($Endpoints)) {
        $index++
        $cert = if ($ep.ignoreCertificateError) { 'IgnoreCert=YES' } else { 'IgnoreCert=NO ' }
        Write-Host ("  [{0}] {1,-14} {2,-12} {3,-38} {4}" -f $index, $ep.alias, $ep.environment, $ep.endpoint, $cert) -ForegroundColor Gray
        if (-not [string]::IsNullOrWhiteSpace([string]$ep.description)) {
            Write-Host ("       {0}" -f $ep.description) -ForegroundColor DarkGray
        }
    }
    Write-Host '------------------------------------------------------------' -ForegroundColor Cyan
    Write-Host '  1,3 / 1-3 = pilih sebagian   A = semua endpoint   B = bulk .txt lintas endpoint' -ForegroundColor DarkGray
    Write-Host '  P = Pre-Check Only (tanpa snapshot)   Q = keluar' -ForegroundColor DarkGray
}

function Resolve-PureIndexSelection {
    <#
    .SYNOPSIS
        Mengubah input pilihan ('1', '1,3,5', '2-4') menjadi daftar angka valid.
    .OUTPUTS
        PSCustomObject { Selected (int[]), Invalid (string[]) }
    #>
    param (
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$InputText,

        [Parameter(Mandatory = $true)]
        [int[]]$ValidNumbers
    )

    $validSet = [System.Collections.Generic.HashSet[int]]::new()
    foreach ($n in @($ValidNumbers)) { [void]$validSet.Add($n) }

    $selected = [System.Collections.Generic.List[int]]::new()
    $seen     = [System.Collections.Generic.HashSet[int]]::new()
    $invalid  = [System.Collections.Generic.List[string]]::new()

    foreach ($token in ([string]$InputText -split ',')) {
        $part = $token.Trim()
        if ([string]::IsNullOrWhiteSpace($part)) { continue }

        if ($part -match '^\d+$') {
            $num = [int]$part
            if ($validSet.Contains($num)) {
                if ($seen.Add($num)) { $selected.Add($num) }
            }
            else {
                $invalid.Add($part)
            }
            continue
        }

        if ($part -match '^(\d+)\s*-\s*(\d+)$') {
            $start = [int]$Matches[1]
            $end   = [int]$Matches[2]
            if ($start -gt $end) { $tmp = $start; $start = $end; $end = $tmp }

            $added = $false
            for ($i = $start; $i -le $end; $i++) {
                if ($validSet.Contains($i)) {
                    if ($seen.Add($i)) { $selected.Add($i) }
                    $added = $true
                }
            }
            if (-not $added) { $invalid.Add($part) }
            continue
        }

        $invalid.Add($part)
    }

    return [PSCustomObject]@{
        Selected = @($selected.ToArray())
        Invalid  = @($invalid.ToArray())
    }
}

function Show-PurePlanTable {
    <#
    .SYNOPSIS
        Menampilkan tabel rencana eksekusi (hasil Pre-Check).
    #>
    param (
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$PlanRows
    )

    Write-Host ''
    Write-Host '==================== TABEL RENCANA EKSEKUSI ====================' -ForegroundColor Cyan
    @($PlanRows) |
        Select-Object EndpointAlias, VolumeName, Suffix, ExpectedSnapshotName, PreCheckStatus, Note |
        Format-Table -AutoSize | Out-Host
}

function Show-PurePreCheckSummary {
    <#
    .SYNOPSIS
        Menampilkan ringkasan hitungan hasil Pre-Check.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$PlanRows
    )

    $rows   = @($PlanRows)
    $counts = [ordered]@{}
    foreach ($status in $script:PreCheckStatuses) {
        $counts[$status] = @($rows | Where-Object { $_.PreCheckStatus -eq $status }).Count
    }

    Write-Host ''
    Write-Host 'Ringkasan Pre-Check ->' -ForegroundColor Cyan
    foreach ($key in $counts.Keys) {
        # Status tambahan hanya ditampilkan bila ada itemnya.
        if ($counts[$key] -eq 0 -and $key -notin @('Ready', 'SnapshotExists', 'NotFound', 'Destroyed')) { continue }
        $color = if ($key -eq 'Ready') { 'Green' } elseif ($key -eq 'SnapshotExists') { 'Yellow' } else { 'Red' }
        Write-Host ("  {0,-20}: {1}" -f $key, $counts[$key]) -ForegroundColor $color
    }
    Write-Host ("  {0,-20}: {1}" -f 'TOTAL', $rows.Count) -ForegroundColor Gray
}

function Show-PureExecutionSummary {
    <#
    .SYNOPSIS
        Menampilkan tabel ringkasan akhir eksekusi.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$Results
    )

    $rows   = @($Results)
    $labels = @('Success', 'Skipped', 'NotFound', 'Destroyed', 'Failed', 'DryRun', 'Cancelled')

    Write-Host ''
    Write-Host '==================== RINGKASAN AKHIR EKSEKUSI ====================' -ForegroundColor Cyan
    $rows | Select-Object EndpointAlias, VolumeName, SnapshotName, Status, DurationMs, Message |
        Format-Table -AutoSize | Out-Host

    Write-Host 'Hitungan status ->' -ForegroundColor Cyan
    foreach ($label in $labels) {
        $count = @($rows | Where-Object { $_.Status -eq $label }).Count
        $color = if ($label -eq 'Success') { 'Green' }
                 elseif ($label -eq 'DryRun') { 'Cyan' }
                 elseif ($label -eq 'Skipped') { 'Yellow' }
                 elseif ($count -gt 0) { 'Red' }
                 else { 'DarkGray' }
        Write-Host ("  {0,-10}: {1}" -f $label, $count) -ForegroundColor $color
    }
}

function Read-PureTicketNumber {
    <#
    .SYNOPSIS
        Prompt NOTIKET dengan validasi terhadap ticketPattern di config.
    .OUTPUTS
        String NOTIKET (uppercase), atau '' bila operator membatalkan (input kosong).
    #>
    $pattern = [string]$script:Config.ticketPattern

    while ($true) {
        $answer = Read-Host "Masukkan NOTIKET (pola regex: $pattern, contoh: CHG-0000-000000) - kosong = batal"
        $value  = ([string]$answer).Trim().ToUpperInvariant()

        if ([string]::IsNullOrWhiteSpace($value)) { return '' }

        try {
            if ($value -notmatch $pattern) {
                Write-Host "[WARN] NOTIKET '$value' tidak sesuai pola $pattern." -ForegroundColor Yellow
                continue
            }
        }
        catch {
            Write-Host "[ERROR] ticketPattern tidak valid di config: $($_.Exception.Message)" -ForegroundColor Red
            return ''
        }

        return $value
    }
}

function Read-PureDatePart {
    <#
    .SYNOPSIS
        Prompt DDMM (default tanggal lokal hari ini) dengan validasi tanggal.
    .OUTPUTS
        String DDMM 4 digit, atau '' bila dibatalkan.
    #>
    $default = Get-Date -Format 'ddMM'
    $year    = (Get-Date).Year

    while ($true) {
        $answer = Read-Host "Masukkan DDMM (Enter = default hari ini: $default) - 'x' = batal"
        $value  = ([string]$answer).Trim()

        if ($value -ieq 'x') { return '' }
        if ([string]::IsNullOrWhiteSpace($value)) { return $default }
        if ($value -notmatch '^\d{4}$') {
            Write-Host '[WARN] Format DDMM harus 4 digit angka (contoh: 0101 untuk 1 Januari).' -ForegroundColor Yellow
            continue
        }

        $day   = [int]$value.Substring(0, 2)
        $month = [int]$value.Substring(2, 2)
        if ($day -lt 1 -or $day -gt 31 -or $month -lt 1 -or $month -gt 12) {
            Write-Host "[WARN] Tanggal tidak valid: DD=$day MM=$month." -ForegroundColor Yellow
            continue
        }

        try {
            [datetime]::new($year, $month, $day) | Out-Null
        }
        catch {
            Write-Host "[WARN] Tanggal $day/$month tidak ada pada tahun $year." -ForegroundColor Yellow
            continue
        }

        return $value
    }
}

function Get-PureSuffixInput {
    <#
    .SYNOPSIS
        Mengumpulkan NOTIKET + DDMM lalu menyusun suffix DDMM-NOTIKET (dengan validasi).
    .OUTPUTS
        PSCustomObject { TicketNumber, DatePart, Suffix } atau $null bila dibatalkan.
    #>
    param (
        [Parameter()]
        [AllowEmptyCollection()]
        [string[]]$VolumeNames = @()
    )

    $longestName = ''
    foreach ($name in @($VolumeNames)) {
        if ([string]::IsNullOrWhiteSpace($name)) { continue }
        if ($name.Length -gt $longestName.Length) { $longestName = $name }
    }

    while ($true) {
        $ticket = Read-PureTicketNumber
        if ([string]::IsNullOrWhiteSpace($ticket)) { return $null }

        $ddmm = Read-PureDatePart
        if ([string]::IsNullOrWhiteSpace($ddmm)) { return $null }

        $suffix = '{0}-{1}' -f $ddmm, $ticket

        if (-not [string]::IsNullOrWhiteSpace($longestName)) {
            $problems = @(Test-PureSuffixForVolume -Suffix $suffix -VolumeName $longestName)
            if ($problems.Count -gt 0) {
                Write-Host "[WARN] Suffix '$suffix' tidak valid untuk volume terpanjang '$longestName': $($problems -join ' ')" -ForegroundColor Yellow
                $retry = ([string](Read-Host 'Ulangi input NOTIKET/DDMM? [Y] ulangi / [N] batal')).Trim()
                if ($retry -notmatch '^[Yy]') { return $null }
                continue
            }
        }

        return [PSCustomObject]@{
            TicketNumber = $ticket
            DatePart     = $ddmm
            Suffix       = $suffix
        }
    }
}

function Request-PureExecutionDecision {
    <#
    .SYNOPSIS
        Menampilkan pilihan konfirmasi akhir eksekusi.
    .OUTPUTS
        'Execute' | 'DryRun' | 'Export' | 'Cancel'
    #>
    param (
        [Parameter(Mandatory = $true)]
        [int]$ReadyCount,

        [int]$SkippedCount = 0
    )

    while ($true) {
        Write-Host ''
        Write-Host "Konfirmasi eksekusi - item Ready: $ReadyCount, item akan di-Skip: $SkippedCount" -ForegroundColor Cyan
        Write-Host '  [Y] Jalankan pembuatan snapshot HANYA untuk item Ready' -ForegroundColor Green
        Write-Host '  [D] Dry-Run / simulasi (tidak membuat snapshot sungguhan)' -ForegroundColor Yellow
        Write-Host '  [P] Export hasil Pre-Check ke log saja (tanpa eksekusi)' -ForegroundColor Cyan
        Write-Host '  [C] Batalkan (kembali ke menu)' -ForegroundColor Red

        $answer = ([string](Read-Host 'Pilih [Y/D/P/C]')).Trim().ToUpperInvariant()
        switch ($answer) {
            'Y' {
                if ($ReadyCount -le 0) {
                    Write-Host '[WARN] Tidak ada item Ready untuk dieksekusi.' -ForegroundColor Yellow
                }
                else {
                    return 'Execute'
                }
            }
            'D' { return 'DryRun' }
            'P' { return 'Export' }
            'C' { return 'Cancel' }
            default { Write-Host "[WARN] Pilihan '$answer' tidak dikenal." -ForegroundColor Yellow }
        }
    }
}

function Select-PureEndpointTarget {
    <#
    .SYNOPSIS
        Menu pilih endpoint: satu, sebagian ('1,3'), rentang ('1-3'), semua ('A'),
        bulk .txt lintas endpoint ('B'), Pre-Check Only ('P'), atau keluar ('Q').
    .OUTPUTS
        PSCustomObject { Mode = 'Endpoints'|'BulkFile'|'Quit', Endpoints, PreCheckOnly }
    #>
    param (
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$Endpoints
    )

    $all     = @($Endpoints)
    $numbers = @(1..$all.Count)

    while ($true) {
        $preCheckOnly = $false
        $answer = ([string](Read-Host "`nPilih endpoint [1-$($all.Count) | 1,3 | 1-3 | A=Semua | B=Bulk .txt lintas endpoint | P=Pre-Check Only | Q=Keluar]")).Trim()

        if ([string]::IsNullOrWhiteSpace($answer)) {
            Write-Host '[WARN] Input kosong.' -ForegroundColor Yellow
            continue
        }

        if ($answer -match '^[Qq]') {
            return [PSCustomObject]@{ Mode = 'Quit'; Endpoints = @(); PreCheckOnly = $false }
        }

        if ($answer -match '^[Bb]') {
            return [PSCustomObject]@{ Mode = 'BulkFile'; Endpoints = @(); PreCheckOnly = $false }
        }

        if ($answer -match '^[Pp]') {
            $preCheckOnly = $true
            $answer = ([string](Read-Host "Pre-Check Only - pilih endpoint [1-$($all.Count) | 1,3 | 1-3 | A=Semua]")).Trim()
            if ($answer -match '^[Bb]') {
                return [PSCustomObject]@{ Mode = 'BulkFile'; Endpoints = @(); PreCheckOnly = $true }
            }
        }

        if ($answer -match '^[Aa]') {
            return [PSCustomObject]@{ Mode = 'Endpoints'; Endpoints = $all; PreCheckOnly = $preCheckOnly }
        }

        $resolved = Resolve-PureIndexSelection -InputText $answer -ValidNumbers $numbers
        if (@($resolved.Invalid).Count -gt 0) {
            Write-Host "[WARN] Pilihan tidak valid: $((@($resolved.Invalid)) -join ', '). Gunakan angka 1-$($all.Count), rentang 1-3, 'A', 'B', 'P', atau 'Q'." -ForegroundColor Yellow
            continue
        }
        if (@($resolved.Selected).Count -eq 0) {
            Write-Host '[WARN] Tidak ada endpoint yang dipilih.' -ForegroundColor Yellow
            continue
        }

        $selected = [System.Collections.Generic.List[object]]::new()
        foreach ($n in @($resolved.Selected)) {
            $selected.Add($all[$n - 1])
        }

        return [PSCustomObject]@{
            Mode          = 'Endpoints'
            Endpoints     = @($selected.ToArray())
            PreCheckOnly  = $preCheckOnly
        }
    }
}

function Select-PureTargetMode {
    <#
    .SYNOPSIS
        Menu mode pemilihan target volume.
    .OUTPUTS
        'Browse' | 'Manual' | 'BulkFile' | 'Back'
    #>
    while ($true) {
        Write-Host ''
        Write-Host '---------------- MODE PEMILIHAN TARGET VOLUME ----------------' -ForegroundColor Cyan
        Write-Host '  [1] Browse interaktif (daftar volume aktif dari array)' -ForegroundColor Green
        Write-Host '  [2] Input manual (1 nama atau beberapa nama dipisah koma)' -ForegroundColor Green
        Write-Host '  [3] Import bulk file .txt (mendukung format Alias:Volume)' -ForegroundColor Green
        Write-Host '  [0] Kembali ke menu endpoint' -ForegroundColor DarkGray

        $answer = ([string](Read-Host 'Pilih mode [1/2/3/0]')).Trim()
        switch ($answer) {
            '1' { return 'Browse' }
            '2' { return 'Manual' }
            '3' { return 'BulkFile' }
            '0' { return 'Back' }
            default { Write-Host "[WARN] Pilihan '$answer' tidak dikenal." -ForegroundColor Yellow }
        }
    }
}

function Select-PureVolumesInteractive {
    <#
    .SYNOPSIS
        Browse interaktif daftar volume aktif dari endpoint yang sudah terhubung.
    .DESCRIPTION
        Mendukung filter kata kunci serta pemilihan: satu (1), multi (1,3,5), atau rentang (2-4).
    .OUTPUTS
        Array PSCustomObject { EndpointAlias, VolumeName, Note, LineNumber }
    #>
    param (
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$Sessions
    )

    $catalog = [System.Collections.Generic.List[object]]::new()
    foreach ($session in @($Sessions)) {
        if (-not $session.Connected) {
            Write-Host "[WARN] Endpoint $($session.Alias) tidak terhubung - daftar volume dilewati." -ForegroundColor Yellow
            continue
        }
        try {
            $lookup = Get-PureActiveVolumeLookup -Session $session
            foreach ($key in @($lookup.Keys)) {
                $catalog.Add([PSCustomObject]@{
                    EndpointAlias = [string]$session.Alias
                    VolumeName    = [string]$key
                })
            }
        }
        catch {
            Write-Host "[WARN] Gagal mengambil daftar volume $($session.Alias): $(Protect-PureSecret -Text $_.Exception.Message)" -ForegroundColor Yellow
        }
    }

    if ($catalog.Count -eq 0) {
        Write-Host '[WARN] Tidak ada volume aktif yang bisa ditampilkan.' -ForegroundColor Yellow
        return @()
    }

    $sorted  = @($catalog | Sort-Object -Property EndpointAlias, VolumeName)
    $keyword = ''

    while ($true) {
        $filtered = if ([string]::IsNullOrWhiteSpace($keyword)) {
            $sorted
        }
        else {
            @($sorted | Where-Object { $_.VolumeName -like "*$keyword*" -or $_.EndpointAlias -like "*$keyword*" })
        }

        Write-Host ''
        Write-Host ("---------------- DAFTAR VOLUME ({0} item{1}) ----------------" -f $filtered.Count, $(if ([string]::IsNullOrWhiteSpace($keyword)) { '' } else { ", filter: '$keyword'" })) -ForegroundColor Cyan
        if ($filtered.Count -eq 0) {
            Write-Host '  (tidak ada volume yang cocok dengan filter)' -ForegroundColor Yellow
        }
        else {
            $i = 0
            foreach ($item in $filtered) {
                $i++
                Write-Host ("  [{0,3}] {1,-14} {2}" -f $i, $item.EndpointAlias, $item.VolumeName) -ForegroundColor Gray
            }
        }
        Write-Host '-------------------------------------------------------------' -ForegroundColor Cyan
        Write-Host "  Pilih: 1 | 1,3,5 | 2-4   F = filter kata kunci   Enter = kembali" -ForegroundColor DarkGray

        $answer = ([string](Read-Host 'Pilihan')).Trim()
        if ([string]::IsNullOrWhiteSpace($answer)) { return @() }

        if ($answer -match '^[Ff]') {
            $newKeyword = ([string](Read-Host "Kata kunci filter (Enter = hapus filter, sekarang: '$keyword')")).Trim()
            $keyword = $newKeyword
            continue
        }

        if ($filtered.Count -eq 0) {
            Write-Host '[WARN] Daftar kosong, ubah filter terlebih dahulu.' -ForegroundColor Yellow
            continue
        }

        $resolved = Resolve-PureIndexSelection -InputText $answer -ValidNumbers @(1..$filtered.Count)
        if (@($resolved.Invalid).Count -gt 0) {
            Write-Host "[WARN] Pilihan tidak valid: $((@($resolved.Invalid)) -join ', ')." -ForegroundColor Yellow
            continue
        }
        if (@($resolved.Selected).Count -eq 0) {
            Write-Host '[WARN] Tidak ada volume yang dipilih.' -ForegroundColor Yellow
            continue
        }

        $targets = [System.Collections.Generic.List[object]]::new()
        foreach ($n in @($resolved.Selected)) {
            $entry = $filtered[$n - 1]
            $targets.Add([PSCustomObject]@{
                EndpointAlias = [string]$entry.EndpointAlias
                VolumeName    = [string]$entry.VolumeName
                Note          = ''
                LineNumber    = 0
            })
        }

        return @($targets.ToArray())
    }
}

function Invoke-PureSnapshotExecution {
    <#
    .SYNOPSIS
        Eksekusi pembuatan snapshot per volume (resilien: isolasi error per volume & per endpoint).
    .DESCRIPTION
        - Item non-Ready tidak dieksekusi, tetapi tetap dicatat ke audit log
          (Skipped / NotFound / Destroyed / Failed).
        - Mode Dry-Run tidak memanggil API pembuatan snapshot sama sekali.
        - Setiap item diukur durasinya (DurationMs) untuk audit log.
    .OUTPUTS
        Array PSCustomObject (baris audit log yang juga dipakai ringkasan akhir).
    #>
    param (
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$PlanRows,

        [Parameter(Mandatory = $true)]
        [string]$InputMode,

        [Parameter(Mandatory = $true)]
        [string]$TicketNumber,

        [Parameter(Mandatory = $true)]
        [string]$Suffix,

        [Parameter()]
        [System.Collections.Generic.Dictionary[string, object]]$EndpointLookup,

        [switch]$ForceDryRun
    )

    $dryRun  = ($ForceDryRun.IsPresent -or $script:DryRunMode -or $WhatIfPreference)
    $action  = if ($dryRun) { 'DryRun' } else { 'CreateSnapshot' }
    $results = [System.Collections.Generic.List[object]]::new()

    foreach ($row in @($PlanRows)) {
        $stopwatch    = [System.Diagnostics.Stopwatch]::StartNew()
        $status       = ''
        $message      = ''
        $snapshotName = [string]$row.ExpectedSnapshotName

        switch ([string]$row.PreCheckStatus) {
            'SnapshotExists' {
                $status  = 'Skipped'
                $message = 'Snapshot dengan suffix sama sudah ada - dilewati.'
            }
            'NotFound' {
                $status  = 'NotFound'
                $message = [string]$row.Note
            }
            'Destroyed' {
                $status  = 'Destroyed'
                $message = [string]$row.Note
            }
            'InvalidEndpoint' {
                $status  = 'Failed'
                $message = [string]$row.Note
            }
            'EndpointUnreachable' {
                $status  = 'Failed'
                $message = [string]$row.Note
            }
            'InvalidSuffix' {
                $status  = 'Failed'
                $message = [string]$row.Note
            }
            'Ready' {
                if ($dryRun) {
                    $status  = 'DryRun'
                    $message = 'Simulasi Dry-Run: tidak ada snapshot dibuat.'
                    # Catatan: New-Pfa2VolumeSnapshotTest tersedia di SDK2 dengan parameter
                    # identik, namun perilakunya belum diverifikasi.
                    # # VERIFY: perilaku riil New-Pfa2VolumeSnapshotTest (endpoint test REST API v2).
                }
                else {
                    # Sesi diambil dari cache; bila sesi hilang/terputus, coba hubung ulang
                    # memakai endpoint config (resilien terhadap sesi yang drop).
                    $session = $null
                    if ($script:ArraySessions.ContainsKey([string]$row.EndpointAlias)) {
                        $session = $script:ArraySessions[[string]$row.EndpointAlias]
                    }
                    if (($null -eq $session -or -not $session.Connected) -and
                        $null -ne $EndpointLookup -and $EndpointLookup.ContainsKey([string]$row.EndpointAlias)) {
                        $session = Connect-PureArraySession -EndpointConfig $EndpointLookup[[string]$row.EndpointAlias]
                    }

                    if ($null -eq $session -or -not $session.Connected) {
                        $status  = 'Failed'
                        $reason  = if ($null -ne $session -and -not [string]::IsNullOrWhiteSpace([string]$session.Error)) { [string]$session.Error } else { 'sesi tidak tersedia' }
                        $message = "Endpoint $($row.EndpointAlias) tidak dapat dihubungi saat eksekusi: $reason"
                    }
                    else {
                        $allowed = $true
                        if ($null -ne $script:MainPSCmdlet) {
                            $allowed = $script:MainPSCmdlet.ShouldProcess(
                                ("{0}/{1}" -f $row.EndpointAlias, $row.VolumeName),
                                ("Buat volume snapshot dengan suffix '{0}'" -f $Suffix)
                            )
                        }

                        if (-not $allowed) {
                            $status  = 'Cancelled'
                            $message = 'Dibatalkan oleh ShouldProcess (-WhatIf / -Confirm).'
                        }
                        else {
                            try {
                                $created = @(New-PureVolumeSnapshotSingle -Session $session -VolumeName ([string]$row.VolumeName) -Suffix $Suffix)

                                $status  = 'Success'
                                $apiName = [string](Get-PurePropertyValue -InputObject ($created | Select-Object -First 1) -Name 'Name' -Default '')
                                if (-not [string]::IsNullOrWhiteSpace($apiName)) { $snapshotName = $apiName }
                                $message = "Snapshot dibuat (objek dikembalikan API: $($created.Count))."
                            }
                            catch {
                                $status  = 'Failed'
                                $message = Protect-PureSecret -Text $_.Exception.Message
                            }
                        }
                    }
                }
            }
            default {
                $status  = 'Failed'
                $message = "PreCheckStatus tidak dikenal: '$($row.PreCheckStatus)'."
            }
        }

        $stopwatch.Stop()
        $durationMs = [int]$stopwatch.ElapsedMilliseconds

        $record = New-PureAuditRecord -InputMode $InputMode -TicketNumber $TicketNumber -Suffix $Suffix `
            -EndpointAlias ([string]$row.EndpointAlias) -EndpointAddress ([string]$row.EndpointAddress) `
            -ArrayName ([string]$row.ArrayName) -VolumeName ([string]$row.VolumeName) `
            -SnapshotName $snapshotName -PreCheckStatus ([string]$row.PreCheckStatus) `
            -Action $action -Status $status -Message $message -DurationMs $durationMs

        Write-PureAuditEntry -Record $record
        $results.Add($record)

        $color = if ($status -eq 'Success') { 'Green' }
                 elseif ($status -in @('DryRun', 'Skipped')) { 'Yellow' }
                 else { 'Red' }
        Write-Host ("  [{0,-9}] {1,-14} {2,-30} {3} ({4} ms)" -f $status, $record.EndpointAlias, $record.VolumeName, $record.SnapshotName, $durationMs) -ForegroundColor $color
    }

    return $results.ToArray()
}

function Write-PurePreCheckOnlyLog {
    <#
    .SYNOPSIS
        Menulis hasil Pre-Check ke audit log tanpa eksekusi snapshot (Action = PreCheckOnly).
    #>
    param (
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$PlanRows,

        [Parameter(Mandatory = $true)]
        [string]$InputMode,

        [Parameter(Mandatory = $true)]
        [string]$TicketNumber,

        [Parameter(Mandatory = $true)]
        [string]$Suffix
    )

    foreach ($row in @($PlanRows)) {
        $status = switch ([string]$row.PreCheckStatus) {
            'Ready'          { 'Success' }
            'SnapshotExists' { 'Skipped' }
            'NotFound'       { 'NotFound' }
            'Destroyed'      { 'Destroyed' }
            default          { 'Failed' }
        }

        $message = [string]$row.Note
        if ([string]::IsNullOrWhiteSpace($message)) {
            $message = "Pre-Check selesai dengan status $($row.PreCheckStatus)."
        }

        $record = New-PureAuditRecord -InputMode $InputMode -TicketNumber $TicketNumber -Suffix $Suffix `
            -EndpointAlias ([string]$row.EndpointAlias) -EndpointAddress ([string]$row.EndpointAddress) `
            -ArrayName ([string]$row.ArrayName) -VolumeName ([string]$row.VolumeName) `
            -SnapshotName ([string]$row.ExpectedSnapshotName) -PreCheckStatus ([string]$row.PreCheckStatus) `
            -Action 'PreCheckOnly' -Status $status -Message $message -DurationMs 0

        Write-PureAuditEntry -Record $record
    }
}

function Write-PureCancelLog {
    <#
    .SYNOPSIS
        Mencatat pembatalan batch ke audit log (Status = Cancelled) untuk semua item rencana.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$PlanRows,

        [Parameter(Mandatory = $true)]
        [string]$InputMode,

        [Parameter(Mandatory = $true)]
        [string]$TicketNumber,

        [Parameter(Mandatory = $true)]
        [string]$Suffix,

        [string]$Reason = 'Dibatalkan oleh operator.'
    )

    foreach ($row in @($PlanRows)) {
        $record = New-PureAuditRecord -InputMode $InputMode -TicketNumber $TicketNumber -Suffix $Suffix `
            -EndpointAlias ([string]$row.EndpointAlias) -EndpointAddress ([string]$row.EndpointAddress) `
            -ArrayName ([string]$row.ArrayName) -VolumeName ([string]$row.VolumeName) `
            -SnapshotName ([string]$row.ExpectedSnapshotName) -PreCheckStatus ([string]$row.PreCheckStatus) `
            -Action 'CreateSnapshot' -Status 'Cancelled' -Message $Reason -DurationMs 0

        Write-PureAuditEntry -Record $record
    }
}

function Invoke-PureSnapshotBatch {
    <#
    .SYNOPSIS
        Orkestrasi satu batch: input suffix -> Pre-Check -> tabel rencana -> konfirmasi -> eksekusi.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$Targets,

        [Parameter(Mandatory = $true)]
        [System.Collections.Generic.Dictionary[string, object]]$EndpointLookup,

        [Parameter(Mandatory = $true)]
        [ValidateSet('Interactive', 'Manual', 'BulkFile')]
        [string]$InputMode,

        [switch]$PreCheckOnly
    )

    $targetList = @($Targets)
    if ($targetList.Count -eq 0) {
        Write-Host '[WARN] Tidak ada target volume untuk diproses.' -ForegroundColor Yellow
        return
    }

    $volumeNames = @($targetList | ForEach-Object { [string](Get-PurePropertyValue -InputObject $_ -Name 'VolumeName' -Default '') })
    $suffixInfo  = Get-PureSuffixInput -VolumeNames $volumeNames
    if ($null -eq $suffixInfo) {
        Write-Host '[INFO] Input NOTIKET/DDMM dibatalkan. Kembali ke menu.' -ForegroundColor Yellow
        return
    }

    Write-Host ("`n[INFO] Suffix snapshot: {0}  (DDMM={1}, NOTIKET={2})" -f $suffixInfo.Suffix, $suffixInfo.DatePart, $suffixInfo.TicketNumber) -ForegroundColor Cyan

    $planRows = @(Invoke-PureTargetPreCheck -Targets $targetList -Suffix $suffixInfo.Suffix -TicketNumber $suffixInfo.TicketNumber -EndpointLookup $EndpointLookup)
    if ($planRows.Count -eq 0) {
        Write-Host '[WARN] Pre-Check tidak menghasilkan baris rencana.' -ForegroundColor Yellow
        return
    }

    Show-PurePlanTable -PlanRows $planRows
    Show-PurePreCheckSummary -PlanRows $planRows

    # --- Mode Pre-Check Only (tanpa eksekusi snapshot)
    if ($PreCheckOnly) {
        Write-PurePreCheckOnlyLog -PlanRows $planRows -InputMode $InputMode -TicketNumber $suffixInfo.TicketNumber -Suffix $suffixInfo.Suffix
        Write-Host '[INFO] Mode Pre-Check Only: tidak ada snapshot dibuat. Hasil sudah dicatat ke audit log.' -ForegroundColor Green
        return
    }

    $ready   = @($planRows | Where-Object { $_.PreCheckStatus -eq 'Ready' })
    $skipped = @($planRows | Where-Object { $_.PreCheckStatus -eq 'SnapshotExists' })
    $blocked = @($planRows | Where-Object { $_.PreCheckStatus -notin @('Ready', 'SnapshotExists') })

    # --- Bila ada item bermasalah, operator diberi pilihan
    if ($blocked.Count -gt 0) {
        Write-Host "`n[WARN] $($blocked.Count) item bermasalah (NotFound / Destroyed / InvalidEndpoint / EndpointUnreachable / InvalidSuffix)." -ForegroundColor Yellow
        $decided = $false
        while (-not $decided) {
            $answer = ([string](Read-Host "Lanjutkan hanya item 'Ready' [Y] | Revisi target/file [R] | Batalkan [C]")).Trim().ToUpperInvariant()
            switch ($answer) {
                'Y' { $decided = $true }
                'R' {
                    Write-Host '[INFO] Silakan ulangi pemilihan target atau perbaiki file .txt, lalu jalankan lagi.' -ForegroundColor Cyan
                    return
                }
                'C' {
                    Write-PureCancelLog -PlanRows $planRows -InputMode $InputMode -TicketNumber $suffixInfo.TicketNumber `
                        -Suffix $suffixInfo.Suffix -Reason 'Dibatalkan operator karena terdapat item pre-check bermasalah.'
                    Write-Host '[INFO] Batch dibatalkan dan tercatat di audit log.' -ForegroundColor Yellow
                    return
                }
                default { Write-Host "[WARN] Pilihan '$answer' tidak dikenal." -ForegroundColor Yellow }
            }
        }
    }

    # --- Konfirmasi akhir
    $decision = Request-PureExecutionDecision -ReadyCount $ready.Count -SkippedCount $skipped.Count
    switch ($decision) {
        'Execute' {
            Write-Host "`n[INFO] Eksekusi snapshot untuk $($ready.Count) item Ready ..." -ForegroundColor Cyan
            $results = @(Invoke-PureSnapshotExecution -PlanRows $planRows -InputMode $InputMode `
                    -TicketNumber $suffixInfo.TicketNumber -Suffix $suffixInfo.Suffix -EndpointLookup $EndpointLookup)
            Show-PureExecutionSummary -Results $results
        }
        'DryRun' {
            Write-Host "`n[INFO] Mode Dry-Run: simulasi untuk $($ready.Count) item Ready (tidak ada snapshot dibuat)." -ForegroundColor Yellow
            $results = @(Invoke-PureSnapshotExecution -PlanRows $planRows -InputMode $InputMode `
                    -TicketNumber $suffixInfo.TicketNumber -Suffix $suffixInfo.Suffix -EndpointLookup $EndpointLookup -ForceDryRun)
            Show-PureExecutionSummary -Results $results
        }
        'Export' {
            Write-PurePreCheckOnlyLog -PlanRows $planRows -InputMode $InputMode -TicketNumber $suffixInfo.TicketNumber -Suffix $suffixInfo.Suffix
            Write-Host '[INFO] Hasil Pre-Check diexport ke audit log (tanpa eksekusi snapshot).' -ForegroundColor Green
        }
        'Cancel' {
            Write-PureCancelLog -PlanRows $planRows -InputMode $InputMode -TicketNumber $suffixInfo.TicketNumber -Suffix $suffixInfo.Suffix
            Write-Host '[INFO] Batch dibatalkan (tercatat di audit log).' -ForegroundColor Yellow
        }
    }
}

function Select-PureSingleEndpoint {
    <#
    .SYNOPSIS
        Meminta operator memilih SATU endpoint dari daftar config (untuk input manual).
    .OUTPUTS
        Endpoint config terpilih, atau $null bila dibatalkan.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$EndpointConfigs
    )

    $list = @($EndpointConfigs)
    if ($list.Count -eq 0) { return $null }
    if ($list.Count -eq 1) { return $list[0] }

    while ($true) {
        Write-Host ''
        Write-Host 'Pilih endpoint untuk target manual:' -ForegroundColor Cyan
        $i = 0
        foreach ($ep in $list) {
            $i++
            Write-Host ("  [{0}] {1,-14} {2,-12} {3}" -f $i, $ep.alias, $ep.environment, $ep.endpoint) -ForegroundColor Gray
        }
        Write-Host '  [0] Batal' -ForegroundColor DarkGray

        $answer = ([string](Read-Host 'Pilihan endpoint')).Trim()
        if ($answer -eq '0' -or [string]::IsNullOrWhiteSpace($answer)) { return $null }

        if ($answer -match '^\d+$') {
            $num = [int]$answer
            if ($num -ge 1 -and $num -le $list.Count) { return $list[$num - 1] }
        }
        Write-Host "[WARN] Pilihan '$answer' tidak valid." -ForegroundColor Yellow
    }
}

function Get-PureBulkFileTargets {
    <#
    .SYNOPSIS
        Menanyakan path file .txt, default endpoint, lalu mem-parsing daftar target bulk.
    .OUTPUTS
        Array PSCustomObject { EndpointAlias, VolumeName, LineNumber, RawLine, InvalidEndpoint, Note }
    #>
    param (
        [Parameter(Mandatory = $true)]
        [System.Collections.Generic.Dictionary[string, object]]$EndpointLookup,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$CandidateEndpoints
    )

    $defaultPath = [string]$script:TargetFileDefault
    $prompt = if (-not [string]::IsNullOrWhiteSpace($defaultPath)) {
        "Path file .txt target [Enter = $defaultPath] - kosong lalu Enter = batal"
    }
    else {
        'Path file .txt target (contoh: .\sample-targets.example.txt) - kosong = batal'
    }

    $path = ([string](Read-Host $prompt)).Trim()
    if ([string]::IsNullOrWhiteSpace($path)) { $path = $defaultPath }
    if ([string]::IsNullOrWhiteSpace($path)) {
        Write-Host '[INFO] Import bulk dibatalkan (path kosong).' -ForegroundColor Yellow
        return @()
    }

    # --- Default endpoint untuk baris tanpa alias
    $candidates = @($CandidateEndpoints)
    $defaultAlias = ''
    if ($candidates.Count -eq 1) {
        $defaultAlias = [string]$candidates[0].alias
        Write-Host "[INFO] Baris tanpa alias akan memakai endpoint: $defaultAlias" -ForegroundColor Gray
    }
    elseif ($candidates.Count -gt 1) {
        Write-Host ''
        Write-Host 'Default endpoint untuk baris TANPA alias (format Alias:Volume tetap didukung):' -ForegroundColor Cyan
        Write-Host '  [0] Tanpa default (baris tanpa alias ditandai InvalidEndpoint)' -ForegroundColor DarkGray
        $i = 0
        foreach ($ep in $candidates) {
            $i++
            Write-Host ("  [{0}] {1,-14} {2,-12} {3}" -f $i, $ep.alias, $ep.environment, $ep.endpoint) -ForegroundColor Gray
        }

        $pick = ([string](Read-Host 'Pilih default endpoint [Enter = 0]')).Trim()
        if ($pick -match '^\d+$') {
            $num = [int]$pick
            if ($num -ge 1 -and $num -le $candidates.Count) {
                $defaultAlias = [string]$candidates[$num - 1].alias
            }
        }
    }

    $knownAliases = @($EndpointLookup.Keys)
    try {
        $parsed = Read-PureBulkTargetFile -Path $path -DefaultEndpointAlias $defaultAlias -KnownAliases $knownAliases
    }
    catch {
        Write-Host "[ERROR] Gagal membaca file target: $($_.Exception.Message)" -ForegroundColor Red
        return @()
    }

    $items = @($parsed.Items)
    Write-Host ("[INFO] File target : {0}" -f $parsed.FilePath) -ForegroundColor Gray
    Write-Host ("[INFO] Item target : {0} | duplikat dibersihkan: {1} | alias tidak dikenal: {2}" -f $items.Count, $parsed.DuplicateCount, $parsed.UnknownAliasCount) -ForegroundColor Cyan

    if ($items.Count -eq 0) {
        Write-Host '[WARN] File target tidak berisi nama volume yang valid.' -ForegroundColor Yellow
        return @()
    }

    return $items
}

function Invoke-PureTargetSelectionFlow {
    <#
    .SYNOPSIS
        Alur setelah endpoint dipilih: pilih mode target volume lalu jalankan batch.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$EndpointConfigs,

        [Parameter(Mandatory = $true)]
        [System.Collections.Generic.Dictionary[string, object]]$EndpointLookup,

        [switch]$PreCheckOnly
    )

    $mode = Select-PureTargetMode
    if ($mode -eq 'Back') { return }

    $targets   = @()
    $inputMode = 'Manual'

    switch ($mode) {
        'Browse' {
            $sessions = [System.Collections.Generic.List[object]]::new()
            foreach ($ep in @($EndpointConfigs)) {
                $sessions.Add((Connect-PureArraySession -EndpointConfig $ep))
            }
            $targets   = @(Select-PureVolumesInteractive -Sessions @($sessions.ToArray()))
            $inputMode = 'Interactive'
        }
        'Manual' {
            $text = ([string](Read-Host 'Masukkan nama volume (pisahkan koma untuk beberapa nama; kosong = batal)')).Trim()
            if ([string]::IsNullOrWhiteSpace($text)) {
                Write-Host '[INFO] Input manual dibatalkan.' -ForegroundColor Yellow
                return
            }

            $split = Split-PureManualTargets -InputText $text
            if ($split.DuplicateCount -gt 0) {
                Write-Host "[INFO] $($split.DuplicateCount) duplikat nama volume dibersihkan." -ForegroundColor DarkGray
            }
            if (@($split.VolumeNames).Count -eq 0) {
                Write-Host '[WARN] Tidak ada nama volume yang valid.' -ForegroundColor Yellow
                return
            }

            $endpoint = Select-PureSingleEndpoint -EndpointConfigs $EndpointConfigs
            if ($null -eq $endpoint) {
                Write-Host '[INFO] Pemilihan endpoint dibatalkan.' -ForegroundColor Yellow
                return
            }

            $targets = @(
                foreach ($name in @($split.VolumeNames)) {
                    [PSCustomObject]@{
                        EndpointAlias   = [string]$endpoint.alias
                        VolumeName      = [string]$name
                        Note            = ''
                        LineNumber      = 0
                        InvalidEndpoint = $false
                    }
                }
            )
            $inputMode = 'Manual'
        }
        'BulkFile' {
            $targets   = @(Get-PureBulkFileTargets -EndpointLookup $EndpointLookup -CandidateEndpoints @($EndpointConfigs))
            $inputMode = 'BulkFile'
        }
    }

    if (@($targets).Count -eq 0) {
        Write-Host '[WARN] Tidak ada target volume yang dipilih.' -ForegroundColor Yellow
        return
    }

    Invoke-PureSnapshotBatch -Targets @($targets) -EndpointLookup $EndpointLookup -InputMode $inputMode -PreCheckOnly:$PreCheckOnly
}

function Invoke-PureBulkFileFlow {
    <#
    .SYNOPSIS
        Alur bulk .txt lintas endpoint (menu 'B').
    #>
    param (
        [Parameter(Mandatory = $true)]
        [System.Collections.Generic.Dictionary[string, object]]$EndpointLookup,

        [switch]$PreCheckOnly
    )

    $targets = @(Get-PureBulkFileTargets -EndpointLookup $EndpointLookup -CandidateEndpoints @($script:Config.endpoints))
    if ($targets.Count -eq 0) {
        Write-Host '[WARN] Tidak ada target volume dari file bulk.' -ForegroundColor Yellow
        return
    }

    Invoke-PureSnapshotBatch -Targets $targets -EndpointLookup $EndpointLookup -InputMode 'BulkFile' -PreCheckOnly:$PreCheckOnly
}

function Invoke-PureInteractiveSession {
    <#
    .SYNOPSIS
        Loop menu utama interaktif sampai operator keluar.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [System.Collections.Generic.Dictionary[string, object]]$EndpointLookup
    )

    $endpoints = @($script:Config.endpoints)
    $running   = $true

    while ($running) {
        Show-PureMainMenu -Endpoints $endpoints
        $selection = Select-PureEndpointTarget -Endpoints $endpoints

        switch ($selection.Mode) {
            'Quit' {
                $running = $false
            }
            'BulkFile' {
                Invoke-PureBulkFileFlow -EndpointLookup $EndpointLookup -PreCheckOnly:([bool]$selection.PreCheckOnly)
            }
            'Endpoints' {
                Invoke-PureTargetSelectionFlow -EndpointConfigs @($selection.Endpoints) `
                    -EndpointLookup $EndpointLookup -PreCheckOnly:([bool]$selection.PreCheckOnly)
            }
        }

        if ($running) {
            Read-Host "`nTekan [Enter] untuk kembali ke menu utama" | Out-Null
        }
    }

    Write-Host "`n[INFO] Selesai. RunId: $($script:RunId)" -ForegroundColor Cyan
}


# ==============================================================================
# REGION: ENTRY POINT
# ==============================================================================

$script:MainPSCmdlet = $PSCmdlet
$script:DryRunMode   = ($DryRun.IsPresent -or $WhatIfPreference)

if ($PSBoundParameters.ContainsKey('TargetFile') -and -not [string]::IsNullOrWhiteSpace($TargetFile)) {
    $script:TargetFileDefault = Resolve-PurePath -Path $TargetFile
}

$configFile = if ($PSBoundParameters.ContainsKey('ConfigPath') -and -not [string]::IsNullOrWhiteSpace($ConfigPath)) {
    Resolve-PurePath -Path $ConfigPath
}
else {
    Join-Path -Path $script:ScriptRoot -ChildPath 'config/endpoints.json'
}

try {
    # --- Pre-Flight global: config, modul SDK2, folder log
    $config            = Read-PureConfig -Path $configFile
    $script:Config     = $config
    $script:SdkVersion = Import-PureSdkModule

    $logDir  = if ([System.IO.Path]::IsPathRooted([string]$config.logDirectory)) {
        [string]$config.logDirectory
    }
    else {
        Resolve-PurePath -Path ([string]$config.logDirectory) -BasePath $script:ScriptRoot
    }
    $logInfo = Initialize-PureLogging -LogDirectory $logDir -LogFormat ([string]$config.logFormat)

    if (-not [string]::IsNullOrWhiteSpace($script:TargetFileDefault) -and -not (Test-Path -LiteralPath $script:TargetFileDefault)) {
        Write-Host "[WARN] File target dari parameter -TargetFile tidak ditemukan: $($script:TargetFileDefault)" -ForegroundColor Yellow
        $script:TargetFileDefault = ''
    }
}
catch {
    Write-Host "[ERROR] Pre-Flight global gagal: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host '[ERROR] Perbaiki konfigurasi/lingkungan lalu jalankan ulang script. Keluar.' -ForegroundColor Red
    exit 1
}

$preFlight = [PSCustomObject]@{
    PowerShellVersion = $PSVersionTable.PSVersion.ToString()
    Platform          = if ($PSVersionTable.ContainsKey('Platform')) { [string]$PSVersionTable['Platform'] } else { 'Win32NT' }
    SdkVersion        = $script:SdkVersion
    ConfigPath        = $configFile
    EndpointCount     = @($script:Config.endpoints).Count
    LogSummary        = (@($logInfo.ActiveLogs) -join ' | ')
    ModeLabel         = if ($script:DryRunMode) { 'DRY-RUN aktif (-DryRun / -WhatIf)' } else { 'Eksekusi normal' }
}

Show-PureStartupBanner -PreFlight $preFlight

if ($script:DryRunMode) {
    Write-Host '[INFO] Mode DRY-RUN: rencana eksekusi tetap dicatat ke audit log dengan Status = DryRun.' -ForegroundColor Yellow
}

$endpointLookup = New-PureEndpointLookup -Endpoints @($script:Config.endpoints)

try {
    Invoke-PureInteractiveSession -EndpointLookup $endpointLookup
}
catch {
    Write-Host "[ERROR] Terjadi kesalahan tak terduga: $(Protect-PureSecret -Text $_.Exception.Message)" -ForegroundColor Red
}
finally {
    # Sesi array SELALU diputus, termasuk saat error / Ctrl+C di dalam try.
    Disconnect-PureArraySessions
    [System.GC]::Collect()
}

exit 0























