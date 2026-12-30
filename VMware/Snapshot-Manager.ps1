#Requires -Version 7.0

<#
.SYNOPSIS
    VMware Interactive Snapshot Manager - Full Build (Fase 1, 2 & 3)
.DESCRIPTION
    Manajemen snapshot interaktif PowerShell 7 + VMware PowerCLI untuk lingkungan Multi-vCenter / Linked Mode:
    - Auto-detect sesi vCenter aktif (tanpa instalasi modul & tanpa login di dalam script)
    - VM Resolution lintas vCenter (anti-placeholder SRM/zero-footprint & duplicate guard)
    - Pre-Check Storage khusus datastore VMDK (>25% Free ATAU >2x Used VM)
    - Menu 1-3: Create / Delete Exact Multi-Nama / Delete by Age (paralel max 3 task, Continuous Queue + Per-VM Lock)
    - Menu 4-6: Native vCenter Scheduled Tasks (CreateSnapshot, RemoveAllSnapshots + RetentionDays, View/Cancel)
    - Menu 7-9: Audit Pre-Check, Ubah Scope vCenter, List Snapshot Filter Pola Nama
#>

# ==============================================================================
# REGION: KONFIGURASI & VARIABEL GLOBAL
# ==============================================================================
$script:TargetVCs         = @()
$script:MinFreePercent    = 25
$script:MinFreeMultiplier = 2
$script:MaxConcurrent     = 3
$script:WibOffset         = [TimeSpan]::FromHours(7)
$script:MaxTaskNameLength = 80

# Daftar pola nama snapshot untuk Menu 9 (case-insensitive, mendukung wildcard *)
$script:SnapshotFilterPatterns = @(
    "*SNAP-*"
    "CHG-*"
    "MAINT-*"
)

# ==============================================================================
# REGION: VALIDASI MODUL & DETEKSI SESI VCENTER AKTIF
# ==============================================================================
function Test-PowerCLIModule {
    $module = Get-Module -ListAvailable -Name VMware.VimAutomation.Core | Select-Object -First 1
    if (-not $module) {
        Write-Host "[ERROR] Modul VMware PowerCLI (VMware.VimAutomation.Core) belum terpasang." -ForegroundColor Red
        Write-Host "Silakan install modul terlebih dahulu (contoh: Install-Module -Name VMware.PowerCLI -Scope CurrentUser atau dari repositori internal Anda), lalu jalankan ulang script ini." -ForegroundColor Yellow
        return $false
    }

    if (-not (Get-Module -Name VMware.VimAutomation.Core)) {
        try {
            Import-Module VMware.VimAutomation.Core -ErrorAction Stop
        }
        catch {
            Write-Host "[ERROR] Gagal memuat modul VMware.VimAutomation.Core: $($_.Exception.Message)" -ForegroundColor Red
            return $false
        }
    }

    return $true
}

function Select-ActiveVCenter {
    param (
        [switch]$ForcePrompt
    )

    $activeSessions = @($global:DefaultVIServers | Where-Object { $_.IsConnected })

    if ($activeSessions.Count -eq 0) {
        Write-Host "[ERROR] Tidak ditemukan sesi vCenter yang aktif di terminal ini." -ForegroundColor Red
        Write-Host "Silakan lakukan login ke vCenter terlebih dahulu menggunakan metode autentikasi standar Anda, lalu jalankan ulang script ini." -ForegroundColor Yellow
        return $false
    }

    # Mode startup: otomatis deteksi, tampilkan address, dan pakai semua sesi aktif (Linked Mode)
    if (-not $ForcePrompt) {
        $script:TargetVCs = $activeSessions
        $modeLabel = if ($activeSessions.Count -gt 1) {
            "Linked Mode ($($activeSessions.Count) vCenter)"
        }
        else {
            "Single Session (1 vCenter)"
        }

        Write-Host "`nSesi vCenter aktif terdeteksi - Otomatis menggunakan ${modeLabel}:" -ForegroundColor Green
        foreach ($vc in $activeSessions) {
            Write-Host "  - $($vc.Name) (User: $($vc.User))" -ForegroundColor Cyan
        }

        Start-Sleep -Seconds 1
        return $true
    }

    # Mode manual (Menu 8: membatasi scope sementara)
    if ($activeSessions.Count -eq 1) {
        $script:TargetVCs = @($activeSessions[0])
        Write-Host "`n[INFO] Hanya ada 1 sesi vCenter aktif saat ini: $($activeSessions[0].Name)" -ForegroundColor Yellow
        return $true
    }

    Write-Host "`nUbah scope target dari $($activeSessions.Count) sesi vCenter aktif:" -ForegroundColor Cyan
    Write-Host "  [A] SEMUA vCenter aktif (Linked Mode)" -ForegroundColor Green
    for ($i = 0; $i -lt $activeSessions.Count; $i++) {
        Write-Host "  [$($i + 1)] Hanya $($activeSessions[$i].Name) (User: $($activeSessions[$i].User))"
    }

    while ($true) {
        $choice = (Read-Host "`nPilih target [A untuk Semua / 1-$($activeSessions.Count), Enter = A]").Trim()

        if ([string]::IsNullOrWhiteSpace($choice) -or $choice -match '^[Aa]$') {
            $script:TargetVCs = $activeSessions
            Write-Host "Target vCenter diatur ke SEMUA: $($script:TargetVCs.Name -join ', ')" -ForegroundColor Green
            return $true
        }

        if ($choice -match '^\d+$') {
            $idx = [int]$choice - 1
            if ($idx -ge 0 -and $idx -lt $activeSessions.Count) {
                $script:TargetVCs = @($activeSessions[$idx])
                Write-Host "Target vCenter diatur ke: $($script:TargetVCs[0].Name)" -ForegroundColor Green
                return $true
            }
        }

        Write-Host "[WARN] Pilihan tidak valid. Ketik 'A' atau angka 1 sampai $($activeSessions.Count)." -ForegroundColor Yellow
    }
}

# ==============================================================================
# REGION: INPUT TARGET VM & HELPER UMUM
# ==============================================================================
function Get-TargetVMInput {
    Write-Host "`nPilih metode input VM:" -ForegroundColor Cyan
    Write-Host "  [1] Single VM (ketik nama manual)"
    Write-Host "  [2] Bulk VM (dari file .txt atau .csv)"
    $modeChoice = (Read-Host "Pilihan (1/2)").Trim()

    if ($modeChoice -eq "1") {
        $vmName = (Read-Host "Masukkan nama VM").Trim()
        if ([string]::IsNullOrWhiteSpace($vmName)) {
            Write-Host "[WARN] Nama VM kosong." -ForegroundColor Yellow
            return $null
        }
        return [PSCustomObject]@{
            Mode    = "Single"
            VMNames = @($vmName)
        }
    }
    elseif ($modeChoice -eq "2") {
        $rawPath  = Read-Host "Masukkan path file (.txt / .csv)"
        $filePath = $rawPath.Trim().Trim('"', "'")

        if (-not (Test-Path -LiteralPath $filePath)) {
            Write-Host "[ERROR] File tidak ditemukan: $filePath" -ForegroundColor Red
            return $null
        }

        $vmList = @()
        if ($filePath -match '\.csv$') {
            $csvData  = Import-Csv -LiteralPath $filePath
            $firstRow = $csvData | Select-Object -First 1
            if (-not $firstRow) {
                Write-Host "[WARN] File CSV kosong." -ForegroundColor Yellow
                return $null
            }

            $colName = $firstRow.PSObject.Properties.Name | Where-Object { $_ -match '^(VM|VMName|Name)$' } | Select-Object -First 1
            if (-not $colName) {
                $colName = $firstRow.PSObject.Properties.Name | Select-Object -First 1
                Write-Host "[INFO] Menggunakan kolom CSV pertama: '$colName'" -ForegroundColor DarkCyan
            }

            $vmList = @($csvData | ForEach-Object {
                $val = $_.$colName
                if (-not [string]::IsNullOrWhiteSpace($val)) { $val.Trim() }
            })
        }
        else {
            $vmList = @(Get-Content -LiteralPath $filePath | ForEach-Object {
                $line = $_.Trim()
                if (-not [string]::IsNullOrWhiteSpace($line) -and -not $line.StartsWith('#')) { $line }
            })
        }

        $vmList = @($vmList | Select-Object -Unique)
        if ($vmList.Count -eq 0) {
            Write-Host "[WARN] Tidak ada nama VM valid di dalam file." -ForegroundColor Yellow
            return $null
        }

        Write-Host "Berhasil memuat $($vmList.Count) nama VM unik dari file." -ForegroundColor Green
        return [PSCustomObject]@{
            Mode    = "Bulk"
            VMNames = $vmList
        }
    }
    else {
        Write-Host "[WARN] Pilihan tidak valid." -ForegroundColor Yellow
        return $null
    }
}

function Get-MultiSnapshotNameInput {
    Write-Host "`nMasukkan nama snapshot yang akan dihapus (Exact Match)." -ForegroundColor Cyan
    Write-Host "Tips: Bisa ketik 1 nama, pisah koma (Nama1, Nama2), atau tempel multi-baris." -ForegroundColor Gray
    Write-Host "Tekan [Enter] pada baris kosong untuk mulai pencarian:`n" -ForegroundColor Gray

    $orderedNames = [System.Collections.Generic.List[string]]::new()
    $seenNames    = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $lineNum      = 1

    while ($true) {
        $line = Read-Host "Baris #$lineNum (Enter kosong = selesai)"
        if ([string]::IsNullOrWhiteSpace($line)) { break }

        $parts = $line -split ','
        foreach ($part in $parts) {
            $clean = $part.Trim().Trim('"', "'")
            if (-not [string]::IsNullOrWhiteSpace($clean)) {
                if ($seenNames.Add($clean)) {
                    $orderedNames.Add($clean)
                }
            }
        }
        $lineNum++
    }

    return @($orderedNames)
}

function ConvertTo-WibString {
    param (
        [Nullable[DateTime]]$DateValue
    )

    if (-not $DateValue.HasValue) { return "-" }
    $dt = $DateValue.Value

    if ($dt.Kind -eq [System.DateTimeKind]::Local) {
        return ([DateTimeOffset]$dt).ToOffset($script:WibOffset).ToString("dd-MM-yyyy HH:mm")
    }

    # vSphere API menyimpan waktu jadwal dalam UTC; jika Kind = Unspecified, tandai eksplisit sebagai UTC
    $utcDt = [DateTime]::SpecifyKind($dt, [System.DateTimeKind]::Utc)
    return ([DateTimeOffset]$utcDt).ToOffset($script:WibOffset).ToString("dd-MM-yyyy HH:mm")
}

function ConvertTo-UtcDateTime {
    param (
        [Parameter(Mandatory = $true)]
        [DateTime]$DateValue
    )

    if ($DateValue.Kind -eq [System.DateTimeKind]::Local) {
        return $DateValue.ToUniversalTime()
    }

    return [DateTime]::SpecifyKind($DateValue, [System.DateTimeKind]::Utc)
}

function Read-ScheduleDateTimeWIB {
    param (
        [Nullable[DateTimeOffset]]$DefaultDateWib = $null,
        [string]$DefaultLabel = ""
    )

    $invariant = [System.Globalization.CultureInfo]::InvariantCulture
    $nowWib    = [DateTimeOffset]::UtcNow.ToOffset($script:WibOffset)
    Write-Host "`nWaktu saat ini (GMT+7 / WIB): $($nowWib.ToString('dd-MM-yyyy HH:mm'))" -ForegroundColor Gray
    Write-Host "Ketik 'batal' kapan saja untuk membatalkan." -ForegroundColor Gray

    while ($true) {
        $parsedDate = $null
        while ($null -eq $parsedDate) {
            $datePrompt = if ($DefaultDateWib.HasValue) {
                $defStr = $DefaultDateWib.Value.ToString("dd-MM-yyyy")
                $suffix = if ($DefaultLabel) { " ($DefaultLabel)" } else { "" }
                "Masukkan tanggal jadwal [dd-MM-yyyy, Enter = $defStr$suffix]"
            }
            else {
                "Masukkan tanggal jadwal [dd-MM-yyyy]"
            }

            $dateInput = (Read-Host $datePrompt).Trim()
            if ($dateInput -match '^(batal|cancel)$') { return $null }

            if ([string]::IsNullOrWhiteSpace($dateInput) -and $DefaultDateWib.HasValue) {
                $parsedDate = $DefaultDateWib.Value.Date
                break
            }

            $tmpDate = [DateTime]::MinValue
            if ([DateTime]::TryParseExact($dateInput, "dd-MM-yyyy", $invariant, [System.Globalization.DateTimeStyles]::None, [ref]$tmpDate)) {
                $parsedDate = $tmpDate
            }
            else {
                Write-Host "[WARN] Format tanggal tidak valid. Gunakan dd-MM-yyyy (contoh: $($nowWib.AddDays(1).ToString('dd-MM-yyyy')))." -ForegroundColor Yellow
            }
        }

        $parsedTime = $null
        while ($null -eq $parsedTime) {
            $timeInput = (Read-Host "Masukkan jam jadwal [HH:mm format 24h, WIB / GMT+7]").Trim()
            if ($timeInput -match '^(batal|cancel)$') { return $null }

            $tmpTime = [DateTime]::MinValue
            if ([DateTime]::TryParseExact($timeInput, "HH:mm", $invariant, [System.Globalization.DateTimeStyles]::None, [ref]$tmpTime)) {
                $parsedTime = $tmpTime
            }
            else {
                Write-Host "[WARN] Format jam tidak valid. Gunakan HH:mm 24 jam (contoh: 09:05 atau 22:30)." -ForegroundColor Yellow
            }
        }

        $runTimeWib = [DateTimeOffset]::new(
            $parsedDate.Year, $parsedDate.Month, $parsedDate.Day,
            $parsedTime.Hour, $parsedTime.Minute, 0,
            $script:WibOffset
        )

        $nowCheckWib = [DateTimeOffset]::UtcNow.ToOffset($script:WibOffset)
        if ($runTimeWib -le $nowCheckWib.AddMinutes(1)) {
            Write-Host "[WARN] Jadwal $($runTimeWib.ToString('dd-MM-yyyy HH:mm')) WIB harus minimal 1 menit lebih maju dari waktu sekarang ($($nowCheckWib.ToString('dd-MM-yyyy HH:mm')) WIB)." -ForegroundColor Yellow
            continue
        }

        return [PSCustomObject]@{
            RunTimeWib = $runTimeWib
            RunTimeUtc = $runTimeWib.UtcDateTime
            DisplayWib = $runTimeWib.ToString("dd-MM-yyyy HH:mm")
        }
    }
}

function Resolve-IndexSelection {
    param (
        [Parameter(Mandatory = $true)]
        [string]$InputText,

        [Parameter(Mandatory = $true)]
        [int[]]$ValidNumbers
    )

    $validSet = [System.Collections.Generic.HashSet[int]]::new()
    foreach ($n in $ValidNumbers) { [void]$validSet.Add($n) }

    $selected = [System.Collections.Generic.List[int]]::new()
    $seen     = [System.Collections.Generic.HashSet[int]]::new()
    $invalid  = [System.Collections.Generic.List[string]]::new()

    foreach ($part in ($InputText -split ',')) {
        $token = $part.Trim()
        if ([string]::IsNullOrWhiteSpace($token)) { continue }

        if ($token -match '^\d+$') {
            $num = [int]$token
            if ($validSet.Contains($num)) {
                if ($seen.Add($num)) {
                    $selected.Add($num)
                }
            }
            else {
                $invalid.Add($token)
            }
        }
        else {
            $invalid.Add($token)
        }
    }

    return [PSCustomObject]@{
        Selected = @($selected)
        Invalid  = @($invalid)
    }
}

# ==============================================================================
# REGION: MODUL VM RESOLUTION & PRE-CHECK STORAGE (FASE 1)
# ==============================================================================
function Resolve-TargetVM {
    param (
        [Parameter(Mandatory = $true)]
        [string]$VMName,

        [Parameter(Mandatory = $true)]
        [ValidateSet("Single", "Bulk")]
        [string]$Mode
    )

    $rawCandidates = [System.Collections.Generic.List[PSCustomObject]]::new()
    foreach ($vc in $script:TargetVCs) {
        $found = @(Get-VM -Name $VMName -Server $vc -ErrorAction SilentlyContinue)
        foreach ($item in $found) {
            $rawCandidates.Add([PSCustomObject]@{
                VM       = $item
                VCServer = $vc
            })
        }
    }

    if ($rawCandidates.Count -eq 0) {
        $vcNames = $script:TargetVCs.Name -join ', '
        return [PSCustomObject]@{
            InputName = $VMName
            Status    = "SKIP (NOT FOUND)"
            VMObject  = $null
            VCServer  = $null
            Note      = "Tidak ditemukan di: $vcNames"
        }
    }

    # Filter 2 Lapis: Singkirkan SRM Placeholder & Zero-Footprint PoweredOff Placeholder
    $validCandidates = @($rawCandidates | Where-Object {
        $vmObj            = $_.VM
        $isSrmPlaceholder = ($null -ne $vmObj.ExtensionData.Config.ManagedBy -and $vmObj.ExtensionData.Config.ManagedBy.Type -eq 'placeholderVm')
        $isZeroFootprint  = ($vmObj.PowerState -eq 'PoweredOff' -and [double]$vmObj.UsedSpaceGB -le 0.01)

        (-not $isSrmPlaceholder) -and (-not $isZeroFootprint)
    })

    if ($validCandidates.Count -eq 0) {
        return [PSCustomObject]@{
            InputName = $VMName
            Status    = "SKIP (PLACEHOLDER)"
            VMObject  = $null
            VCServer  = $null
            Note      = "Hanya ditemukan VM placeholder replikasi (0 GB / SRM)"
        }
    }

    if ($validCandidates.Count -eq 1) {
        return [PSCustomObject]@{
            InputName = $VMName
            Status    = "RESOLVED"
            VMObject  = $validCandidates[0].VM
            VCServer  = $validCandidates[0].VCServer
            Note      = "OK"
        }
    }

    if ($Mode -eq "Bulk") {
        $dupVCs = ($validCandidates | ForEach-Object { $_.VCServer.Name } | Select-Object -Unique) -join ', '
        return [PSCustomObject]@{
            InputName = $VMName
            Status    = "SKIP (DUPLICATE)"
            VMObject  = $null
            VCServer  = $null
            Note      = "Ditemukan $($validCandidates.Count) VM aktif bernama sama ($dupVCs)"
        }
    }

    Write-Host "`n[PERHATIAN] Ditemukan $($validCandidates.Count) VM valid bernama '$VMName':" -ForegroundColor Yellow
    for ($i = 0; $i -lt $validCandidates.Count; $i++) {
        $c        = $validCandidates[$i].VM
        $vcName   = $validCandidates[$i].VCServer.Name
        $hostName = if ($c.VMHost) { $c.VMHost.Name } else { "N/A" }
        $usedGB   = [math]::Round([double]$c.UsedSpaceGB, 2)
        Write-Host "  [$($i + 1)] $($c.Name) | vCenter: $vcName | State: $($c.PowerState) | Used: ${usedGB} GB | Host: $hostName"
    }
    Write-Host "  [0] Batalkan / Skip VM ini"

    $pick = (Read-Host "Pilih nomor VM target").Trim()
    if ($pick -match '^\d+$') {
        $idx = [int]$pick - 1
        if ($idx -ge 0 -and $idx -lt $validCandidates.Count) {
            return [PSCustomObject]@{
                InputName = $VMName
                Status    = "RESOLVED"
                VMObject  = $validCandidates[$idx].VM
                VCServer  = $validCandidates[$idx].VCServer
                Note      = "Dipilih manual"
            }
        }
    }

    return [PSCustomObject]@{
        InputName = $VMName
        Status    = "SKIP (CANCELLED)"
        VMObject  = $null
        VCServer  = $null
        Note      = "Dibatalkan saat pemilihan duplikat"
    }
}

function Invoke-SnapshotPreCheck {
    param (
        [Parameter(Mandatory = $true)]
        [string[]]$VMNames,

        [Parameter(Mandatory = $true)]
        [ValidateSet("Single", "Bulk")]
        [string]$Mode
    )

    $results = [System.Collections.Generic.List[PSCustomObject]]::new()
    $total   = $VMNames.Count
    $counter = 0

    Write-Host "`nMenjalankan VM Resolution & Pre-Check Storage untuk $total target..." -ForegroundColor Cyan

    foreach ($name in $VMNames) {
        $counter++
        Write-Progress -Activity "Pre-Check Snapshot Storage" -Status "Memeriksa $name ($counter/$total)" -PercentComplete (($counter / $total) * 100)

        $res = Resolve-TargetVM -VMName $name -Mode $Mode
        if ($res.Status -ne "RESOLVED") {
            $results.Add([PSCustomObject]@{
                VMName     = $name
                VCenter    = "-"
                PowerState = "-"
                VMUsedGB   = 0
                Datastore  = "-"
                DSFreeGB   = 0
                DSFreePct  = 0
                Status     = $res.Status
                Reason     = $res.Note
                VMObject   = $null
                VCServer   = $null
            })
            continue
        }

        $vm       = $res.VMObject
        $vmVC     = $res.VCServer
        $vmUsedGB = [math]::Round([double]$vm.UsedSpaceGB, 2)
        $req2xGB  = [math]::Round($vmUsedGB * $script:MinFreeMultiplier, 2)

        # Query HardDisk & Datastore dikunci ketat ke vCenter pemilik VM (VMDK-only)
        $hardDisks   = @(Get-HardDisk -VM $vm -Server $vmVC -ErrorAction SilentlyContinue)
        $vmdkDsNames = @($hardDisks | ForEach-Object {
            if ($_.Filename -match '^\[([^\]]+)\]') { $Matches[1] }
        } | Select-Object -Unique)

        if ($vmdkDsNames.Count -eq 0) {
            $results.Add([PSCustomObject]@{
                VMName     = $vm.Name
                VCenter    = $vmVC.Name
                PowerState = $vm.PowerState.ToString()
                VMUsedGB   = $vmUsedGB
                Datastore  = "-"
                DSFreeGB   = 0
                DSFreePct  = 0
                Status     = "SKIP (NO VMDK)"
                Reason     = "Tidak ada Virtual Hard Disk (.vmdk) terdeteksi"
                VMObject   = $null
                VCServer   = $vmVC
            })
            continue
        }

        $vmDatastores = @(Get-Datastore -VM $vm -Server $vmVC -ErrorAction SilentlyContinue | Where-Object { $_.Name -in $vmdkDsNames })

        if ($vmDatastores.Count -eq 0) {
            $results.Add([PSCustomObject]@{
                VMName     = $vm.Name
                VCenter    = $vmVC.Name
                PowerState = $vm.PowerState.ToString()
                VMUsedGB   = $vmUsedGB
                Datastore  = ($vmdkDsNames -join ", ")
                DSFreeGB   = 0
                DSFreePct  = 0
                Status     = "SKIP (DS ERROR)"
                Reason     = "Gagal membaca metadata datastore VMDK"
                VMObject   = $null
                VCServer   = $vmVC
            })
            continue
        }

        $dsEvaluations = foreach ($ds in $vmDatastores) {
            $freeGB  = [math]::Round([double]$ds.FreeSpaceGB, 2)
            $capGB   = [math]::Round([double]$ds.CapacityGB, 2)
            $freePct = if ($capGB -gt 0) { [math]::Round(($freeGB / $capGB) * 100, 2) } else { 0 }

            $passPct = ($freePct -gt $script:MinFreePercent)
            $pass2x  = ($freeGB -gt $req2xGB)
            $passed  = ($passPct -or $pass2x)

            $reasonText = if ($passPct -and $pass2x) {
                "OK (>$($script:MinFreePercent)% & >$($script:MinFreeMultiplier)x VM)"
            }
            elseif ($passPct) {
                "OK (>$($script:MinFreePercent)% Free)"
            }
            elseif ($pass2x) {
                "OK (>$($script:MinFreeMultiplier)x VM: butuh >${req2xGB}GB)"
            }
            else {
                "FAIL (Free <$($script:MinFreePercent)% & <${req2xGB}GB)"
            }

            [PSCustomObject]@{
                Name    = $ds.Name
                FreeGB  = $freeGB
                FreePct = $freePct
                Passed  = $passed
                Reason  = $reasonText
            }
        }

        $failedDs = @($dsEvaluations | Where-Object { -not $_.Passed } | Sort-Object FreeGB)
        if ($failedDs.Count -gt 0) {
            $focusDs = $failedDs[0]
            $dsLabel = if ($vmDatastores.Count -gt 1) { "$($focusDs.Name) (+$($vmDatastores.Count - 1))" } else { $focusDs.Name }
            # VMObject tetap disimpan pada status FAIL untuk mendukung override operator di Menu 4
            # (Menu 1 tetap memfilter ketat Status -like "*PASS*")
            $results.Add([PSCustomObject]@{
                VMName     = $vm.Name
                VCenter    = $vmVC.Name
                PowerState = $vm.PowerState.ToString()
                VMUsedGB   = $vmUsedGB
                Datastore  = $dsLabel
                DSFreeGB   = $focusDs.FreeGB
                DSFreePct  = $focusDs.FreePct
                Status     = "FAIL"
                Reason     = $focusDs.Reason
                VMObject   = $vm
                VCServer   = $vmVC
            })
        }
        else {
            $focusDs = ($dsEvaluations | Sort-Object FreeGB | Select-Object -First 1)
            $dsLabel = if ($vmDatastores.Count -gt 1) { "$($focusDs.Name) (+$($vmDatastores.Count - 1))" } else { $focusDs.Name }
            $results.Add([PSCustomObject]@{
                VMName     = $vm.Name
                VCenter    = $vmVC.Name
                PowerState = $vm.PowerState.ToString()
                VMUsedGB   = $vmUsedGB
                Datastore  = $dsLabel
                DSFreeGB   = $focusDs.FreeGB
                DSFreePct  = $focusDs.FreePct
                Status     = "PASS"
                Reason     = $focusDs.Reason
                VMObject   = $vm
                VCServer   = $vmVC
            })
        }
    }

    Write-Progress -Activity "Pre-Check Snapshot Storage" -Completed
    return $results
}

function Show-PreCheckReport {
    param (
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$PreCheckResults
    )

    $arr     = @($PreCheckResults)
    $passCnt = @($arr | Where-Object { $_.Status -like "*PASS*" }).Count
    $failCnt = @($arr | Where-Object { $_.Status -like "*FAIL*" }).Count
    $skipCnt = @($arr | Where-Object { $_.Status -like "*SKIP*" }).Count

    Write-Host "`n==================== HASIL PRE-CHECK STORAGE ====================" -ForegroundColor Cyan
    $arr | Select-Object VMName, VCenter, PowerState,
        @{Name = "Used(GB)"; Expression = { $_.VMUsedGB }},
        Datastore,
        @{Name = "DSFree(GB)"; Expression = { $_.DSFreeGB }},
        @{Name = "DSFree(%)"; Expression = { "$($_.DSFreePct)%" }},
        Status, Reason | Format-Table -AutoSize | Out-Host

    Write-Host "Ringkasan -> " -NoNewline
    Write-Host "PASS: $passCnt" -ForegroundColor Green -NoNewline
    Write-Host " | " -NoNewline
    Write-Host "FAIL: $failCnt" -ForegroundColor Red -NoNewline
    Write-Host " | " -NoNewline
    Write-Host "SKIP: $skipCnt" -ForegroundColor Yellow
    Write-Host "=================================================================`n" -ForegroundColor Cyan
}

# ==============================================================================
# REGION: ENGINE PARALEL (CONTINUOUS QUEUE + PER-VM LOCK) & SNAPSHOT CATALOG
# ==============================================================================
function Get-SnapshotTreeCount {
    param (
        [object[]]$Nodes
    )

    if (-not $Nodes -or $Nodes.Count -eq 0) { return 0 }
    $count = 0
    foreach ($node in $Nodes) {
        $count++
        if ($node.ChildSnapshotList -and $node.ChildSnapshotList.Count -gt 0) {
            $count += (Get-SnapshotTreeCount -Nodes $node.ChildSnapshotList)
        }
    }
    return $count
}

function Get-SnapshotCatalog {
    Write-Host "`nMemindai daftar snapshot aktif pada $($script:TargetVCs.Count) vCenter target..." -ForegroundColor Cyan
    $catalog = [System.Collections.Generic.List[PSCustomObject]]::new()

    foreach ($vc in $script:TargetVCs) {
        Write-Host "  -> Memeriksa $($vc.Name)..." -ForegroundColor DarkCyan
        $vmViews = @(Get-View -ViewType VirtualMachine -Property Snapshot -Server $vc -ErrorAction SilentlyContinue | Where-Object { $null -ne $_.Snapshot })
        if ($vmViews.Count -eq 0) { continue }

        $vmIds        = @($vmViews | ForEach-Object { "$($_.MoRef.Type)-$($_.MoRef.Value)" })
        $vmsWithSnaps = @(Get-VM -Id $vmIds -Server $vc -ErrorAction SilentlyContinue)
        if ($vmsWithSnaps.Count -eq 0) { continue }

        $snaps = @(Get-Snapshot -VM $vmsWithSnaps -Server $vc -ErrorAction SilentlyContinue)
        foreach ($s in $snaps) {
            $catalog.Add([PSCustomObject]@{
                VCServer = $vc
                VCName   = $vc.Name
                VMName   = $s.VM.Name
                VMKey    = "$($vc.Uid)|$($s.VM.Id)"
                Name     = $s.Name
                Created  = $s.Created
                SizeGB   = [math]::Round([double]$s.SizeGB, 2)
                Snapshot = $s
            })
        }
    }

    return @($catalog)
}

function Invoke-ParallelSnapshotQueue {
    param (
        [Parameter(Mandatory = $true)]
        [ValidateSet("Create", "Remove")]
        [string]$Action,

        [Parameter(Mandatory = $true)]
        [object[]]$QueueItems
    )

    $pending = [System.Collections.Generic.List[PSCustomObject]]::new()
    foreach ($item in $QueueItems) { $pending.Add($item) }

    $totalItems      = $pending.Count
    $dispatchedCount = 0
    $errorCount      = 0
    $activeJobs      = @()
    $actionLabel     = if ($Action -eq "Create") { "pembuatan" } else { "penghapusan" }

    Write-Host "`nMemulai proses $actionLabel paralel (Maksimal $($script:MaxConcurrent) task aktif, Per-VM Lock aktif)..." -ForegroundColor Green

    while ($pending.Count -gt 0) {
        $runningTasks = @(Get-Task -Server $script:TargetVCs -Status Running, Queued -ErrorAction SilentlyContinue)
        $runningUids  = @($runningTasks | ForEach-Object { $_.Uid })
        $activeJobs   = @($activeJobs | Where-Object { $_.TaskUid -in $runningUids })

        $dispatchedInCycle = $false
        if ($activeJobs.Count -lt $script:MaxConcurrent) {
            $lockedVMKeys = @($activeJobs | ForEach-Object { $_.VMKey })
            $nextIndex    = -1

            for ($i = 0; $i -lt $pending.Count; $i++) {
                if ($pending[$i].VMKey -notin $lockedVMKeys) {
                    $nextIndex = $i
                    break
                }
            }

            if ($nextIndex -ge 0) {
                $job = $pending[$nextIndex]
                $pending.RemoveAt($nextIndex)
                $progressNum = $dispatchedCount + $errorCount + 1

                try {
                    if ($Action -eq "Create") {
                        $vmObj       = $job.VMObject
                        $memFlag     = $job.IncludeMemory -and ($vmObj.PowerState -eq 'PoweredOn')
                        $quiesceFlag = $job.Quiesce -and ($vmObj.PowerState -eq 'PoweredOn')

                        Write-Host "[$progressNum/$totalItems] [$($job.VCName)] Melempar task CREATE '$($job.SnapName)' pada VM '$($job.VMName)' (Mem:$memFlag, Quiesce:$quiesceFlag)..." -ForegroundColor White
                        $task = New-Snapshot -VM $vmObj -Name $job.SnapName -Description $job.SnapDesc -Memory:$memFlag -Quiesce:$quiesceFlag -Confirm:$false -RunAsync -ErrorAction Stop
                    }
                    else {
                        $orderTag = if ($job.OrderTag) { "$($job.OrderTag) " } else { "" }
                        Write-Host "[$progressNum/$totalItems] $orderTag[$($job.VCName)] Melempar task REMOVE '$($job.SnapName)' pada VM '$($job.VMName)'..." -ForegroundColor White
                        $task = Remove-Snapshot -Snapshot $job.Snapshot -RemoveChildren:$false -Confirm:$false -RunAsync -ErrorAction Stop
                    }

                    $activeJobs += [PSCustomObject]@{
                        TaskUid = $task.Uid
                        TaskObj = $task
                        VMKey   = $job.VMKey
                        VMName  = $job.VMName
                    }
                    $dispatchedCount++
                    $dispatchedInCycle = $true
                }
                catch {
                    Write-Host "[ERROR] Gagal melempar task pada VM '$($job.VMName)' ($($job.SnapName)): $($_.Exception.Message)" -ForegroundColor Red
                    $errorCount++
                    $dispatchedInCycle = $true
                }
            }
        }

        if (-not $dispatchedInCycle) {
            Start-Sleep -Seconds 3
        }
    }

    $runningTasks = @(Get-Task -Server $script:TargetVCs -Status Running, Queued -ErrorAction SilentlyContinue)
    $runningUids  = @($runningTasks | ForEach-Object { $_.Uid })
    $activeJobs   = @($activeJobs | Where-Object { $_.TaskUid -in $runningUids })

    if ($activeJobs.Count -gt 0) {
        Write-Host "`nMenunggu $($activeJobs.Count) task terakhir selesai di vCenter..." -ForegroundColor Cyan
        $remainingTasks = @($activeJobs | ForEach-Object { $_.TaskObj })
        Wait-Task -Task $remainingTasks -ErrorAction SilentlyContinue | Out-Null
    }

    Write-Host "`nSelesai! Task berhasil dilempar: $dispatchedCount | Gagal dilempar: $errorCount" -ForegroundColor Green
}

# ==============================================================================
# REGION: MODUL FASE 2 (CREATE, DELETE & LIST SNAPSHOT)
# ==============================================================================
function Invoke-CreateSnapshotFlow {
    $inputData = Get-TargetVMInput
    if (-not $inputData) { return }

    $report = @(Invoke-SnapshotPreCheck -VMNames $inputData.VMNames -Mode $inputData.Mode)
    if ($report.Count -eq 0) {
        Write-Host "[WARN] Tidak ada hasil pre-check." -ForegroundColor Yellow
        return
    }

    Show-PreCheckReport -PreCheckResults $report

    $passedItems = @($report | Where-Object { $_.Status -like "*PASS*" -and $null -ne $_.VMObject })
    if ($passedItems.Count -eq 0) {
        Write-Host "[WARN] Tidak ada VM yang lolos Pre-Check Storage (PASS = 0). Proses dibatalkan." -ForegroundColor Yellow
        return
    }

    Write-Host "Hanya $($passedItems.Count) VM berstatus PASS yang akan diproses." -ForegroundColor Green

    $snapName = (Read-Host "`nMasukkan Nama Snapshot").Trim()
    if ([string]::IsNullOrWhiteSpace($snapName)) {
        Write-Host "[WARN] Nama snapshot tidak boleh kosong. Proses dibatalkan." -ForegroundColor Yellow
        return
    }

    $snapDesc   = (Read-Host "Masukkan Deskripsi (opsional, Enter untuk kosong)").Trim()
    $memInput   = (Read-Host "Include VM Memory? [Y/N, default N]").Trim()
    $quiesceIn  = (Read-Host "Quiesce Guest File System? [Y/N, default N]").Trim()
    $includeMem = ($memInput -match '^[Yy]$')
    $useQuiesce = ($quiesceIn -match '^[Yy]$')

    Write-Host "`n--- KONFIRMASI PEMBUATAN SNAPSHOT ---" -ForegroundColor Cyan
    Write-Host " Jumlah VM PASS : $($passedItems.Count)"
    Write-Host " Nama Snapshot  : $snapName"
    Write-Host " Deskripsi      : $(if ($snapDesc) { $snapDesc } else { '-' })"
    Write-Host " Memory         : $includeMem (otomatis False jika VM PoweredOff)"
    Write-Host " Quiesce        : $useQuiesce (otomatis False jika VM PoweredOff)"
    Write-Host " Paralel Limit  : $($script:MaxConcurrent) task aktif"

    $confirm = (Read-Host "`nLanjutkan pembuatan snapshot untuk $($passedItems.Count) VM di atas? [Y/N]").Trim()
    if ($confirm -notmatch '^[Yy]$') {
        Write-Host "Proses dibatalkan." -ForegroundColor Yellow
        return
    }

    $queue = foreach ($item in $passedItems) {
        [PSCustomObject]@{
            VCName        = $item.VCenter
            VCServer      = $item.VCServer
            VMName        = $item.VMName
            VMKey         = "$($item.VCServer.Uid)|$($item.VMObject.Id)"
            VMObject      = $item.VMObject
            SnapName      = $snapName
            SnapDesc      = $snapDesc
            IncludeMemory = $includeMem
            Quiesce       = $useQuiesce
        }
    }

    Invoke-ParallelSnapshotQueue -Action "Create" -QueueItems @($queue)
}

function Invoke-DeleteByNameFlow {
    $targetNames = @(Get-MultiSnapshotNameInput)
    if ($targetNames.Count -eq 0) {
        Write-Host "[WARN] Tidak ada nama snapshot yang dimasukkan." -ForegroundColor Yellow
        return
    }

    $catalog = @(Get-SnapshotCatalog)
    if ($catalog.Count -eq 0) {
        Write-Host "[INFO] Tidak ditemukan snapshot aktif pada seluruh vCenter target." -ForegroundColor Yellow
        return
    }

    $orderedQueue = [System.Collections.Generic.List[PSCustomObject]]::new()
    $summaryLines = [System.Collections.Generic.List[PSCustomObject]]::new()
    $orderNum     = 0

    foreach ($name in $targetNames) {
        $orderNum++
        $matched = @($catalog | Where-Object { $_.Name -eq $name } | Sort-Object VCName, VMName, Created)

        $summaryLines.Add([PSCustomObject]@{
            Urutan    = "#$orderNum"
            NamaInput = $name
            Ditemukan = $matched.Count
        })

        foreach ($m in $matched) {
            $orderedQueue.Add([PSCustomObject]@{
                OrderTag = "[#$orderNum]"
                VCName   = $m.VCName
                VCServer = $m.VCServer
                VMName   = $m.VMName
                VMKey    = $m.VMKey
                SnapName = $m.Name
                Created  = $m.Created
                SizeGB   = $m.SizeGB
                Snapshot = $m.Snapshot
            })
        }
    }

    Write-Host "`n--- RINGKASAN PENCARIAN PER NAMA ---" -ForegroundColor Cyan
    $summaryLines | Format-Table -AutoSize | Out-Host

    if ($orderedQueue.Count -eq 0) {
        Write-Host "[WARN] Tidak ada snapshot yang cocok dengan daftar nama di atas." -ForegroundColor Yellow
        return
    }

    Write-Host "Ditemukan total $($orderedQueue.Count) snapshot (urutan eksekusi sesuai input):`n" -ForegroundColor Green
    $seq = [ref]0
    $orderedQueue | Select-Object `
        @{Name = "No"; Expression = { $seq.Value += 1; $seq.Value }},
        @{Name = "Batch"; Expression = { $_.OrderTag }},
        @{Name = "VCenter"; Expression = { $_.VCName }},
        @{Name = "VM Name"; Expression = { $_.VMName }},
        @{Name = "Snapshot Name"; Expression = { $_.SnapName }},
        Created,
        @{Name = "Size(GB)"; Expression = { $_.SizeGB }} | Format-Table -AutoSize | Out-Host

    $confirm = (Read-Host "Apakah Anda yakin ingin menghapus $($orderedQueue.Count) snapshot di atas? [Y/N]").Trim()
    if ($confirm -notmatch '^[Yy]$') {
        Write-Host "Proses dibatalkan." -ForegroundColor Yellow
        return
    }

    Invoke-ParallelSnapshotQueue -Action "Remove" -QueueItems @($orderedQueue)
}

function Invoke-DeleteByAgeFlow {
    $rawDays = (Read-Host "`nMasukkan batas umur snapshot dalam hari (misal: 30 untuk snapshot > 30 hari)").Trim()
    if ($rawDays -notmatch '^\d+$' -or [int]$rawDays -le 0) {
        Write-Host "[WARN] Input hari harus berupa angka bulat lebih dari 0." -ForegroundColor Yellow
        return
    }

    $daysOld    = [int]$rawDays
    $targetDate = (Get-Date).AddDays(-$daysOld)
    Write-Host "Mencari snapshot yang dibuat sebelum $targetDate (lebih tua dari $daysOld hari)..." -ForegroundColor Cyan

    $catalog = @(Get-SnapshotCatalog)
    $matched = @($catalog | Where-Object { $_.Created -lt $targetDate } | Sort-Object Created)

    if ($matched.Count -eq 0) {
        Write-Host "[INFO] Tidak ditemukan snapshot berumur lebih dari $daysOld hari pada vCenter target." -ForegroundColor Yellow
        return
    }

    $now = Get-Date
    Write-Host "`nDitemukan $($matched.Count) snapshot berumur > $daysOld hari (diurutkan dari yang paling tua):`n" -ForegroundColor Green
    $matched | Select-Object `
        @{Name = "VCenter"; Expression = { $_.VCName }},
        @{Name = "VM Name"; Expression = { $_.VMName }},
        @{Name = "Snapshot Name"; Expression = { $_.Name }},
        Created,
        @{Name = "Age(Days)"; Expression = { ($now - $_.Created).Days }},
        @{Name = "Size(GB)"; Expression = { $_.SizeGB }} | Format-Table -AutoSize | Out-Host

    $confirm = (Read-Host "Apakah Anda yakin ingin menghapus $($matched.Count) snapshot di atas? [Y/N]").Trim()
    if ($confirm -notmatch '^[Yy]$') {
        Write-Host "Proses dibatalkan." -ForegroundColor Yellow
        return
    }

    $queue = foreach ($m in $matched) {
        [PSCustomObject]@{
            OrderTag = ""
            VCName   = $m.VCName
            VCServer = $m.VCServer
            VMName   = $m.VMName
            VMKey    = $m.VMKey
            SnapName = $m.Name
            Created  = $m.Created
            SizeGB   = $m.SizeGB
            Snapshot = $m.Snapshot
        }
    }

    Invoke-ParallelSnapshotQueue -Action "Remove" -QueueItems @($queue)
}

function Invoke-ListFilteredSnapshotsFlow {
    if (-not $script:SnapshotFilterPatterns -or $script:SnapshotFilterPatterns.Count -eq 0) {
        Write-Host "[WARN] Daftar pola filter (`$script:SnapshotFilterPatterns) masih kosong." -ForegroundColor Yellow
        return
    }

    Write-Host "`nFilter pola aktif: $($script:SnapshotFilterPatterns -join ', ')" -ForegroundColor Cyan
    $catalog = @(Get-SnapshotCatalog)
    if ($catalog.Count -eq 0) {
        Write-Host "[INFO] Tidak ditemukan snapshot aktif pada seluruh vCenter target." -ForegroundColor Yellow
        return
    }

    $matched = @($catalog | Where-Object {
        $snapName = $_.Name
        $isMatch  = $false
        foreach ($pattern in $script:SnapshotFilterPatterns) {
            if ($snapName -like $pattern) {
                $isMatch = $true
                break
            }
        }
        $isMatch
    } | Sort-Object Created)

    if ($matched.Count -eq 0) {
        Write-Host "[INFO] Tidak ditemukan snapshot yang cocok dengan pola filter di atas." -ForegroundColor Yellow
        return
    }

    $now       = Get-Date
    $totalSize = [math]::Round(($matched | Measure-Object -Property SizeGB -Sum).Sum, 2)

    Write-Host "`nDitemukan $($matched.Count) snapshot sesuai filter (diurutkan dari yang paling tua):`n" -ForegroundColor Green
    $matched | Select-Object `
        @{Name = "VM";            Expression = { $_.VMName }},
        @{Name = "Nama Snapshot"; Expression = { $_.Name }},
        @{Name = "Size";          Expression = { "$($_.SizeGB) GiB" }},
        @{Name = "Create";        Expression = { $_.Created.ToString("dd/MM/yyyy HH:mm") }},
        @{Name = "Age (D)";       Expression = { ($now - $_.Created).Days }} | Format-Table -AutoSize | Out-Host

    Write-Host "Total: $($matched.Count) snapshot | Estimasi Total Size: $totalSize GiB" -ForegroundColor Cyan
}

# ==============================================================================
# REGION: MODUL FASE 3 (NATIVE VCENTER SCHEDULED TASKS)
# ==============================================================================
function Get-ExistingScheduledTaskNames {
    param (
        [Parameter(Mandatory = $true)]
        $VCServer
    )

    $nameSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $stMgr   = Get-View -Id $VCServer.ExtensionData.Content.ScheduledTaskManager -Server $VCServer -ErrorAction SilentlyContinue
    if ($stMgr -and $stMgr.ScheduledTask) {
        $taskViews = @(Get-View -Id $stMgr.ScheduledTask -Property Info.Name -Server $VCServer -ErrorAction SilentlyContinue)
        foreach ($tv in $taskViews) {
            if ($tv.Info -and $tv.Info.Name) {
                [void]$nameSet.Add($tv.Info.Name)
            }
        }
    }

    # Unary comma mencegah PowerShell meng-unroll HashSet saat return
    return , $nameSet
}

function New-UniqueScheduledTaskName {
    param (
        [Parameter(Mandatory = $true)]
        [string]$VMName,

        [Parameter(Mandatory = $true)]
        [string]$TaskType,

        [string]$TicketNumber = "",

        [Parameter(Mandatory = $true)]
        [System.Collections.Generic.HashSet[string]]$ExistingNames
    )

    $ticketClean = if ($TicketNumber) { $TicketNumber.Trim() } else { "" }
    $suffix      = if ($ticketClean) { " - $TaskType $ticketClean" } else { " - $TaskType" }

    $maxVmLen = $script:MaxTaskNameLength - $suffix.Length
    if ($maxVmLen -ge 6) {
        $trimmedVm = if ($VMName.Length -gt $maxVmLen) { $VMName.Substring(0, $maxVmLen) } else { $VMName }
        $baseName  = "$trimmedVm$suffix"
    }
    else {
        $combined = "$VMName$suffix"
        $baseName = if ($combined.Length -gt $script:MaxTaskNameLength) { $combined.Substring(0, $script:MaxTaskNameLength) } else { $combined }
    }

    $candidate = $baseName
    $seq       = 2
    while ($ExistingNames.Contains($candidate)) {
        $dupSuffix = "-$seq"
        $maxBase   = $script:MaxTaskNameLength - $dupSuffix.Length
        $cutBase   = if ($baseName.Length -gt $maxBase) { $baseName.Substring(0, $maxBase) } else { $baseName }
        $candidate = "$cutBase$dupSuffix"
        $seq++
    }

    [void]$ExistingNames.Add($candidate)
    return $candidate
}

function Select-FailedVMOverrides {
    param (
        [Parameter(Mandatory = $true)]
        [object[]]$FailedItems
    )

    $numbered = [System.Collections.Generic.List[PSCustomObject]]::new()
    for ($i = 0; $i -lt $FailedItems.Count; $i++) {
        $f = $FailedItems[$i]
        $numbered.Add([PSCustomObject]@{
            No        = $i + 1
            VMName    = $f.VMName
            VCenter   = $f.VCenter
            UsedGB    = $f.VMUsedGB
            DSFreeGB  = $f.DSFreeGB
            DSFreePct = "$($f.DSFreePct)%"
            Reason    = $f.Reason
            SourceObj = $f
        })
    }

    Write-Host "`n--- DAFTAR VM STATUS FAIL (BELUM LOLOS PRE-CHECK) ---" -ForegroundColor Yellow
    $numbered | Select-Object No, VMName, VCenter, UsedGB, DSFreeGB, DSFreePct, Reason | Format-Table -AutoSize | Out-Host

    $rawPick = (Read-Host "Masukkan nomor VM FAIL yang ingin disertakan (pisah koma, misal: 1,3)").Trim()
    if ([string]::IsNullOrWhiteSpace($rawPick)) { return @() }

    $validNums = @($numbered | ForEach-Object { $_.No })
    $parsed    = Resolve-IndexSelection -InputText $rawPick -ValidNumbers $validNums
    if ($parsed.Invalid.Count -gt 0) {
        Write-Host "[WARN] Input tidak valid diabaikan: $($parsed.Invalid -join ', ')" -ForegroundColor Yellow
    }

    $chosen = foreach ($num in $parsed.Selected) {
        ($numbered | Where-Object { $_.No -eq $num }).SourceObj
    }
    return @($chosen)
}

function Invoke-ScheduleCreateSnapshotFlow {
    $inputData = Get-TargetVMInput
    if (-not $inputData) { return }

    $report = @(Invoke-SnapshotPreCheck -VMNames $inputData.VMNames -Mode $inputData.Mode)
    if ($report.Count -eq 0) {
        Write-Host "[WARN] Tidak ada hasil pre-check." -ForegroundColor Yellow
        return
    }

    Show-PreCheckReport -PreCheckResults $report

    $passedItems = @($report | Where-Object { $_.Status -like "*PASS*" -and $null -ne $_.VMObject })
    $failedItems = @($report | Where-Object { $_.Status -like "*FAIL*" -and $null -ne $_.VMObject })

    if ($passedItems.Count -eq 0 -and $failedItems.Count -eq 0) {
        Write-Host "[WARN] Tidak ada VM valid yang dapat dijadwalkan (PASS = 0, FAIL = 0)." -ForegroundColor Yellow
        return
    }

    $selectedItems = [System.Collections.Generic.List[PSCustomObject]]::new()

    if ($failedItems.Count -eq 0) {
        foreach ($p in $passedItems) {
            $selectedItems.Add([PSCustomObject]@{ PreCheck = $p; Tag = "PASS" })
        }
    }
    elseif ($passedItems.Count -gt 0) {
        Write-Host "Ditemukan $($failedItems.Count) VM berstatus FAIL. Keputusan eksekusi di tangan operator:" -ForegroundColor Yellow
        Write-Host "  [1] Lanjut hanya VM PASS ($($passedItems.Count) VM) [Default]" -ForegroundColor Green
        Write-Host "  [2] Sertakan SEMUA VM PASS + FAIL ($($passedItems.Count + $failedItems.Count) VM - Override)" -ForegroundColor Yellow
        Write-Host "  [3] Pilih VM FAIL tertentu untuk ditambahkan" -ForegroundColor Yellow
        Write-Host "  [0] Batalkan"

        $opChoice = (Read-Host "Pilihan (0-3, Enter = 1)").Trim()
        if ([string]::IsNullOrWhiteSpace($opChoice) -or $opChoice -eq "1") {
            foreach ($p in $passedItems) { $selectedItems.Add([PSCustomObject]@{ PreCheck = $p; Tag = "PASS" }) }
        }
        elseif ($opChoice -eq "2") {
            foreach ($p in $passedItems) { $selectedItems.Add([PSCustomObject]@{ PreCheck = $p; Tag = "PASS" }) }
            foreach ($f in $failedItems) { $selectedItems.Add([PSCustomObject]@{ PreCheck = $f; Tag = "FAIL-OVERRIDE" }) }
        }
        elseif ($opChoice -eq "3") {
            foreach ($p in $passedItems) { $selectedItems.Add([PSCustomObject]@{ PreCheck = $p; Tag = "PASS" }) }
            $overrides = @(Select-FailedVMOverrides -FailedItems $failedItems)
            foreach ($ov in $overrides) { $selectedItems.Add([PSCustomObject]@{ PreCheck = $ov; Tag = "FAIL-OVERRIDE" }) }
        }
        else {
            Write-Host "Proses dibatalkan." -ForegroundColor Yellow
            return
        }
    }
    else {
        Write-Host "PASS = 0, namun ditemukan $($failedItems.Count) VM valid berstatus FAIL. Keputusan eksekusi di tangan operator:" -ForegroundColor Yellow
        Write-Host "  [1] Sertakan SEMUA VM FAIL ($($failedItems.Count) VM - Override)" -ForegroundColor Yellow
        Write-Host "  [2] Pilih VM FAIL tertentu untuk dijadwalkan" -ForegroundColor Yellow
        Write-Host "  [0] Batalkan [Default]"

        $opChoice = (Read-Host "Pilihan (0-2, Enter = 0)").Trim()
        if ($opChoice -eq "1") {
            foreach ($f in $failedItems) { $selectedItems.Add([PSCustomObject]@{ PreCheck = $f; Tag = "FAIL-OVERRIDE" }) }
        }
        elseif ($opChoice -eq "2") {
            $overrides = @(Select-FailedVMOverrides -FailedItems $failedItems)
            foreach ($ov in $overrides) { $selectedItems.Add([PSCustomObject]@{ PreCheck = $ov; Tag = "FAIL-OVERRIDE" }) }
        }
        else {
            Write-Host "Proses dibatalkan." -ForegroundColor Yellow
            return
        }
    }

    if ($selectedItems.Count -eq 0) {
        Write-Host "[WARN] Tidak ada VM yang dipilih untuk dijadwalkan." -ForegroundColor Yellow
        return
    }

    $ticketNo = (Read-Host "`nMasukkan No Tiket (contoh: CHG-0000, opsional)").Trim()
    $snapName = (Read-Host "Masukkan Nama Snapshot").Trim()
    if ([string]::IsNullOrWhiteSpace($snapName)) {
        Write-Host "[WARN] Nama snapshot tidak boleh kosong. Proses dibatalkan." -ForegroundColor Yellow
        return
    }

    $snapDesc   = (Read-Host "Masukkan Deskripsi Snapshot (opsional, Enter untuk kosong)").Trim()
    $memInput   = (Read-Host "Include VM Memory? [Y/N, default N]").Trim()
    $quiesceIn  = (Read-Host "Quiesce Guest File System? [Y/N, default N]").Trim()
    $includeMem = ($memInput -match '^[Yy]$')
    $useQuiesce = ($quiesceIn -match '^[Yy]$')

    $schedule = Read-ScheduleDateTimeWIB
    if (-not $schedule) {
        Write-Host "Penjadwalan dibatalkan." -ForegroundColor Yellow
        return
    }

    # Bangun rencana jadwal & nama task unik per vCenter
    $nameCache = @{}
    $planList  = [System.Collections.Generic.List[PSCustomObject]]::new()
    $seq       = 0

    foreach ($entry in $selectedItems) {
        $seq++
        $item   = $entry.PreCheck
        $vmVC   = $item.VCServer
        $vmObj  = $item.VMObject
        $vcKey  = $vmVC.Uid

        if (-not $nameCache.ContainsKey($vcKey)) {
            $nameCache[$vcKey] = Get-ExistingScheduledTaskNames -VCServer $vmVC
        }

        $taskName    = New-UniqueScheduledTaskName -VMName $item.VMName -TaskType "CreateSnap" -TicketNumber $ticketNo -ExistingNames $nameCache[$vcKey]
        $memFlag     = $includeMem -and ($vmObj.PowerState -eq 'PoweredOn')
        $quiesceFlag = $useQuiesce -and ($vmObj.PowerState -eq 'PoweredOn')

        $planList.Add([PSCustomObject]@{
            No            = $seq
            VMName        = $item.VMName
            VCenter       = $vmVC.Name
            PreCheckTag   = $entry.Tag
            TaskName      = $taskName
            PowerState    = $item.PowerState
            MemoryFlag    = $memFlag
            QuiesceFlag   = $quiesceFlag
            JadwalWIB     = $schedule.DisplayWib
            VMObject      = $vmObj
            VCServer      = $vmVC
        })
    }

    Write-Host "`n--- KONFIRMASI JADWAL CREATE SNAPSHOT (NATIVE VCENTER) ---" -ForegroundColor Cyan
    Write-Host " Jumlah VM       : $($planList.Count)"
    Write-Host " Nama Snapshot   : $snapName"
    Write-Host " Deskripsi       : $(if ($snapDesc) { $snapDesc } else { '-' })"
    Write-Host " No Tiket        : $(if ($ticketNo) { $ticketNo } else { '-' })"
    Write-Host " Jadwal (WIB)    : $($schedule.DisplayWib) GMT+7 (UTC: $($schedule.RunTimeUtc.ToString('dd-MM-yyyy HH:mm')))"
    Write-Host " Mode Eksekusi   : Native vCenter OnceTaskScheduler (semua VM di jam yang sama)`n"

    $planList | Select-Object No, VMName, VCenter, PreCheckTag, TaskName,
        @{Name = "Mem"; Expression = { $_.MemoryFlag }},
        @{Name = "Quiesce"; Expression = { $_.QuiesceFlag }},
        JadwalWIB | Format-Table -AutoSize | Out-Host

    $offCount = @($planList | Where-Object { $_.PowerState -eq 'PoweredOff' }).Count
    if ($offCount -gt 0 -and ($includeMem -or $useQuiesce)) {
        Write-Host "[INFO] $offCount VM sedang PoweredOff; Memory & Quiesce diset False untuk VM tersebut." -ForegroundColor Yellow
    }

    $confirm = (Read-Host "`nDaftarkan $($planList.Count) jadwal snapshot di atas ke vCenter? [Y/N]").Trim()
    if ($confirm -notmatch '^[Yy]$') {
        Write-Host "Proses dibatalkan." -ForegroundColor Yellow
        return
    }

    $okCnt  = 0
    $errCnt = 0
    Write-Host "`nMendaftarkan jadwal ke ScheduledTaskManager masing-masing vCenter..." -ForegroundColor Green

    foreach ($p in $planList) {
        try {
            $vmVC   = $p.VCServer
            $vmView = Get-View -Id $p.VMObject.Id -Property Name -Server $vmVC -ErrorAction Stop
            $stMgr  = Get-View -Id $vmVC.ExtensionData.Content.ScheduledTaskManager -Server $vmVC -ErrorAction Stop

            $argName = New-Object VMware.Vim.MethodActionArgument
            $argName.Value = [string]$snapName

            $argDesc = New-Object VMware.Vim.MethodActionArgument
            $argDesc.Value = [string]$snapDesc

            $argMem = New-Object VMware.Vim.MethodActionArgument
            $argMem.Value = [bool]$p.MemoryFlag

            $argQui = New-Object VMware.Vim.MethodActionArgument
            $argQui.Value = [bool]$p.QuiesceFlag

            $action = New-Object VMware.Vim.MethodAction
            $action.Name     = "CreateSnapshot_Task"
            $action.Argument = @($argName, $argDesc, $argMem, $argQui)

            $scheduler = New-Object VMware.Vim.OnceTaskScheduler
            $scheduler.RunTime = $schedule.RunTimeUtc

            $ticketLabel = if ($ticketNo) { " | Ticket: $ticketNo" } else { "" }
            $taskSpec = New-Object VMware.Vim.ScheduledTaskSpec
            $taskSpec.Name        = $p.TaskName
            $taskSpec.Description = "Scheduled CreateSnapshot | Snap: $snapName$ticketLabel | ScheduledWIB: $($schedule.DisplayWib) | By: $($vmVC.User)"
            $taskSpec.Enabled     = $true
            $taskSpec.Action      = $action
            $taskSpec.Scheduler   = $scheduler

            $stMgr.CreateScheduledTask($vmView.MoRef, $taskSpec) | Out-Null
            Write-Host "  [OK] [$($p.VCenter)] $($p.TaskName) -> $($p.JadwalWIB) WIB" -ForegroundColor Green
            $okCnt++
        }
        catch {
            Write-Host "  [ERROR] [$($p.VCenter)] Gagal menjadwalkan $($p.VMName): $($_.Exception.Message)" -ForegroundColor Red
            $errCnt++
        }
    }

    Write-Host "`nSelesai! Jadwal berhasil dibuat: $okCnt | Gagal: $errCnt" -ForegroundColor Cyan
}

function Invoke-ScheduleDeleteSnapshotFlow {
    if (-not ([System.Management.Automation.PSTypeName]'VMware.Vim.SnapshotSelectionSpec').Type) {
        Write-Host "[ERROR] Tipe VMware.Vim.SnapshotSelectionSpec tidak tersedia pada versi PowerCLI saat ini." -ForegroundColor Red
        return
    }

    $inputData = Get-TargetVMInput
    if (-not $inputData) { return }

    Write-Host "`nMelakukan VM Resolution untuk $($inputData.VMNames.Count) target..." -ForegroundColor Cyan
    $resolvedList = [System.Collections.Generic.List[PSCustomObject]]::new()
    $skippedList  = [System.Collections.Generic.List[PSCustomObject]]::new()

    foreach ($name in $inputData.VMNames) {
        $res = Resolve-TargetVM -VMName $name -Mode $inputData.Mode
        if ($res.Status -ne "RESOLVED") {
            $skippedList.Add([PSCustomObject]@{
                VMName = $name
                Status = $res.Status
                Note   = $res.Note
            })
            continue
        }

        $vmVC      = $res.VCServer
        $vmObj     = $res.VMObject
        $vmView    = Get-View -Id $vmObj.Id -Property Name, Snapshot -Server $vmVC -ErrorAction SilentlyContinue
        $snapCount = if ($vmView -and $vmView.Snapshot) {
            Get-SnapshotTreeCount -Nodes $vmView.Snapshot.RootSnapshotList
        }
        else { 0 }

        $resolvedList.Add([PSCustomObject]@{
            VMName      = $vmObj.Name
            VCenter     = $vmVC.Name
            VCServer    = $vmVC
            VMObject    = $vmObj
            ActiveSnaps = $snapCount
        })
    }

    if ($skippedList.Count -gt 0) {
        Write-Host "`n--- VM DILEWATI ($($skippedList.Count)) ---" -ForegroundColor Yellow
        $skippedList | Format-Table -AutoSize | Out-Host
    }

    if ($resolvedList.Count -eq 0) {
        Write-Host "[WARN] Tidak ada VM valid yang dapat dijadwalkan untuk hapus snapshot." -ForegroundColor Yellow
        return
    }

    $ticketNo = (Read-Host "`nMasukkan No Tiket (contoh: CHG-0000, opsional)").Trim()

    $retentionDays = 3
    while ($true) {
        $rawRetention = (Read-Host "Deletion settings - Delete snapshots older than (hari) [Enter = 3]").Trim()
        if ($rawRetention -match '^(batal|cancel)$') {
            Write-Host "Proses dibatalkan." -ForegroundColor Yellow
            return
        }
        if ([string]::IsNullOrWhiteSpace($rawRetention)) {
            $retentionDays = 3
            break
        }
        if ($rawRetention -match '^\d+$' -and [int]$rawRetention -ge 1) {
            $retentionDays = [int]$rawRetention
            break
        }
        Write-Host "[WARN] Masukkan angka bulat minimal 1 (contoh: 1, 2, atau 3)." -ForegroundColor Yellow
    }

    $defaultDateWib = [DateTimeOffset]::UtcNow.ToOffset($script:WibOffset).AddDays($retentionDays)
    $schedule       = Read-ScheduleDateTimeWIB -DefaultDateWib $defaultDateWib -DefaultLabel "H+$retentionDays"
    if (-not $schedule) {
        Write-Host "Penjadwalan dibatalkan." -ForegroundColor Yellow
        return
    }

    $nameCache = @{}
    $planList  = [System.Collections.Generic.List[PSCustomObject]]::new()
    $seq       = 0

    foreach ($item in $resolvedList) {
        $seq++
        $vmVC  = $item.VCServer
        $vcKey = $vmVC.Uid

        if (-not $nameCache.ContainsKey($vcKey)) {
            $nameCache[$vcKey] = Get-ExistingScheduledTaskNames -VCServer $vmVC
        }

        $taskName = New-UniqueScheduledTaskName -VMName $item.VMName -TaskType "DeleteSnap" -TicketNumber $ticketNo -ExistingNames $nameCache[$vcKey]

        $planList.Add([PSCustomObject]@{
            No            = $seq
            VMName        = $item.VMName
            VCenter       = $item.VCenter
            ActiveSnaps   = $item.ActiveSnaps
            TaskName      = $taskName
            OlderThanDays = $retentionDays
            JadwalWIB     = $schedule.DisplayWib
            VMObject      = $item.VMObject
            VCServer      = $vmVC
        })
    }

    Write-Host "`n--- KONFIRMASI JADWAL DELETE SNAPSHOT (NATIVE VCENTER) ---" -ForegroundColor Cyan
    Write-Host " Jumlah VM       : $($planList.Count)"
    Write-Host " No Tiket        : $(if ($ticketNo) { $ticketNo } else { '-' })"
    Write-Host " Older Than      : $retentionDays hari (SnapshotSelectionSpec.RetentionDays)"
    Write-Host " Jadwal (WIB)    : $($schedule.DisplayWib) GMT+7 (UTC: $($schedule.RunTimeUtc.ToString('dd-MM-yyyy HH:mm')))"
    Write-Host " API Method      : RemoveAllSnapshots_Task(consolidate=null, spec={RetentionDays=$retentionDays})`n"

    $planList | Select-Object No, VMName, VCenter, ActiveSnaps, TaskName, OlderThanDays, JadwalWIB | Format-Table -AutoSize | Out-Host

    $confirm = (Read-Host "Daftarkan $($planList.Count) jadwal hapus snapshot di atas ke vCenter? [Y/N]").Trim()
    if ($confirm -notmatch '^[Yy]$') {
        Write-Host "Proses dibatalkan." -ForegroundColor Yellow
        return
    }

    $okCnt  = 0
    $errCnt = 0
    Write-Host "`nMendaftarkan jadwal hapus ke ScheduledTaskManager masing-masing vCenter..." -ForegroundColor Green

    foreach ($p in $planList) {
        try {
            $vmVC   = $p.VCServer
            $vmView = Get-View -Id $p.VMObject.Id -Property Name -Server $vmVC -ErrorAction Stop
            $stMgr  = Get-View -Id $vmVC.ExtensionData.Content.ScheduledTaskManager -Server $vmVC -ErrorAction Stop

            $argConsolidate = New-Object VMware.Vim.MethodActionArgument
            $argConsolidate.Value = $null

            $selSpec = New-Object VMware.Vim.SnapshotSelectionSpec
            $selSpec.RetentionDays = [int]$retentionDays

            $argSpec = New-Object VMware.Vim.MethodActionArgument
            $argSpec.Value = $selSpec

            $action = New-Object VMware.Vim.MethodAction
            $action.Name     = "RemoveAllSnapshots_Task"
            $action.Argument = @($argConsolidate, $argSpec)

            $scheduler = New-Object VMware.Vim.OnceTaskScheduler
            $scheduler.RunTime = $schedule.RunTimeUtc

            $ticketLabel = if ($ticketNo) { " | Ticket: $ticketNo" } else { "" }
            $taskSpec = New-Object VMware.Vim.ScheduledTaskSpec
            $taskSpec.Name        = $p.TaskName
            $taskSpec.Description = "Scheduled DeleteSnapshot (older than ${retentionDays}d)$ticketLabel | ScheduledWIB: $($schedule.DisplayWib) | By: $($vmVC.User)"
            $taskSpec.Enabled     = $true
            $taskSpec.Action      = $action
            $taskSpec.Scheduler   = $scheduler

            $stMgr.CreateScheduledTask($vmView.MoRef, $taskSpec) | Out-Null
            Write-Host "  [OK] [$($p.VCenter)] $($p.TaskName) -> $($p.JadwalWIB) WIB (>${retentionDays}d)" -ForegroundColor Green
            $okCnt++
        }
        catch {
            Write-Host "  [ERROR] [$($p.VCenter)] Gagal menjadwalkan hapus $($p.VMName): $($_.Exception.Message)" -ForegroundColor Red
            $errCnt++
        }
    }

    Write-Host "`nSelesai! Jadwal hapus berhasil dibuat: $okCnt | Gagal: $errCnt" -ForegroundColor Cyan
}

function Get-VCenterScheduledTaskList {
    Write-Host "`nMembaca Scheduled Tasks dari $($script:TargetVCs.Count) vCenter target..." -ForegroundColor Cyan
    $allTasks = [System.Collections.Generic.List[PSCustomObject]]::new()

    foreach ($vc in $script:TargetVCs) {
        $stMgr = Get-View -Id $vc.ExtensionData.Content.ScheduledTaskManager -Server $vc -ErrorAction SilentlyContinue
        if (-not $stMgr -or -not $stMgr.ScheduledTask) { continue }

        $taskViews = @(Get-View -Id $stMgr.ScheduledTask -Property Info -Server $vc -ErrorAction SilentlyContinue)
        if ($taskViews.Count -eq 0) { continue }

        # Resolve nama target entity secara batch (hemat round-trip)
        $entityLookup    = @{}
        $uniqueEntityIds = @($taskViews | Where-Object { $null -ne $_.Info.Entity } | ForEach-Object { "$($_.Info.Entity.Type)-$($_.Info.Entity.Value)" } | Select-Object -Unique)

        if ($uniqueEntityIds.Count -gt 0) {
            try {
                $entityViews = @(Get-View -Id $uniqueEntityIds -Property Name -Server $vc -ErrorAction Stop)
                foreach ($ev in $entityViews) {
                    $entityLookup["$($ev.MoRef.Type)-$($ev.MoRef.Value)"] = $ev.Name
                }
            }
            catch {
                # Fallback jika salah satu entity sudah terhapus
                foreach ($eid in $uniqueEntityIds) {
                    try {
                        $ev = Get-View -Id $eid -Property Name -Server $vc -ErrorAction Stop
                        if ($ev) { $entityLookup[$eid] = $ev.Name }
                    }
                    catch {
                        $entityLookup[$eid] = "(Deleted/Unknown)"
                    }
                }
            }
        }

        foreach ($tv in $taskViews) {
            $info   = $tv.Info
            $action = $info.Action
            $entityKey = if ($info.Entity) { "$($info.Entity.Type)-$($info.Entity.Value)" } else { "" }
            $targetName = if ($entityKey -and $entityLookup.ContainsKey($entityKey)) { $entityLookup[$entityKey] } else { "-" }

            $funcLabel      = "-"
            $isSnapshotTask = $false

            if ($action -is [VMware.Vim.MethodAction]) {
                $mName   = $action.Name
                $argsArr = @($action.Argument)

                if ($mName -eq "CreateSnapshot_Task") {
                    $funcLabel      = "CreateSnapshot"
                    $isSnapshotTask = $true
                }
                elseif ($mName -eq "RemoveAllSnapshots_Task") {
                    $isSnapshotTask = $true
                    $specArg = if ($argsArr.Count -ge 2) { $argsArr[1].Value } else { $null }
                    if ($specArg -is [VMware.Vim.SnapshotSelectionSpec] -and $null -ne $specArg.RetentionDays) {
                        $funcLabel = "DeleteSnap (>$($specArg.RetentionDays)d)"
                    }
                    else {
                        $funcLabel = "RemoveAllSnapshots"
                    }
                }
                else {
                    $funcLabel = $mName
                    if ($mName -match 'snapshot') { $isSnapshotTask = $true }
                }
            }
            elseif ($action -is [VMware.Vim.CreateTaskAction]) {
                $funcLabel = $action.TaskTypeId
                if ($action.TaskTypeId -match 'snapshot') { $isSnapshotTask = $true }
            }
            elseif ($null -ne $action) {
                $funcLabel = $action.GetType().Name
            }

            $nextRunUtc  = if ($null -ne $info.NextRunTime) { ConvertTo-UtcDateTime -DateValue $info.NextRunTime } else { $null }
            $schedRunUtc = if ($info.Scheduler -and $info.Scheduler.PSObject.Properties['RunTime'] -and $null -ne $info.Scheduler.RunTime) {
                ConvertTo-UtcDateTime -DateValue $info.Scheduler.RunTime
            }
            else { $null }

            $sortTimeUtc = if ($null -ne $nextRunUtc) { $nextRunUtc } elseif ($null -ne $schedRunUtc) { $schedRunUtc } else { [DateTime]::MinValue }

            $jadwalStr = if ($null -ne $info.NextRunTime) {
                ConvertTo-WibString -DateValue $info.NextRunTime
            }
            elseif ($null -ne $schedRunUtc) {
                ConvertTo-WibString -DateValue $schedRunUtc
            }
            elseif ($info.Scheduler) {
                "Recurring ($($info.Scheduler.GetType().Name -replace 'TaskScheduler$', ''))"
            }
            else {
                "-"
            }

            $stateStr = if ($null -ne $info.State) { $info.State.ToString() } else { "-" }

            $allTasks.Add([PSCustomObject]@{
                VCServer       = $vc
                VCenter        = $vc.Name
                TaskMoRef      = $tv.MoRef
                TaskName       = $info.Name
                TargetVM       = $targetName
                Function       = $funcLabel
                Jadwal         = $jadwalStr
                State          = $stateStr
                Enable         = [bool]$info.Enabled
                IsSnapshotTask = $isSnapshotTask
                NextRunTimeUtc = $nextRunUtc
                SortTimeUtc    = $sortTimeUtc
            })
        }
    }

    return @($allTasks)
}

function Invoke-ManageSchedulesFlow {
    Write-Host "`nPilih filter tampilan jadwal:" -ForegroundColor Cyan
    Write-Host "  [1] Jadwal Snapshot Aktif / Akan Berjalan (Default)" -ForegroundColor Green
    Write-Host "  [2] Riwayat Task Snapshot (30 Hari Terakhir + Aktif)"
    Write-Host "  [3] Semua Riwayat Task Snapshot (Tanpa Batas Waktu)"
    Write-Host "  [4] Semua Scheduled Task vCenter (Termasuk Non-Snapshot)"
    $filterChoice = (Read-Host "Pilihan (1-4, Enter = 1)").Trim()
    if ([string]::IsNullOrWhiteSpace($filterChoice)) { $filterChoice = "1" }

    $allTasks = @(Get-VCenterScheduledTaskList)
    if ($allTasks.Count -eq 0) {
        Write-Host "[INFO] Tidak ditemukan scheduled task pada vCenter target." -ForegroundColor Yellow
        return
    }

    $nowUtc = [DateTime]::UtcNow
    $filtered = switch ($filterChoice) {
        "1" {
            @($allTasks | Where-Object {
                $_.IsSnapshotTask -and $_.Enable -and $null -ne $_.NextRunTimeUtc -and $_.NextRunTimeUtc -ge $nowUtc.AddMinutes(-1)
            } | Sort-Object SortTimeUtc, TaskName)
        }
        "2" {
            $cutoffUtc = $nowUtc.AddDays(-30)
            @($allTasks | Where-Object {
                $_.IsSnapshotTask -and $_.SortTimeUtc -ge $cutoffUtc
            } | Sort-Object SortTimeUtc -Descending)
        }
        "3" {
            @($allTasks | Where-Object { $_.IsSnapshotTask } | Sort-Object SortTimeUtc -Descending)
        }
        "4" {
            @($allTasks | Sort-Object SortTimeUtc -Descending)
        }
        default {
            Write-Host "[WARN] Pilihan filter tidak dikenal. Menggunakan filter [1]." -ForegroundColor Yellow
            @($allTasks | Where-Object {
                $_.IsSnapshotTask -and $_.Enable -and $null -ne $_.NextRunTimeUtc -and $_.NextRunTimeUtc -ge $nowUtc.AddMinutes(-1)
            } | Sort-Object SortTimeUtc, TaskName)
        }
    }

    if ($filtered.Count -eq 0) {
        Write-Host "[INFO] Tidak ada scheduled task yang cocok dengan filter tersebut." -ForegroundColor Yellow
        return
    }

    $displayList = [System.Collections.Generic.List[PSCustomObject]]::new()
    for ($i = 0; $i -lt $filtered.Count; $i++) {
        $t = $filtered[$i]
        $displayList.Add([PSCustomObject]@{
            No        = $i + 1
            "Task Name" = $t.TaskName
            "Target VM" = $t.TargetVM
            Function  = $t.Function
            Jadwal    = $t.Jadwal
            State     = $t.State
            Enable    = $t.Enable
            VCenter   = $t.VCenter
            VCServer  = $t.VCServer
            TaskMoRef = $t.TaskMoRef
        })
    }

    Write-Host "`nDitemukan $($displayList.Count) scheduled task (Waktu dalam GMT+7 / WIB):`n" -ForegroundColor Green
    $displayList | Select-Object No, "Task Name", "Target VM", Function, Jadwal, State, Enable | Format-Table -AutoSize | Out-Host

    Write-Host "Aksi:" -ForegroundColor Cyan
    Write-Host "  [1] Batalkan / Hapus jadwal berdasarkan nomor (contoh: 1 atau 1,3,5)"
    Write-Host "  [2] Batalkan / Hapus jadwal berdasarkan kata kunci / No Tiket"
    Write-Host "  [0] Kembali ke menu utama"
    $actionChoice = (Read-Host "Pilihan (0-2, Enter = 0)").Trim()

    if ([string]::IsNullOrWhiteSpace($actionChoice) -or $actionChoice -eq "0") { return }

    $toCancel = @()
    if ($actionChoice -eq "1") {
        $rawNums = (Read-Host "Masukkan nomor jadwal yang akan dibatalkan (pisah koma)").Trim()
        if ([string]::IsNullOrWhiteSpace($rawNums)) { return }

        $validNums = @($displayList | ForEach-Object { $_.No })
        $parsed    = Resolve-IndexSelection -InputText $rawNums -ValidNumbers $validNums
        if ($parsed.Invalid.Count -gt 0) {
            Write-Host "[WARN] Nomor tidak valid diabaikan: $($parsed.Invalid -join ', ')" -ForegroundColor Yellow
        }

        $toCancel = @(foreach ($num in $parsed.Selected) {
            $displayList | Where-Object { $_.No -eq $num }
        })
    }
    elseif ($actionChoice -eq "2") {
        $keyword = (Read-Host "Masukkan kata kunci / No Tiket (contoh: CHG-0000)").Trim()
        if ([string]::IsNullOrWhiteSpace($keyword)) { return }

        $toCancel = @($displayList | Where-Object { $_."Task Name" -like "*$keyword*" })
    }
    else {
        Write-Host "[WARN] Pilihan tidak valid." -ForegroundColor Yellow
        return
    }

    if ($toCancel.Count -eq 0) {
        Write-Host "[WARN] Tidak ada jadwal yang cocok untuk dibatalkan." -ForegroundColor Yellow
        return
    }

    Write-Host "`n--- KONFIRMASI PEMBATALAN JADWAL ($($toCancel.Count) TASK) ---" -ForegroundColor Yellow
    $toCancel | Select-Object No, VCenter, "Task Name", "Target VM", Function, Jadwal, State, Enable | Format-Table -AutoSize | Out-Host

    $confirm = (Read-Host "Apakah Anda yakin ingin MENGHAPUS $($toCancel.Count) jadwal di atas dari vCenter? [Y/N]").Trim()
    if ($confirm -notmatch '^[Yy]$') {
        Write-Host "Pembatalan jadwal diurungkan." -ForegroundColor Yellow
        return
    }

    $okCnt  = 0
    $errCnt = 0
    foreach ($item in $toCancel) {
        try {
            $tv = Get-View -Id $item.TaskMoRef -Server $item.VCServer -ErrorAction Stop
            $tv.RemoveScheduledTask()
            Write-Host "  [OK] [$($item.VCenter)] Jadwal '$($item.'Task Name')' telah dihapus." -ForegroundColor Green
            $okCnt++
        }
        catch {
            Write-Host "  [ERROR] [$($item.VCenter)] Gagal menghapus '$($item.'Task Name')': $($_.Exception.Message)" -ForegroundColor Red
            $errCnt++
        }
    }

    Write-Host "`nSelesai! Jadwal terhapus: $okCnt | Gagal: $errCnt" -ForegroundColor Cyan
}

# ==============================================================================
# REGION: MENU INTERAKTIF & WORKFLOW HANDLER
# ==============================================================================
function Show-MainMenu {
    Clear-Host
    $vcSummary   = ($script:TargetVCs.Name -join ', ')
    $scopeLabel  = if ($script:TargetVCs.Count -gt 1) { "Linked / Multi-vCenter ($($script:TargetVCs.Count))" } else { "Single vCenter" }
    $userSummary = ($script:TargetVCs.User | Select-Object -Unique) -join ', '

    Write-Host "================================================================" -ForegroundColor Cyan
    Write-Host "             VMWARE SNAPSHOT MANAGER - INTERACTIVE              " -ForegroundColor White
    Write-Host "================================================================" -ForegroundColor Cyan
    Write-Host " Scope   : $scopeLabel" -ForegroundColor Cyan
    Write-Host " vCenter : $vcSummary" -ForegroundColor Green
    Write-Host " User    : $userSummary" -ForegroundColor Gray
    Write-Host " Rules   : Free DS > $($script:MinFreePercent)% ATAU > $($script:MinFreeMultiplier)x Used VM | Max Paralel: $($script:MaxConcurrent)" -ForegroundColor DarkCyan
    Write-Host "================================================================" -ForegroundColor Cyan
    Write-Host " [ MANAJEMEN SNAPSHOT MANUAL ]" -ForegroundColor Yellow
    Write-Host "  1. Buat Snapshot (Single / Bulk)          [Aktif]" -ForegroundColor Green
    Write-Host "  2. Hapus Snapshot - Exact Multi-Nama      [Aktif]" -ForegroundColor Green
    Write-Host "  3. Hapus Snapshot - Umur / Hari           [Aktif]" -ForegroundColor Green
    Write-Host ""
    Write-Host " [ MANAJEMEN JADWAL (NATIVE VCENTER) ]" -ForegroundColor Yellow
    Write-Host "  4. Jadwalkan Pembuatan Snapshot           [Aktif]" -ForegroundColor Green
    Write-Host "  5. Jadwalkan Penghapusan Snapshot         [Aktif]" -ForegroundColor Green
    Write-Host "  6. Lihat / Batalkan Jadwal Aktif          [Aktif]" -ForegroundColor Green
    Write-Host ""
    Write-Host " [ UTILITAS ]" -ForegroundColor Yellow
    Write-Host "  7. Pre-Check Storage Only (Audit / Dry-Run)" -ForegroundColor Green
    Write-Host "  8. Ubah Scope Target vCenter (dari sesi aktif)"
    Write-Host "  9. List Snapshot - Filter Pola Nama" -ForegroundColor Green
    Write-Host "  0. Keluar"
    Write-Host "================================================================" -ForegroundColor Cyan
}

function Invoke-PreCheckAuditFlow {
    $inputData = Get-TargetVMInput
    if (-not $inputData) { return }

    $report = @(Invoke-SnapshotPreCheck -VMNames $inputData.VMNames -Mode $inputData.Mode)
    if ($report.Count -eq 0) {
        Write-Host "[WARN] Tidak ada hasil pre-check untuk ditampilkan." -ForegroundColor Yellow
        return
    }
    Show-PreCheckReport -PreCheckResults $report
}

# ==============================================================================
# REGION: ENTRY POINT
# ==============================================================================
if (-not (Test-PowerCLIModule)) { exit 1 }
if (-not (Select-ActiveVCenter)) { exit 1 }

if (-not $script:TargetVCs -or $script:TargetVCs.Count -eq 0) {
    Write-Host "[ERROR] TargetVCs kosong setelah inisialisasi. Cek error di atas sebelum masuk menu." -ForegroundColor Red
    exit 1
}

$running = $true
while ($running) {
    Show-MainMenu
    $menuChoice = (Read-Host "Pilih menu (0-9)").Trim()

    switch ($menuChoice) {
        "1" { Invoke-CreateSnapshotFlow }
        "2" { Invoke-DeleteByNameFlow }
        "3" { Invoke-DeleteByAgeFlow }
        "4" { Invoke-ScheduleCreateSnapshotFlow }
        "5" { Invoke-ScheduleDeleteSnapshotFlow }
        "6" { Invoke-ManageSchedulesFlow }
        "7" { Invoke-PreCheckAuditFlow }
        "8" { Select-ActiveVCenter -ForcePrompt | Out-Null }
        "9" { Invoke-ListFilteredSnapshotsFlow }
        "0" { $running = $false }
        default {
            Write-Host "`n[WARN] Pilihan '$menuChoice' tidak dikenal." -ForegroundColor Yellow
        }
    }

    if ($running) {
        Read-Host "`nTekan [Enter] untuk kembali ke menu utama" | Out-Null
    }
}
