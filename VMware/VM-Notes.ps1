#Requires -Version 7.0
<#
.SYNOPSIS
    Update & Rollback VM Annotation (Notes) di vCenter dari file Excel (.xlsx).
.DESCRIPTION
    - Validasi modul PowerCLI & ImportExcel (tanpa auto-install dan tanpa login prompt).
    - Mendukung vCenter Linked Mode ($global:DefaultVIServers).
    - Validasi duplikat VM di Excel, duplikat non-SRM (fail-closed), dan otomatis skip SRM Placeholder.
    - Target dikunci dengan vCenter + MoRefId serta Pre-Write Check sebelum menulis.
    - Mode [1] Update Notes dari Excel (Dry-Run -> Backup CSV -> Eksekusi -> Audit Log).
    - Mode [2] Rollback dari CSV Backup (Dry-Run -> Eksekusi -> Audit Log).
#>

[CmdletBinding()]
param(
    [string]$OutputDirectory = (Join-Path -Path (Get-Location).Path -ChildPath 'Output_VMNotes')
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# ==============================================================================
# HELPER FUNCTIONS
# ==============================================================================

function Write-SectionHeader {
    param([string]$Title)
    Write-Host ''
    Write-Host ('=' * 78) -ForegroundColor DarkCyan
    Write-Host "  $Title" -ForegroundColor Cyan
    Write-Host ('=' * 78) -ForegroundColor DarkCyan
}

function ConvertTo-Lf {
    param([AllowNull()][string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    return ($Text -replace "`r`n", "`n" -replace "`r", "`n")
}

function Get-SafeString {
    param([AllowNull()]$Value)
    if ($null -eq $Value) { return '' }
    return $Value.ToString().Trim()
}

function Get-TimestampFile {
    return (Get-Date -Format 'dd-MM-yyyy_HHmmss')
}

function Get-TimestampDisplay {
    return (Get-Date -Format 'dd-MM-yyyy HH:mm:ss')
}

function Ensure-OutputDirectory {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) {
        New-Item -Path $Path -ItemType Directory -Force | Out-Null
    }
}

function Test-Prerequisites {
    $requiredModules = @('VMware.VimAutomation.Core', 'ImportExcel')
    $missing = @()

    foreach ($mod in $requiredModules) {
        if (-not (Get-Module -ListAvailable -Name $mod)) {
            $missing += $mod
        }
    }

    if ($missing.Count -gt 0) {
        Write-Host "[ERROR] Modul wajib tidak ditemukan: $($missing -join ', ')" -ForegroundColor Red
        Write-Host 'Script tidak melakukan auto-install modul. Pastikan modul sudah terpasang di lingkungan ini.' -ForegroundColor Yellow
        return $false
    }

    foreach ($mod in $requiredModules) {
        if (-not (Get-Module -Name $mod)) {
            try {
                Import-Module -Name $mod -ErrorAction Stop | Out-Null
            }
            catch {
                Write-Host "[ERROR] Gagal memuat modul '$mod': $($_.Exception.Message)" -ForegroundColor Red
                return $false
            }
        }
    }

    $connectedServers = @($global:DefaultVIServers | Where-Object { $_.IsConnected })
    if ($connectedServers.Count -eq 0) {
        Write-Host '[ERROR] Tidak ada sesi vCenter aktif pada $global:DefaultVIServers.' -ForegroundColor Red
        Write-Host 'Silakan login terlebih dahulu menggunakan Connect-VIServer sebelum menjalankan script ini.' -ForegroundColor Yellow
        return $false
    }

    return $true
}

function Select-TargetVCenters {
    $connected = @($global:DefaultVIServers | Where-Object { $_.IsConnected } | Sort-Object Name -Unique)
    if ($connected.Count -eq 1) {
        Write-Host "Target vCenter aktif: $($connected[0].Name)" -ForegroundColor Green
        return $connected
    }

    Write-SectionHeader 'Pilih Target vCenter (Linked Mode Terdeteksi)'
    for ($i = 0; $i -lt $connected.Count; $i++) {
        Write-Host "  [$($i + 1)] $($connected[$i].Name) (User: $($connected[$i].User))"
    }
    Write-Host '  [A] Semua vCenter yang terhubung'
    Write-Host '  [0] Batal'

    while ($true) {
        $choice = (Read-Host "`nPilih target vCenter").Trim()
        if ($choice -eq '0') { return @() }
        if ($choice -ieq 'A') { return $connected }

        $num = 0
        if ([int]::TryParse($choice, [ref]$num) -and $num -ge 1 -and $num -le $connected.Count) {
            return @($connected[$num - 1])
        }
        Write-Host 'Pilihan tidak valid. Masukkan nomor vCenter, A, atau 0.' -ForegroundColor Yellow
    }
}

function Format-IpList {
    param([string[]]$RawValues)
    $seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $result = [System.Collections.Generic.List[string]]::new()

    foreach ($raw in $RawValues) {
        if ([string]::IsNullOrWhiteSpace($raw)) { continue }
        $tokens = $raw -split '[,;\r\n]+'
        foreach ($token in $tokens) {
            $clean = $token.Trim()
            if ([string]::IsNullOrWhiteSpace($clean)) { continue }
            if ($clean -in @('-', '--', 'N/A', 'NA', 'null')) { continue }
            if ($seen.Add($clean)) {
                $result.Add($clean)
            }
        }
    }

    return ($result -join ', ')
}

function Format-FieldLine {
    param(
        [string]$Label,
        [AllowEmptyString()][string]$Value
    )
    if ([string]::IsNullOrWhiteSpace($Value)) {
        return "${Label}:"
    }
    return "${Label}: $Value"
}

function New-NoteBlock {
    param(
        [string]$Ticket,
        [string]$Hostname,
        [AllowEmptyString()][string]$Application,
        [AllowEmptyString()][string]$IpAddress,
        [AllowEmptyString()][string]$Pic
    )

    $lines = @(
        $Ticket
        (Format-FieldLine -Label 'Hostname'    -Value $Hostname)
        (Format-FieldLine -Label 'Application' -Value $Application)
        (Format-FieldLine -Label 'IP Address'  -Value $IpAddress)
        (Format-FieldLine -Label 'Request/PIC' -Value $Pic)
        'Notes:'
    )
    return ($lines -join "`n")
}

function Resolve-VmNotesUpdate {
    param(
        [AllowNull()][string]$CurrentNotesRaw,
        [string]$Ticket,
        [string]$Hostname,
        [AllowEmptyString()][string]$Application,
        [AllowEmptyString()][string]$IpAddress,
        [AllowEmptyString()][string]$Pic
    )

    $existingLf = ConvertTo-Lf -Text $CurrentNotesRaw
    $newBlock = New-NoteBlock -Ticket $Ticket -Hostname $Hostname -Application $Application -IpAddress $IpAddress -Pic $Pic

    # Kondisi 1: Kosong total
    if ([string]::IsNullOrWhiteSpace($existingLf)) {
        return [PSCustomObject]@{
            Action   = 'Ready (New)'
            Reason   = 'Notes kosong, diisi blok pola baru'
            NewNotes = $newBlock
        }
    }

    $lines = @($existingLf -split "`n")
    $nonEmptyLines = @($lines | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    $emptyLabelCount = 0
    $filledLabelCount = 0
    $otherLines = [System.Collections.Generic.List[string]]::new()

    foreach ($l in $nonEmptyLines) {
        if ($l -match '^(?i)\s*(Hostname|Application|IP\s*Address|Request(?:or)?\s*/\s*PIC|Notes)\s*:\s*(.*)$') {
            if ([string]::IsNullOrWhiteSpace($Matches[2])) {
                $emptyLabelCount++
            }
            else {
                $filledLabelCount++
            }
        }
        else {
            $otherLines.Add($l.Trim())
        }
    }

    $isEmptyTemplate = ($emptyLabelCount -ge 2) -and ($filledLabelCount -eq 0) -and (
        $otherLines.Count -eq 0 -or
        ($otherLines.Count -eq 1 -and ($otherLines[0] -ieq $Ticket -or $otherLines[0] -match '(?i)(X{2,}|0{4,}|_{2,}|TBD|TEMPLATE|TIKET|TICKET)'))
    )

    if ($isEmptyTemplate) {
        $oldHeader = if ($otherLines.Count -eq 1) { $otherLines[0] } else { '(tanpa tiket)' }
        return [PSCustomObject]@{
            Action   = 'Ready (Replace Empty Template)'
            Reason   = "Template kosong terdeteksi ('$oldHeader'), langsung diisi data Excel"
            NewNotes = $newBlock
        }
    }
    $ticketIndices = [System.Collections.Generic.List[int]]::new()
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($lines[$i].Trim() -ieq $Ticket) {
            $ticketIndices.Add($i)
        }
    }

    # Kondisi 3 & 5: Tiket yang sama sudah ada di dalam Notes
    if ($ticketIndices.Count -gt 0) {
        $ticketIdx = $ticketIndices[$ticketIndices.Count - 1]
        $blockEndIdx = $ticketIdx

        for ($i = $ticketIdx + 1; $i -lt $lines.Count; $i++) {
            $trimmedLine = $lines[$i].Trim()
            if ([string]::IsNullOrWhiteSpace($trimmedLine)) {
                break
            }
            if ($trimmedLine -match '^(?i)(CHG|RFC|INC|SR|CRQ|WO|REQ|TASK|PRB|RITM)-') {
                break
            }
            $blockEndIdx = $i
        }

        $fieldOrder = @('Hostname', 'Application', 'IP Address', 'Request/PIC', 'Notes')
        $fieldPatterns = @{
            'Hostname'    = '^\s*Hostname\s*:\s*(.*)$'
            'Application' = '^\s*Application\s*:\s*(.*)$'
            'IP Address'  = '^\s*IP\s*Address\s*:\s*(.*)$'
            'Request/PIC' = '^\s*Request(?:or)?\s*/\s*PIC\s*:\s*(.*)$'
            'Notes'       = '^\s*Notes\s*:\s*(.*)$'
        }
        $excelValues = @{
            'Hostname'    = $Hostname
            'Application' = $Application
            'IP Address'  = $IpAddress
            'Request/PIC' = $Pic
            'Notes'       = ''
        }

        $seenFields = @{}
        $updatedBody = [System.Collections.Generic.List[string]]::new()
        $changed = $false
        $filledFields = [System.Collections.Generic.List[string]]::new()
        $existingBodyCount = $blockEndIdx - $ticketIdx

        if ($existingBodyCount -gt 0) {
            for ($i = $ticketIdx + 1; $i -le $blockEndIdx; $i++) {
                $line = $lines[$i]
                $matchedKey = $null

                foreach ($key in $fieldOrder) {
                    if ($line -match $fieldPatterns[$key]) {
                        $matchedKey = $key
                        $currentVal = $Matches[1].Trim()
                        $seenFields[$key] = $true

                        if ([string]::IsNullOrWhiteSpace($currentVal) -and -not [string]::IsNullOrWhiteSpace($excelValues[$key])) {
                            $updatedBody.Add((Format-FieldLine -Label $key -Value $excelValues[$key]))
                            $changed = $true
                            $filledFields.Add($key)
                        }
                        else {
                            $updatedBody.Add($line)
                        }
                        break
                    }
                }

                if ($null -eq $matchedKey) {
                    $updatedBody.Add($line)
                }
            }
        }

        # Lengkapi field standar yang belum tertulis sama sekali di bawah tiket
        $missingDataFields = @($fieldOrder | Where-Object { $_ -ne 'Notes' -and -not $seenFields.ContainsKey($_) })
        $missingNotesField = -not $seenFields.ContainsKey('Notes')

        if ($existingBodyCount -eq 0) {
            # Hanya ada baris tiket saja, bawahnya belum ada field
            foreach ($key in $fieldOrder) {
                $updatedBody.Add((Format-FieldLine -Label $key -Value $excelValues[$key]))
                if (-not [string]::IsNullOrWhiteSpace($excelValues[$key])) {
                    $filledFields.Add($key)
                }
            }
            $changed = $true
        }
        elseif ($missingDataFields.Count -gt 0) {
            $notesLinePos = -1
            for ($j = 0; $j -lt $updatedBody.Count; $j++) {
                if ($updatedBody[$j] -match $fieldPatterns['Notes']) {
                    $notesLinePos = $j
                    break
                }
            }

            $linesToInsert = [System.Collections.Generic.List[string]]::new()
            foreach ($key in $missingDataFields) {
                $linesToInsert.Add((Format-FieldLine -Label $key -Value $excelValues[$key]))
                $filledFields.Add($key)
            }

            if ($notesLinePos -ge 0) {
                $updatedBody.InsertRange($notesLinePos, $linesToInsert)
            }
            else {
                $updatedBody.AddRange($linesToInsert)
                if ($missingNotesField) {
                    $updatedBody.Add('Notes:')
                }
            }
            $changed = $true
        }

        if (-not $changed) {
            return [PSCustomObject]@{
                Action   = 'Skipped (Duplicate Ticket)'
                Reason   = "Tiket '$Ticket' sudah ada dan semua field terkait sudah terisi"
                NewNotes = $existingLf
            }
        }

        $finalLines = [System.Collections.Generic.List[string]]::new()
        if ($ticketIdx -gt 0) {
            for ($i = 0; $i -lt $ticketIdx; $i++) { $finalLines.Add($lines[$i]) }
        }
        $finalLines.Add($lines[$ticketIdx])
        $finalLines.AddRange($updatedBody)
        if ($blockEndIdx -lt ($lines.Count - 1)) {
            for ($i = $blockEndIdx + 1; $i -lt $lines.Count; $i++) { $finalLines.Add($lines[$i]) }
        }

        $filledDesc = if ($filledFields.Count -gt 0) { $filledFields -join ', ' } else { 'struktur field' }
        return [PSCustomObject]@{
            Action   = 'Ready (Fill Missing Fields)'
            Reason   = "Tiket '$Ticket' sudah ada, melengkapi field kosong: $filledDesc"
            NewNotes = ($finalLines -join "`n")
        }
    }

    # Kondisi 2 & 4: Tiket belum ada -> Append blok baru di bawah
    $patternHitCount = 0
    foreach ($regex in @('(?im)^\s*Hostname\s*:', '(?im)^\s*Application\s*:', '(?im)^\s*IP\s*Address\s*:', '(?im)^\s*Request(?:or)?\s*/\s*PIC\s*:')) {
        if ($existingLf -match $regex) { $patternHitCount++ }
    }

    $trimmedExisting = $existingLf.TrimEnd("`n", ' ', "`t")
    $appendedNotes = "$trimmedExisting`n`n$newBlock"

    if ($patternHitCount -ge 2) {
        return [PSCustomObject]@{
            Action   = 'Ready (Append - Pattern)'
            Reason   = 'Sudah ada pola tiket lain, append blok baru di bawah'
            NewNotes = $appendedNotes
        }
    }
    else {
        return [PSCustomObject]@{
            Action   = 'Ready (Append - Unstructured)'
            Reason   = 'Catatan bebas lama dipertahankan di atas, append blok pola baru di bawah'
            NewNotes = $appendedNotes
        }
    }
}

function Get-VCenterVmInventory {
    param([Parameter(Mandatory)]$TargetServers)

    $vmIndex = [System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $totalVms = 0
    $totalTemplatesSkipped = 0

    foreach ($vc in $TargetServers) {
        Write-Host "  Mengambil inventori VM dari vCenter: $($vc.Name) ..." -ForegroundColor Gray

        # Ambil peta Folder & Datacenter untuk menampilkan path folder saat duplikat/peringatan
        $containerMap = @{}
        $datacenters = @(Get-View -Server $vc -ViewType Datacenter -Property Name -ErrorAction SilentlyContinue)
        foreach ($dc in $datacenters) {
            $containerMap[$dc.MoRef.ToString()] = [PSCustomObject]@{
                Name   = $dc.Name
                Type   = 'Datacenter'
                Parent = $null
            }
        }

        $folders = @(Get-View -Server $vc -ViewType Folder -Property Name, Parent -ErrorAction SilentlyContinue)
        foreach ($f in $folders) {
            $containerMap[$f.MoRef.ToString()] = [PSCustomObject]@{
                Name   = $f.Name
                Type   = 'Folder'
                Parent = if ($f.Parent) { $f.Parent.ToString() } else { $null }
            }
        }

        $vmViews = @(Get-View -Server $vc -ViewType VirtualMachine -Property @(
            'Name',
            'Config.Template',
            'Config.ManagedBy',
            'Config.Annotation',
            'Runtime.PowerState',
            'Parent',
            'Guest.IpAddress',
            'Guest.Net'
        ))

        foreach ($vm in $vmViews) {
            # Abaikan Template sejak awal
            if ($vm.Config -and $vm.Config.Template) {
                $totalTemplatesSkipped++
                continue
            }

            $totalVms++

            # Resolve folder path
            $pathParts = [System.Collections.Generic.List[string]]::new()
            $currKey = if ($vm.Parent) { $vm.Parent.ToString() } else { $null }
            $guard = 0
            while ($currKey -and $containerMap.ContainsKey($currKey) -and $guard -lt 25) {
                $node = $containerMap[$currKey]
                if (-not ($node.Type -eq 'Folder' -and $node.Name -eq 'vm')) {
                    $pathParts.Insert(0, $node.Name)
                }
                $currKey = $node.Parent
                $guard++
            }
            $folderPath = if ($pathParts.Count -gt 0) { $pathParts -join '/' } else { '-' }

            # Ambil IP dari VMware Tools (untuk diagnostik duplikat)
            $toolsIps = [System.Collections.Generic.List[string]]::new()
            if ($vm.Guest -and $vm.Guest.Net) {
                foreach ($nic in $vm.Guest.Net) {
                    foreach ($ip in @($nic.IpAddress)) {
                        if ($ip -match '^\d{1,3}(\.\d{1,3}){3}$' -and $ip -notmatch '^(127\.|169\.254\.)') {
                            if (-not $toolsIps.Contains($ip)) { $toolsIps.Add($ip) }
                        }
                    }
                }
            }
            if ($toolsIps.Count -eq 0 -and $vm.Guest -and $vm.Guest.IpAddress) {
                $toolsIps.Add($vm.Guest.IpAddress)
            }

            $managedByType = if ($vm.Config -and $vm.Config.ManagedBy) { [string]$vm.Config.ManagedBy.Type } else { '' }
            $managedByExt  = if ($vm.Config -and $vm.Config.ManagedBy) { [string]$vm.Config.ManagedBy.ExtensionKey } else { '' }
            $isPlaceholder = ($managedByType -ieq 'placeholderVm')
            $srmFolderWarn = (-not $isPlaceholder) -and ($folderPath -match '(?i)(placeholder|srm)')

            $item = [PSCustomObject]@{
                VCenter          = $vc.Name
                VIServer         = $vc
                MoRefId          = $vm.MoRef.Value
                VMName           = $vm.Name
                FolderPath       = $folderPath
                PowerState       = if ($vm.Runtime) { [string]$vm.Runtime.PowerState } else { 'Unknown' }
                ToolsIP          = if ($toolsIps.Count -gt 0) { $toolsIps -join ', ' } else { '-' }
                IsPlaceholder    = $isPlaceholder
                ManagedByType    = $managedByType
                ManagedByExt     = $managedByExt
                SrmFolderWarning = $srmFolderWarn
                CurrentNotesRaw  = if ($vm.Config -and $null -ne $vm.Config.Annotation) { [string]$vm.Config.Annotation } else { '' }
            }

            $lookupKey = $vm.Name.Trim().ToLowerInvariant()
            if (-not $vmIndex.ContainsKey($lookupKey)) {
                $vmIndex[$lookupKey] = [System.Collections.Generic.List[object]]::new()
            }
            $vmIndex[$lookupKey].Add($item)
        }
    }

    Write-Host "  Total VM terindeks: $totalVms (Template diabaikan: $totalTemplatesSkipped)" -ForegroundColor Gray
    return $vmIndex
}

function Read-ExcelSourceData {
    while ($true) {
        $rawPath = (Read-Host "`nMasukkan path file Excel (.xlsx) [0 untuk batal]").Trim()
        if ($rawPath -eq '0') { return $null }

        $excelPath = $rawPath.Trim('"', "'").Trim()
        if (-not (Test-Path -LiteralPath $excelPath -PathType Leaf)) {
            Write-Host "[ERROR] File tidak ditemukan: $excelPath" -ForegroundColor Red
            continue
        }

        if ([System.IO.Path]::GetExtension($excelPath) -ine '.xlsx') {
            Write-Host '[WARN] File bukan ber-ekstensi .xlsx. Pastikan format file valid.' -ForegroundColor Yellow
        }

        try {
            $sheets = @(Get-ExcelSheetInfo -Path $excelPath)
        }
        catch {
            Write-Host "[ERROR] Gagal membaca struktur Excel: $($_.Exception.Message)" -ForegroundColor Red
            continue
        }

        if ($sheets.Count -eq 0) {
            Write-Host '[ERROR] Tidak ada worksheet di dalam file Excel.' -ForegroundColor Red
            continue
        }

        $selectedSheet = $sheets[0].Name
        if ($sheets.Count -gt 1) {
            Write-Host "`nWorksheet yang ditemukan:" -ForegroundColor Cyan
            for ($i = 0; $i -lt $sheets.Count; $i++) {
                Write-Host "  [$($i + 1)] $($sheets[$i].Name)"
            }
            while ($true) {
                $sChoice = (Read-Host 'Pilih nomor worksheet').Trim()
                $sNum = 0
                if ([int]::TryParse($sChoice, [ref]$sNum) -and $sNum -ge 1 -and $sNum -le $sheets.Count) {
                    $selectedSheet = $sheets[$sNum - 1].Name
                    break
                }
                Write-Host 'Pilihan sheet tidak valid.' -ForegroundColor Yellow
            }
        }
        else {
            Write-Host "Menggunakan worksheet: $selectedSheet" -ForegroundColor Gray
        }

        try {
            $rows = @(Import-Excel -Path $excelPath -WorksheetName $selectedSheet)
        }
        catch {
            Write-Host "[ERROR] Gagal mengimpor data Excel: $($_.Exception.Message)" -ForegroundColor Red
            continue
        }

        if ($rows.Count -eq 0) {
            Write-Host '[ERROR] Worksheet kosong (tidak ada baris data).' -ForegroundColor Red
            continue
        }

        # Pemetaan nama header (gabung dari semua baris, toleran spasi/underscore/NBSP)
        $headerSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
        foreach ($r in $rows) {
            foreach ($prop in $r.PSObject.Properties.Name) {
                [void]$headerSet.Add($prop)
            }
        }
        $headers = @($headerSet)
        $headerLookup = @{}
        foreach ($h in $headers) {
            $norm = ($h -replace '[\u00A0\s_]+', ' ').Trim().ToLowerInvariant()
            if (-not $headerLookup.ContainsKey($norm)) {
                $headerLookup[$norm] = $h
            }
        }

        $findHeader = {
            param([string[]]$Aliases)
            foreach ($a in $Aliases) {
                if ($headerLookup.ContainsKey($a)) { return $headerLookup[$a] }
            }
            return $null
        }

        $colMap = @{
            VMName      = & $findHeader @('vm name', 'vmname', 'vm name (hostname)', 'hostname')
            Tiket       = & $findHeader @('tiket', 'ticket')
            IPA         = & $findHeader @('ip a', 'ipa')
            IPB         = & $findHeader @('ip b', 'ipb')
            IPC         = & $findHeader @('ip c', 'ipc')
            Application = & $findHeader @('application', 'app')
            PIC         = & $findHeader @('pic', 'request/pic')
        }

        $missingRequired = @()
        foreach ($req in @('VMName', 'Tiket', 'IPA', 'Application', 'PIC')) {
            if (-not $colMap[$req]) { $missingRequired += $req }
        }

        if ($missingRequired.Count -gt 0) {
            Write-Host "[ERROR] Header kolom wajib tidak ditemukan: $($missingRequired -join ', ')" -ForegroundColor Red
            Write-Host "Header yang terdeteksi di sheet '$selectedSheet': $($headers -join ', ')" -ForegroundColor Yellow
            Write-Host 'Header yang diharapkan: VM Name, Tiket, IP A, IP B, IP C, Application, PIC' -ForegroundColor Yellow
            continue
        }

        if (-not $colMap['IPB'] -or -not $colMap['IPC']) {
            Write-Host '[INFO] Kolom IP B dan/atau IP C tidak ditemukan di sheet, akan dianggap kosong.' -ForegroundColor Yellow
        }

        # Parsing baris data
        $parsedRows = [System.Collections.Generic.List[object]]::new()
        $excelRowNum = 1
        foreach ($r in $rows) {
            $excelRowNum++ # Baris 1 adalah header
            $vmName = Get-SafeString $r.($colMap['VMName'])
            $tiket  = Get-SafeString $r.($colMap['Tiket'])
            $ipA    = Get-SafeString $r.($colMap['IPA'])
            $ipB    = if ($colMap['IPB']) { Get-SafeString $r.($colMap['IPB']) } else { '' }
            $ipC    = if ($colMap['IPC']) { Get-SafeString $r.($colMap['IPC']) } else { '' }
            $app    = Get-SafeString $r.($colMap['Application'])
            $pic    = Get-SafeString $r.($colMap['PIC'])

            # Abaikan baris Excel yang kosong total
            if ([string]::IsNullOrWhiteSpace($vmName) -and
                [string]::IsNullOrWhiteSpace($tiket) -and
                [string]::IsNullOrWhiteSpace($ipA) -and
                [string]::IsNullOrWhiteSpace($ipB) -and
                [string]::IsNullOrWhiteSpace($ipC) -and
                [string]::IsNullOrWhiteSpace($app) -and
                [string]::IsNullOrWhiteSpace($pic)) {
                continue
            }

            $parsedRows.Add([PSCustomObject]@{
                ExcelRow    = $excelRowNum
                VMName      = $vmName
                Tiket       = $tiket
                IpAddress   = Format-IpList -RawValues @($ipA, $ipB, $ipC)
                Application = $app
                PIC         = $pic
            })
        }

        return [PSCustomObject]@{
            FilePath  = $excelPath
            SheetName = $selectedSheet
            Rows      = $parsedRows
        }
    }
}

function Show-PreviewItems {
    param(
        [Parameter(Mandatory)][object[]]$Items,
        [int]$Limit = 5,
        [string]$BeforeLabel = 'SEBELUM',
        [string]$AfterLabel = 'SESUDAH'
    )

    $countToShow = if ($Limit -le 0 -or $Items.Count -lt $Limit) { $Items.Count } else { $Limit }
    Write-SectionHeader "Preview Perubahan ($countToShow dari $($Items.Count) VM)"

    for ($i = 0; $i -lt $countToShow; $i++) {
        $item = $Items[$i]
        Write-Host "`n[$($i + 1)/$($Items.Count)] VM: $($item.VMName) | vCenter: $($item.vCenter) | MoRefId: $($item.MoRefId)" -ForegroundColor Cyan
        Write-Host "    Status : $($item.Status) - $($item.Reason)" -ForegroundColor Green
        if ($item.PSObject.Properties['Warning'] -and -not [string]::IsNullOrWhiteSpace($item.Warning)) {
            Write-Host "    WARN   : $($item.Warning)" -ForegroundColor Yellow
        }

        Write-Host "    --- $BeforeLabel ---" -ForegroundColor DarkGray
        if ([string]::IsNullOrEmpty($item.OriginalNotes)) {
            Write-Host '    (kosong)' -ForegroundColor DarkGray
        }
        else {
            foreach ($line in ((ConvertTo-Lf $item.OriginalNotes) -split "`n")) {
                Write-Host "    $line" -ForegroundColor Gray
            }
        }

        Write-Host "    --- $AfterLabel ---" -ForegroundColor DarkYellow
        if ([string]::IsNullOrEmpty($item.NewNotes)) {
            Write-Host '    (kosong)' -ForegroundColor DarkYellow
        }
        else {
            foreach ($line in ((ConvertTo-Lf $item.NewNotes) -split "`n")) {
                Write-Host "    $line" -ForegroundColor White
            }
        }
    }
}

function Show-SkippedAndFailedTable {
    param([object[]]$AllRecords)

    $skippedOrFailed = @($AllRecords | Where-Object { $_.Status -like 'Skipped*' -or $_.Status -eq 'Failed' })
    Write-SectionHeader "Daftar VM Ter-Skip / Gagal ($($skippedOrFailed.Count) item)"

    if ($skippedOrFailed.Count -eq 0) {
        Write-Host '  Tidak ada VM yang ter-skip atau gagal.' -ForegroundColor Green
        return
    }

    $skippedOrFailed |
        Select-Object ExcelRow, VMName, vCenter, MoRefId, Status, Reason |
        Format-Table -AutoSize -Wrap
}

# ==============================================================================
# MODE 1: UPDATE NOTES DARI EXCEL
# ==============================================================================

function Invoke-UpdateNotesMode {
    Write-SectionHeader 'MODE 1: Update VM Notes dari Excel'

    $targetServers = @(Select-TargetVCenters)
    if ($targetServers.Count -eq 0) { return }

    $excelData = Read-ExcelSourceData
    if ($null -eq $excelData) { return }

    if ($excelData.Rows.Count -eq 0) {
        Write-Host '[WARN] Tidak ada baris data aktif yang dapat diproses.' -ForegroundColor Yellow
        return
    }

    Write-Host "`nMemulai Pre-Check & Dry-Run untuk $($excelData.Rows.Count) baris Excel..." -ForegroundColor Cyan
    $vmInventory = Get-VCenterVmInventory -TargetServers $targetServers

    # Deteksi duplikat VM Name di dalam Excel (anomali -> semua baris ganda di-skip)
    $excelNameCounts = @{}
    foreach ($row in $excelData.Rows) {
        if (-not [string]::IsNullOrWhiteSpace($row.VMName)) {
            $k = $row.VMName.ToLowerInvariant()
            if ($excelNameCounts.ContainsKey($k)) { $excelNameCounts[$k]++ } else { $excelNameCounts[$k] = 1 }
        }
    }

    $readyList = [System.Collections.Generic.List[object]]::new()
    $skippedList = [System.Collections.Generic.List[object]]::new()

    $addRecord = {
        param(
            [System.Collections.Generic.List[object]]$TargetList,
            [int]$ExcelRow,
            [string]$VMName,
            [string]$Tiket,
            [string]$vCenter,
            [string]$MoRefId,
            [string]$FolderPath,
            [string]$PowerState,
            [string]$ToolsIP,
            [string]$ExcelIP,
            [string]$Status,
            [string]$Reason,
            [string]$Warning,
            [AllowEmptyString()][string]$OriginalNotes,
            [AllowEmptyString()][string]$NewNotes,
            $VIServer
        )
        $TargetList.Add([PSCustomObject]@{
            ExcelRow      = $ExcelRow
            VMName        = $VMName
            Tiket         = $Tiket
            vCenter       = $vCenter
            MoRefId       = $MoRefId
            FolderPath    = $FolderPath
            PowerState    = $PowerState
            ToolsIP       = $ToolsIP
            ExcelIP       = $ExcelIP
            Status        = $Status
            Reason        = $Reason
            Warning       = $Warning
            OriginalNotes = $OriginalNotes
            NewNotes      = $NewNotes
            VIServer      = $VIServer
        })
    }

    foreach ($row in $excelData.Rows) {
        # Validasi baris Excel kosong/anomali
        if ([string]::IsNullOrWhiteSpace($row.VMName)) {
            & $addRecord $skippedList $row.ExcelRow '(kosong)' $row.Tiket '-' '-' '-' '-' '-' $row.IpAddress `
                'Skipped (Empty VM Name)' 'Kolom VM Name kosong pada Excel' '' '' '' $null
            continue
        }

        $nameKey = $row.VMName.ToLowerInvariant()
        if ($excelNameCounts[$nameKey] -gt 1) {
            & $addRecord $skippedList $row.ExcelRow $row.VMName $row.Tiket '-' '-' '-' '-' '-' $row.IpAddress `
                'Skipped (Duplicate in Excel)' "Anomali: VM Name muncul $($excelNameCounts[$nameKey]) kali di Excel (semua baris di-skip)" '' '' '' $null
            continue
        }

        if ([string]::IsNullOrWhiteSpace($row.Tiket)) {
            & $addRecord $skippedList $row.ExcelRow $row.VMName '(kosong)' '-' '-' '-' '-' '-' $row.IpAddress `
                'Skipped (Empty Ticket)' 'Kolom Tiket kosong pada Excel' '' '' '' $null
            continue
        }

        # Cari di inventori vCenter
        if (-not $vmInventory.ContainsKey($nameKey)) {
            & $addRecord $skippedList $row.ExcelRow $row.VMName $row.Tiket '-' '-' '-' '-' '-' $row.IpAddress `
                'Skipped (Not Found)' 'VM tidak ditemukan pada target vCenter yang dipilih' '' '' '' $null
            continue
        }

        $matches = @($vmInventory[$nameKey])
        $placeholders = @($matches | Where-Object { $_.IsPlaceholder })
        $regularVms   = @($matches | Where-Object { -not $_.IsPlaceholder })

        # Skenario 2 & 5: Hanya Placeholder yang ditemukan (tidak ada VM reguler)
        if ($regularVms.Count -eq 0) {
            if ($placeholders.Count -eq 1) {
                $ph = $placeholders[0]
                & $addRecord $skippedList $row.ExcelRow $ph.VMName $row.Tiket $ph.VCenter $ph.MoRefId $ph.FolderPath $ph.PowerState $ph.ToolsIP $row.IpAddress `
                    'Skipped (SRM Placeholder Only)' 'Hanya ditemukan SRM Placeholder VM pada target vCenter (VM aktif tidak ada di cakupan ini)' '' $ph.CurrentNotesRaw '' $null
            }
            else {
                foreach ($ph in $placeholders) {
                    & $addRecord $skippedList $row.ExcelRow $ph.VMName $row.Tiket $ph.VCenter $ph.MoRefId $ph.FolderPath $ph.PowerState $ph.ToolsIP $row.IpAddress `
                        'Skipped (Manual Review)' "Anomali SRM: ditemukan $($placeholders.Count) objek placeholderVm tanpa VM reguler" '' $ph.CurrentNotesRaw '' $null
                }
            }
            continue
        }

        # Catat semua SRM Placeholder yang berpasangan sebagai Skipped (transparan di log & terminal)
        foreach ($ph in $placeholders) {
            & $addRecord $skippedList $row.ExcelRow $ph.VMName $row.Tiket $ph.VCenter $ph.MoRefId $ph.FolderPath $ph.PowerState $ph.ToolsIP $row.IpAddress `
                'Skipped (SRM Placeholder)' 'SRM Placeholder VM otomatis dilewati' '' $ph.CurrentNotesRaw '' $null
        }

        # Skenario 3: Duplikat non-SRM (2+ VM reguler bernama sama -> fail-closed, skip semua)
        if ($regularVms.Count -gt 1) {
            foreach ($dup in $regularVms) {
                & $addRecord $skippedList $row.ExcelRow $dup.VMName $row.Tiket $dup.VCenter $dup.MoRefId $dup.FolderPath $dup.PowerState $dup.ToolsIP $row.IpAddress `
                    'Skipped (Ambiguous Duplicate)' "Ditemukan $($regularVms.Count) VM non-SRM bernama sama (Folder: $($dup.FolderPath), Power: $($dup.PowerState), ToolsIP: $($dup.ToolsIP))" '' $dup.CurrentNotesRaw '' $null
            }
            continue
        }

        # Tepat 1 VM reguler -> Evaluasi 5 kondisi Notes
        $targetVm = $regularVms[0]
        $softWarn = if ($targetVm.SrmFolderWarning) { "Folder mengandung kata SRM/Placeholder ($($targetVm.FolderPath)), bukan placeholderVm resmi" } else { '' }

        $eval = Resolve-VmNotesUpdate `
            -CurrentNotesRaw $targetVm.CurrentNotesRaw `
            -Ticket $row.Tiket `
            -Hostname $row.VMName `
            -Application $row.Application `
            -IpAddress $row.IpAddress `
            -Pic $row.PIC

        if ($eval.Action -like 'Skipped*') {
            & $addRecord $skippedList $row.ExcelRow $targetVm.VMName $row.Tiket $targetVm.VCenter $targetVm.MoRefId $targetVm.FolderPath $targetVm.PowerState $targetVm.ToolsIP $row.IpAddress `
                $eval.Action $eval.Reason $softWarn $targetVm.CurrentNotesRaw $eval.NewNotes $null
        }
        else {
            & $addRecord $readyList $row.ExcelRow $targetVm.VMName $row.Tiket $targetVm.VCenter $targetVm.MoRefId $targetVm.FolderPath $targetVm.PowerState $targetVm.ToolsIP $row.IpAddress `
                $eval.Action $eval.Reason $softWarn $targetVm.CurrentNotesRaw $eval.NewNotes $targetVm.VIServer
        }
    }

    # Ringkasan Dry-Run & Ekspor CSV Dry-Run
    $allDryRun = @($readyList) + @($skippedList)
    Ensure-OutputDirectory -Path $OutputDirectory
    $runStamp = Get-TimestampFile
    $dryRunCsvPath = Join-Path -Path $OutputDirectory -ChildPath "dryrun-notes_${runStamp}.csv"

    $allDryRun |
        Select-Object ExcelRow, VMName, Tiket, vCenter, MoRefId, FolderPath, PowerState, ToolsIP, ExcelIP, Status, Reason, Warning, OriginalNotes, NewNotes |
        Export-Csv -Path $dryRunCsvPath -NoTypeInformation -Encoding utf8BOM

    Write-SectionHeader 'Ringkasan Pre-Check & Dry-Run'
    $allDryRun | Group-Object Status | Sort-Object Name | ForEach-Object {
        $color = if ($_.Name -like 'Ready*') { 'Green' } else { 'Yellow' }
        Write-Host ("  {0,-35} : {1}" -f $_.Name, $_.Count) -ForegroundColor $color
    }
    Write-Host "`n  Total Siap Update : $($readyList.Count)" -ForegroundColor Cyan
    Write-Host "  Total Ter-Skip    : $($skippedList.Count)" -ForegroundColor Yellow
    Write-Host "  Laporan Dry-Run   : $dryRunCsvPath" -ForegroundColor Gray

    if ($readyList.Count -eq 0) {
        Write-Host "`nTidak ada VM yang perlu di-update." -ForegroundColor Yellow
        Show-SkippedAndFailedTable -AllRecords $allDryRun
        return
    }

    # Tampilkan contoh preview (maks 5)
    Show-PreviewItems -Items @($readyList) -Limit 5

    # Konfirmasi eksplisit
    while ($true) {
        Write-Host ''
        $confirm = (Read-Host "Ketik 'YES' untuk eksekusi update ($($readyList.Count) VM), 'P' untuk lihat semua preview, atau 'N' untuk batal").Trim()
        if ($confirm -ieq 'P') {
            Show-PreviewItems -Items @($readyList) -Limit 0
            continue
        }
        if ($confirm -ceq 'YES') {
            break
        }
        Write-Host 'Eksekusi dibatalkan oleh pengguna. Tidak ada perubahan pada vCenter.' -ForegroundColor Yellow
        Show-SkippedAndFailedTable -AllRecords $allDryRun
        return
    }

    # Backup CSV otomatis sebelum mulai menulis ke vCenter
    $backupStamp = Get-TimestampFile
    $backupTimeDisplay = Get-TimestampDisplay
    $backupCsvPath = Join-Path -Path $OutputDirectory -ChildPath "backup-notes_${backupStamp}.csv"

    try {
        $readyList | ForEach-Object {
            [PSCustomObject]@{
                vCenter       = $_.vCenter
                MoRefId       = $_.MoRefId
                VMName        = $_.VMName
                OriginalNotes = $_.OriginalNotes
                Timestamp     = $backupTimeDisplay
            }
        } | Export-Csv -Path $backupCsvPath -NoTypeInformation -Encoding utf8BOM

        Write-Host "`n[BACKUP] Notes lama ($($readyList.Count) VM) tersimpan di: $backupCsvPath" -ForegroundColor Green
    }
    catch {
        Write-Host "[ERROR] Gagal membuat file backup CSV: $($_.Exception.Message)" -ForegroundColor Red
        Write-Host 'Eksekusi dibatalkan demi keamanan.' -ForegroundColor Yellow
        return
    }

    # Eksekusi sekuensial dengan Pre-Write Check & error handling per VM
    Write-SectionHeader 'Eksekusi Update Notes ke vCenter'
    $executionResults = [System.Collections.Generic.List[object]]::new()
    $idx = 0

    foreach ($item in $readyList) {
        $idx++
        Write-Host "[$idx/$($readyList.Count)] Memproses $($item.VMName) ($($item.vCenter) / $($item.MoRefId)) ..." -NoNewline

        $execStatus = ''
        $execReason = ''

        try {
            # Pre-Write Check (re-verify objek lewat MoRefId)
            $freshView = Get-View -Server $item.VIServer -Id "VirtualMachine-$($item.MoRefId)" -Property @(
                'Name',
                'Config.Template',
                'Config.ManagedBy',
                'Config.Annotation'
            ) -ErrorAction Stop

            if ($freshView.Config -and $freshView.Config.Template) {
                $execStatus = 'Skipped (Pre-Write Guardrail)'
                $execReason = 'Objek berubah menjadi Template saat Pre-Write Check'
            }
            elseif ($freshView.Config -and $freshView.Config.ManagedBy -and $freshView.Config.ManagedBy.Type -ieq 'placeholderVm') {
                $execStatus = 'Skipped (SRM Placeholder)'
                $execReason = 'Objek terdeteksi sebagai placeholderVm saat Pre-Write Check'
            }
            elseif ($freshView.Name.Trim() -ine $item.VMName.Trim()) {
                $execStatus = 'Skipped (Pre-Write Guardrail)'
                $execReason = "Nama VM berubah sejak Dry-Run ('$($item.VMName)' -> '$($freshView.Name)')"
            }
            else {
                $freshNotesLf = ConvertTo-Lf -Text ([string]$freshView.Config.Annotation)
                $dryRunNotesLf = ConvertTo-Lf -Text $item.OriginalNotes

                if ($freshNotesLf -cne $dryRunNotesLf) {
                    $execStatus = 'Skipped (Changed Since Dry-Run)'
                    $execReason = 'Notes VM telah berubah oleh proses/admin lain sejak Dry-Run'
                }
                else {
                    $spec = [VMware.Vim.VirtualMachineConfigSpec]::new()
                    $spec.Annotation = $item.NewNotes
                    $freshView.ReconfigVM($spec)

                    $execStatus = 'Updated'
                    $execReason = $item.Reason
                }
            }
        }
        catch {
            $execStatus = 'Failed'
            $execReason = $_.Exception.Message
        }

        $color = switch -Wildcard ($execStatus) {
            'Updated'  { 'Green' }
            'Skipped*' { 'Yellow' }
            default    { 'Red' }
        }
        Write-Host " [$execStatus]" -ForegroundColor $color

        $executionResults.Add([PSCustomObject]@{
            Timestamp     = Get-TimestampDisplay
            ExcelRow      = $item.ExcelRow
            VMName        = $item.VMName
            Tiket         = $item.Tiket
            vCenter       = $item.vCenter
            MoRefId       = $item.MoRefId
            FolderPath    = $item.FolderPath
            PowerState    = $item.PowerState
            ToolsIP       = $item.ToolsIP
            ExcelIP       = $item.ExcelIP
            Status        = $execStatus
            Reason        = $execReason
            Warning       = $item.Warning
            OriginalNotes = $item.OriginalNotes
            NewNotes      = $item.NewNotes
        })
    }

    # Gabungkan hasil eksekusi + seluruh skipped dari pre-check ke CSV Audit Log
    $finalAudit = [System.Collections.Generic.List[object]]::new()
    $finalAudit.AddRange($executionResults)
    $auditTime = Get-TimestampDisplay
    foreach ($sk in $skippedList) {
        $finalAudit.Add([PSCustomObject]@{
            Timestamp     = $auditTime
            ExcelRow      = $sk.ExcelRow
            VMName        = $sk.VMName
            Tiket         = $sk.Tiket
            vCenter       = $sk.vCenter
            MoRefId       = $sk.MoRefId
            FolderPath    = $sk.FolderPath
            PowerState    = $sk.PowerState
            ToolsIP       = $sk.ToolsIP
            ExcelIP       = $sk.ExcelIP
            Status        = $sk.Status
            Reason        = $sk.Reason
            Warning       = $sk.Warning
            OriginalNotes = $sk.OriginalNotes
            NewNotes      = $sk.NewNotes
        })
    }

    $auditCsvPath = Join-Path -Path $OutputDirectory -ChildPath "audit-notes_${backupStamp}.csv"
    $finalAudit | Export-Csv -Path $auditCsvPath -NoTypeInformation -Encoding utf8BOM

    # Ringkasan akhir & daftar VM ter-skip/gagal di terminal
    $updatedCount = @($finalAudit | Where-Object { $_.Status -eq 'Updated' }).Count
    $failedCount  = @($finalAudit | Where-Object { $_.Status -eq 'Failed' }).Count
    $skippedCount = @($finalAudit | Where-Object { $_.Status -like 'Skipped*' }).Count

    Write-SectionHeader 'Ringkasan Akhir Eksekusi'
    Write-Host "  Updated   : $updatedCount" -ForegroundColor Green
    Write-Host "  Failed    : $failedCount" -ForegroundColor Red
    Write-Host "  Skipped   : $skippedCount" -ForegroundColor Yellow
    Write-Host "  Backup    : $backupCsvPath" -ForegroundColor Gray
    Write-Host "  Audit Log : $auditCsvPath" -ForegroundColor Gray

    Show-SkippedAndFailedTable -AllRecords @($finalAudit)
}

# ==============================================================================
# MODE 2: ROLLBACK DARI CSV BACKUP
# ==============================================================================

function Select-BackupCsvFile {
    $candidates = @()
    if (Test-Path -LiteralPath $OutputDirectory) {
        $candidates = @(Get-ChildItem -LiteralPath $OutputDirectory -Filter 'backup-notes_*.csv' -File |
            Sort-Object LastWriteTime -Descending |
            Select-Object -First 15)
    }

    if ($candidates.Count -gt 0) {
        Write-Host "`nFile Backup CSV terbaru di '$OutputDirectory':" -ForegroundColor Cyan
        for ($i = 0; $i -lt $candidates.Count; $i++) {
            Write-Host ("  [{0}] {1}  ({2})" -f ($i + 1), $candidates[$i].Name, $candidates[$i].LastWriteTime.ToString('dd-MM-yyyy HH:mm:ss'))
        }
        Write-Host '  [M] Masukkan path file CSV manual'
        Write-Host '  [0] Batal'

        while ($true) {
            $choice = (Read-Host "`nPilih file backup").Trim()
            if ($choice -eq '0') { return $null }
            if ($choice -ieq 'M') { break }

            $num = 0
            if ([int]::TryParse($choice, [ref]$num) -and $num -ge 1 -and $num -le $candidates.Count) {
                return $candidates[$num - 1].FullName
            }
            Write-Host 'Pilihan tidak valid.' -ForegroundColor Yellow
        }
    }

    while ($true) {
        $manualPath = (Read-Host 'Masukkan path lengkap file Backup CSV [0 untuk batal]').Trim()
        if ($manualPath -eq '0') { return $null }
        $cleanPath = $manualPath.Trim('"', "'").Trim()
        if (Test-Path -LiteralPath $cleanPath -PathType Leaf) {
            return $cleanPath
        }
        Write-Host "[ERROR] File tidak ditemukan: $cleanPath" -ForegroundColor Red
    }
}

function Invoke-RollbackMode {
    Write-SectionHeader 'MODE 2: Rollback VM Notes dari CSV Backup'

    $csvPath = Select-BackupCsvFile
    if (-not $csvPath) { return }

    try {
        $backupRows = @(Import-Csv -Path $csvPath)
    }
    catch {
        Write-Host "[ERROR] Gagal membaca CSV backup: $($_.Exception.Message)" -ForegroundColor Red
        return
    }

    if ($backupRows.Count -eq 0) {
        Write-Host '[WARN] File CSV backup kosong.' -ForegroundColor Yellow
        return
    }

    $requiredCols = @('vCenter', 'MoRefId', 'VMName', 'OriginalNotes')
    $csvHeaders = @($backupRows[0].PSObject.Properties.Name)
    $missingCols = @($requiredCols | Where-Object { $_ -notin $csvHeaders })
    if ($missingCols.Count -gt 0) {
        Write-Host "[ERROR] Struktur CSV backup tidak valid. Kolom hilang: $($missingCols -join ', ')" -ForegroundColor Red
        return
    }

    # Opsional filter VM tertentu
    Write-Host "`nTotal VM dalam file backup: $($backupRows.Count)" -ForegroundColor Cyan
    $filterInput = (Read-Host 'Tekan Enter untuk rollback SEMUA VM, atau ketik nama VM tertentu dipisah koma').Trim()
    $filterSet = $null
    if (-not [string]::IsNullOrWhiteSpace($filterInput)) {
        $filterSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($name in ($filterInput -split ',')) {
            $n = $name.Trim()
            if (-not [string]::IsNullOrWhiteSpace($n)) { [void]$filterSet.Add($n) }
        }
        $backupRows = @($backupRows | Where-Object { $filterSet.Contains($_.VMName.Trim()) })
        if ($backupRows.Count -eq 0) {
            Write-Host '[WARN] Tidak ada VM di file backup yang cocok dengan filter tersebut.' -ForegroundColor Yellow
            return
        }
        Write-Host "VM terfilter untuk rollback: $($backupRows.Count)" -ForegroundColor Gray
    }

    # Peta vCenter aktif
    $serverMap = @{}
    foreach ($vc in @($global:DefaultVIServers | Where-Object { $_.IsConnected })) {
        $serverMap[$vc.Name.ToLowerInvariant()] = $vc
    }

    $readyRollback = [System.Collections.Generic.List[object]]::new()
    $skippedRollback = [System.Collections.Generic.List[object]]::new()

    Write-Host "`nMenjalankan Pre-Check Rollback..." -ForegroundColor Cyan
    $rowNum = 1
    foreach ($row in $backupRows) {
        $rowNum++
        $vcName = Get-SafeString $row.vCenter
        $moRef  = Get-SafeString $row.MoRefId
        $vmName = Get-SafeString $row.VMName
        $targetNotes = ConvertTo-Lf -Text ([string]$row.OriginalNotes)

        if (-not $serverMap.ContainsKey($vcName.ToLowerInvariant())) {
            $skippedRollback.Add([PSCustomObject]@{
                ExcelRow      = $rowNum
                VMName        = $vmName
                vCenter       = $vcName
                MoRefId       = $moRef
                Status        = 'Skipped (vCenter Not Connected)'
                Reason        = "Sesi ke vCenter '$vcName' tidak aktif di DefaultVIServers"
                OriginalNotes = ''
                NewNotes      = $targetNotes
                VIServer      = $null
            })
            continue
        }

        $vcObj = $serverMap[$vcName.ToLowerInvariant()]

        try {
            $view = Get-View -Server $vcObj -Id "VirtualMachine-$moRef" -Property @(
                'Name',
                'Config.Template',
                'Config.ManagedBy',
                'Config.Annotation'
            ) -ErrorAction Stop
        }
        catch {
            $skippedRollback.Add([PSCustomObject]@{
                ExcelRow      = $rowNum
                VMName        = $vmName
                vCenter       = $vcName
                MoRefId       = $moRef
                Status        = 'Skipped (Not Found)'
                Reason        = "Objek MoRefId '$moRef' tidak ditemukan di vCenter '$vcName'"
                OriginalNotes = ''
                NewNotes      = $targetNotes
                VIServer      = $null
            })
            continue
        }

        $currentNotesLf = ConvertTo-Lf -Text ([string]$view.Config.Annotation)

        if ($view.Config -and $view.Config.Template) {
            $skippedRollback.Add([PSCustomObject]@{
                ExcelRow      = $rowNum
                VMName        = $vmName
                vCenter       = $vcName
                MoRefId       = $moRef
                Status        = 'Skipped (Template)'
                Reason        = 'Objek adalah Template, tidak dilakukan rollback'
                OriginalNotes = $currentNotesLf
                NewNotes      = $targetNotes
                VIServer      = $null
            })
            continue
        }

        if ($view.Config -and $view.Config.ManagedBy -and $view.Config.ManagedBy.Type -ieq 'placeholderVm') {
            $skippedRollback.Add([PSCustomObject]@{
                ExcelRow      = $rowNum
                VMName        = $vmName
                vCenter       = $vcName
                MoRefId       = $moRef
                Status        = 'Skipped (SRM Placeholder)'
                Reason        = 'Objek adalah SRM Placeholder VM, dilewati'
                OriginalNotes = $currentNotesLf
                NewNotes      = $targetNotes
                VIServer      = $null
            })
            continue
        }

        if ($view.Name.Trim() -ine $vmName) {
            $skippedRollback.Add([PSCustomObject]@{
                ExcelRow      = $rowNum
                VMName        = $vmName
                vCenter       = $vcName
                MoRefId       = $moRef
                Status        = 'Skipped (VMName Mismatch)'
                Reason        = "Nama VM pada MoRefId tidak cocok (Backup: '$vmName', vCenter: '$($view.Name)')"
                OriginalNotes = $currentNotesLf
                NewNotes      = $targetNotes
                VIServer      = $null
            })
            continue
        }

        if ($currentNotesLf -ceq $targetNotes) {
            $skippedRollback.Add([PSCustomObject]@{
                ExcelRow      = $rowNum
                VMName        = $vmName
                vCenter       = $vcName
                MoRefId       = $moRef
                Status        = 'Skipped (Already Matches Backup)'
                Reason        = 'Notes saat ini sudah identik dengan isi backup'
                OriginalNotes = $currentNotesLf
                NewNotes      = $targetNotes
                VIServer      = $null
            })
            continue
        }

        $readyRollback.Add([PSCustomObject]@{
            ExcelRow      = $rowNum
            VMName        = $view.Name
            vCenter       = $vcName
            MoRefId       = $moRef
            Status        = 'Ready (Rollback)'
            Reason        = 'Siap dikembalikan ke OriginalNotes dari backup'
            OriginalNotes = $currentNotesLf
            NewNotes      = $targetNotes
            VIServer      = $vcObj
        })
    }

    $allDryRun = @($readyRollback) + @($skippedRollback)
    Write-SectionHeader 'Ringkasan Dry-Run Rollback'
    $allDryRun | Group-Object Status | Sort-Object Name | ForEach-Object {
        $color = if ($_.Name -like 'Ready*') { 'Green' } else { 'Yellow' }
        Write-Host ("  {0,-35} : {1}" -f $_.Name, $_.Count) -ForegroundColor $color
    }

    if ($readyRollback.Count -eq 0) {
        Write-Host "`nTidak ada VM yang perlu di-rollback." -ForegroundColor Yellow
        Show-SkippedAndFailedTable -AllRecords $allDryRun
        return
    }

    Show-PreviewItems -Items @($readyRollback) -Limit 5 -BeforeLabel 'SAAT INI' -AfterLabel 'AKAN DIKEMBALIKAN KE'

    while ($true) {
        Write-Host ''
        $confirm = (Read-Host "Ketik 'YES' untuk eksekusi ROLLBACK ($($readyRollback.Count) VM), 'P' untuk lihat semua preview, atau 'N' untuk batal").Trim()
        if ($confirm -ieq 'P') {
            Show-PreviewItems -Items @($readyRollback) -Limit 0 -BeforeLabel 'SAAT INI' -AfterLabel 'AKAN DIKEMBALIKAN KE'
            continue
        }
        if ($confirm -ceq 'YES') {
            break
        }
        Write-Host 'Rollback dibatalkan oleh pengguna.' -ForegroundColor Yellow
        Show-SkippedAndFailedTable -AllRecords $allDryRun
        return
    }

    Write-SectionHeader 'Eksekusi Rollback ke vCenter'
    $rollbackResults = [System.Collections.Generic.List[object]]::new()
    $idx = 0

    foreach ($item in $readyRollback) {
        $idx++
        Write-Host "[$idx/$($readyRollback.Count)] Rollback $($item.VMName) ($($item.vCenter) / $($item.MoRefId)) ..." -NoNewline

        $execStatus = ''
        $execReason = ''

        try {
            $freshView = Get-View -Server $item.VIServer -Id "VirtualMachine-$($item.MoRefId)" -Property @(
                'Name',
                'Config.Template',
                'Config.ManagedBy',
                'Config.Annotation'
            ) -ErrorAction Stop

            $freshNotesLf = ConvertTo-Lf -Text ([string]$freshView.Config.Annotation)

            if ($freshView.Config -and $freshView.Config.ManagedBy -and $freshView.Config.ManagedBy.Type -ieq 'placeholderVm') {
                $execStatus = 'Skipped (SRM Placeholder)'
                $execReason = 'Objek terdeteksi sebagai placeholderVm saat Pre-Write Check'
            }
            elseif ($freshView.Name.Trim() -ine $item.VMName.Trim()) {
                $execStatus = 'Skipped (VMName Mismatch)'
                $execReason = "Nama VM berubah sejak Dry-Run ('$($item.VMName)' -> '$($freshView.Name)')"
            }
            elseif ($freshNotesLf -cne $item.OriginalNotes) {
                $execStatus = 'Skipped (Changed Since Dry-Run)'
                $execReason = 'Notes VM berubah sejak Dry-Run Rollback'
            }
            else {
                $spec = [VMware.Vim.VirtualMachineConfigSpec]::new()
                $spec.Annotation = $item.NewNotes
                $freshView.ReconfigVM($spec)

                $execStatus = 'RolledBack'
                $execReason = 'Notes berhasil dikembalikan sesuai CSV backup'
            }
        }
        catch {
            $execStatus = 'Failed'
            $execReason = $_.Exception.Message
        }

        $color = switch -Wildcard ($execStatus) {
            'RolledBack' { 'Green' }
            'Skipped*'   { 'Yellow' }
            default      { 'Red' }
        }
        Write-Host " [$execStatus]" -ForegroundColor $color

        $rollbackResults.Add([PSCustomObject]@{
            Timestamp     = Get-TimestampDisplay
            ExcelRow      = $item.ExcelRow
            VMName        = $item.VMName
            vCenter       = $item.vCenter
            MoRefId       = $item.MoRefId
            Status        = $execStatus
            Reason        = $execReason
            NotesBefore   = $item.OriginalNotes
            RestoredNotes = $item.NewNotes
        })
    }

    $finalAudit = [System.Collections.Generic.List[object]]::new()
    $finalAudit.AddRange($rollbackResults)
    $auditTime = Get-TimestampDisplay
    foreach ($sk in $skippedRollback) {
        $finalAudit.Add([PSCustomObject]@{
            Timestamp     = $auditTime
            ExcelRow      = $sk.ExcelRow
            VMName        = $sk.VMName
            vCenter       = $sk.vCenter
            MoRefId       = $sk.MoRefId
            Status        = $sk.Status
            Reason        = $sk.Reason
            NotesBefore   = $sk.OriginalNotes
            RestoredNotes = $sk.NewNotes
        })
    }

    Ensure-OutputDirectory -Path $OutputDirectory
    $auditCsvPath = Join-Path -Path $OutputDirectory -ChildPath "audit-rollback_$(Get-TimestampFile).csv"
    $finalAudit | Export-Csv -Path $auditCsvPath -NoTypeInformation -Encoding utf8BOM

    $okCount   = @($finalAudit | Where-Object { $_.Status -eq 'RolledBack' }).Count
    $failCount = @($finalAudit | Where-Object { $_.Status -eq 'Failed' }).Count
    $skipCount = @($finalAudit | Where-Object { $_.Status -like 'Skipped*' }).Count

    Write-SectionHeader 'Ringkasan Akhir Rollback'
    Write-Host "  RolledBack : $okCount" -ForegroundColor Green
    Write-Host "  Failed     : $failCount" -ForegroundColor Red
    Write-Host "  Skipped    : $skipCount" -ForegroundColor Yellow
    Write-Host "  Audit Log  : $auditCsvPath" -ForegroundColor Gray

    Show-SkippedAndFailedTable -AllRecords @($finalAudit)
}

# ==============================================================================
# MAIN ENTRYPOINT
# ==============================================================================

if (-not (Test-Prerequisites)) {
    return
}

while ($true) {
    Write-SectionHeader 'vCenter VM Notes Manager (PowerShell 7 + PowerCLI)'
    $activeVcs = @($global:DefaultVIServers | Where-Object { $_.IsConnected } | Select-Object -ExpandProperty Name -Unique)
    Write-Host "  Sesi vCenter Aktif : $($activeVcs -join ', ')" -ForegroundColor Gray
    Write-Host "  Folder Output      : $OutputDirectory" -ForegroundColor Gray
    Write-Host ''
    Write-Host '  [1] Update Notes dari Excel (.xlsx)'
    Write-Host '  [2] Rollback Notes dari CSV Backup'
    Write-Host '  [0] Keluar'

    $menuChoice = (Read-Host "`nPilih menu").Trim()
    switch ($menuChoice) {
        '1' { Invoke-UpdateNotesMode }
        '2' { Invoke-RollbackMode }
        '0' {
            Write-Host 'Selesai.' -ForegroundColor Cyan
            return
        }
        default {
            Write-Host 'Pilihan tidak valid. Masukkan 1, 2, atau 0.' -ForegroundColor Yellow
        }
    }
}