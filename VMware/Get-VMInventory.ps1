[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$Server,

    [System.Management.Automation.PSCredential]$Credential,

    [string]$OutputCsv
)

#Requires -Modules VMware.PowerCLI

try {
    if ($Credential) {
        Connect-VIServer -Server $Server -Credential $Credential -ErrorAction Stop | Out-Null
    } else {
        Connect-VIServer -Server $Server -ErrorAction Stop | Out-Null
    }

    $report = Get-VM | Select-Object -Property @(
        'Name'
        @{Name = 'PowerState'; Expression = { $_.PowerState }}
        @{Name = 'NumCPU'; Expression = { $_.NumCpu }}
        @{Name = 'MemoryGB'; Expression = { [math]::Round($_.MemoryGB, 2) }}
        @{Name = 'GuestOS'; Expression = { $_.Guest }}
        @{Name = 'VMHost'; Expression = { $_.VMHost.Name }}
        @{Name = 'Datastore'; Expression = { (@($_.DatastoreIdList | ForEach-Object { (Get-Datastore -Id $_).Name }) -join ', ') }}
        'Folder'
    )

    $report | Format-Table -AutoSize

    if ($OutputCsv) {
        $report | Export-Csv -Path $OutputCsv -NoTypeInformation -Encoding UTF8
        Write-Host "Laporan disimpan ke $OutputCsv" -ForegroundColor Green
    }
}
catch {
    Write-Error "Gagal mendapatkan inventaris VM: $($_.Exception.Message)"
}
finally {
    if ($global:DefaultVIServers) {
        Disconnect-VIServer -Server * -Confirm:$false -ErrorAction SilentlyContinue
    }
}
