<#
.SYNOPSIS
    Takes OS disk snapshots of ALL VMs in an Azure subscription (via REST API) and exports a report to Excel.
    Does NOT use New-AzSnapshotConfig / New-AzSnapshot (avoids Az.Compute cast bugs).

.EXAMPLE
    .\Create-OSDiskSnapshots.ps1 -SubscriptionId "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"

.EXAMPLE
    # Only specific VMs, all snapshots into one RG
    .\Create-OSDiskSnapshots.ps1 -SubscriptionId "xxxx" -VMNames "SAZGLBPDMT02" -SnapshotResourceGroup "rg-snapshots"
#>

param(
    [Parameter(Mandatory = $true)]
    [string]$SubscriptionId,

    # Optional: put all snapshots in one RG. If empty, snapshot goes in the same RG as the VM.
    [string]$SnapshotResourceGroup = "",

    # Optional: only process these VMs
    [string[]]$VMNames = @(),

    [string]$OutputFolder = ".",

    # Default = FULL snapshot. Add -Incremental only if you want incremental snapshots.
    [switch]$Incremental
)

$apiVersion = "2023-10-02"

# ---------- Prerequisites ----------
foreach ($m in @("Az.Accounts", "Az.Compute")) {
    if (-not (Get-Module -ListAvailable -Name $m)) {
        Install-Module $m -Scope CurrentUser -Force -AllowClobber
    }
}
$useExcel = $true
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    try { Install-Module ImportExcel -Scope CurrentUser -Force -ErrorAction Stop }
    catch { $useExcel = $false; Write-Warning "ImportExcel not available - report will be CSV." }
}

# ---------- Login & context ----------
if (-not (Get-AzContext)) { Connect-AzAccount | Out-Null }
Set-AzContext -SubscriptionId $SubscriptionId | Out-Null
$subName = (Get-AzContext).Subscription.Name
Write-Host "Subscription: $subName ($SubscriptionId)" -ForegroundColor Cyan

# ---------- Get VMs ----------
$vms = @(Get-AzVM)
if ($VMNames.Count -gt 0) { $vms = @($vms | Where-Object { $VMNames -contains $_.Name }) }
Write-Host "Total VMs to process: $($vms.Count)" -ForegroundColor Green

$timestamp = Get-Date -Format "yyyyMMdd-HHmm"
$report    = New-Object System.Collections.Generic.List[object]
$counter   = 0

# ---------- Phase 1: submit snapshot requests ----------
foreach ($vm in $vms) {
    $counter++
    Write-Progress -Activity "Submitting OS disk snapshots" -Status "$counter of $($vms.Count): $($vm.Name)" -PercentComplete (($counter / $vms.Count) * 100)

    $row = [pscustomobject][ordered]@{
        SubscriptionName = [string]$subName
        VMName           = [string]$vm.Name
        VMResourceGroup  = [string]$vm.ResourceGroupName
        Location         = [string]$vm.Location
        OSType           = [string]$vm.StorageProfile.OsDisk.OsType
        OSDiskName       = [string]$vm.StorageProfile.OsDisk.Name
        OSDiskSizeGB     = [string]$vm.StorageProfile.OsDisk.DiskSizeGB
        SnapshotName     = ""
        SnapshotRG       = ""
        SnapshotType     = ""
        Status           = ""
        CreatedTime      = ""
        Error            = ""
    }

    try {
        $osDiskId = [string]$vm.StorageProfile.OsDisk.ManagedDisk.Id
        if ([string]::IsNullOrWhiteSpace($osDiskId)) {
            throw "OS disk is not a managed disk (unmanaged/ephemeral) - skipped."
        }

        $snapName = "snap-$($vm.Name)-os-$timestamp"
        if ($snapName.Length -gt 80) { $snapName = $snapName.Substring(0, 80) }
        $targetRG = if ($SnapshotResourceGroup) { $SnapshotResourceGroup } else { [string]$vm.ResourceGroupName }

        $body = @{
            location   = [string]$vm.Location
            tags       = @{
                SourceVM   = [string]$vm.Name
                SourceDisk = [string]$vm.StorageProfile.OsDisk.Name
                CreatedBy  = "OSDiskSnapshotScript"
                CreatedOn  = (Get-Date -Format "yyyy-MM-dd")
            }
            sku        = @{ name = "Standard_LRS" }
            properties = @{
                creationData = @{ createOption = "Copy"; sourceResourceId = $osDiskId }
                incremental  = $Incremental.IsPresent
            }
        } | ConvertTo-Json -Depth 6

        $path = "/subscriptions/$SubscriptionId/resourceGroups/$targetRG/providers/Microsoft.Compute/snapshots/${snapName}?api-version=$apiVersion"
        $resp = Invoke-AzRestMethod -Method PUT -Path $path -Payload $body

        if ($resp.StatusCode -ge 200 -and $resp.StatusCode -lt 300) {
            $row.SnapshotName = $snapName
            $row.SnapshotRG   = $targetRG
            $row.SnapshotType = if ($Incremental) { "Incremental" } else { "Full" }
            $row.Status       = "Submitted"
            Write-Host "[$counter/$($vms.Count)] SUBMITTED : $($vm.Name) -> $snapName" -ForegroundColor Green
        }
        else {
            $msg = $resp.Content
            try { $msg = ($resp.Content | ConvertFrom-Json).error.message } catch {}
            throw "HTTP $($resp.StatusCode): $msg"
        }
    }
    catch {
        $row.Status = "Failed"
        $row.Error  = [string]$_.Exception.Message
        Write-Host "[$counter/$($vms.Count)] FAILED    : $($vm.Name) - $($row.Error)" -ForegroundColor Red
    }

    $report.Add($row)
}

# ---------- Phase 2: verify snapshots reached Succeeded ----------
$pending  = @($report | Where-Object Status -eq "Submitted")
$deadline = (Get-Date).AddMinutes(15)
Write-Host "`nVerifying $($pending.Count) snapshot(s)..." -ForegroundColor Cyan

while ($pending.Count -gt 0 -and (Get-Date) -lt $deadline) {
    foreach ($row in $pending) {
        try {
            $path = "/subscriptions/$SubscriptionId/resourceGroups/$($row.SnapshotRG)/providers/Microsoft.Compute/snapshots/$($row.SnapshotName)?api-version=$apiVersion"
            $r = Invoke-AzRestMethod -Method GET -Path $path
            if ($r.StatusCode -eq 200) {
                $j = $r.Content | ConvertFrom-Json
                $state = [string]$j.properties.provisioningState
                if ($state -eq "Succeeded") {
                    $row.Status      = "Success"
                    $row.CreatedTime = [string]$j.properties.timeCreated
                }
                elseif ($state -eq "Failed") {
                    $row.Status = "Failed"
                    $row.Error  = "Provisioning state: Failed"
                }
            }
        } catch { }
    }
    $pending = @($report | Where-Object Status -eq "Submitted")
    if ($pending.Count -gt 0) { Start-Sleep -Seconds 10 }
}
foreach ($row in $pending) { $row.Status = "Submitted (verify in portal)" }

# ---------- Export report ----------
if (-not (Test-Path $OutputFolder)) { New-Item -ItemType Directory -Path $OutputFolder | Out-Null }
$baseName = Join-Path $OutputFolder "OSDisk-Snapshot-Report-$timestamp"

if ($useExcel) {
    $file = "$baseName.xlsx"
    $report | Export-Excel -Path $file -WorksheetName "Snapshots" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow
} else {
    $file = "$baseName.csv"
    $report | Export-Csv -Path $file -NoTypeInformation
}

$ok   = @($report | Where-Object Status -eq "Success").Count
$fail = @($report | Where-Object Status -eq "Failed").Count
Write-Host "`n========== SUMMARY ==========" -ForegroundColor Cyan
Write-Host "Total VMs : $($vms.Count)"
Write-Host "Success   : $ok" -ForegroundColor Green
Write-Host "Failed    : $fail" -ForegroundColor Red
Write-Host "Report    : $file"
