# Azure OS Disk Snapshot Script

PowerShell script that takes an OS disk snapshot of **every VM in an Azure subscription** and exports a report (Excel) with the snapshot names.

## Features
- Lists all VMs in the subscription and shows the total count
- Creates a **full** snapshot of each VM's OS disk (incremental optional)
- Snapshot name format: `snap-<vmname>-os-<yyyyMMdd-HHmm>`
- Uses the Azure REST API (`Invoke-AzRestMethod`), so it avoids Az.Compute snapshot cmdlet issues
- Verifies each snapshot reaches `Succeeded`
- Exports `OSDisk-Snapshot-Report-<timestamp>.xlsx` (falls back to CSV if `ImportExcel` is unavailable)

## Prerequisites
- PowerShell 5.1 or 7+
- Az modules (`Az.Accounts`, `Az.Compute`) and `ImportExcel` (auto-installed if missing)
- Contributor (or equivalent) access on the VM and snapshot resource groups

## Usage

```powershell
# All VMs, snapshots stored in each VM's resource group
.\Create-OSDiskSnapshots.ps1 -SubscriptionId "<subscription-id>"

# All snapshots in one dedicated resource group
.\Create-OSDiskSnapshots.ps1 -SubscriptionId "<subscription-id>" -SnapshotResourceGroup "rg-snapshots"

# Only specific VMs (e.g. re-run failed ones)
.\Create-OSDiskSnapshots.ps1 -SubscriptionId "<subscription-id>" -VMNames "VM1","VM2"

# Incremental snapshots instead of full
.\Create-OSDiskSnapshots.ps1 -SubscriptionId "<subscription-id>" -Incremental
```

## Parameters
| Parameter | Description |
|---|---|
| `-SubscriptionId` | Required. Target subscription |
| `-SnapshotResourceGroup` | Optional. Put all snapshots in one RG |
| `-VMNames` | Optional. Process only these VMs |
| `-OutputFolder` | Optional. Report folder (default: current) |
| `-Incremental` | Optional. Incremental instead of full snapshots |

## Report columns
SubscriptionName, VMName, VMResourceGroup, Location, OSType, OSDiskName, OSDiskSizeGB, SnapshotName, SnapshotRG, SnapshotType, Status, CreatedTime, Error

## Notes
- Snapshots are crash-consistent (VM is not stopped). Use Azure Backup for application-consistent backups.
- VMs with ephemeral or unmanaged OS disks cannot be snapshotted and are reported as `Failed`.
- Full snapshots are billed for the full disk size. Delete old snapshots when no longer needed.
