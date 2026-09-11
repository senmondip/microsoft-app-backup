# microsoft-app-backup

PowerShell scripts for verifying Exchange and SharePoint backup coverage on Windows Server.

`exchange-backup-verify` checks Exchange mailbox databases after a backup run and confirms transaction logs were truncated. `sharepoint-farm-backup-audit` enumerates farm components and reports the age of the most recent backup for each. Both read from the local server or a named remote host and write results to the console or a CSV file.

## Scripts

| Script | Purpose |
| --- | --- |
| `exchange-backup-verify` | Confirms database and log truncation after an Exchange backup. |
| `sharepoint-farm-backup-audit` | Reports SharePoint farm component coverage and last backup age. |

## Requirements

- Windows Server with PowerShell 5.1 or later
- Exchange Management Shell (for `exchange-backup-verify`)
- SharePoint Management Shell (for `sharepoint-farm-backup-audit`)
- An account with Exchange View-Only Organization Management or SharePoint Farm Administrator rights
- Remote execution requires PowerShell remoting enabled on the target host

## Usage

Verify Exchange databases and log truncation on the local server:

```powershell
.\exchange-backup-verify.ps1
```

Check a specific database and fail if the last successful backup is older than 24 hours:

```powershell
.\exchange-backup-verify.ps1 -Database "MBX-DB01" -MaxBackupAgeHours 24
```

Audit a SharePoint farm and export the results:

```powershell
.\sharepoint-farm-backup-audit.ps1 -ComputerName SP-APP01 -OutputCsv .\farm-backup-audit.csv
```

Report only components whose last backup is older than seven days:

```powershell
.\sharepoint-farm-backup-audit.ps1 -MaxBackupAgeDays 7 -FailedOnly
```

Both scripts exit non-zero when a check fails, so they can be run from a scheduled task or monitoring job.

---

These scripts are generalised from production data-protection work and contain no customer data or site specifics.
