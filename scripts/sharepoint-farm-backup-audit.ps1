<#
.SYNOPSIS
    SharePoint farm backup audit.

.DESCRIPTION
    Audits an on-premises SharePoint Server farm for native farm backup recency
    (Full and Differential) and component-level backup coverage.

    Specifically, this script:
      1. Connects to the local SharePoint farm via Microsoft.SharePoint.PowerShell.
      2. Enumerates live farm components (Configuration/Service/Content databases,
         Web Applications, and Service Applications).
      3. Queries SharePoint backup history (Get-SPBackupHistory) in the supplied
         backup root directory and identifies the most recent Full, Differential,
         and overall backup attempts.
      4. Parses the latest completed Full backup manifest (spbackup.xml) when
         available to verify that every live farm database, web application, and
         service application was included and completed without errors.
      5. Produces either an actionable human-readable report or structured JSON
         (--json) and exits with a deterministic status code for monitoring.

.OPERATIONAL ASSUMPTIONS
    - Platform: Runs on a SharePoint Server (2016, 2019, or Subscription Edition)
      member host using 64-bit Windows PowerShell 5.1 (Desktop edition). The
      Microsoft.SharePoint.PowerShell snap-in is not supported in PowerShell 7+.
    - Permissions: The executing account must have SharePoint_Shell_Access
      (Add-SPShellAdmin) on the configuration and content databases, Farm
      Administrator rights to inspect farm topology, and read access to the
      backup directory (spbrtoc.xml and spbrXXXX\spbackup.xml).
    - Backup Scope: Audits SharePoint native farm backups (Backup-SPFarm). If
      backups are performed solely via third-party VSS agents or native SQL Server
      maintenance plans without Backup-SPFarm, spbrtoc.xml will not reflect them.
    - Configuration-only backups exclude content databases and service data; by
      default they do not satisfy the Full backup recency check.

.HOW TO RUN
    .\sharepoint-farm-backup-audit.ps1 --backup-dir "\\fileserver\share\sp-backups"
    .\sharepoint-farm-backup-audit.ps1 --backup-dir "\\fileserver\share\sp-backups" --max-full-age-hours 168 --max-diff-age-hours 24 --json

    Environment variables (overridden by CLI flags):
      SP_BACKUP_DIRECTORY     Backup root path containing spbrtoc.xml
      SP_MAX_FULL_AGE_HOURS   Maximum allowed age in hours for a Full backup (default: 168)
      SP_MAX_DIFF_AGE_HOURS   Maximum allowed age in hours for a Diff backup (default: 24, 0 disables)

    Exit codes:
      0 = Healthy (backup age and component coverage meet thresholds)
      1 = Warning or Critical audit findings (stale, failed, or missing coverage)
      2 = Execution error (invalid arguments, missing snap-in/permissions, unreachable farm/path)
#>

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Show-Usage {
    $usage = @'
SharePoint farm backup audit

Usage:
  sharepoint-farm-backup-audit.ps1 --backup-dir <path> [options]

Options:
  --backup-dir, --backup-directory <path>
      Root directory passed to Backup-SPFarm (contains spbrtoc.xml).
      Can also be set via SP_BACKUP_DIRECTORY.

  --max-full-age-hours <hours>
      Maximum acceptable age in hours for the latest completed Full backup.
      Default: 168 (7 days). Can also be set via SP_MAX_FULL_AGE_HOURS.

  --max-diff-age-hours <hours>
      Maximum acceptable age in hours since the latest completed Full or
      Differential backup. Set to 0 to disable Differential checks.
      Default: 24. Can also be set via SP_MAX_DIFF_AGE_HOURS.

  --include-config-only
      Allow configuration-only backups to count toward backup recency.
      Not recommended for disaster recovery audits because content is excluded.

  --json
      Emit the audit report as JSON on stdout instead of human-readable text.

  --help, -h
      Show this help message and exit.

Examples:
  .\sharepoint-farm-backup-audit.ps1 --backup-dir "\\nas\spbackups"
  .\sharepoint-farm-backup-audit.ps1 --backup-dir "E:\SPBackups" --max-full-age-hours 72 --json
'@
    Write-Output $usage
}

function Write-ErrorLine {
    param([Parameter(Mandatory = $true)][string]$Message)
    [Console]::Error.WriteLine("ERROR: $Message")
}

function Get-SafeProperty {
    param(
        [AllowNull()]$InputObject,
        [Parameter(Mandatory = $true)][string]$Name,
        $Default = $null
    )
    if ($null -eq $InputObject) {
        return $Default
    }
    $prop = $InputObject.PSObject.Properties[$Name]
    if ($null -eq $prop) {
        return $Default
    }
    if ($null -eq $prop.Value) {
        return $Default
    }
    return $prop.Value
}

function ConvertTo-NormalizedGuid {
    param([AllowNull()][string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) {
        return $null
    }
    $parsed = [Guid]::Empty
    if ([Guid]::TryParse($Value.Trim(), [ref]$parsed)) {
        return $parsed.ToString('D').ToLowerInvariant()
    }
    return $null
}

function ConvertTo-SafeDateTime {
    param([AllowNull()]$Value)
    if ($null -eq $Value) {
        return $null
    }
    $dt = [DateTime]::MinValue
    if ($Value -is [DateTime]) {
        $dt = $Value
    }
    else {
        $text = $Value.ToString().Trim()
        if ([string]::IsNullOrWhiteSpace($text)) {
            return $null
        }
        if (-not [DateTime]::TryParse($text, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::AssumeLocal, [ref]$dt)) {
            if (-not [DateTime]::TryParse($text, [ref]$dt)) {
                return $null
            }
        }
    }
    # SharePoint leaves uncompleted or crashed job timestamps at 0001-01-01 or 1899/1900.
    if ($dt.Year -le 1900) {
        return $null
    }
    return $dt.ToUniversalTime()
}

function ConvertTo-SafeInt {
    param([AllowNull()]$Value, [int]$Default = 0)
    if ($null -eq $Value) {
        return $Default
    }
    $out = 0
    if ([int]::TryParse($Value.ToString().Trim(), [ref]$out)) {
        return $out
    }
    return $Default
}

function ConvertTo-SafeBool {
    param([AllowNull()]$Value, [bool]$Default = $false)
    if ($null -eq $Value) {
        return $Default
    }
    if ($Value -is [bool]) {
        return $Value
    }
    $out = $false
    if ([bool]::TryParse($Value.ToString().Trim(), [ref]$out)) {
        return $out
    }
    return $Default
}

function Parse-CliArguments {
    param([string[]]$InputArgs)

    $defaultFullHours = 168
    if (-not [string]::IsNullOrWhiteSpace($env:SP_MAX_FULL_AGE_HOURS)) {
        $parsedFull = 0
        if (-not [int]::TryParse($env:SP_MAX_FULL_AGE_HOURS, [ref]$parsedFull) -or $parsedFull -lt 1) {
            throw "Invalid SP_MAX_FULL_AGE_HOURS value '$($env:SP_MAX_FULL_AGE_HOURS)'. Expected a positive integer."
        }
        $defaultFullHours = $parsedFull
    }

    $defaultDiffHours = 24
    if (-not [string]::IsNullOrWhiteSpace($env:SP_MAX_DIFF_AGE_HOURS)) {
        $parsedDiff = 0
        if (-not [int]::TryParse($env:SP_MAX_DIFF_AGE_HOURS, [ref]$parsedDiff) -or $parsedDiff -lt 0) {
            throw "Invalid SP_MAX_DIFF_AGE_HOURS value '$($env:SP_MAX_DIFF_AGE_HOURS)'. Expected a non-negative integer."
        }
        $defaultDiffHours = $parsedDiff
    }

    $config = [PSCustomObject]@{
        ShowHelp          = $false
        BackupDirectory   = $env:SP_BACKUP_DIRECTORY
        MaxFullAgeHours   = $defaultFullHours
        MaxDiffAgeHours   = $defaultDiffHours
        IncludeConfigOnly = $false
        Json              = $false
    }

    $i = 0
    while ($i -lt $InputArgs.Count) {
        $arg = $InputArgs[$i]
        $flagName = $arg
        $inlineValue = $null
        $hasInlineValue = $false

        if ($arg -match '^(--?[A-Za-z0-9-]+)=(.*)$') {
            $flagName = $Matches[1]
            $inlineValue = $Matches[2]
            $hasInlineValue = $true
        }

        switch -Regex ($flagName.ToLowerInvariant()) {
            '^(--help|-h|-help|/\?)$' {
                if ($hasInlineValue) {
                    throw "Option '$flagName' does not accept a value."
                }
                $config.ShowHelp = $true
            }
            '^(--json|-json)$' {
                if ($hasInlineValue) {
                    throw "Option '$flagName' does not accept a value."
                }
                $config.Json = $true
            }
            '^(--include-config-only|-includeconfigonly)$' {
                if ($hasInlineValue) {
                    throw "Option '$flagName' does not accept a value."
                }
                $config.IncludeConfigOnly = $true
            }
            '^(--backup-dir|--backup-directory|-backupdirectory)$' {
                if ($hasInlineValue) {
                    $val = $inlineValue
                }
                else {
                    if ($i + 1 -ge $InputArgs.Count) {
                        throw "Option '$flagName' requires a directory path argument."
                    }
                    $i++
                    $val = $InputArgs[$i]
                }
                if ([string]::IsNullOrWhiteSpace($val)) {
                    throw "Option '$flagName' cannot be empty."
                }
                $config.BackupDirectory = $val.Trim()
            }
            '^(--max-full-age-hours|-maxfullagehours)$' {
                if ($hasInlineValue) {
                    $val = $inlineValue
                }
                else {
                    if ($i + 1 -ge $InputArgs.Count) {
                        throw "Option '$flagName' requires an integer value."
                    }
                    $i++
                    $val = $InputArgs[$i]
                }
                $parsed = 0
                if (-not [int]::TryParse($val, [ref]$parsed) -or $parsed -lt 1) {
                    throw "Invalid value '$val' for '$flagName'. Expected an integer >= 1."
                }
                $config.MaxFullAgeHours = $parsed
            }
            '^(--max-diff-age-hours|-maxdiffagehours)$' {
                if ($hasInlineValue) {
                    $val = $inlineValue
                }
                else {
                    if ($i + 1 -ge $InputArgs.Count) {
                        throw "Option '$flagName' requires an integer value."
                    }
                    $i++
                    $val = $InputArgs[$i]
                }
                $parsed = 0
                if (-not [int]::TryParse($val, [ref]$parsed) -or $parsed -lt 0) {
                    throw "Invalid value '$val' for '$flagName'. Expected an integer >= 0."
                }
                $config.MaxDiffAgeHours = $parsed
            }
            default {
                throw "Unknown argument '$arg'. Run with --help to see supported options."
            }
        }
        $i++
    }

    return $config
}

function Initialize-SharePointSnapIn {
    # SharePoint Server management snap-in relies on .NET Framework 4.x / Desktop CLR.
    $psEdition = Get-SafeProperty -InputObject $PSVersionTable -Name 'PSEdition' -Default 'Desktop'
    if ($psEdition -ne 'Desktop') {
        throw "Unsupported PowerShell edition '$psEdition'. SharePoint Server cmdlets require 64-bit Windows PowerShell 5.1 (Desktop)."
    }

    if (-not [Environment]::Is64BitProcess) {
        throw "SharePoint Server PowerShell requires a 64-bit process. Re-run using 64-bit Windows PowerShell."
    }

    $loaded = Get-PSSnapin -Name 'Microsoft.SharePoint.PowerShell' -ErrorAction SilentlyContinue
    if ($null -eq $loaded) {
        $registered = Get-PSSnapin -Name 'Microsoft.SharePoint.PowerShell' -Registered -ErrorAction SilentlyContinue
        if ($null -eq $registered) {
            throw "Microsoft.SharePoint.PowerShell snap-in is not registered on this host. Run this script on a SharePoint Server farm member."
        }
        Add-PSSnapin -Name 'Microsoft.SharePoint.PowerShell' -ErrorAction Stop
    }

    foreach ($cmd in @('Get-SPFarm', 'Get-SPServer', 'Get-SPDatabase', 'Get-SPWebApplication', 'Get-SPServiceApplication', 'Get-SPBackupHistory')) {
        if ($null -eq (Get-Command -Name $cmd -ErrorAction SilentlyContinue)) {
            throw "Required SharePoint cmdlet '$cmd' is unavailable after loading Microsoft.SharePoint.PowerShell."
        }
    }
}

function Get-BackupHistoryEntries {
    param([Parameter(Mandatory = $true)][string]$BackupDirectory)

    if (-not (Test-Path -LiteralPath $BackupDirectory -PathType Container)) {
        throw "Backup directory '$BackupDirectory' does not exist or is inaccessible."
    }

    $tocPath = Join-Path -Path $BackupDirectory -ChildPath 'spbrtoc.xml'
    if (-not (Test-Path -LiteralPath $tocPath -PathType Leaf)) {
        return @()
    }

    $rawHistory = @()
    try {
        $rawHistory = @(Get-SPBackupHistory -Directory $BackupDirectory -ShowBackup -ErrorAction Stop)
    }
    catch {
        throw "Failed to read SharePoint backup history from '$BackupDirectory': $($_.Exception.Message)"
    }

    $entries = New-Object System.Collections.Generic.List[object]
    foreach ($item in $rawHistory) {
        $method = [string](Get-SafeProperty -InputObject $item -Name 'SPBackupMethod' -Default '')
        if ([string]::IsNullOrWhiteSpace($method)) {
            # Some SharePoint builds expose BackupMethod or RequestType on history objects.
            $method = [string](Get-SafeProperty -InputObject $item -Name 'BackupMethod' -Default 'Unknown')
        }

        $startUtc = ConvertTo-SafeDateTime (Get-SafeProperty -InputObject $item -Name 'SPStartTime')
        $finishUtc = ConvertTo-SafeDateTime (Get-SafeProperty -InputObject $item -Name 'SPFinishTime')
        $errCount = ConvertTo-SafeInt (Get-SafeProperty -InputObject $item -Name 'SPErrorCount') 0
        $warnCount = ConvertTo-SafeInt (Get-SafeProperty -InputObject $item -Name 'SPWarningCount') 0
        $failureMsg = [string](Get-SafeProperty -InputObject $item -Name 'SPFailureMessage' -Default '')
        $configOnly = ConvertTo-SafeBool (Get-SafeProperty -InputObject $item -Name 'SPConfigurationOnly') $false
        $dirName = [string](Get-SafeProperty -InputObject $item -Name 'SPDirectoryName' -Default '')
        if ([string]::IsNullOrWhiteSpace($dirName)) {
            $dirNum = Get-SafeProperty -InputObject $item -Name 'SPDirectoryNumber'
            if ($null -ne $dirNum -and "$dirNum" -match '^\d+$') {
                $dirName = ('spbr{0:D4}' -f [int]$dirNum)
            }
        }
        $backupId = [string](Get-SafeProperty -InputObject $item -Name 'SPId' -Default (Get-SafeProperty -InputObject $item -Name 'SPBackupRestoreId' -Default ''))
        $topComp = [string](Get-SafeProperty -InputObject $item -Name 'SPTopComponent' -Default '')

        $succeeded = ($null -ne $finishUtc) -and ($errCount -eq 0) -and ([string]::IsNullOrWhiteSpace($failureMsg))

        $entries.Add([PSCustomObject]@{
            BackupId         = $backupId
            Method           = $method
            DirectoryName    = $dirName
            DirectoryPath    = if ([string]::IsNullOrWhiteSpace($dirName)) { $null } else { Join-Path -Path $BackupDirectory -ChildPath $dirName }
            StartTimeUtc     = $startUtc
            FinishTimeUtc    = $finishUtc
            ErrorCount       = $errCount
            WarningCount     = $warnCount
            FailureMessage   = $failureMsg.Trim()
            ConfigOnly       = $configOnly
            TopComponent     = $topComp
            Succeeded        = $succeeded
        })
    }

    return @($entries | Sort-Object -Property @{
        Expression = { if ($null -ne $_.FinishTimeUtc) { $_.FinishTimeUtc } elseif ($null -ne $_.StartTimeUtc) { $_.StartTimeUtc } else { [DateTime]::MinValue } }
        Descending = $true
    })
}

function Get-XmlChildText {
    param(
        [Parameter(Mandatory = $true)][System.Xml.XmlNode]$Node,
        [Parameter(Mandatory = $true)][string[]]$Names
    )
    foreach ($name in $Names) {
        $child = $Node.SelectSingleNode($name)
        if ($null -ne $child -and -not [string]::IsNullOrWhiteSpace($child.InnerText)) {
            return $child.InnerText.Trim()
        }
        $infoNode = $Node.SelectSingleNode("SPBackupObjectInformation/$name")
        if ($null -ne $infoNode -and -not [string]::IsNullOrWhiteSpace($infoNode.InnerText)) {
            return $infoNode.InnerText.Trim()
        }
    }
    return $null
}

function Read-BackupManifestComponents {
    param([AllowNull()][string]$JobDirectory)

    if ([string]::IsNullOrWhiteSpace($JobDirectory) -or -not (Test-Path -LiteralPath $JobDirectory -PathType Container)) {
        return [PSCustomObject]@{
            ManifestFound = $false
            ManifestPath  = $null
            Error         = 'Job directory is missing or inaccessible.'
            Components    = @()
        }
    }

    $manifestPath = Join-Path -Path $JobDirectory -ChildPath 'spbackup.xml'
    if (-not (Test-Path -LiteralPath $manifestPath -PathType Leaf)) {
        return [PSCustomObject]@{
            ManifestFound = $false
            ManifestPath  = $manifestPath
            Error         = 'spbackup.xml was not found in the backup job directory.'
            Components    = @()
        }
    }

    try {
        [xml]$doc = Get-Content -LiteralPath $manifestPath -Raw -ErrorAction Stop
    }
    catch {
        return [PSCustomObject]@{
            ManifestFound = $false
            ManifestPath  = $manifestPath
            Error         = "Failed to parse spbackup.xml: $($_.Exception.Message)"
            Components    = @()
        }
    }

    # SharePoint spbackup.xml stores a nested tree of SPBackupRestoreObject nodes.
    $nodes = $doc.SelectNodes('.//SPBackupRestoreObject')
    $components = New-Object System.Collections.Generic.List[object]

    foreach ($node in $nodes) {
        $compName = Get-XmlChildText -Node $node -Names @('SPName', 'Name')
        $compIdRaw = Get-XmlChildText -Node $node -Names @('SPId', 'Id')
        $compId = ConvertTo-NormalizedGuid $compIdRaw
        $compType = Get-XmlChildText -Node $node -Names @('SPType', 'Type')
        $phase = Get-XmlChildText -Node $node -Names @('SPCurrentPhase', 'CurrentPhase')
        $errCount = ConvertTo-SafeInt (Get-XmlChildText -Node $node -Names @('SPErrorCount', 'ErrorCount')) 0
        $warnCount = ConvertTo-SafeInt (Get-XmlChildText -Node $node -Names @('SPWarningCount', 'WarningCount')) 0
        $failMsg = Get-XmlChildText -Node $node -Names @('SPFailureMessage', 'FailureMessage')

        if ([string]::IsNullOrWhiteSpace($compName) -and [string]::IsNullOrWhiteSpace($compId)) {
            continue
        }

        $compSucceeded = ($errCount -eq 0) -and ([string]::IsNullOrWhiteSpace($failMsg)) -and ($phase -ne 'Error')
        $components.Add([PSCustomObject]@{
            Id             = $compId
            Name           = $compName
            Type           = $compType
            Phase          = $phase
            ErrorCount     = $errCount
            WarningCount   = $warnCount
            FailureMessage = $failMsg
            Succeeded      = $compSucceeded
        })
    }

    return [PSCustomObject]@{
        ManifestFound = $true
        ManifestPath  = $manifestPath
        Error         = $null
        Components    = @($components)
    }
}

function Get-LiveFarmComponents {
    $items = New-Object System.Collections.Generic.List[object]

    $databases = @(Get-SPDatabase -ErrorAction Stop)
    foreach ($db in $databases) {
        $dbId = ConvertTo-NormalizedGuid ([string](Get-SafeProperty -InputObject $db -Name 'Id'))
        $dbName = [string](Get-SafeProperty -InputObject $db -Name 'Name' -Default '')
        $dbType = [string](Get-SafeProperty -InputObject $db -Name 'Type' -Default 'Database')
        $dbServer = [string](Get-SafeProperty -InputObject $db -Name 'NormalizedDataSource' -Default '')
        $dbStatus = [string](Get-SafeProperty -InputObject $db -Name 'Status' -Default 'Unknown')

        $items.Add([PSCustomObject]@{
            Category = 'Database'
            SubType  = $dbType
            Id       = $dbId
            Name     = $dbName
            Location = $dbServer
            Status   = $dbStatus
        })
    }

    $webApps = @(Get-SPWebApplication -IncludeCentralAdministration -ErrorAction Stop)
    foreach ($wa in $webApps) {
        $waId = ConvertTo-NormalizedGuid ([string](Get-SafeProperty -InputObject $wa -Name 'Id'))
        $waName = [string](Get-SafeProperty -InputObject $wa -Name 'DisplayName' -Default '')
        $waUrl = [string](Get-SafeProperty -InputObject $wa -Name 'Url' -Default '')
        $isCa = ConvertTo-SafeBool (Get-SafeProperty -InputObject $wa -Name 'IsAdministrationWebApplication') $false

        $items.Add([PSCustomObject]@{
            Category = if ($isCa) { 'CentralAdministration' } else { 'WebApplication' }
            SubType  = 'SPWebApplication'
            Id       = $waId
            Name     = $waName
            Location = $waUrl
            Status   = 'Online'
        })
    }

    $svcApps = @(Get-SPServiceApplication -ErrorAction Stop)
    foreach ($sa in $svcApps) {
        $saId = ConvertTo-NormalizedGuid ([string](Get-SafeProperty -InputObject $sa -Name 'Id'))
        $saName = [string](Get-SafeProperty -InputObject $sa -Name 'DisplayName' -Default '')
        $saType = [string](Get-SafeProperty -InputObject $sa -Name 'TypeName' -Default 'ServiceApplication')
        $saStatus = [string](Get-SafeProperty -InputObject $sa -Name 'Status' -Default 'Unknown')

        $items.Add([PSCustomObject]@{
            Category = 'ServiceApplication'
            SubType  = $saType
            Id       = $saId
            Name     = $saName
            Location = ''
            Status   = $saStatus
        })
    }

    return @($items)
}

function Resolve-ComponentCoverage {
    param(
        [Parameter(Mandatory = $true)][object[]]$LiveComponents,
        [Parameter(Mandatory = $true)]$ManifestResult
    )

    if (-not $ManifestResult.ManifestFound) {
        return @($LiveComponents | ForEach-Object {
            [PSCustomObject]@{
                Category       = $_.Category
                SubType        = $_.SubType
                Id             = $_.Id
                Name           = $_.Name
                Location       = $_.Location
                FarmStatus     = $_.Status
                CoverageState  = 'Unknown'
                BackupErrors   = $null
                FailureMessage = $ManifestResult.Error
            }
        })
    }

    $byId = @{}
    $byName = @{}
    foreach ($mc in $ManifestResult.Components) {
        if (-not [string]::IsNullOrWhiteSpace($mc.Id) -and -not $byId.ContainsKey($mc.Id)) {
            $byId[$mc.Id] = $mc
        }
        if (-not [string]::IsNullOrWhiteSpace($mc.Name)) {
            $key = $mc.Name.Trim().ToLowerInvariant()
            if (-not $byName.ContainsKey($key)) {
                $byName[$key] = $mc
            }
        }
    }

    $results = New-Object System.Collections.Generic.List[object]
    foreach ($comp in $LiveComponents) {
        $match = $null
        if (-not [string]::IsNullOrWhiteSpace($comp.Id) -and $byId.ContainsKey($comp.Id)) {
            $match = $byId[$comp.Id]
        }
        elseif (-not [string]::IsNullOrWhiteSpace($comp.Name)) {
            $nameKey = $comp.Name.Trim().ToLowerInvariant()
            if ($byName.ContainsKey($nameKey)) {
                $match = $byName[$nameKey]
            }
        }

        if ($null -eq $match) {
            $coverageState = 'MissingFromBackup'
            $errCount = $null
            $failMsg = 'Component was not found in the latest completed Full backup manifest.'
        }
        elseif (-not $match.Succeeded) {
            $coverageState = 'FailedInBackup'
            $errCount = $match.ErrorCount
            $failMsg = $match.FailureMessage
        }
        else {
            $coverageState = 'Covered'
            $errCount = $match.ErrorCount
            $failMsg = ''
        }

        $results.Add([PSCustomObject]@{
            Category       = $comp.Category
            SubType        = $comp.SubType
            Id             = $comp.Id
            Name           = $comp.Name
            Location       = $comp.Location
            FarmStatus     = $comp.Status
            CoverageState  = $coverageState
            BackupErrors   = $errCount
            FailureMessage = $failMsg
        })
    }

    return @($results)
}

function Format-BackupSummary {
    param([AllowNull()]$Entry, [Parameter(Mandatory = $true)][DateTime]$NowUtc)

    if ($null -eq $Entry) {
        return $null
    }

    $refTime = if ($null -ne $Entry.FinishTimeUtc) { $Entry.FinishTimeUtc } else { $Entry.StartTimeUtc }
    $ageHours = $null
    if ($null -ne $refTime) {
        $ageHours = [Math]::Round(($NowUtc - $refTime).TotalHours, 2)
    }

    return [PSCustomObject]@{
        BackupId       = $Entry.BackupId
        Method         = $Entry.Method
        DirectoryName  = $Entry.DirectoryName
        StartTimeUtc   = if ($null -ne $Entry.StartTimeUtc) { $Entry.StartTimeUtc.ToString('o') } else { $null }
        FinishTimeUtc  = if ($null -ne $Entry.FinishTimeUtc) { $Entry.FinishTimeUtc.ToString('o') } else { $null }
        AgeHours       = $ageHours
        Succeeded      = $Entry.Succeeded
        ConfigOnly     = $Entry.ConfigOnly
        ErrorCount     = $Entry.ErrorCount
        WarningCount   = $Entry.WarningCount
        FailureMessage = $Entry.FailureMessage
    }
}

function Format-HumanReport {
    param([Parameter(Mandatory = $true)]$Report)

    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add('========================================================================')
    $lines.Add('SharePoint Farm Backup Audit')
    $lines.Add('========================================================================')
    $lines.Add("Status           : $($Report.OverallStatus)")
    $lines.Add("Audited At (UTC) : $($Report.AuditedAtUtc)")
    $lines.Add("Farm             : $($Report.Farm.Name) (Build $($Report.Farm.BuildVersion), Servers: $($Report.Farm.ServerCount))")
    $lines.Add("Backup Directory : $($Report.BackupDirectory)")
    $lines.Add('')
    $lines.Add('Backup Recency')
    $lines.Add('------------------------------------------------------------------------')

    if ($null -eq $Report.Backups.LatestSuccessfulFull) {
        $lines.Add('  Latest Full Backup : NONE FOUND')
    }
    else {
        $f = $Report.Backups.LatestSuccessfulFull
        $lines.Add("  Latest Full Backup : $($f.FinishTimeUtc) (Age: $($f.AgeHours)h / Max: $($Report.Thresholds.MaxFullAgeHours)h) [$($f.DirectoryName)]")
    }

    if ($Report.Thresholds.MaxDiffAgeHours -gt 0) {
        if ($null -eq $Report.Backups.LatestSuccessfulAny) {
            $lines.Add('  Latest Any Backup  : NONE FOUND')
        }
        else {
            $a = $Report.Backups.LatestSuccessfulAny
            $lines.Add("  Latest Any Backup  : $($a.Method) at $($a.FinishTimeUtc) (Age: $($a.AgeHours)h / Max: $($Report.Thresholds.MaxDiffAgeHours)h) [$($a.DirectoryName)]")
        }
    }

    if ($null -ne $Report.Backups.LatestAttempt -and -not $Report.Backups.LatestAttempt.Succeeded) {
        $la = $Report.Backups.LatestAttempt
        $lines.Add("  Latest Attempt     : FAILED ($($la.Method) [$($la.DirectoryName)], Errors: $($la.ErrorCount)) $($la.FailureMessage)")
    }

    $lines.Add('')
    $lines.Add('Component Coverage')
    $lines.Add('------------------------------------------------------------------------')
    $s = $Report.CoverageSummary
    $lines.Add("  Total: $($s.Total) | Covered: $($s.Covered) | Missing: $($s.MissingFromBackup) | Failed: $($s.FailedInBackup) | Unknown: $($s.Unknown)")

    $problemComponents = @($Report.Components | Where-Object { $_.CoverageState -ne 'Covered' })
    if ($problemComponents.Count -gt 0) {
        $lines.Add('')
        $lines.Add('  Uncovered / Failed / Unknown Components:')
        foreach ($c in $problemComponents) {
            $loc = if ([string]::IsNullOrWhiteSpace($c.Location)) { '' } else { " ($($c.Location))" }
            $lines.Add("    - [$($c.CoverageState)] $($c.Category): $($c.Name)$loc")
            if (-not [string]::IsNullOrWhiteSpace($c.FailureMessage)) {
                $lines.Add("      Detail: $($c.FailureMessage)")
            }
        }
    }

    $lines.Add('')
    $lines.Add('Actionable Findings')
    $lines.Add('------------------------------------------------------------------------')
    if ($Report.Findings.Count -eq 0) {
        $lines.Add('  No issues detected. Farm backup recency and component coverage are healthy.')
    }
    else {
        foreach ($finding in $Report.Findings) {
            $lines.Add("  [$($finding.Severity)] $($finding.Message)")
            if (-not [string]::IsNullOrWhiteSpace($finding.Action)) {
                $lines.Add("    Action: $($finding.Action)")
            }
        }
    }
    $lines.Add('========================================================================')

    return ($lines -join [Environment]::NewLine)
}

try {
    $config = Parse-CliArguments -InputArgs $args
}
catch {
    Write-ErrorLine $_.Exception.Message
    exit 2
}

if ($config.ShowHelp) {
    Show-Usage
    exit 0
}

if ([string]::IsNullOrWhiteSpace($config.BackupDirectory)) {
    Write-ErrorLine 'Backup directory is required. Provide --backup-dir <path> or set SP_BACKUP_DIRECTORY.'
    exit 2
}

try {
    Initialize-SharePointSnapIn
}
catch {
    Write-ErrorLine $_.Exception.Message
    exit 2
}

try {
    $farm = Get-SPFarm -ErrorAction Stop
    if ($null -eq $farm) {
        throw 'Get-SPFarm returned null. Verify this host is joined to a SharePoint farm and your account has SharePoint_Shell_Access.'
    }
    $servers = @(Get-SPServer -ErrorAction Stop)
    $liveComponents = Get-LiveFarmComponents
    $history = Get-BackupHistoryEntries -BackupDirectory $config.BackupDirectory
}
catch {
    Write-ErrorLine $_.Exception.Message
    exit 2
}

$nowUtc = (Get-Date).ToUniversalTime()

$eligibleHistory = @($history | Where-Object {
    $_.Succeeded -and ($config.IncludeConfigOnly -or -not $_.ConfigOnly)
})

$latestAttempt = if ($history.Count -gt 0) { $history[0] } else { $null }
$latestFull = $eligibleHistory | Where-Object { $_.Method -ieq 'Full' } | Select-Object -First 1
$latestAny = $eligibleHistory | Select-Object -First 1

$manifestResult = if ($null -ne $latestFull) {
    Read-BackupManifestComponents -JobDirectory $latestFull.DirectoryPath
}
else {
    [PSCustomObject]@{
        ManifestFound = $false
        ManifestPath  = $null
        Error         = 'No completed Full backup exists to provide a component manifest.'
        Components    = @()
    }
}

$coverageList = Resolve-ComponentCoverage -LiveComponents $liveComponents -ManifestResult $manifestResult

$coveredCount = @($coverageList | Where-Object { $_.CoverageState -eq 'Covered' }).Count
$missingCount = @($coverageList | Where-Object { $_.CoverageState -eq 'MissingFromBackup' }).Count
$failedCount = @($coverageList | Where-Object { $_.CoverageState -eq 'FailedInBackup' }).Count
$unknownCount = @($coverageList | Where-Object { $_.CoverageState -eq 'Unknown' }).Count

$findings = New-Object System.Collections.Generic.List[object]

$fullSummary = Format-BackupSummary -Entry $latestFull -NowUtc $nowUtc
$anySummary = Format-BackupSummary -Entry $latestAny -NowUtc $nowUtc
$attemptSummary = Format-BackupSummary -Entry $latestAttempt -NowUtc $nowUtc

if ($null -eq $fullSummary) {
    $findings.Add([PSCustomObject]@{
        Severity = 'Critical'
        Code     = 'NO_FULL_BACKUP'
        Message  = "No successful Full farm backup was found in '$($config.BackupDirectory)'."
        Action   = "Run 'Backup-SPFarm -Directory <path> -BackupMethod Full' and verify spbrtoc.xml permissions."
    })
}
elseif ($null -eq $fullSummary.AgeHours -or $fullSummary.AgeHours -gt $config.MaxFullAgeHours) {
    $findings.Add([PSCustomObject]@{
        Severity = 'Critical'
        Code     = 'STALE_FULL_BACKUP'
        Message  = "Latest Full backup is $($fullSummary.AgeHours) hours old, exceeding the $($config.MaxFullAgeHours) hour limit."
        Action   = 'Investigate the scheduled Backup-SPFarm job and execute a fresh Full farm backup.'
    })
}

if ($config.MaxDiffAgeHours -gt 0) {
    if ($null -eq $anySummary) {
        $findings.Add([PSCustomObject]@{
            Severity = 'Critical'
            Code     = 'NO_RECENT_BACKUP'
            Message  = "No successful Full or Differential backup was found within the $($config.MaxDiffAgeHours) hour threshold."
            Action   = 'Verify your scheduled Differential/Full backup task is enabled and completing.'
        })
    }
    elseif ($null -eq $anySummary.AgeHours -or $anySummary.AgeHours -gt $config.MaxDiffAgeHours) {
        $findings.Add([PSCustomObject]@{
            Severity = 'Warning'
            Code     = 'STALE_DIFF_BACKUP'
            Message  = "Latest backup ($($anySummary.Method)) is $($anySummary.AgeHours) hours old, exceeding the $($config.MaxDiffAgeHours) hour limit."
            Action   = 'Check scheduled Differential backup execution and review spbackup.log for stalls.'
        })
    }
}

if ($null -ne $attemptSummary -and -not $attemptSummary.Succeeded) {
    $findings.Add([PSCustomObject]@{
        Severity = 'Warning'
        Code     = 'LATEST_ATTEMPT_FAILED'
        Message  = "Most recent backup attempt ($($attemptSummary.Method) in $($attemptSummary.DirectoryName)) did not complete cleanly (Errors: $($attemptSummary.ErrorCount))."
        Action   = "Inspect '$($latestAttempt.DirectoryPath)\spbackup.log' for failing components or SQL/share permissions."
    })
}

if (-not $manifestResult.ManifestFound -and $null -ne $fullSummary) {
    $findings.Add([PSCustomObject]@{
        Severity = 'Warning'
        Code     = 'MANIFEST_UNAVAILABLE'
        Message  = "Could not inspect per-component coverage: $($manifestResult.Error)"
        Action   = "Verify '$($manifestResult.ManifestPath)' exists and has not been pruned."
    })
}

if ($missingCount -gt 0) {
    $findings.Add([PSCustomObject]@{
        Severity = 'Critical'
        Code     = 'UNCOVERED_COMPONENTS'
        Message  = "$missingCount live farm component(s) were not present in the latest Full backup."
        Action   = 'Run a new Full farm backup so newly added databases, web apps, or service apps are protected.'
    })
}

if ($failedCount -gt 0) {
    $findings.Add([PSCustomObject]@{
        Severity = 'Critical'
        Code     = 'FAILED_COMPONENTS'
        Message  = "$failedCount live farm component(s) reported errors inside the latest Full backup."
        Action   = 'Review spbackup.log for the affected components and re-run Backup-SPFarm.'
    })
}

$overallStatus = 'Healthy'
if (@($findings | Where-Object { $_.Severity -eq 'Critical' }).Count -gt 0) {
    $overallStatus = 'Critical'
}
elseif ($findings.Count -gt 0) {
    $overallStatus = 'Warning'
}

$farmBuild = Get-SafeProperty -InputObject $farm -Name 'BuildVersion'
$report = [PSCustomObject]@{
    Title           = 'SharePoint farm backup audit'
    AuditedAtUtc    = $nowUtc.ToString('o')
    OverallStatus   = $overallStatus
    BackupDirectory = $config.BackupDirectory
    Thresholds      = [PSCustomObject]@{
        MaxFullAgeHours   = $config.MaxFullAgeHours
        MaxDiffAgeHours   = $config.MaxDiffAgeHours
        IncludeConfigOnly = $config.IncludeConfigOnly
    }
    Farm            = [PSCustomObject]@{
        Id           = ConvertTo-NormalizedGuid ([string](Get-SafeProperty -InputObject $farm -Name 'Id'))
        Name         = [string](Get-SafeProperty -InputObject $farm -Name 'Name' -Default '')
        BuildVersion = if ($null -ne $farmBuild) { $farmBuild.ToString() } else { '' }
        ServerCount  = $servers.Count
    }
    Backups         = [PSCustomObject]@{
        TotalHistoryEntries  = $history.Count
        LatestAttempt        = $attemptSummary
        LatestSuccessfulFull = $fullSummary
        LatestSuccessfulAny  = $anySummary
    }
    CoverageSummary = [PSCustomObject]@{
        Total             = $coverageList.Count
        Covered           = $coveredCount
        MissingFromBackup = $missingCount
        FailedInBackup    = $failedCount
        Unknown           = $unknownCount
    }
    Components      = @($coverageList)
    Findings        = @($findings)
}

if ($config.Json) {
    $report | ConvertTo-Json -Depth 8
}
else {
    Write-Output (Format-HumanReport -Report $report)
}

if ($overallStatus -eq 'Healthy') {
    exit 0
}
exit 1
